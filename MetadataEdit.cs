using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using System;
using System.ComponentModel.Design;
using Task = System.Threading.Tasks.Task;
using System.Text.RegularExpressions;
using System.Linq;
using EnvDTE;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Data;
using System.Text;
using System.Drawing;

namespace CppMetadataEditor
{
    internal sealed class MetadataEdit
    {
        public const int CommandId = 0x0100;

        public static readonly Guid CommandSet = new Guid("ed04a4eb-ccf7-4402-ad84-92ac998c7621");

        private readonly AsyncPackage package;

        private MetadataEdit(AsyncPackage package, OleMenuCommandService commandService)
        {
            this.package = package ?? throw new ArgumentNullException(nameof(package));
            commandService = commandService ?? throw new ArgumentNullException(nameof(commandService));

            var menuCommandID = new CommandID(CommandSet, CommandId);
            var menuItem = new MenuCommand(this.Execute, menuCommandID);
            commandService.AddCommand(menuItem);
        }

        public static MetadataEdit Instance
        {
            get;
            private set;
        }

        private Microsoft.VisualStudio.Shell.IAsyncServiceProvider ServiceProvider
        {
            get
            {
                return this.package;
            }
        }

        public static async Task InitializeAsync(AsyncPackage package)
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(package.DisposalToken);

            OleMenuCommandService commandService = await package.GetServiceAsync(typeof(IMenuCommandService)) as OleMenuCommandService;
            Instance = new MetadataEdit(package, commandService);
        }

        private void Execute(object sender, EventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();

            try
            {
                DTE dte = (DTE)Microsoft.VisualStudio.Shell.Package.GetGlobalService(typeof(DTE));
                if (dte == null || dte.ActiveDocument == null)
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        "No active document found.",
                        "Error",
                        OLEMSGICON.OLEMSGICON_CRITICAL,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                Document activeDoc = dte.ActiveDocument;
                if (!activeDoc.FullName.EndsWith(".cpp", StringComparison.OrdinalIgnoreCase) &&
                    !activeDoc.FullName.EndsWith(".cc", StringComparison.OrdinalIgnoreCase) &&
                    !activeDoc.FullName.EndsWith(".h", StringComparison.OrdinalIgnoreCase) &&
                    !activeDoc.FullName.EndsWith(".hh", StringComparison.OrdinalIgnoreCase))
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        "Active document is not a C++ file.",
                        "Error",
                        OLEMSGICON.OLEMSGICON_CRITICAL,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                TextDocument textDoc = activeDoc.Object("TextDocument") as TextDocument;
                if (textDoc == null)
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        "Cannot access text document.",
                        "Error",
                        OLEMSGICON.OLEMSGICON_CRITICAL,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                var selection = textDoc.Selection;
                int line = selection.AnchorPoint.Line;
                int column = selection.AnchorPoint.LineCharOffset;

                string fileContent = textDoc.StartPoint.CreateEditPoint().GetText(textDoc.EndPoint);
                string[] lines = fileContent.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);

                string block = ExtractMetadataBlock(lines, line - 1);
                if (string.IsNullOrEmpty(block))
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        "No metadata block found at cursor.",
                        "MetadataEdit",
                        OLEMSGICON.OLEMSGICON_WARNING,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                var metadata = ParseMetadataBlockToTable(block);
                if (metadata.Table.Count == 0)
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        "No metadata entries found in block.",
                        "MetadataEdit",
                        OLEMSGICON.OLEMSGICON_WARNING,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                var members = GetStructMembers(fileContent, metadata.StructName);
                if (members.Count == 0)
                {
                    VsShellUtilities.ShowMessageBox(
                        this.package,
                        $"No class or struct definition found for '{metadata.StructName}'.",
                        "MetadataEdit",
                        OLEMSGICON.OLEMSGICON_WARNING,
                        OLEMSGBUTTON.OLEMSGBUTTON_OK,
                        OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
                    return;
                }

                ShowMetadataTableEditor(activeDoc, lines, line - 1, metadata.StructName, metadata.Table, fileContent, metadata.Indent, metadata.NonMetadataLines, metadata.Terminators);
            }
            catch (Exception ex)
            {
                VsShellUtilities.ShowMessageBox(
                    this.package,
                    $"Error: {ex.Message}",
                    "Error",
                    OLEMSGICON.OLEMSGICON_CRITICAL,
                    OLEMSGBUTTON.OLEMSGBUTTON_OK,
                    OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
            }
        }

        private static string ExtractMetadataBlock(string[] lines, int cursorLine)
        {
            int start = cursorLine;
            while (start >= 0 && !ContainsBrace(lines[start], '{')) start--;
            if (start < 0) return null;

            int end = start;
            int braceCount = 0;
            bool foundOpen = false;
            for (; end < lines.Length; end++)
            {
                string line = lines[end];
                int pos = 0;
                while (pos < line.Length)
                {
                    if (IsInCommentOrString(line, pos))
                    {
                        pos++;
                        continue;
                    }
                    if (line[pos] == '{')
                    {
                        braceCount++;
                        foundOpen = true;
                    }
                    else if (line[pos] == '}')
                    {
                        braceCount--;
                        if (foundOpen && braceCount == 0)
                        {
                            // Found the matching }
                            break;
                        }
                    }
                    pos++;
                }
                if (braceCount == 0 && foundOpen) break;
            }
            if (end >= lines.Length) return null;

            var blockLines = lines.Skip(start + 1).Take(end - start - 1);
            return string.Join("\n", blockLines);
        }

        private static bool ContainsBrace(string line, char brace)
        {
            int pos = 0;
            while (pos < line.Length)
            {
                if (IsInCommentOrString(line, pos))
                {
                    pos++;
                    continue;
                }
                if (line[pos] == brace) return true;
                pos++;
            }
            return false;
        }

        private static bool IsInCommentOrString(string line, int pos)
        {
            bool inString = false;
            bool inChar = false;
            bool inLineComment = false;
            bool inBlockComment = false;
            for (int i = 0; i <= pos; i++)
            {
                char c = line[i];
                if (inBlockComment)
                {
                    if (c == '*' && i + 1 < line.Length && line[i + 1] == '/')
                    {
                        inBlockComment = false;
                        i++; // Skip /
                    }
                }
                else if (inLineComment)
                {
                    // Line comment continues to end of line
                }
                else if (inString)
                {
                    if (c == '"' && (i == 0 || line[i - 1] != '\\'))
                    {
                        inString = false;
                    }
                }
                else if (inChar)
                {
                    if (c == '\'' && (i == 0 || line[i - 1] != '\\'))
                    {
                        inChar = false;
                    }
                }
                else
                {
                    if (c == '/' && i + 1 < line.Length)
                    {
                        if (line[i + 1] == '/')
                        {
                            inLineComment = true;
                            i++; // Skip /
                        }
                        else if (line[i + 1] == '*')
                        {
                            inBlockComment = true;
                            i++; // Skip *
                        }
                    }
                    else if (c == '"')
                    {
                        inString = true;
                    }
                    else if (c == '\'')
                    {
                        inChar = true;
                    }
                }
            }
            return inString || inChar || inLineComment || inBlockComment;
        }

        private static MetadataTable ParseMetadataBlockToTable(string block)
        {
            var table = new List<List<ArgValue>>();
            var nonMetadataLines = new List<string>();
            string structName = null;
            string indent = null;
            string terminator = null;
            var terminators = new List<string>();
            int pos = 0;
            while (pos < block.Length)
            {
                // Find current line
                int lineStart = pos == 0 ? 0 : block.LastIndexOf('\n', pos - 1) + 1;
                if (lineStart < 0) lineStart = 0;
                int lineEnd = block.IndexOf('\n', lineStart);
                if (lineEnd == -1) lineEnd = block.Length;
                string currentLine = block.Substring(lineStart, lineEnd - lineStart).Trim();

                if (currentLine.StartsWith("//") || currentLine.StartsWith("/*"))
                {
                    // Add comment line to nonMetadataLines
                    string commentLine = block.Substring(lineStart, lineEnd - lineStart + (lineEnd < block.Length ? 1 : 0)).TrimEnd('\r', '\n');
                    nonMetadataLines.Add(commentLine);
                    pos = lineEnd + 1;
                    if (pos > block.Length) pos = block.Length;
                    continue;
                }

                // Find the start of a metadata entry: word( 
                var match = Regex.Match(block.Substring(pos), @"(\w+)\(");
                if (!match.Success)
                {
                    // No more matches, add remaining as non-metadata
                    string remaining = block.Substring(pos);
                    if (!string.IsNullOrWhiteSpace(remaining))
                    {
                        var remainingLines = remaining.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.TrimEnd('\r', '\n'));
                        nonMetadataLines.AddRange(remainingLines);
                    }
                    break;
                }
                int matchStart = pos + match.Index;
                string currentStructName = match.Groups[1].Value;
                if (structName == null)
                {
                    structName = currentStructName;
                }
                if (currentStructName != structName)
                {
                    // Skip if not matching struct name
                    pos = matchStart + match.Length;
                    continue;
                }

                // Now parse the arguments until ); or ),
                int argStart = matchStart + match.Length;
                int braceCount = 1; // We have the opening (
                int endPos = argStart;
                bool inQuote = false;
                while (endPos < block.Length)
                {
                    char c = block[endPos];
                    if (c == '"')
                    {
                        inQuote = !inQuote;
                    }
                    else if (!inQuote)
                    {
                        if (c == '(') braceCount++;
                        else if (c == ')') braceCount--;
                        else if ((c == ';' || c == ',' || c == '}') && braceCount == 0)
                        {
                            // Found the end
                            break;
                        }
                    }
                    endPos++;
                }
                if (endPos > block.Length || (endPos < block.Length && block[endPos] != ';' && block[endPos] != ',' && block[endPos] != '}'))
                {
                    // Invalid, skip
                    pos = matchStart + 1;
                    continue;
                }

                string argsStr = block.Substring(argStart, endPos - argStart - 1);
                var args = SplitArgs(argsStr);

                if (indent == null)
                {
                    int lineStart2 = block.LastIndexOf('\n', matchStart);
                    if (lineStart2 == -1) lineStart2 = 0;
                    else lineStart2++;
                    string linePrefix = block.Substring(lineStart2, matchStart - lineStart2);
                    indent = linePrefix;
                }

                if (terminator == null)
                {
                    terminator = endPos < block.Length ? block[endPos].ToString() : "}";
                }

                terminators.Add(endPos < block.Length ? block[endPos].ToString() : "}");

                table.Add(args);

                // Add any non-metadata before this match
                string before = block.Substring(pos, matchStart - pos);
                if (!string.IsNullOrWhiteSpace(before))
                {
                    var beforeLines = before.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None).Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.TrimEnd('\r', '\n'));
                    nonMetadataLines.AddRange(beforeLines);
                }

                pos = Math.Min(endPos + 1, block.Length); // After ;
            }
            return new MetadataTable { StructName = structName, Table = table, Indent = indent ?? "\t", NonMetadataLines = nonMetadataLines, Terminator = terminator ?? ";", Terminators = terminators };
        }

        private static List<ArgValue> SplitArgs(string args)
        {
            var result = new List<ArgValue>();
            var sb = new StringBuilder();
            bool inQuote = false;
            bool hasQuotes = false;
            foreach (char c in args)
            {
                if (c == '"')
                {
                    inQuote = !inQuote;
                    hasQuotes = true;
                }
                if (c == ',' && !inQuote)
                {
                    result.Add(new ArgValue { Value = sb.ToString().Trim().Trim('"'), HasQuotes = hasQuotes });
                    sb.Clear();
                    hasQuotes = false;
                }
                else
                {
                    sb.Append(c);
                }
            }
            if (sb.Length > 0)
                result.Add(new ArgValue { Value = sb.ToString().Trim().Trim('"'), HasQuotes = hasQuotes });
            return result;
        }

        private void ShowMetadataTableEditor(Document activeDoc, string[] lines, int cursorLine, string structName, List<List<ArgValue>> table, string fileContent, string indent, List<string> nonMetadataLines, List<string> terminators)
        {
            var dataTable = new DataTable();
            dataTable.Columns.Add("序号", typeof(int));
            var members = GetStructMembers(fileContent, structName);
            if (table.Count > 0 && members.Count == table[0].Count)
            {
                for (int i = 0; i < members.Count; i++)
                {
                    dataTable.Columns.Add(members[i], typeof(string));
                }
            }
            else
            {
                for (int i = 0; i < table[0].Count; i++)
                {
                    dataTable.Columns.Add($"Column{i + 1}", typeof(string));
                }
            }
            int rowIndex = 0;
            foreach (var row in table)
            {
                var newRow = dataTable.NewRow();
                newRow["序号"] = ++rowIndex;
                for (int i = 0; i < row.Count; i++)
                {
                    newRow[i + 1] = row[i].Value;
                }
                dataTable.Rows.Add(newRow);
            }

            var form = new Form
            {
                Text = $"Metadata Table Editor - {structName}",
                Size = new Size(800, 600),
                StartPosition = FormStartPosition.CenterScreen
            };

            var menuStrip = new MenuStrip();
            var fileMenu = new ToolStripMenuItem("保存");
            var editMenu = new ToolStripMenuItem("编辑");
            var toolsMenu = new ToolStripMenuItem("工具");
            var helpMenu = new ToolStripMenuItem("说明");
            menuStrip.Items.Add(fileMenu);
            menuStrip.Items.Add(editMenu);
            menuStrip.Items.Add(toolsMenu);
            menuStrip.Items.Add(helpMenu);
            form.MainMenuStrip = menuStrip;
            form.Controls.Add(menuStrip);

            var dataGridView = new DataGridView
            {
                DataSource = dataTable,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = true,
                ReadOnly = false,
                ColumnHeadersVisible = true,
                Dock = DockStyle.None,
                Top = menuStrip.Height,
                Left = 0,
                Width = form.ClientSize.Width,
                Height = form.ClientSize.Height - menuStrip.Height,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToResizeRows = false,
                AllowUserToResizeColumns = true,
                EnableHeadersVisualStyles = false
            };

            dataGridView.ColumnHeadersDefaultCellStyle.Font = new Font(dataGridView.Font, FontStyle.Bold);
            dataGridView.ColumnHeadersDefaultCellStyle.BackColor = Color.LightGray;
            dataGridView.DefaultCellStyle.BackColor = Color.FromArgb(248, 248, 248);
            dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(236, 236, 236);

            form.Controls.Add(dataGridView);

            bool isModified = false;

            Action saveAction = () =>
            {
                ThreadHelper.ThrowIfNotOnUIThread();

                var newTable = new List<List<ArgValue>>();
                foreach (DataGridViewRow row in dataGridView.Rows)
                {
                    if (!row.IsNewRow)
                    {
                        var rowData = new List<ArgValue>();
                        for (int i = 1; i < row.Cells.Count; i++)
                        {
                            string val = row.Cells[i].Value?.ToString() ?? "";
                            bool hasQuotes = table.Count > 0 ? table[0][i - 1].HasQuotes : false;
                            rowData.Add(new ArgValue { Value = val, HasQuotes = hasQuotes });
                        }
                        newTable.Add(rowData);
                    }
                }

                string newBlock = TableToMetadataBlock(structName, newTable, indent, nonMetadataLines, terminators);

                string newContent = ReplaceMetadataBlock(fileContent, cursorLine, newBlock);

                TextDocument textDoc = activeDoc.Object("TextDocument") as TextDocument;
                textDoc.StartPoint.CreateEditPoint().ReplaceText(textDoc.EndPoint, newContent, (int)EnvDTE.vsEPReplaceTextOptions.vsEPReplaceTextKeepMarkers);

                activeDoc.Save();

                isModified = false;
            };

            var saveMenuItem = new ToolStripMenuItem("写回文件", null, (s, e) =>
            {
                dataGridView.EndEdit();
                saveAction();
                form.Close();
            });
            fileMenu.DropDownItems.Add(saveMenuItem);

            var copyMenuItem = new ToolStripMenuItem("复制", null, (s, e) => Copy(dataGridView)) { ShortcutKeys = Keys.Control | Keys.C };
            var pasteMenuItem = new ToolStripMenuItem("粘贴", null, (s, e) => Paste(dataGridView, ref isModified)) { ShortcutKeys = Keys.Control | Keys.V };
            var cutMenuItem = new ToolStripMenuItem("剪切", null, (s, e) => Cut(dataGridView, ref isModified)) { ShortcutKeys = Keys.Control | Keys.X };
            var addRowMenuItem = new ToolStripMenuItem("添加行", null, (s, e) =>
            {
                dataTable.Rows.Add();
                UpdateRowNumbers();
                isModified = true;
            });
            var insertRowMenuItem = new ToolStripMenuItem("插入行", null, (s, e) =>
            {
                int index = dataGridView.CurrentRow?.Index ?? dataGridView.Rows.Count;
                dataTable.Rows.InsertAt(dataTable.NewRow(), index);
                UpdateRowNumbers();
                isModified = true;
            });
            var deleteRowMenuItem = new ToolStripMenuItem("删除行", null, (s, e) =>
            {
                if (dataGridView.SelectedRows.Count > 0)
                {
                    foreach (DataGridViewRow row in dataGridView.SelectedRows)
                    {
                        if (!row.IsNewRow) dataGridView.Rows.Remove(row);
                    }
                    UpdateRowNumbers();
                    isModified = true;
                }
            });
            editMenu.DropDownItems.Add(copyMenuItem);
            editMenu.DropDownItems.Add(pasteMenuItem);
            editMenu.DropDownItems.Add(cutMenuItem);
            editMenu.DropDownItems.Add(new ToolStripSeparator());
            editMenu.DropDownItems.Add(addRowMenuItem);
            editMenu.DropDownItems.Add(insertRowMenuItem);
            editMenu.DropDownItems.Add(deleteRowMenuItem);

            var findMenuItem = new ToolStripMenuItem("查找", null, (s, e) => ShowFindDialog()) { ShortcutKeys = Keys.Control | Keys.F };
            var replaceMenuItem = new ToolStripMenuItem("替换", null, (s, e) => ShowReplaceDialog()) { ShortcutKeys = Keys.Control | Keys.H };

            toolsMenu.DropDownItems.Add(findMenuItem);
            toolsMenu.DropDownItems.Add(replaceMenuItem);

            var helpMenuItem = new ToolStripMenuItem("支持的数据类型", null, (s, e) =>
            {
                MessageBox.Show("插件支持以下数据类型：\n" +
                    "string, BOOL, bool, int, uint, int8, int16, int32, int64, uint8, uint16, uint32, uint64, float, double, real",
                    "支持的数据类型",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
            helpMenu.DropDownItems.Add(helpMenuItem);

            var contextMenu = new ContextMenuStrip();
            var contextCopyMenuItem = new ToolStripMenuItem("复制", null, (s, e) => Copy(dataGridView));
            var contextPasteMenuItem = new ToolStripMenuItem("粘贴", null, (s, e) => Paste(dataGridView, ref isModified));
            var contextCutMenuItem = new ToolStripMenuItem("剪切", null, (s, e) => Cut(dataGridView, ref isModified));
            var contextAddRowMenuItem = new ToolStripMenuItem("添加行", null, (s, e) =>
            {
                dataTable.Rows.Add();
                UpdateRowNumbers();
                isModified = true;
            });
            var contextInsertRowMenuItem = new ToolStripMenuItem("插入行", null, (s, e) =>
            {
                int index = dataGridView.CurrentRow?.Index ?? dataGridView.Rows.Count;
                dataTable.Rows.InsertAt(dataTable.NewRow(), index);
                UpdateRowNumbers();
                isModified = true;
            });
            var contextDeleteRowMenuItem = new ToolStripMenuItem("删除行", null, (s, e) =>
            {
                if (dataGridView.SelectedRows.Count > 0)
                {
                    foreach (DataGridViewRow row in dataGridView.SelectedRows)
                    {
                        if (!row.IsNewRow) dataGridView.Rows.Remove(row);
                    }
                    UpdateRowNumbers();
                    isModified = true;
                }
            });
            contextMenu.Items.Add(contextCopyMenuItem);
            contextMenu.Items.Add(contextPasteMenuItem);
            contextMenu.Items.Add(contextCutMenuItem);
            contextMenu.Items.Add(new ToolStripSeparator());
            contextMenu.Items.Add(contextAddRowMenuItem);
            contextMenu.Items.Add(contextInsertRowMenuItem);
            contextMenu.Items.Add(contextDeleteRowMenuItem);
            dataGridView.ContextMenuStrip = contextMenu;

            using (var graphics = dataGridView.CreateGraphics())
            {
                foreach (DataGridViewColumn col in dataGridView.Columns)
                {
                    int headerWidth = TextRenderer.MeasureText(col.HeaderText, dataGridView.Font).Width + 20;
                    int totalValueWidth = 0;
                    int count = 0;
                    foreach (DataGridViewRow row in dataGridView.Rows)
                    {
                        if (row.Cells[col.Index].Value != null)
                        {
                            string text = row.Cells[col.Index].Value.ToString();
                            totalValueWidth += TextRenderer.MeasureText(text, dataGridView.Font).Width;
                            count++;
                        }
                    }
                    int avgWidth = count > 0 ? totalValueWidth / count : 0;
                    int maxWidth = 250;
                    int width = Math.Max(headerWidth, Math.Min(avgWidth + 20, maxWidth));
                    col.Width = width;
                }
            }

            if (dataGridView.Columns.Contains("序号"))
            {
                dataGridView.Columns["序号"].ReadOnly = true;
                dataGridView.Columns["序号"].SortMode = DataGridViewColumnSortMode.NotSortable;
            }

            for (int i = 1; i < dataGridView.Columns.Count; i++)
            {
                dataGridView.Columns[i].SortMode = DataGridViewColumnSortMode.Programmatic;
            }

            var columnSortOrders = new Dictionary<int, SortOrder>();

            dataGridView.ColumnHeaderMouseClick += (s, e) =>
            {
                if (e.ColumnIndex == 0) return;
                if (!columnSortOrders.ContainsKey(e.ColumnIndex))
                {
                    columnSortOrders[e.ColumnIndex] = SortOrder.None;
                }
                SortOrder current = columnSortOrders[e.ColumnIndex];
                SortOrder next = current == SortOrder.Ascending ? SortOrder.Descending : SortOrder.Ascending;
                columnSortOrders[e.ColumnIndex] = next;

                bool isNumeric = !table[0][e.ColumnIndex - 1].HasQuotes;
                List<object[]> sortedValues;
                if (isNumeric)
                {
                    sortedValues = dataTable.Rows.Cast<DataRow>().OrderBy(row =>
                    {
                        string val = row[e.ColumnIndex]?.ToString() ?? "";
                        return double.TryParse(val, out double d) ? d : double.MaxValue;
                    }).Select(row =>
                    {
                        var values = new object[dataTable.Columns.Count];
                        for (int j = 0; j < dataTable.Columns.Count; j++)
                        {
                            values[j] = row[j];
                        }
                        return values;
                    }).ToList();
                }
                else
                {
                    sortedValues = dataTable.Rows.Cast<DataRow>().OrderBy(row => row[e.ColumnIndex]?.ToString() ?? "").Select(row =>
                    {
                        var values = new object[dataTable.Columns.Count];
                        for (int j = 0; j < dataTable.Columns.Count; j++)
                        {
                            values[j] = row[j];
                        }
                        return values;
                    }).ToList();
                }
                if (next == SortOrder.Descending)
                {
                    sortedValues.Reverse();
                }

                for (int i = 0; i < sortedValues.Count; i++)
                {
                    for (int j = 0; j < dataTable.Columns.Count; j++)
                    {
                        dataTable.Rows[i][j] = sortedValues[i][j];
                    }
                }
                UpdateRowNumbers();
                dataGridView.Refresh();
                dataGridView.InvalidateColumn(e.ColumnIndex);
            };

            dataGridView.CellPainting += (s, e) =>
            {
                if (e.RowIndex == -1) // Header row
                {
                    e.PaintBackground(e.ClipBounds, true);
                    string text = e.Value?.ToString() ?? "";
                    Size textSize = TextRenderer.MeasureText(text, e.CellStyle.Font);
                    int textY = e.CellBounds.Y + (e.CellBounds.Height - textSize.Height) / 2;
                    e.Graphics.DrawString(text, e.CellStyle.Font, Brushes.Black, e.CellBounds.X, textY);
                    // Draw arrow if sorted
                    if (e.ColumnIndex > 0 && columnSortOrders.ContainsKey(e.ColumnIndex) && columnSortOrders[e.ColumnIndex] != SortOrder.None)
                    {
                        int arrowX = e.CellBounds.X + textSize.Width + 2; // Tight next to text
                        int arrowY = textY + (textSize.Height - 8) / 2; // Center arrow relative to text height
                        if (columnSortOrders[e.ColumnIndex] == SortOrder.Ascending)
                        {
                            // Draw up arrow
                            e.Graphics.FillPolygon(Brushes.Black, new Point[] { new Point(arrowX, arrowY + 8), new Point(arrowX + 4, arrowY), new Point(arrowX + 8, arrowY + 8) });
                        }
                        else
                        {
                            // Draw down arrow
                            e.Graphics.FillPolygon(Brushes.Black, new Point[] { new Point(arrowX, arrowY), new Point(arrowX + 4, arrowY + 8), new Point(arrowX + 8, arrowY) });
                        }
                    }
                    e.Handled = true;
                }
            };

            dataGridView.CellBeginEdit += (s, e) =>
            {
                if (dataGridView.Columns[e.ColumnIndex].Name == "序号")
                {
                    e.Cancel = true;
                }
            };

            dataGridView.CellValueChanged += (s, e) =>
            {
                isModified = true;
            };

            dataGridView.Sorted += (s, e) =>
            {
                for (int i = 0; i < dataGridView.Rows.Count; i++)
                {
                    dataGridView.Rows[i].Cells["序号"].Value = i + 1;
                }
                isModified = true;
            };

            void UpdateMenuItems()
            {
                bool hasSelectedCells = dataGridView.SelectedCells.Cast<DataGridViewCell>().Any(c => c.ColumnIndex > 0);
                bool hasClipboardText = false;
                try
                {
                    hasClipboardText = !string.IsNullOrEmpty(Clipboard.GetText());
                }
                catch
                {

                }

                copyMenuItem.Enabled = hasSelectedCells;
                cutMenuItem.Enabled = hasSelectedCells;
                pasteMenuItem.Enabled = hasClipboardText;
                deleteRowMenuItem.Enabled = dataGridView.SelectedRows.Count > 0;

                contextCopyMenuItem.Enabled = hasSelectedCells;
                contextCutMenuItem.Enabled = hasSelectedCells;
                contextPasteMenuItem.Enabled = hasClipboardText;
                contextDeleteRowMenuItem.Enabled = dataGridView.SelectedRows.Count > 0;
            }

            dataGridView.SelectionChanged += (s, e) => UpdateMenuItems();
            dataGridView.CellEnter += (s, e) => UpdateMenuItems(); // In case selection changes via keyboard

            UpdateMenuItems(); // Initial update

            form.FormClosing += (s, e) =>
            {
                dataGridView.EndEdit();
                if (isModified)
                {
                    var result = MessageBox.Show("数据已被修改。是否写回文件？", "确认", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                    if (result == DialogResult.Yes)
                    {
                        saveAction();
                    }
                    else if (result == DialogResult.Cancel)
                    {
                        e.Cancel = true;
                    }
                }
            };

            form.ShowDialog();

            void Copy(DataGridView dgv)
            {
                var selectedCells = dgv.SelectedCells.Cast<DataGridViewCell>().Where(c => c.ColumnIndex > 0).OrderBy(c => c.RowIndex).ThenBy(c => c.ColumnIndex).ToList();
                if (selectedCells.Count == 0) return;
                var sb = new StringBuilder();
                int currentRow = -1;
                foreach (var cell in selectedCells)
                {
                    if (cell.RowIndex != currentRow)
                    {
                        if (currentRow != -1) sb.AppendLine();
                        currentRow = cell.RowIndex;
                    }
                    else
                    {
                        sb.Append('\t');
                    }
                    sb.Append(cell.Value?.ToString() ?? "");
                }
                Clipboard.SetText(sb.ToString());
            }

            void Paste(DataGridView dgv, ref bool modified)
            {
                string clipboardText = Clipboard.GetText();
                if (!string.IsNullOrEmpty(clipboardText))
                {
                    var selectedCells = dgv.SelectedCells.Cast<DataGridViewCell>().Where(c => c.ColumnIndex > 0).OrderBy(c => c.RowIndex).ThenBy(c => c.ColumnIndex).ToList();
                    if (selectedCells.Count == 0) return;
                    var clipboardLines = clipboardText.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    var values = new List<string>();
                    foreach (var line in clipboardLines)
                    {
                        values.AddRange(line.Split('\t'));
                    }
                    for (int i = 0; i < Math.Min(values.Count, selectedCells.Count); i++)
                    {
                        selectedCells[i].Value = values[i];
                    }
                    modified = true;
                }
            }

            void Cut(DataGridView dgv, ref bool modified)
            {
                Copy(dgv);
                foreach (DataGridViewCell cell in dgv.SelectedCells)
                {
                    if (cell.ColumnIndex > 0)
                    {
                        cell.Value = "";
                    }
                }
                modified = true;
            }

            void UpdateRowNumbers()
            {
                for (int i = 0; i < dataGridView.Rows.Count; i++)
                {
                    dataGridView.Rows[i].Cells["序号"].Value = i + 1;
                }
            }

            void ShowFindDialog()
            {
                using (var findForm = new Form
                {
                    Text = "查找",
                    Size = new Size(300, 180),
                    StartPosition = FormStartPosition.CenterParent,
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    MaximizeBox = false,
                    MinimizeBox = false,
                    KeyPreview = true
                })
                {
                    var textBox = new TextBox { Location = new Point(10, 10), Width = 260 };
                    var forwardRadio = new RadioButton { Text = "向前", Location = new Point(10, 40), Checked = false, Width = 80 };
                    var backwardRadio = new RadioButton { Text = "向后", Location = new Point(100, 40), Checked = true, Width = 80 };
                    var exactMatchCheckBox = new CheckBox { Text = "完全匹配", Location = new Point(10, 70), Checked = false };
                    var findButton = new Button { Text = "查找", Location = new Point(200, 100), DialogResult = DialogResult.None };

                    string placeholder = "请输入查找内容";
                    textBox.Text = placeholder;
                    textBox.ForeColor = Color.Gray;

                    textBox.Enter += (s, e) =>
                    {
                        if (textBox.Text == placeholder)
                        {
                            textBox.Text = "";
                            textBox.ForeColor = Color.Black;
                        }
                    };

                    textBox.Leave += (s, e) =>
                    {
                        if (string.IsNullOrWhiteSpace(textBox.Text))
                        {
                            textBox.Text = placeholder;
                            textBox.ForeColor = Color.Gray;
                        }
                    };

                    findForm.Controls.Add(textBox);
                    findForm.Controls.Add(forwardRadio);
                    findForm.Controls.Add(backwardRadio);
                    findForm.Controls.Add(exactMatchCheckBox);
                    findForm.Controls.Add(findButton);

                    findButton.Click += (s, e) =>
                    {
                        string searchText = textBox.Text;
                        if (searchText == placeholder || string.IsNullOrWhiteSpace(searchText)) return;
                        bool forward = forwardRadio.Checked;
                        bool exactMatch = exactMatchCheckBox.Checked;
                        FindInGrid(searchText, forward, exactMatch, out bool found, out int row, out int col, out string value);
                        if (found)
                        {
                            dataGridView.CurrentCell = dataGridView.Rows[row].Cells[col];
                            dataGridView.Rows[row].Cells[col].Selected = true;
                        }
                        else
                        {
                            MessageBox.Show("未找到匹配项。", "查找", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                    };

                    findForm.KeyDown += (s, e) =>
                    {
                        if (e.KeyCode == Keys.Escape)
                        {
                            findForm.Close();
                        }
                    };

                    findForm.ShowDialog(form);
                }
            }

            void FindInGrid(string searchText, bool forward, bool exactMatch, out bool found, out int row, out int col, out string value)
            {
                found = false;
                row = -1;
                col = -1;
                value = null;

                if (string.IsNullOrEmpty(searchText)) return;

                int startRow = dataGridView.CurrentCell?.RowIndex ?? 0;
                int startCol = dataGridView.CurrentCell?.ColumnIndex ?? 0;

                int currentRow = startRow;
                int currentCol = startCol;

                Func<string, bool> matchFunc = exactMatch
                    ? (Func<string, bool>)(cellValue => cellValue == searchText)
                    : (cellValue => cellValue.Contains(searchText));

                // Note: The 'forward' parameter corresponds to the "向后" (backward) radio button in the UI.
                // When forward = true, it searches upward (backward in user perspective).
                // When forward = false, it searches downward (forward in user perspective).
                // This is because the UI radio button for "向前" (forward) has Checked = false by default,
                // so forward = false means user selected "向前", which should search downward.
                if (forward)
                {
                    // Backward search (upward) - corresponds to user selecting "向后"
                    currentCol--;
                    if (currentCol < 0)
                    {
                        currentCol = dataGridView.Columns.Count - 1;
                        currentRow--;
                    }
                    for (; currentRow >= 0; currentRow--)
                    {
                        for (; currentCol >= 0; currentCol--)
                        {
                            string cellValue = dataGridView.Rows[currentRow].Cells[currentCol].Value?.ToString() ?? "";
                            if (matchFunc(cellValue))
                            {
                                found = true;
                                row = currentRow;
                                col = currentCol;
                                value = cellValue;
                                return;
                            }
                        }
                        currentCol = dataGridView.Columns.Count - 1;
                    }
                }
                else
                {
                    // Forward search (downward) - corresponds to user selecting "向前"
                    currentCol++;
                    if (currentCol >= dataGridView.Columns.Count)
                    {
                        currentCol = 0;
                        currentRow++;
                    }
                    for (; currentRow < dataGridView.Rows.Count; currentRow++)
                    {
                        for (; currentCol < dataGridView.Columns.Count; currentCol++)
                        {
                            string cellValue = dataGridView.Rows[currentRow].Cells[currentCol].Value?.ToString() ?? "";
                            if (matchFunc(cellValue))
                            {
                                found = true;
                                row = currentRow;
                                col = currentCol;
                                value = cellValue;
                                return;
                            }
                        }
                        currentCol = 0;
                    }
                }
            }

            void ShowReplaceDialog()
            {
                using (var replaceForm = new Form
                {
                    Text = "替换",
                    Size = new Size(350, 220),
                    StartPosition = FormStartPosition.CenterParent,
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    MaximizeBox = false,
                    MinimizeBox = false,
                    KeyPreview = true
                })
                {
                    var findTextBox = new TextBox { Location = new Point(10, 10), Width = 310 };
                    var replaceTextBox = new TextBox { Location = new Point(10, 40), Width = 310 };
                    var forwardRadio = new RadioButton { Text = "向前", Location = new Point(10, 70), Checked = false, Width = 80 };
                    var backwardRadio = new RadioButton { Text = "向后", Location = new Point(100, 70), Checked = true, Width = 80 };
                    var exactMatchCheckBox = new CheckBox { Text = "完全匹配", Location = new Point(10, 100), Checked = true };
                    var findNextButton = new Button { Text = "查找下一个", Location = new Point(10, 130), Width = 100 };
                    var replaceButton = new Button { Text = "替换", Location = new Point(120, 130), Width = 80, Enabled = false };
                    var replaceAllButton = new Button { Text = "全部替换", Location = new Point(210, 130), Width = 80 };

                    string findPlaceholder = "请输入查找内容";
                    findTextBox.Text = findPlaceholder;
                    findTextBox.ForeColor = Color.Gray;

                    findTextBox.Enter += (s, e) =>
                    {
                        if (findTextBox.Text == findPlaceholder)
                        {
                            findTextBox.Text = "";
                            findTextBox.ForeColor = Color.Black;
                        }
                    };

                    findTextBox.Leave += (s, e) =>
                    {
                        if (string.IsNullOrWhiteSpace(findTextBox.Text))
                        {
                            findTextBox.Text = findPlaceholder;
                            findTextBox.ForeColor = Color.Gray;
                        }
                    };

                    string replacePlaceholder = "请输入替换内容";
                    replaceTextBox.Text = replacePlaceholder;
                    replaceTextBox.ForeColor = Color.Gray;

                    replaceTextBox.Enter += (s, e) =>
                    {
                        if (replaceTextBox.Text == replacePlaceholder)
                        {
                            replaceTextBox.Text = "";
                            replaceTextBox.ForeColor = Color.Black;
                        }
                    };

                    replaceTextBox.Leave += (s, e) =>
                    {
                        if (string.IsNullOrWhiteSpace(replaceTextBox.Text))
                        {
                            replaceTextBox.Text = replacePlaceholder;
                            replaceTextBox.ForeColor = Color.Gray;
                        }
                    };

                    replaceForm.Controls.Add(findTextBox);
                    replaceForm.Controls.Add(replaceTextBox);
                    replaceForm.Controls.Add(forwardRadio);
                    replaceForm.Controls.Add(backwardRadio);
                    replaceForm.Controls.Add(exactMatchCheckBox);
                    replaceForm.Controls.Add(findNextButton);
                    replaceForm.Controls.Add(replaceButton);
                    replaceForm.Controls.Add(replaceAllButton);

                    string lastFoundValue = null;
                    int lastFoundRow = -1;
                    int lastFoundCol = -1;

                    findNextButton.Click += (s, e) =>
                    {
                        string searchText = findTextBox.Text;
                        if (searchText == findPlaceholder || string.IsNullOrWhiteSpace(searchText)) return;
                        bool forward = forwardRadio.Checked;
                        bool exactMatch = exactMatchCheckBox.Checked;
                        FindInGrid(searchText, forward, exactMatch, out bool found, out int row, out int col, out string value);
                        if (found)
                        {
                            dataGridView.CurrentCell = dataGridView.Rows[row].Cells[col];
                            dataGridView.Rows[row].Cells[col].Selected = true;
                        }
                        else
                        {
                            MessageBox.Show("未找到匹配项。", "查找", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        lastFoundRow = found ? row : -1;
                        lastFoundCol = found ? col : -1;
                        lastFoundValue = found ? value : null;
                        replaceButton.Enabled = found;
                    };

                    replaceButton.Click += (s, e) =>
                    {
                        if (lastFoundRow >= 0 && lastFoundCol >= 0)
                        {
                            dataGridView.Rows[lastFoundRow].Cells[lastFoundCol].Value = replaceTextBox.Text;
                            isModified = true;
                            lastFoundValue = null;
                            replaceButton.Enabled = false;
                        }
                    };

                    replaceAllButton.Click += (s, e) =>
                    {
                        string searchText = findTextBox.Text;
                        string replaceText = replaceTextBox.Text;
                        if (searchText == findPlaceholder || string.IsNullOrWhiteSpace(searchText)) return;
                        bool exactMatch = exactMatchCheckBox.Checked;
                        ReplaceAllInGrid(searchText, replaceText, exactMatch);
                    };

                    replaceForm.KeyDown += (s, e) =>
                    {
                        if (e.KeyCode == Keys.Escape)
                        {
                            replaceForm.Close();
                        }
                    };

                    replaceForm.ShowDialog(form);
                }
            }

            void ReplaceAllInGrid(string searchText, string replacementText, bool exactMatch)
            {
                if (string.IsNullOrEmpty(searchText)) return;

                int rowCount = dataGridView.Rows.Count;
                int colCount = dataGridView.Columns.Count;

                Func<string, bool> matchFunc = exactMatch
                    ? (Func<string, bool>)(cellValue => cellValue == searchText)
                    : (cellValue => cellValue.Contains(searchText));

                for (int row = 0; row < rowCount; row++)
                {
                    for (int col = 0; col < colCount; col++)
                    {
                        string cellValue = dataGridView.Rows[row].Cells[col].Value?.ToString() ?? "";
                        if (matchFunc(cellValue))
                        {
                            dataGridView.Rows[row].Cells[col].Value = cellValue.Replace(searchText, replacementText);
                        }
                    }
                }
                isModified = true;
            }
        }

        private static string TableToMetadataBlock(string structName, List<List<ArgValue>> table, string indent, List<string> nonMetadataLines, List<string> terminators)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < table.Count; i++)
            {
                var args = table[i].Select((v, j) => table[0][j].HasQuotes ? $"\"{v.Value}\"" : v.Value);
                string term = i < terminators.Count ? terminators[i] : ";";
                string termStr = term == "}" ? "" : term;
                sb.AppendLine($"{indent}{structName}({string.Join(", ", args)}){termStr}");
            }
            foreach (var line in nonMetadataLines)
            {
                sb.AppendLine(line);
            }
            return sb.ToString();
        }

        private static string ReplaceMetadataBlock(string fileContent, int cursorLine, string newBlock)
        {
            string[] lines = fileContent.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            string block = ExtractMetadataBlock(lines, cursorLine);
            if (string.IsNullOrEmpty(block)) return fileContent;

            int start = cursorLine;
            while (start >= 0 && !ContainsBrace(lines[start], '{')) start--;
            int end = start;
            int braceCount = 0;
            bool foundOpen = false;
            for (; end < lines.Length; end++)
            {
                string line = lines[end];
                int pos = 0;
                while (pos < line.Length)
                {
                    if (IsInCommentOrString(line, pos))
                    {
                        pos++;
                        continue;
                    }
                    if (line[pos] == '{')
                    {
                        braceCount++;
                        foundOpen = true;
                    }
                    else if (line[pos] == '}')
                    {
                        braceCount--;
                        if (foundOpen && braceCount == 0)
                        {
                            // Found the matching }
                            break;
                        }
                    }
                    pos++;
                }
                if (braceCount == 0 && foundOpen) break;
            }

            var newLines = lines.ToList();
            newLines.RemoveRange(start + 1, end - start - 1);
            newLines.InsertRange(start + 1, newBlock.TrimEnd('\r', '\n').Split(new[] { "\r\n", "\n" }, StringSplitOptions.None));
            return string.Join(newLines[0].Contains("\r\n") ? "\r\n" : "\n", newLines);
        }

        private static List<string> GetStructMembers(string fileContent, string structName)
        {
            var members = new List<string>();
            var structRegex = new Regex($@"(?:struct|class)\s+{Regex.Escape(structName)}\s*\{{", RegexOptions.Multiline);
            var match = structRegex.Match(fileContent);
            if (match.Success)
            {
                int start = match.Index + match.Length;
                int braceCount = 1; // We have the opening {
                int end = start;
                while (end < fileContent.Length)
                {
                    char c = fileContent[end];
                    if (c == '{') braceCount++;
                    else if (c == '}') braceCount--;
                    if (braceCount == 0)
                    {
                        // Found the matching }
                        break;
                    }
                    end++;
                }
                if (end < fileContent.Length && fileContent[end] == '}')
                {
                    string body = fileContent.Substring(start, end - start);
                    var topLevel = new StringBuilder();
                    int innerBraceLevel = 0;
                    foreach (char c in body)
                    {
                        if (c == '{') innerBraceLevel++;
                        else if (c == '}') innerBraceLevel--;
                        else if (innerBraceLevel == 0) topLevel.Append(c);
                    }
                    var memberMatches = Regex.Matches(topLevel.ToString(), @"^\s*(?:string|BOOL|bool|int|uint|int8|int16|int32|int64|uint8|uint16|uint32|uint64|float|double|real)\s+(\w+);", RegexOptions.Multiline);
                    foreach (Match m in memberMatches)
                    {
                        members.Add(m.Groups[1].Value);
                    }
                }
            }
            return members;
        }

        private class ArgValue
        {
            public string Value { get; set; }
            public bool HasQuotes { get; set; }
        }

        private class MetadataTable
        {
            public string StructName { get; set; }
            public List<List<ArgValue>> Table { get; set; }
            public string Indent { get; set; }
            public List<string> NonMetadataLines { get; set; }
            public string Terminator { get; set; }
            public List<string> Terminators { get; set; }
        }
    }
}

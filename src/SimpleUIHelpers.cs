using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    internal static class SimpleUi
    {
        internal static readonly Color Ink = Color.FromArgb(34, 48, 65);
        internal static readonly Color Blue = Color.FromArgb(33, 94, 165);
        internal static readonly Color Muted = Color.FromArgb(87, 100, 116);
        internal static readonly Color Error = Color.FromArgb(166, 43, 34);

        internal static T Identify<T>(T control, string name, string accessible) where T : Control
        {
            control.Name = name; control.AccessibleName = accessible; return control;
        }
        internal static Button Button(string name, string text, EventHandler action)
        {
            Button button = Identify(new Button(), name, text);
            button.Text = text; button.AutoSize = true; button.MinimumSize = new Size(84, 29);
            button.Margin = new Padding(3); button.UseVisualStyleBackColor = true;
            if (action != null) button.Click += action;
            return button;
        }
        internal static Label Label(string name, string text)
        {
            Label label = Identify(new Label(), name, text);
            label.Text = text; label.AutoSize = true; label.ForeColor = Ink;
            label.Margin = new Padding(3, 6, 3, 3);
            return label;
        }
        internal static CheckBox Check(string name, string text, bool value)
        {
            CheckBox control = Identify(new CheckBox(), name, text);
            control.Text = text; control.Checked = value; control.AutoSize = true;
            control.Margin = new Padding(6, 8, 12, 3); return control;
        }
        internal static ComboBox Combo(string name, string accessible)
        {
            ComboBox box = Identify(new ScrollSafeComboBox(), name, accessible);
            box.DropDownStyle = ComboBoxStyle.DropDownList; box.Dock = DockStyle.None;
            box.Anchor = AnchorStyles.Top | AnchorStyles.Left; box.Width = 270;
            box.DropDownWidth = 520; box.IntegralHeight = false; box.MaxDropDownItems = 12;
            return box;
        }
        private sealed class ScrollSafeComboBox : ComboBox
        {
            private const int WmMouseWheel = 0x020A;
            private readonly ToolTip selectedValueTip = new ToolTip();
            [DllImport("user32.dll", CharSet = CharSet.Auto)]
            private static extern IntPtr SendMessage(IntPtr hWnd, int message, IntPtr wParam, IntPtr lParam);
            protected override void OnSelectedIndexChanged(EventArgs e)
            {
                base.OnSelectedIndexChanged(e); selectedValueTip.SetToolTip(this, Text); AccessibleDescription = Text;
            }
            protected override void WndProc(ref Message message)
            {
                if (message.Msg == WmMouseWheel && !DroppedDown)
                {
                    Control parent = Parent;
                    while (parent != null)
                    {
                        ScrollableControl scrollable = parent as ScrollableControl;
                        if (scrollable != null && scrollable.AutoScroll)
                        {
                            if (scrollable.IsHandleCreated) SendMessage(scrollable.Handle, message.Msg, message.WParam, message.LParam);
                            return;
                        }
                        parent = parent.Parent;
                    }
                    return;
                }
                base.WndProc(ref message);
            }
            protected override void Dispose(bool disposing)
            {
                if (disposing) selectedValueTip.Dispose();
                base.Dispose(disposing);
            }
        }
        internal static NumericUpDown Header(string name, string accessible)
        {
            NumericUpDown number = Identify(new NumericUpDown(), name, accessible);
            number.Minimum = 1; number.Maximum = 1048576; number.Value = 1;
            number.Width = 74; number.ThousandsSeparator = false; return number;
        }
        internal static DataGridView Grid(string name, string accessible)
        {
            DataGridView grid = Identify(new DataGridView(), name, accessible);
            grid.Dock = DockStyle.Fill; grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.FixedSingle; grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false; grid.AllowUserToOrderColumns = false;
            grid.AutoGenerateColumns = false; grid.ReadOnly = true; grid.MultiSelect = false;
            grid.RowHeadersVisible = false; grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            grid.RowTemplate.Height = 23; grid.ColumnHeadersHeight = 27;
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(232, 239, 247);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Ink;
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(217, 232, 249);
            grid.DefaultCellStyle.SelectionForeColor = Ink;
            return grid;
        }
        internal static TableLayoutPanel Table(int columns)
        {
            TableLayoutPanel panel = new TableLayoutPanel();
            panel.ColumnCount = columns; panel.Dock = DockStyle.Fill; panel.Margin = Padding.Empty;
            panel.Padding = Padding.Empty;
            // A lone auto column retains its preferred width after DPI scaling and a smaller resize.
            if (columns == 1) panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return panel;
        }
        internal static void FitToWorkingArea(Form form)
        {
            Rectangle area = Screen.FromControl(form).WorkingArea;
            form.MinimumSize = new Size(Math.Min(form.MinimumSize.Width, area.Width), Math.Min(form.MinimumSize.Height, area.Height));
            if (form.Width > area.Width || form.Height > area.Height)
            {
                form.Size = new Size(Math.Min(form.Width, area.Width), Math.Min(form.Height, area.Height));
                form.Location = new Point(area.Left + Math.Max(0, (area.Width - form.Width) / 2), area.Top + Math.Max(0, (area.Height - form.Height) / 2));
            }
        }
        internal static string Letter(int index)
        {
            string value = "";
            for (int n = index + 1; n > 0; n = (n - 1) / 26) value = (char)('A' + (n - 1) % 26) + value;
            return value;
        }
        internal static string Column(int index, string header)
        {
            return Letter(index) + "列 · " + (string.IsNullOrEmpty(header) ? "（空表头）" : header);
        }
        internal static string CompareHeaders(IList<string> first, IList<string> other)
        {
            int count = Math.Max(first.Count, other.Count);
            for (int i = 0; i < count; i++)
            {
                if (i >= first.Count) return Letter(i) + "列：比第一张表多出“" + HeaderText(other[i]) + "”";
                if (i >= other.Count) return Letter(i) + "列：缺少第一张表的“" + HeaderText(first[i]) + "”";
                string expected = HeaderNormalizer.Normalize(first[i]), actual = HeaderNormalizer.Normalize(other[i]);
                if (!string.Equals(expected, actual, StringComparison.Ordinal))
                    return Letter(i) + "列：清洗后应为“" + HeaderText(expected) + "”，实际是“" + HeaderText(actual) + "”";
            }
            return "";
        }
        private static string HeaderText(string value) { return string.IsNullOrEmpty(value) ? "空表头" : value; }
        internal static SimpleSheet CopySheet(SimpleSheet value)
        {
            if (value == null) return null;
            return new SimpleSheet { FilePath = value.FilePath, SheetName = value.SheetName,
                HeaderRow = value.HeaderRow, Headers = new List<string>(value.Headers ?? new List<string>()) };
        }
        internal static SimpleRequest Snapshot(SimpleRequest value)
        {
            if (value == null) throw new ArgumentException("请先选择要处理的表。");
            SimpleRequest copy = new SimpleRequest { Mode = value.Mode, Target = CopySheet(value.Target),
                Reference = CopySheet(value.Reference), TargetColumn = value.TargetColumn,
                ReferenceColumn = value.ReferenceColumn, TrimEdges = value.TrimEdges,
                IgnoreCase = value.IgnoreCase, RemoveInvisible = value.RemoveInvisible,
                IgnoreInnerWhitespace = value.IgnoreInnerWhitespace, SortSameFileDuplicates = value.SortSameFileDuplicates, OutputPath = value.OutputPath,
                TempDirectory = value.TempDirectory, MaxRows = value.MaxRows };
            if (value.Sheets != null) foreach (SimpleSheet sheet in value.Sheets) copy.Sheets.Add(CopySheet(sheet));
            return copy;
        }
        internal static void FillPreview(DataGridView grid, IList<string> headers, IList<string[]> rows, int firstRow)
        {
            grid.SuspendLayout();
            try
            {
                grid.Rows.Clear(); grid.Columns.Clear();
                DataGridViewTextBoxColumn number = new DataGridViewTextBoxColumn();
                number.Name = "RowNumber"; number.HeaderText = "行号"; number.Width = 55;
                number.Frozen = true; number.SortMode = DataGridViewColumnSortMode.NotSortable;
                grid.Columns.Add(number);
                for (int i = 0; i < headers.Count; i++)
                {
                    DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
                    column.Name = "Column" + i.ToString(CultureInfo.InvariantCulture);
                    column.HeaderText = Column(i, headers[i]); column.Width = 138;
                    column.SortMode = DataGridViewColumnSortMode.NotSortable; grid.Columns.Add(column);
                }
                foreach (string[] row in rows)
                {
                    object[] values = new object[headers.Count + 1];
                    values[0] = firstRow++;
                    for (int i = 0; i < headers.Count; i++) values[i + 1] = i < row.Length ? row[i] : "";
                    grid.Rows.Add(values);
                }
                grid.ClearSelection();
            }
            finally { grid.ResumeLayout(); }
        }
        internal static List<string[]> Preview(SheetMetadata sheet)
        {
            List<string[]> result = new List<string[]>();
            if (sheet != null) foreach (List<CellData> row in sheet.Preview) result.Add(SimpleData.Preview(row));
            return result;
        }
    }

    internal sealed class SimpleHeaderDialog : Form
    {
        private readonly DataGridView headers = SimpleUi.Grid("HeaderColumns", "导入表头及要保存的列名");
        private readonly RadioButton edit = SimpleUi.Identify(new RadioButton(), "HeaderEditExisting", "编辑当前表头行");
        private readonly RadioButton insert = SimpleUi.Identify(new RadioButton(), "HeaderInsertRow", "插入新的表头行");
        private readonly NumericUpDown row = SimpleUi.Header("HeaderInsertRowNumber", "插入表头的位置");
        private readonly CheckBox deleteTrailing = SimpleUi.Check("HeaderDeleteTrailingColumns", "同时删除后续无表头列", false);
        private readonly int originalRow;
        internal int HeaderRow { get { return insert.Checked ? (int)row.Value : originalRow; } }
        internal bool InsertHeader { get { return insert.Checked; } }
        internal bool DeleteTrailingBlankColumns { get { return deleteTrailing.Checked; } }
        internal List<string> Headers
        {
            get
            {
                List<string> values = new List<string>();
                foreach (DataGridViewRow item in headers.Rows) values.Add(Convert.ToString(item.Cells[2].Value, CultureInfo.InvariantCulture) ?? "");
                return values;
            }
        }

        internal SimpleHeaderDialog(SimpleSheet selected, bool deleteOnly)
        {
            Name = "SimpleHeaderEditor"; AccessibleName = "表头编辑和插入";
            Text = deleteOnly ? "删除所选表的后续无表头列" : "编辑 / 插入所选表的表头";
            Font = new Font("Microsoft YaHei UI", 9F); AutoScaleDimensions = new SizeF(96F, 96F); AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(700, 500); Size = new Size(860, 580); StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false; MaximizeBox = false; ShowInTaskbar = false; originalRow = selected.HeaderRow;
            TableLayoutPanel body = SimpleUi.Table(1); body.Padding = new Padding(10); body.RowCount = 7;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 52)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 36)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 40)); Controls.Add(body);
            Label source = SimpleUi.Label("HeaderSource", "所选源文件：" + selected.FilePath + Environment.NewLine + "工作表：" + selected.SheetName + "；当前导入表头：第 " + selected.HeaderRow + " 行");
            source.AutoSize = false; source.Dock = DockStyle.Fill; source.AutoEllipsis = true; body.Controls.Add(source, 0, 0);
            FlowLayoutPanel modes = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            edit.Text = "编辑第 " + selected.HeaderRow + " 行列名"; edit.AutoSize = true; edit.Checked = true; edit.Margin = new Padding(4, 8, 15, 3);
            insert.Text = "插入新的表头行（原有行下移）"; insert.AutoSize = true; insert.Margin = new Padding(4, 8, 3, 3);
            modes.Controls.Add(edit); modes.Controls.Add(insert); body.Controls.Add(modes, 0, 1);
            FlowLayoutPanel position = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            position.Controls.Add(SimpleUi.Label("HeaderInsertPositionLabel", "插入到第"));
            row.Maximum = string.Equals(System.IO.Path.GetExtension(selected.FilePath), ".xls", StringComparison.OrdinalIgnoreCase) ? 65536 : 1048576;
            row.Value = selected.HeaderRow; row.Enabled = false;
            position.Controls.Add(row); position.Controls.Add(SimpleUi.Label("HeaderInsertPositionSuffix", "行；下方“保存列名”一列可直接修改。")); body.Controls.Add(position, 0, 2);
            insert.CheckedChanged += delegate { row.Enabled = insert.Checked; };
            headers.ReadOnly = deleteOnly; headers.EditMode = DataGridViewEditMode.EditOnEnter;
            headers.Columns.Add(new DataGridViewTextBoxColumn { Name = "HeaderColumnLetter", HeaderText = "物理列", Width = 70, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            headers.Columns.Add(new DataGridViewTextBoxColumn { Name = "HeaderImportedName", HeaderText = "导入列名（原样）", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            headers.Columns.Add(new DataGridViewTextBoxColumn { Name = "HeaderEditedName", HeaderText = "保存列名（点此编辑）", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, ReadOnly = deleteOnly, SortMode = DataGridViewColumnSortMode.NotSortable });
            for (int i = 0; i < selected.Headers.Count; i++) headers.Rows.Add(SimpleUi.Letter(i), selected.Headers[i], selected.Headers[i]);
            if (headers.Rows.Count == 0 && !deleteOnly) headers.Rows.Add("A", "", "");
            body.Controls.Add(headers, 0, 3);
            FlowLayoutPanel options = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            Button add = SimpleUi.Button("HeaderAddColumn", "增加一列表头", delegate
            {
                if (headers.Rows.Count >= 256) { MessageBox.Show(this, "简版最多支持256列。", "列数上限", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
                int index = headers.Rows.Add(SimpleUi.Letter(headers.Rows.Count), "", ""); headers.CurrentCell = headers.Rows[index].Cells[2]; headers.BeginEdit(true);
            });
            add.Enabled = !deleteOnly; deleteTrailing.Checked = deleteOnly; deleteTrailing.Enabled = !deleteOnly;
            options.Controls.Add(add); options.Controls.Add(deleteTrailing); body.Controls.Add(options, 0, 4);
            if (deleteOnly) { edit.Enabled = false; insert.Enabled = false; }
            Label notice = SimpleUi.Label("HeaderEditNotice", "这项操作会写回所选源文件，并同时保留修改前文件的完整备份。删除后续无表头列会同时删除这些列的数据。点击下方按钮后先检查影响范围，再由您确认。");
            notice.AutoSize = false; notice.Dock = DockStyle.Fill; notice.ForeColor = SimpleUi.Error; body.Controls.Add(notice, 0, 5);
            FlowLayoutPanel actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            Button cancel = SimpleUi.Button("HeaderEditCancel", "取消", null); cancel.DialogResult = DialogResult.Cancel;
            Button apply = SimpleUi.Button("HeaderEditApply", "检查并确认…", delegate
            {
                headers.EndEdit();
                bool any = false; foreach (string value in Headers) if (!string.IsNullOrWhiteSpace(value)) { any = true; break; }
                if (!any && !deleteOnly) { MessageBox.Show(this, "请至少填写一个列名。若表头在别的行，请取消后调整表头行。", "请填写列名", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
                DialogResult = DialogResult.OK;
            });
            actions.Controls.Add(cancel); actions.Controls.Add(apply); body.Controls.Add(actions, 0, 6); AcceptButton = apply; CancelButton = cancel;
        }
    }

    internal sealed class SimpleLookupPicker
    {
        internal readonly GroupBox View;
        internal readonly TextBox PathBox;
        internal readonly Button Choose;
        internal readonly ComboBox Sheet;
        internal readonly ComboBox Column;
        internal readonly NumericUpDown HeaderRow;
        internal readonly Button HeaderEdit;
        internal readonly Button DeleteTrailingColumns;
        internal readonly Button DataTools;
        internal readonly Label Hint;
        internal readonly TextBox Values;
        internal readonly DataGridView Preview;
        internal WorkbookMetadata Metadata;
        internal CancellationTokenSource Cancellation;
        internal int Version;
        internal bool Updating;
        internal string FilePath = "";

        internal SimpleLookupPicker(string prefix, string title)
        {
            View = SimpleUi.Identify(new GroupBox(), prefix + "Panel", title);
            View.Text = title; View.Dock = DockStyle.Fill; View.Padding = new Padding(9, 5, 9, 7);
            View.Margin = new Padding(4); View.ForeColor = SimpleUi.Ink;
            TableLayoutPanel content = SimpleUi.Table(1); content.RowCount = 9;
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 100));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 170));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
            View.Controls.Add(content);
            TableLayoutPanel file = SimpleUi.Table(2);
            file.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            file.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            PathBox = SimpleUi.Identify(new TextBox(), prefix + "FilePath", title + "文件路径");
            PathBox.ReadOnly = true; PathBox.Dock = DockStyle.Fill; PathBox.Margin = new Padding(3, 6, 3, 3);
            Choose = SimpleUi.Button(prefix + "ChooseFile", "选择文件…", null);
            file.Controls.Add(PathBox, 0, 0); file.Controls.Add(Choose, 1, 0); content.Controls.Add(file, 0, 0);
            TableLayoutPanel sheet = SimpleUi.Table(4);
            sheet.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            sheet.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            sheet.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            sheet.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 79));
            Sheet = SimpleUi.Combo(prefix + "Sheet", title + "工作表");
            HeaderRow = SimpleUi.Header(prefix + "HeaderRow", title + "表头在第几行");
            HeaderRow.AccessibleDescription = "默认第1行；只有表头不在第一行时才需要修改。";
            sheet.Controls.Add(SimpleUi.Label(prefix + "SheetLabel", "工作表"), 0, 0);
            sheet.Controls.Add(Sheet, 1, 0);
            sheet.Controls.Add(SimpleUi.Label(prefix + "HeaderLabel", "表头行"), 2, 0);
            sheet.Controls.Add(HeaderRow, 3, 0); content.Controls.Add(sheet, 0, 1);
            TableLayoutPanel headerTools = SimpleUi.Table(2);
            headerTools.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); headerTools.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            HeaderEdit = SimpleUi.Button(prefix + "EditHeaders", "编辑 / 插入表头…", null);
            DeleteTrailingColumns = SimpleUi.Button(prefix + "DeleteTrailingColumns", "删除后续无表头列…", null);
            HeaderEdit.AutoSize = false; HeaderEdit.MinimumSize = Size.Empty; HeaderEdit.Dock = DockStyle.Fill;
            DeleteTrailingColumns.AutoSize = false; DeleteTrailingColumns.MinimumSize = Size.Empty; DeleteTrailingColumns.Dock = DockStyle.Fill;
            headerTools.Controls.Add(HeaderEdit, 0, 0); headerTools.Controls.Add(DeleteTrailingColumns, 1, 0); content.Controls.Add(headerTools, 0, 2);
            FlowLayoutPanel dataTools = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
            DataTools = SimpleUi.Button(prefix + "DataTools", "整理列数据…", null);
            dataTools.Controls.Add(DataTools); dataTools.Controls.Add(SimpleUi.Label(prefix + "DataToolsHint", "补齐两列 / 日期转换")); content.Controls.Add(dataTools, 0, 3);
            TableLayoutPanel column = SimpleUi.Table(2);
            column.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            column.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            Column = SimpleUi.Combo(prefix + "Column", title + "比较列");
            column.Controls.Add(SimpleUi.Label(prefix + "ColumnLabel", "比较哪一列"), 0, 0);
            column.Controls.Add(Column, 1, 0); content.Controls.Add(column, 0, 4);
            content.Controls.Add(SimpleUi.Label(prefix + "ValuesLabel", "这一列的前 5 行内容（空白也保留）"), 0, 5);
            Values = SimpleUi.Identify(new TextBox(), prefix + "ColumnPreview", title + "比较列前5行内容");
            Values.ReadOnly = true; Values.Multiline = true; Values.Dock = DockStyle.Fill;
            Values.ScrollBars = ScrollBars.None; Values.WordWrap = false;
            Values.AccessibleDescription = "前5行逐行显示且不另设滚动条；较长内容在下方原始数据表格或鼠标悬停摘要中查看。";
            Values.BackColor = Color.FromArgb(246, 249, 252); content.Controls.Add(Values, 0, 6);
            Preview = SimpleUi.Grid(prefix + "RowsPreview", title + "原始数据前5行全部列");
            Preview.ScrollBars = ScrollBars.Horizontal;
            content.Controls.Add(Preview, 0, 7);
            Hint = SimpleUi.Label(prefix + "Hint", "选择文件后，可预览原始数据的前 5 行。");
            Hint.AutoSize = false; Hint.Dock = DockStyle.Fill; Hint.AutoEllipsis = true;
            Hint.ForeColor = SimpleUi.Muted; content.Controls.Add(Hint, 0, 8);
        }
        internal SheetMetadata Selected
        {
            get { return Metadata != null && Sheet.SelectedIndex >= 0 && Sheet.SelectedIndex < Metadata.Sheets.Count ? Metadata.Sheets[Sheet.SelectedIndex] : null; }
        }
        internal SimpleSheet Selection()
        {
            SheetMetadata selected = Selected;
            return selected == null ? null : new SimpleSheet { FilePath = FilePath,
                SheetName = selected.Name, HeaderRow = (int)HeaderRow.Value, Headers = new List<string>(selected.Headers) };
        }
    }

    internal sealed class SimpleMergeEntry
    {
        internal string FilePath;
        internal WorkbookMetadata Metadata;
        internal string SheetName = "";
        internal int HeaderRow = 1;
        internal string Error = "";
        internal bool Loading;
        internal int Version;
        internal CancellationTokenSource Cancellation;
        internal SheetMetadata Selected
        {
            get
            {
                if (Metadata != null) foreach (SheetMetadata sheet in Metadata.Sheets)
                    if (string.Equals(sheet.Name, SheetName, StringComparison.Ordinal)) return sheet;
                return null;
            }
        }
        internal SimpleSheet Selection()
        {
            SheetMetadata selected = Selected;
            return selected == null ? null : new SimpleSheet { FilePath = FilePath, SheetName = selected.Name,
                HeaderRow = HeaderRow, Headers = new List<string>(selected.Headers) };
        }
    }
}

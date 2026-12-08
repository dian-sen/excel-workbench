using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    internal sealed class UiChoice<T>
    {
        public T Value;
        public string Text;
        public UiChoice(T value, string text) { Value = value; Text = text; }
        public override string ToString() { return Text; }
    }

    internal static class UiText
    {
        internal static string ColumnLetter(int index)
        {
            string result = "";
            for (int n = index + 1; n > 0; n = (n - 1) / 26) result = (char)('A' + (n - 1) % 26) + result;
            return result;
        }
        internal static string Operator(FilterOperator value)
        {
            string[] names = { "等于", "不等于", "包含", "开头是", "结尾是", "属于列表", "大于", "大于或等于", "小于", "小于或等于", "介于（含边界）", "为空", "不为空" };
            return names[(int)value] + " (" + value + ")";
        }
        internal static string Filter(FilterNode node)
        {
            if (node.IsGroup) return node.Any ? "OR — 满足任一条件" : "AND — 满足全部条件";
            string values = node.Operator == FilterOperator.IsEmpty || node.Operator == FilterOperator.IsNotEmpty ? "" : "  “" + node.Value + "”";
            if (node.Operator == FilterOperator.Between) values += " 至 “" + node.Value2 + "”";
            return node.Column + "  " + Operator(node.Operator) + values;
        }
        internal static Button Button(string name, string text, EventHandler action)
        {
            Button button = new Button { Name = name, AccessibleName = text, Text = text, AutoSize = true, MinimumSize = new Size(88, 29), Margin = new Padding(4), UseVisualStyleBackColor = true };
            if (action != null) button.Click += action;
            return button;
        }
        internal static Label Label(string text)
        {
            return new Label { Text = text, AutoSize = true, Margin = new Padding(5, 9, 5, 5) };
        }
        internal static DataGridView Grid(string name)
        {
            return new DataGridView { Name = name, AccessibleName = name, Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AutoGenerateColumns = false, BackgroundColor = Color.White, BorderStyle = BorderStyle.FixedSingle, RowHeadersVisible = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, MultiSelect = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None, RowTemplate = { Height = 26 }, EnableHeadersVisualStyles = false, ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(231, 237, 246), ForeColor = Color.FromArgb(28, 42, 65), WrapMode = DataGridViewTriState.False }, ColumnHeadersHeight = 30 };
        }
    }

    // The contract contains public fields; a property adapter makes every option editable and documented.
    internal sealed class UiColumnProperties
    {
        private readonly ColumnSpec column;
        internal UiColumnProperties(ColumnSpec value) { column = value; if (column.Clean == null) column.Clean = new CleanOptions(); }
        [Category("01 列定义"), DisplayName("逻辑列名"), Description("所有文件通过此名称映射；名称必须唯一。更名会同步更新映射、筛选和 LatestBy。")]
        public string Name { get { return column.Name; } set { if (string.IsNullOrWhiteSpace(value)) throw new ArgumentException("列名不能为空。"); column.Name = value.Trim(); } }
        [Category("01 列定义"), DisplayName("列类型"), Description("Text=文本；Identifier=标识符（保留前导零）；Number=数值；Date=日期。")]
        public ColumnKind Kind { get { return column.Kind; } set { column.Kind = value; } }
        [Category("01 列定义"), DisplayName("作为组合键"), Description("勾选多个列即组成复合键。合并、重复检测、查找需配置键列。")]
        public bool Key { get { return column.Key; } set { column.Key = value; } }
        [Category("01 列定义"), DisplayName("键值必填"), Description("此键列缺失时标记无效键；与“包含空键”选项共同影响匹配。")]
        public bool RequiredKey { get { return column.RequiredKey; } set { column.RequiredKey = value; } }
        [Category("02 标识符与日期"), DisplayName("允许数值型标识符"), Description("仅在明确接受 Excel 数值精度和原始前导零丢失风险时启用；不保证恢复已丢失数字。")]
        public bool AllowNumericIdentifier { get { return column.AllowNumericIdentifier; } set { column.AllowNumericIdentifier = value; } }
        [Category("02 标识符与日期"), DisplayName("标识符固定宽度"), Description("0=不补零；正整数表示显式左侧补零宽度。")]
        public int FixedWidth { get { return column.FixedWidth; } set { if (value < 0) throw new ArgumentException("固定宽度不能小于 0。"); column.FixedWidth = value; } }
        [Category("02 标识符与日期"), DisplayName("日期格式"), Description("例如 yyyy-MM-dd。使用明确格式可避免地区日期歧义。")]
        public string DateFormat { get { return column.DateFormat; } set { column.DateFormat = value ?? ""; } }
        [Category("03 聚合规则"), DisplayName("聚合方式"), Description("First 首值；Last 末值；PreferNonEmpty 优先非空；Latest 按日期最新；Sum 求和；Min/Max 最小/最大；Count 计数；DistinctJoin 去重连接。")]
        public AggregateKind Aggregate { get { return column.Aggregate; } set { column.Aggregate = value; } }
        [Category("03 聚合规则"), DisplayName("LatestBy 日期逻辑列"), Description("Aggregate=Latest 时填写用于判断最新记录的日期逻辑列名。")]
        public string LatestBy { get { return column.LatestBy; } set { column.LatestBy = value ?? ""; } }
        [Category("03 聚合规则"), DisplayName("去重连接分隔符")]
        public string JoinSeparator { get { return column.JoinSeparator; } set { column.JoinSeparator = value ?? ""; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("裁剪首尾空白")]
        public bool TrimEdges { get { return column.Clean.TrimEdges; } set { column.Clean.TrimEdges = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("不换行空格转普通空格"), Description("将 NBSP（U+00A0）转换为普通空格。")]
        public bool MapNbsp { get { return column.Clean.MapNbsp; } set { column.Clean.MapNbsp = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("全角空格转普通空格")]
        public bool MapFullWidthSpace { get { return column.Clean.MapFullWidthSpace; } set { column.Clean.MapFullWidthSpace = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("移除零宽空格")]
        public bool RemoveZeroWidthSpace { get { return column.Clean.RemoveZeroWidthSpace; } set { column.Clean.RemoveZeroWidthSpace = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("移除 BOM 字符")]
        public bool RemoveBom { get { return column.Clean.RemoveBom; } set { column.Clean.RemoveBom = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("连续空格合并为一个")]
        public bool CollapseSpaces { get { return column.Clean.CollapseSpaces; } set { column.Clean.CollapseSpaces = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("移除内部空白"), Description("会改变文本语义，请按列选择。")]
        public bool RemoveInternalWhitespace { get { return column.Clean.RemoveInternalWhitespace; } set { column.Clean.RemoveInternalWhitespace = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("换行转空格")]
        public bool NewlinesToSpace { get { return column.Clean.NewlinesToSpace; } set { column.Clean.NewlinesToSpace = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("忽略大小写")]
        public bool FoldCase { get { return column.Clean.FoldCase; } set { column.Clean.FoldCase = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("全角数字转半角")]
        public bool FoldFullWidthDigits { get { return column.Clean.FoldFullWidthDigits; } set { column.Clean.FoldFullWidthDigits = value; } }
        [Category("04 清洗（全部显式选项）"), DisplayName("空值占位符"), Description("使用竖线 | 分隔，例如 NULL|N/A|无。按当前列清洗规则处理。留空表示无额外占位符。")]
        public string NullTokens { get { return string.Join("|", column.Clean.NullTokens ?? new List<string>()); } set { column.Clean.NullTokens = string.IsNullOrEmpty(value) ? new List<string>() : value.Split('|').ToList(); } }
    }

    internal sealed class UiConditionDialog : Form
    {
        private readonly ComboBox column = new ComboBox();
        private readonly ComboBox operation = new ComboBox();
        private readonly TextBox value = new TextBox();
        private readonly TextBox value2 = new TextBox();
        internal FilterNode Result;
        internal UiConditionDialog(IList<ColumnSpec> columns, FilterNode existing)
        {
            Text = existing == null ? "添加筛选条件" : "编辑筛选条件"; Name = "ConditionDialog"; AccessibleName = Text;
            StartPosition = FormStartPosition.CenterParent; Size = new Size(560, 330); MinimumSize = new Size(500, 330); MaximizeBox = false; MinimizeBox = false; Font = new Font("Microsoft YaHei UI", 9F);
            TableLayoutPanel layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 6, Padding = new Padding(14) };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 105)); layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            column.Name = "ConditionColumn"; column.AccessibleName = "条件逻辑列"; column.DropDownStyle = ComboBoxStyle.DropDownList; column.Dock = DockStyle.Fill;
            foreach (ColumnSpec c in columns) column.Items.Add(c.Name);
            operation.Name = "ConditionOperator"; operation.AccessibleName = "条件运算符"; operation.DropDownStyle = ComboBoxStyle.DropDownList; operation.Dock = DockStyle.Fill;
            foreach (FilterOperator op in Enum.GetValues(typeof(FilterOperator))) operation.Items.Add(new UiChoice<FilterOperator>(op, UiText.Operator(op)));
            value.Name = "ConditionValue"; value.AccessibleName = "条件值或列表"; value.Dock = DockStyle.Fill;
            value2.Name = "ConditionValue2"; value2.AccessibleName = "区间上界"; value2.Dock = DockStyle.Fill;
            layout.Controls.Add(UiText.Label("逻辑列"), 0, 0); layout.Controls.Add(column, 1, 0);
            layout.Controls.Add(UiText.Label("运算符"), 0, 1); layout.Controls.Add(operation, 1, 1);
            layout.Controls.Add(UiText.Label("值 / 列表"), 0, 2); layout.Controls.Add(value, 1, 2);
            layout.Controls.Add(UiText.Label("区间上界"), 0, 3); layout.Controls.Add(value2, 1, 3);
            Label help = new Label { AutoSize = true, Dock = DockStyle.Fill, Text = "列表值以分号分隔（不使用逗号）；Between 使用上下界。\r\n条件比较使用列类型与清洗规则，日期请使用该列指定格式。", Padding = new Padding(2, 8, 2, 8) };
            layout.Controls.Add(help, 0, 4); layout.SetColumnSpan(help, 2);
            FlowLayoutPanel actions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            Button ok = UiText.Button("ConditionOK", "确定", delegate { SaveCondition(); });
            Button cancel = UiText.Button("ConditionCancel", "取消", delegate { DialogResult = DialogResult.Cancel; });
            actions.Controls.Add(ok); actions.Controls.Add(cancel); layout.Controls.Add(actions, 0, 5); layout.SetColumnSpan(actions, 2);
            AcceptButton = ok; CancelButton = cancel; Controls.Add(layout);
            if (columns.Count > 0) column.SelectedIndex = 0;
            operation.SelectedIndex = existing == null ? 0 : (int)existing.Operator;
            if (existing != null) { column.SelectedItem = existing.Column; value.Text = existing.Value; value2.Text = existing.Value2; }
            operation.SelectedIndexChanged += delegate { UpdateValues(); }; UpdateValues();
        }
        private void UpdateValues()
        {
            UiChoice<FilterOperator> op = operation.SelectedItem as UiChoice<FilterOperator>;
            if (op == null) return;
            value.Enabled = op.Value != FilterOperator.IsEmpty && op.Value != FilterOperator.IsNotEmpty;
            value2.Enabled = op.Value == FilterOperator.Between;
        }
        private void SaveCondition()
        {
            if (column.SelectedItem == null || operation.SelectedItem == null) { MessageBox.Show(this, "请选择逻辑列与运算符。", "检查条件"); return; }
            FilterOperator op = ((UiChoice<FilterOperator>)operation.SelectedItem).Value;
            if (op == FilterOperator.Between && (string.IsNullOrWhiteSpace(value.Text) || string.IsNullOrWhiteSpace(value2.Text))) { MessageBox.Show(this, "区间需要同时填写上下界。", "检查条件"); return; }
            Result = new FilterNode { Column = (string)column.SelectedItem, Operator = op, Value = value.Enabled ? value.Text : "", Value2 = value2.Enabled ? value2.Text : "" };
            DialogResult = DialogResult.OK;
        }
    }

    internal interface IUiPager : IDisposable
    {
        long Count { get; }
        string[][] GetPage(int page, int pageSize);
    }
    internal sealed class UiResultPager : IUiPager
    {
        private readonly ResultPager pager;
        internal UiResultPager(string path) { pager = new ResultPager(path); }
        public long Count { get { return pager.Count; } }
        public string[][] GetPage(int page, int pageSize) { return pager.GetPage(page, pageSize); }
        public void Dispose() { pager.Dispose(); }
    }
    internal sealed class UiFilteredPager : IUiPager
    {
        private const int BlockSize = 300;
        private readonly List<long> blocks;
        private readonly string file;
        private readonly FileStream stream;
        private readonly BinaryReader reader;
        private readonly long count;
        private UiFilteredPager(string path, List<long> index, long rows)
        {
            file = path; blocks = index; count = rows; stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read); reader = new BinaryReader(stream, Encoding.UTF8);
        }
        public long Count { get { return count; } }
        internal static UiFilteredPager Create(string rowsPath, string keyword, int statusIndex, string status, CancellationToken token, Action<long, long> report)
        {
            string directory = AppTemp.CreateDirectory(null, "ExcelWorkbench-UI-");
            string path = Path.Combine(directory, "filtered.rows");
            List<long> positions = new List<long>(); long scanned = 0, kept = 0;
            bool cacheOperation = true;
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (BinaryWriter writer = new BinaryWriter(fs, Encoding.UTF8))
                {
                    cacheOperation = false;
                    foreach (string[] row in DiskRows.Read(rowsPath))
                    {
                        token.ThrowIfCancellationRequested(); scanned++;
                        bool statusMatch = string.IsNullOrEmpty(status) || (statusIndex >= 0 && statusIndex < row.Length && string.Equals(row[statusIndex], status, StringComparison.OrdinalIgnoreCase));
                        bool textMatch = string.IsNullOrEmpty(keyword) || row.Any(s => s != null && s.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0);
                        if (statusMatch && textMatch)
                        {
                            if (kept % BlockSize == 0) positions.Add(fs.Position);
                            cacheOperation = true;
                            writer.Write(row.Length); foreach (string cell in row) writer.Write(cell ?? ""); kept++;
                            cacheOperation = false;
                        }
                        if (scanned % 512 == 0 && report != null) report(scanned, kept);
                    }
                    cacheOperation = true; writer.Flush(); fs.Flush();
                }
                cacheOperation = false;
                if (report != null) report(scanned, kept);
                cacheOperation = true;
                return new UiFilteredPager(path, positions, kept);
            }
            catch (Exception ex)
            {
                try { File.Delete(path); } catch { }
                try { Directory.Delete(directory); } catch { }
                if (cacheOperation) throw AppTemp.ExplainWriteFailure(ex, directory);
                throw;
            }
        }
        public string[][] GetPage(int page, int pageSize)
        {
            long start = (long)page * pageSize;
            if (start < 0 || start >= count) return new string[0][];
            int block = checked((int)(start / BlockSize)); stream.Position = blocks[block];
            for (long i = (long)block * BlockSize; i < start; i++) ReadRow();
            List<string[]> rows = new List<string[]>();
            for (int i = 0; i < pageSize && start + i < count; i++) rows.Add(ReadRow());
            return rows.ToArray();
        }
        private string[] ReadRow()
        {
            int cells = reader.ReadInt32(); if (cells < 0 || cells > 16384) throw new InvalidDataException("筛选缓存损坏。");
            string[] row = new string[cells]; for (int i = 0; i < cells; i++) row[i] = reader.ReadString(); return row;
        }
        public void Dispose()
        {
            reader.Dispose();
            try { File.Delete(file); } catch { }
            try { Directory.Delete(Path.GetDirectoryName(file)); } catch { }
        }
    }
}

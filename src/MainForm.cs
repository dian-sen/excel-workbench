using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    public sealed partial class MainForm : Form
    {
        private JobConfig config = new JobConfig();
        private readonly IWorkbookIO io;
        private readonly Dictionary<string, WorkbookMetadata> metadata = new Dictionary<string, WorkbookMetadata>(StringComparer.OrdinalIgnoreCase);
        private readonly TabControl tabs = new TabControl();
        private readonly TabPage inputsTab = new TabPage("1  数据源与映射");
        private readonly TabPage columnsTab = new TabPage("2  逻辑列与清洗");
        private readonly TabPage filtersTab = new TabPage("3  嵌套筛选");
        private readonly TabPage runTab = new TabPage("4  预检与运行");
        private readonly TabPage resultsTab = new TabPage("5  结果与明细");
        private readonly FlowLayoutPanel topBar = new FlowLayoutPanel();
        private readonly ComboBox mode = new ComboBox();
        private readonly DataGridView inputGrid = UiText.Grid("InputFilesGrid");
        private readonly CheckedListBox sheets = new CheckedListBox();
        private readonly NumericUpDown headerRow = new NumericUpDown();
        private readonly NumericUpDown previewLimit = new NumericUpDown();
        private readonly DataGridView mappingGrid = UiText.Grid("ColumnMappingGrid");
        private readonly DataGridView previewGrid = UiText.Grid("SourcePreviewGrid");
        private readonly ListBox columnList = new ListBox();
        private readonly PropertyGrid properties = new PropertyGrid();
        private readonly TreeView filterTree = new TreeView();
        private readonly CheckBox includeEmpty = new CheckBox();
        private readonly CheckBox formulaCache = new CheckBox();
        private readonly CheckBox cleanExport = new CheckBox();
        private readonly CheckBox partial = new CheckBox();
        private readonly NumericUpDown memory = new NumericUpDown();
        private readonly TextBox output = new TextBox();
        private readonly TextBox preflightNotes = new TextBox();
        private readonly DataGridView preflightGrid = UiText.Grid("PreflightSampleGrid");
        private readonly TextBox summary = new TextBox();
        private readonly ComboBox resultTable = new ComboBox();
        private readonly ComboBox statusFilter = new ComboBox();
        private readonly TextBox keyword = new TextBox();
        private readonly DataGridView resultGrid = UiText.Grid("ResultsGrid");
        private readonly TextBox detail = new TextBox();
        private readonly Label pageLabel = new Label();
        private readonly NumericUpDown pageNumber = new NumericUpDown();
        private readonly NumericUpDown pageSize = new NumericUpDown();
        private readonly StatusStrip statusBar = new StatusStrip();
        private readonly ToolStripStatusLabel statusLabel = new ToolStripStatusLabel();
        private readonly ToolStripProgressBar progressBar = new ToolStripProgressBar();
        private readonly Button cancel;
        private Button run;
        private Button export;
        private FlowLayoutPanel resultTools;
        private FlowLayoutPanel pageTools;
        private FlowLayoutPanel runTools;
        private Panel optionsPanel;
        private CancellationTokenSource cancellation;
        private readonly System.Windows.Forms.Timer progressTimer = new System.Windows.Forms.Timer();
        private WorkProgress latestProgress;
        private bool loading;
        private bool busy;
        private bool closeAfterCancel;
        private long revision;
        private long checkedRevision = -1;
        private long resultRevision = -1;
        private JobResult jobResult;
        private JobConfig resultConfig;
        private IUiPager pager;
        private string[][] pageRows = new string[0][];
        private int currentPage;
        private List<string> activeHeaders = new List<string>();
        private string activeRowsPath = "";
        private int activeStatusIndex = -1;

        public MainForm() : this(new WorkbookIO()) { }
        public MainForm(IWorkbookIO workbookIO)
        {
            if (workbookIO == null) throw new ArgumentNullException("workbookIO");
            io = workbookIO;
            Name = "ExcelWorkbenchMainForm"; AccessibleName = "Excel 数据整理工作台"; Text = "Excel 数据整理工作台";
            Font = new Font("Microsoft YaHei UI", 9F); AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(1000, 700); Size = new Size(1180, Math.Max(700, Math.Min(790, Screen.PrimaryScreen.WorkingArea.Height))); StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(244, 247, 251);
            topBar.Dock = DockStyle.Top; topBar.AutoSize = true; topBar.Padding = new Padding(10, 5, 10, 4); topBar.WrapContents = true;
            topBar.Controls.Add(UiText.Label("任务"));
            mode.Name = "TaskModeCombo"; mode.AccessibleName = "任务类型"; mode.DropDownStyle = ComboBoxStyle.DropDownList; mode.Width = 215;
            mode.Items.Add(new UiChoice<TaskMode>(TaskMode.Append, "追加 Append — 纵向汇总"));
            mode.Items.Add(new UiChoice<TaskMode>(TaskMode.Merge, "合并 Merge — 按键聚合"));
            mode.Items.Add(new UiChoice<TaskMode>(TaskMode.Duplicates, "重复 Duplicates — 标记重复"));
            mode.Items.Add(new UiChoice<TaskMode>(TaskMode.Lookup, "查找 Lookup — A 索引匹配 B"));
            topBar.Controls.Add(mode);
            topBar.Controls.Add(UiText.Button("NewRuleButton", "新建规则", delegate { NewRule(); }));
            topBar.Controls.Add(UiText.Button("LoadRuleButton", "载入规则…", delegate { LoadRule(); }));
            topBar.Controls.Add(UiText.Button("SaveRuleButton", "保存规则…", delegate { SaveRule(); }));
            cancel = UiText.Button("CancelWorkButton", "取消当前操作", delegate { if (cancellation != null) { cancellation.Cancel(); cancel.Enabled = false; statusLabel.Text = "正在取消，请等待当前读写安全结束…"; } });
            cancel.Enabled = false;
            FlowLayoutPanel cancelHost = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(6, 0, 8, 0) }; cancelHost.Controls.Add(cancel);
            tabs.Name = "WorkflowTabs"; tabs.AccessibleName = "任务步骤"; tabs.Dock = DockStyle.Fill; tabs.Padding = new Point(16, 7);
            tabs.TabPages.AddRange(new[] { inputsTab, columnsTab, filtersTab, runTab, resultsTab });
            BuildInputs(); BuildColumns(); BuildFilters(); BuildRun(); BuildResults();
            statusLabel.Spring = true; statusLabel.TextAlign = ContentAlignment.MiddleLeft; statusLabel.Text = "添加 Excel 文件，检查工作表与列映射。";
            progressBar.Style = ProgressBarStyle.Marquee; progressBar.Visible = false; progressBar.Width = 150;
            statusBar.Name = "WorkStatusBar"; statusBar.Items.Add(statusLabel); statusBar.Items.Add(progressBar);
            Controls.Add(tabs); Controls.Add(cancelHost); Controls.Add(topBar); Controls.Add(statusBar);
            mode.SelectedIndexChanged += delegate { if (!loading && mode.SelectedItem != null) { config.Mode = ((UiChoice<TaskMode>)mode.SelectedItem).Value; InvalidateConfig("任务已更改，请重新预检。"); } };
            progressTimer.Interval = 180; progressTimer.Tick += delegate { DrainProgress(); };
            FormClosing += OnClosing;
            LoadConfigIntoControls();
        }

        private static TableLayoutPanel Rows(params float[] heights)
        {
            TableLayoutPanel panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = heights.Length, Padding = new Padding(9) };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            foreach (float height in heights) panel.RowStyles.Add(height < 0 ? new RowStyle(SizeType.Percent, -height) : height == 0 ? new RowStyle(SizeType.AutoSize) : new RowStyle(SizeType.Absolute, height));
            return panel;
        }
        private static FlowLayoutPanel Toolbar() { return new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0) }; }
        private void BuildInputs()
        {
            TableLayoutPanel layout = Rows(0, 120, 0, -100);
            FlowLayoutPanel tools = Toolbar();
            tools.Controls.Add(UiText.Button("AddFilesButton", "添加文件…", delegate { AddFiles(); }));
            tools.Controls.Add(UiText.Button("RemoveFileButton", "移除选中文件", delegate { RemoveFile(); }));
            tools.Controls.Add(UiText.Label("角色：查找任务中 A 为索引库，B 为待查表；其余任务使用 Input。"));
            inputGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "InputPath", HeaderText = "Excel 文件（支持多文件）", Width = 760, ReadOnly = true });
            DataGridViewComboBoxColumn role = new DataGridViewComboBoxColumn { Name = "InputRole", HeaderText = "角色", Width = 115, FlatStyle = FlatStyle.Flat };
            role.Items.AddRange("Input", "A", "B"); inputGrid.Columns.Add(role);
            inputGrid.SelectionChanged += delegate { if (!loading) RefreshSheets(); };
            inputGrid.CurrentCellDirtyStateChanged += delegate { if (inputGrid.IsCurrentCellDirty) inputGrid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            inputGrid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e) { if (!loading && e.RowIndex >= 0 && e.ColumnIndex == 1) { ((InputSource)inputGrid.Rows[e.RowIndex].Tag).Role = Convert.ToString(inputGrid.Rows[e.RowIndex].Cells[1].Value); InvalidateConfig("数据源角色已更改。"); } };
            inputGrid.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; statusLabel.Text = "角色值无效，请选择 Input、A 或 B。"; };
            FlowLayoutPanel inspectTools = Toolbar();
            inspectTools.Controls.Add(UiText.Label("所选表表头行"));
            headerRow.Name = "HeaderRowNumeric"; headerRow.AccessibleName = "表头行号"; headerRow.Minimum = 1; headerRow.Maximum = 1048576; headerRow.Value = 1; headerRow.Width = 80;
            inspectTools.Controls.Add(headerRow); inspectTools.Controls.Add(UiText.Label("预览行数"));
            previewLimit.Name = "PreviewLimitNumeric"; previewLimit.AccessibleName = "预览行数最多200"; previewLimit.Minimum = 1; previewLimit.Maximum = 200; previewLimit.Value = 50; previewLimit.Width = 65;
            inspectTools.Controls.Add(previewLimit);
            inspectTools.Controls.Add(UiText.Button("InspectWorkbookButton", "后台检查 / 刷新预览", async delegate { await InspectSelectedAsync(); }));
            inspectTools.Controls.Add(UiText.Button("DeriveColumnsButton", "按当前表头建立逻辑列", delegate { DeriveColumns(); }));
            headerRow.ValueChanged += delegate { if (!loading) { SheetInput sheet = SelectedSheet(); if (sheet != null) sheet.HeaderRow = (int)headerRow.Value; InvalidateConfig("表头行已更改，需刷新预览并重新预检。"); RefreshSheetViews(); } };
            SplitContainer split = new SplitContainer { Size = new Size(900, 350), Dock = DockStyle.Fill, Panel1MinSize = 155, SplitterDistance = 190 };
            TableLayoutPanel sheetPanel = Rows(0, -100);
            sheetPanel.Controls.Add(UiText.Label("勾选参与处理的工作表"), 0, 0);
            sheets.Name = "SheetsCheckedList"; sheets.AccessibleName = "工作表选择"; sheets.Dock = DockStyle.Fill; sheets.CheckOnClick = true; sheets.IntegralHeight = false;
            sheets.SelectedIndexChanged += delegate { if (!loading) RefreshSheetViews(); };
            sheets.ItemCheck += OnSheetCheck;
            sheetPanel.Controls.Add(sheets, 0, 1); split.Panel1.Controls.Add(sheetPanel);
            TabControl views = new TabControl { Name = "SourceViewsTabs", Dock = DockStyle.Fill };
            TabPage map = new TabPage("物理列 → 逻辑列"); TabPage preview = new TabPage("原始数据预览（最多 200 行）");
            mappingGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "PhysicalColumn", HeaderText = "实际列：字母 + 原始表头", Width = 330, ReadOnly = true });
            mappingGrid.Columns.Add(new DataGridViewComboBoxColumn { Name = "LogicalColumn", HeaderText = "映射到逻辑列（空表示忽略）", Width = 290, FlatStyle = FlatStyle.Flat });
            mappingGrid.CurrentCellDirtyStateChanged += delegate { if (mappingGrid.IsCurrentCellDirty) mappingGrid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            mappingGrid.CellValueChanged += OnMappingChanged;
            mappingGrid.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; statusLabel.Text = "映射引用了不存在的逻辑列，请重新选择。"; };
            previewGrid.ReadOnly = true; previewGrid.SelectionMode = DataGridViewSelectionMode.CellSelect; previewGrid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText;
            map.Controls.Add(mappingGrid); preview.Controls.Add(previewGrid); views.TabPages.Add(map); views.TabPages.Add(preview); split.Panel2.Controls.Add(views);
            layout.Controls.Add(tools, 0, 0); layout.Controls.Add(inputGrid, 0, 1); layout.Controls.Add(inspectTools, 0, 2); layout.Controls.Add(split, 0, 3); inputsTab.Controls.Add(layout);
        }
        private void BuildColumns()
        {
            TableLayoutPanel layout = Rows(0, 0, -100); FlowLayoutPanel tools = Toolbar();
            tools.Controls.Add(UiText.Button("AddLogicalColumnButton", "添加逻辑列", delegate { AddColumn(); }));
            tools.Controls.Add(UiText.Button("RemoveLogicalColumnButton", "移除逻辑列", delegate { RemoveColumn(); }));
            tools.Controls.Add(UiText.Button("MoveColumnUpButton", "上移", delegate { MoveColumn(-1); }));
            tools.Controls.Add(UiText.Button("MoveColumnDownButton", "下移", delegate { MoveColumn(1); }));
            layout.Controls.Add(tools, 0, 0); layout.Controls.Add(UiText.Label("选中列后编辑右侧属性；多个键列组成复合键。所有清洗选项均按列配置，不会隐式删除字符。"), 0, 1);
            SplitContainer split = new SplitContainer { Size = new Size(900, 400), Dock = DockStyle.Fill, Panel1MinSize = 200, Panel2MinSize = 350, SplitterDistance = 295 };
            columnList.Name = "LogicalColumnsList"; columnList.AccessibleName = "逻辑列列表"; columnList.Dock = DockStyle.Fill; columnList.IntegralHeight = false;
            columnList.SelectedIndexChanged += delegate { if (!loading) { ColumnSpec c = SelectedColumn(); properties.SelectedObject = c == null ? null : new UiColumnProperties(c); } };
            properties.Name = "ColumnPropertiesGrid"; properties.AccessibleName = "列定义、聚合与全部清洗选项"; properties.Dock = DockStyle.Fill; properties.PropertySort = PropertySort.Categorized; properties.ToolbarVisible = false; properties.HelpVisible = true;
            properties.PropertyValueChanged += OnColumnPropertyChanged;
            split.Panel1.Controls.Add(columnList); split.Panel2.Controls.Add(properties); layout.Controls.Add(split, 0, 2); columnsTab.Controls.Add(layout);
        }
        private void BuildFilters()
        {
            TableLayoutPanel layout = Rows(0, 0, -100); FlowLayoutPanel tools = Toolbar();
            tools.Controls.Add(UiText.Button("AddAndGroupButton", "添加 AND 组", delegate { AddGroup(false); }));
            tools.Controls.Add(UiText.Button("AddOrGroupButton", "添加 OR 组", delegate { AddGroup(true); }));
            tools.Controls.Add(UiText.Button("AddConditionButton", "添加条件…", delegate { EditCondition(false); }));
            tools.Controls.Add(UiText.Button("EditFilterButton", "编辑 / 切换 AND·OR", delegate { EditCondition(true); }));
            tools.Controls.Add(UiText.Button("RemoveFilterButton", "移除节点", delegate { RemoveFilter(); }));
            tools.Controls.Add(UiText.Button("MoveFilterUpButton", "上移", delegate { MoveFilter(-1); }));
            tools.Controls.Add(UiText.Button("MoveFilterDownButton", "下移", delegate { MoveFilter(1); }));
            filterTree.Name = "FilterTree"; filterTree.AccessibleName = "AND OR 嵌套筛选树"; filterTree.Dock = DockStyle.Fill; filterTree.HideSelection = false; filterTree.FullRowSelect = true; filterTree.ItemHeight = 30;
            filterTree.NodeMouseDoubleClick += delegate { EditCondition(true); };
            layout.Controls.Add(tools, 0, 0); layout.Controls.Add(UiText.Label("选中组可在其中添加子组与条件，支持任意层级 AND / OR。空根组表示不过滤；所有条件使用清洗后的类型化比较值。"), 0, 1); layout.Controls.Add(filterTree, 0, 2); filtersTab.Controls.Add(layout);
        }
        private void BuildRun()
        {
            TableLayoutPanel layout = Rows(0, 0, 0, 155, -100);
            optionsPanel = new Panel { Dock = DockStyle.Fill, AutoSize = true }; TableLayoutPanel options = Rows(0, 0); options.Padding = new Padding(0);
            FlowLayoutPanel flags = Toolbar();
            ConfigureCheck(includeEmpty, "IncludeEmptyKeysCheck", "包含空键", flags, delegate { config.IncludeEmptyKeys = includeEmpty.Checked; });
            ConfigureCheck(formulaCache, "UseFormulaCacheCheck", "允许公式缓存值（不重算）", flags, delegate { config.UseFormulaCache = formulaCache.Checked; });
            ConfigureCheck(cleanExport, "ExportCleanValuesCheck", "导出清洗值（仍保留原值明细）", flags, delegate { config.ExportCleanValues = cleanExport.Checked; });
            ConfigureCheck(partial, "AllowPartialCheck", "允许部分结果（超限等情况）", flags, delegate { config.AllowPartial = partial.Checked; });
            FlowLayoutPanel resources = Toolbar(); resources.Controls.Add(UiText.Label("内存预算 MB"));
            memory.Name = "MemoryBudgetNumeric"; memory.AccessibleName = "内存预算MB"; memory.Minimum = 8; memory.Maximum = 512; memory.Increment = 16; memory.Value = 128; memory.Width = 80;
            memory.ValueChanged += delegate { if (!loading) { config.MemoryBudgetMb = (int)memory.Value; InvalidateConfig("内存预算已更改。"); } }; resources.Controls.Add(memory);
            resources.Controls.Add(UiText.Label("导出路径")); output.Name = "OutputPathText"; output.AccessibleName = "完整导出路径"; output.Width = 430;
            output.TextChanged += delegate { if (!loading) { config.OutputPath = output.Text; InvalidateConfig("输出路径已更改，请重新预检。"); } }; resources.Controls.Add(output);
            resources.Controls.Add(UiText.Button("ChooseOutputButton", "选择…", delegate { ChooseOutput(); }));
            options.Controls.Add(flags, 0, 0); options.Controls.Add(resources, 0, 1); optionsPanel.Controls.Add(options);
            runTools = Toolbar(); runTools.Controls.Add(UiText.Button("PreflightButton", "预检并查看样本", async delegate { await PreflightAsync(); }));
            run = UiText.Button("RunJobButton", "开始处理", async delegate { await RunAsync(); }); runTools.Controls.Add(run);
            export = UiText.Button("ExportResultsButton", "导出当前结果", async delegate { await ExportAsync(); }); runTools.Controls.Add(export);
            preflightNotes.Name = "PreflightNotesText"; preflightNotes.AccessibleName = "预检风险和错误"; preflightNotes.Multiline = true; preflightNotes.ReadOnly = true; preflightNotes.Dock = DockStyle.Fill; preflightNotes.ScrollBars = ScrollBars.Both; preflightNotes.BackColor = Color.White; preflightNotes.Text = "先预检并阅读样本与风险提示，再开始处理。处理完成后单独点击导出。";
            preflightGrid.ReadOnly = true;
            foreach (string h in new[] { "文件", "工作表", "逻辑列", "物理列", "类型", "原始值", "风险提示" }) preflightGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = h, Width = h == "原始值" || h == "风险提示" ? 240 : 130 });
            layout.Controls.Add(optionsPanel, 0, 0); layout.Controls.Add(runTools, 0, 1); layout.Controls.Add(UiText.Label("预检只检查有限样本；处理阶段会检查全部行。进度仅报告实际计数，未知总量时不显示百分比。"), 0, 2); layout.Controls.Add(preflightNotes, 0, 3); layout.Controls.Add(preflightGrid, 0, 4); runTab.Controls.Add(layout);
        }
        private void ConfigureCheck(CheckBox check, string name, string text, Control parent, Action change)
        {
            check.Name = name; check.AccessibleName = text; check.Text = text; check.AutoSize = true; check.Margin = new Padding(6, 8, 8, 5);
            check.CheckedChanged += delegate { if (!loading) { change(); InvalidateConfig("处理选项已更改。"); } }; parent.Controls.Add(check);
        }
        private void BuildResults()
        {
            TableLayoutPanel layout = Rows(76, 0, -100, 0, 135);
            summary.Name = "ResultSummaryText"; summary.AccessibleName = "结果统计与部分结果状态"; summary.Multiline = true; summary.ReadOnly = true; summary.Dock = DockStyle.Fill; summary.ScrollBars = ScrollBars.Vertical; summary.BackColor = Color.White; summary.Text = "尚无结果。处理与导出是两个独立步骤。";
            resultTools = Toolbar(); resultTools.Controls.Add(UiText.Label("表"));
            resultTable.Name = "ResultTableCombo"; resultTable.AccessibleName = "结果或异常明细表"; resultTable.DropDownStyle = ComboBoxStyle.DropDownList; resultTable.Width = 180; resultTools.Controls.Add(resultTable);
            resultTools.Controls.Add(UiText.Label("状态")); statusFilter.Name = "ResultStatusFilter"; statusFilter.AccessibleName = "状态筛选"; statusFilter.Width = 140; statusFilter.Items.Add("全部状态"); statusFilter.SelectedIndex = 0; resultTools.Controls.Add(statusFilter);
            resultTools.Controls.Add(UiText.Label("关键词")); keyword.Name = "ResultKeywordText"; keyword.AccessibleName = "结果全文关键词"; keyword.Width = 175; resultTools.Controls.Add(keyword);
            resultTools.Controls.Add(UiText.Button("FilterResultsButton", "筛选", async delegate { await FilterResultsAsync(false); }));
            resultTools.Controls.Add(UiText.Button("ResetResultFilterButton", "清除筛选", async delegate { await FilterResultsAsync(true); }));
            resultTools.Controls.Add(UiText.Button("OpenRunTabButton", "前往导出", delegate { tabs.SelectedTab = runTab; }));
            resultTable.SelectedIndexChanged += async delegate { if (!loading && !busy) await OpenSelectedResultAsync(); };
            resultGrid.ReadOnly = true; resultGrid.VirtualMode = true; resultGrid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText;
            resultGrid.CellValueNeeded += delegate(object sender, DataGridViewCellValueEventArgs e) { if (e.RowIndex >= 0 && e.RowIndex < pageRows.Length && e.ColumnIndex >= 0 && e.ColumnIndex < pageRows[e.RowIndex].Length) e.Value = pageRows[e.RowIndex][e.ColumnIndex]; };
            resultGrid.SelectionChanged += delegate { ShowRowDetail(); };
            resultGrid.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; statusLabel.Text = "结果单元格无法显示：" + e.Exception.Message; };
            pageTools = Toolbar();
            pageTools.Controls.Add(UiText.Button("FirstResultPageButton", "首页", async delegate { await ChangePageAsync(0); }));
            pageTools.Controls.Add(UiText.Button("PreviousResultPageButton", "上一页", async delegate { await ChangePageAsync(currentPage - 1); }));
            pageTools.Controls.Add(UiText.Button("NextResultPageButton", "下一页", async delegate { await ChangePageAsync(currentPage + 1); }));
            pageTools.Controls.Add(UiText.Label("跳至页")); pageNumber.Name = "ResultPageNumeric"; pageNumber.AccessibleName = "跳转页码"; pageNumber.Minimum = 1; pageNumber.Maximum = 1; pageNumber.Width = 70; pageTools.Controls.Add(pageNumber);
            pageTools.Controls.Add(UiText.Button("GoResultPageButton", "转到", async delegate { await ChangePageAsync((int)pageNumber.Value - 1); }));
            pageTools.Controls.Add(UiText.Label("每页")); pageSize.Name = "ResultPageSizeNumeric"; pageSize.AccessibleName = "每页200至500行"; pageSize.Minimum = 200; pageSize.Maximum = 500; pageSize.Increment = 100; pageSize.Value = 300; pageSize.Width = 65; pageTools.Controls.Add(pageSize);
            pageSize.ValueChanged += async delegate { if (!loading && !busy && pager != null) await ChangePageAsync(0); };
            pageLabel.AutoSize = true; pageLabel.Margin = new Padding(7, 9, 3, 2); pageLabel.Name = "ResultPageLabel"; pageTools.Controls.Add(pageLabel);
            detail.Name = "ResultDetailText"; detail.AccessibleName = "选中行原值、比较值与风险明细"; detail.Multiline = true; detail.ReadOnly = true; detail.ScrollBars = ScrollBars.Both; detail.Dock = DockStyle.Fill; detail.WordWrap = false; detail.BackColor = Color.White; detail.Text = "选中结果行查看所有字段；可切换“异常与冲突”和“来源明细”等表。";
            layout.Controls.Add(summary, 0, 0); layout.Controls.Add(resultTools, 0, 1); layout.Controls.Add(resultGrid, 0, 2); layout.Controls.Add(pageTools, 0, 3); layout.Controls.Add(detail, 0, 4); resultsTab.Controls.Add(layout);
        }

        private InputSource SelectedInput() { return inputGrid.CurrentRow == null ? null : inputGrid.CurrentRow.Tag as InputSource; }
        private string SelectedSheetName() { return sheets.SelectedItem == null ? "" : Convert.ToString(sheets.SelectedItem); }
        private SheetInput SelectedSheet() { InputSource input = SelectedInput(); string name = SelectedSheetName(); return input == null ? null : input.Sheets.FirstOrDefault(s => s.Name == name); }
        private ColumnSpec SelectedColumn() { UiChoice<ColumnSpec> item = columnList.SelectedItem as UiChoice<ColumnSpec>; return item == null ? null : item.Value; }
        private static string MetadataKey(string path, int row) { return path + "\r\n" + row; }
        private SheetMetadata SelectedMetadata()
        {
            InputSource input = SelectedInput(); if (input == null) return null;
            SheetInput selection = SelectedSheet(); int row = selection == null ? (int)headerRow.Value : selection.HeaderRow;
            WorkbookMetadata book; if (!metadata.TryGetValue(MetadataKey(input.Path, row), out book)) return null;
            return book.Sheets.FirstOrDefault(s => s.Name == SelectedSheetName());
        }
        private void AddFiles()
        {
            using (OpenFileDialog dialog = new OpenFileDialog { Title = "选择 Excel 文件", Filter = "Excel 工作簿 (*.xlsx;*.xls)|*.xlsx;*.xls|所有文件 (*.*)|*.*", Multiselect = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                foreach (string file in dialog.FileNames) if (!config.Inputs.Any(i => string.Equals(i.Path, file, StringComparison.OrdinalIgnoreCase))) config.Inputs.Add(new InputSource { Path = Path.GetFullPath(file), Role = config.Mode == TaskMode.Lookup ? (config.Inputs.Count == 0 ? "A" : "B") : "Input" });
                RefreshInputs(); InvalidateConfig("已添加文件；选择文件后点击后台检查。");
            }
        }
        private void RemoveFile()
        {
            InputSource input = SelectedInput(); if (input == null) return;
            config.Inputs.Remove(input); RefreshInputs(); InvalidateConfig("已移除文件。");
        }
        private void RefreshInputs()
        {
            bool old = loading; loading = true; InputSource selected = SelectedInput(); inputGrid.Rows.Clear();
            foreach (InputSource input in config.Inputs) { int row = inputGrid.Rows.Add(input.Path, input.Role); inputGrid.Rows[row].Tag = input; if (input == selected) inputGrid.CurrentCell = inputGrid.Rows[row].Cells[0]; }
            loading = old; RefreshSheets();
        }
        private void RefreshSheets()
        {
            bool old = loading; loading = true; sheets.Items.Clear(); InputSource input = SelectedInput();
            if (input != null)
            {
                WorkbookMetadata book = metadata.Where(p => p.Key.StartsWith(input.Path + "\r\n", StringComparison.OrdinalIgnoreCase)).Select(p => p.Value).FirstOrDefault();
                List<string> names = book == null ? new List<string>() : book.Sheets.Select(s => s.Name).ToList();
                foreach (SheetInput s in input.Sheets) if (!names.Contains(s.Name)) names.Add(s.Name);
                foreach (string name in names) sheets.Items.Add(name, input.Sheets.Any(s => s.Name == name));
                if (sheets.Items.Count > 0) sheets.SelectedIndex = 0;
            }
            loading = old; RefreshSheetViews();
        }
        private void OnSheetCheck(object sender, ItemCheckEventArgs e)
        {
            if (loading) return; InputSource input = SelectedInput(); if (input == null) return;
            string name = Convert.ToString(sheets.Items[e.Index]);
            if (e.NewValue == CheckState.Checked) { if (!input.Sheets.Any(s => s.Name == name)) input.Sheets.Add(new SheetInput { Name = name, HeaderRow = (int)headerRow.Value }); }
            else input.Sheets.RemoveAll(s => s.Name == name);
            InvalidateConfig("工作表选择已更改。");
            BeginInvoke((Action)delegate { if (!IsDisposed) RefreshSheetViews(); });
        }
        private void RefreshSheetViews()
        {
            bool old = loading; loading = true;
            SheetInput selected = SelectedSheet(); if (selected != null) headerRow.Value = Math.Max(headerRow.Minimum, Math.Min(headerRow.Maximum, selected.HeaderRow));
            mappingGrid.Rows.Clear(); previewGrid.Rows.Clear(); previewGrid.Columns.Clear();
            DataGridViewComboBoxColumn logical = (DataGridViewComboBoxColumn)mappingGrid.Columns[1]; logical.Items.Clear(); logical.Items.Add("");
            foreach (ColumnSpec c in config.Columns) if (!logical.Items.Contains(c.Name)) logical.Items.Add(c.Name);
            SheetMetadata sheet = SelectedMetadata();
            if (sheet != null)
            {
                for (int i = 0; i < sheet.Headers.Count; i++)
                {
                    string caption = UiText.ColumnLetter(i) + " · " + (string.IsNullOrEmpty(sheet.Headers[i]) ? "（空表头）" : sheet.Headers[i]);
                    string mapped = selected == null ? "" : selected.Columns.Where(p => p.Value == i).Select(p => p.Key).FirstOrDefault() ?? "";
                    if (!logical.Items.Contains(mapped)) logical.Items.Add(mapped);
                    int r = mappingGrid.Rows.Add(caption, mapped); mappingGrid.Rows[r].Tag = i;
                    previewGrid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = caption, Width = 155, SortMode = DataGridViewColumnSortMode.NotSortable });
                }
                foreach (List<CellData> row in sheet.Preview.Take((int)previewLimit.Value))
                {
                    object[] cells = new object[sheet.Headers.Count]; for (int c = 0; c < cells.Length && c < row.Count; c++) cells[c] = row[c].Raw; if (cells.Length > 0) previewGrid.Rows.Add(cells);
                }
            }
            mappingGrid.Enabled = selected != null && sheet != null; loading = old;
        }
        private async Task InspectSelectedAsync()
        {
            if (busy) return; InputSource input = SelectedInput(); if (input == null) { ShowNotice("请先添加并选择文件。"); return; }
            string selectedName = SelectedSheetName(); int row = (int)headerRow.Value; int limit = (int)previewLimit.Value;
            SetBusy(true, "读取工作表与有限预览…");
            try
            {
                CancellationToken token = cancellation.Token; WorkbookMetadata book = await Task.Run(() => io.Inspect(input.Path, row, limit, token), token);
                metadata[MetadataKey(input.Path, row)] = book;
                if (input.Sheets.Count == 0) foreach (SheetMetadata sheet in book.Sheets) input.Sheets.Add(new SheetInput { Name = sheet.Name, HeaderRow = row });
                RefreshSheets(); if (!string.IsNullOrEmpty(selectedName) && sheets.Items.Contains(selectedName)) sheets.SelectedItem = selectedName;
                InvalidateConfig("文件已检查；确认表头和映射后继续。");
                if (book.Warnings.Count > 0) ShowNotice(string.Join(Environment.NewLine, book.Warnings));
            }
            catch (OperationCanceledException) { statusLabel.Text = "已取消文件检查。"; }
            catch (Exception ex) { ShowError("无法检查文件", ex); }
            finally { SetBusy(false, null); }
        }
        private void OnMappingChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (loading || e.RowIndex < 0 || e.ColumnIndex != 1) return;
            SheetInput sheet = SelectedSheet(); if (sheet == null) return;
            int physical = (int)mappingGrid.Rows[e.RowIndex].Tag; string logical = Convert.ToString(mappingGrid.Rows[e.RowIndex].Cells[1].Value);
            foreach (string key in sheet.Columns.Where(p => p.Value == physical).Select(p => p.Key).ToList()) sheet.Columns.Remove(key);
            if (!string.IsNullOrEmpty(logical)) sheet.Columns[logical] = physical;
            InvalidateConfig("物理列映射已更改。"); RefreshSheetViews();
        }
        private void DeriveColumns()
        {
            SheetMetadata source = SelectedMetadata(); SheetInput sheet = SelectedSheet();
            if (source == null || sheet == null) { ShowNotice("请勾选工作表并先检查文件。不同表头行需分别刷新预览。"); return; }
            for (int i = 0; i < source.Headers.Count; i++)
            {
                string raw = string.IsNullOrWhiteSpace(source.Headers[i]) ? "列" + UiText.ColumnLetter(i) : source.Headers[i].Trim();
                bool duplicate = source.Headers.Count(h => string.Equals((h ?? "").Trim(), raw, StringComparison.Ordinal)) > 1;
                string name = duplicate ? raw + " [" + UiText.ColumnLetter(i) + "]" : raw;
                if (!config.Columns.Any(c => c.Name == name)) config.Columns.Add(new ColumnSpec { Name = name });
                sheet.Columns[name] = i;
            }
            RefreshColumns(null); RefreshSheetViews(); InvalidateConfig("已按物理列建立逻辑列；请检查类型与键列，再为其他表设置映射。");
        }
        private void AddColumn()
        {
            string name = "逻辑列"; int suffix = 1; while (config.Columns.Any(c => c.Name == name + suffix)) suffix++;
            ColumnSpec column = new ColumnSpec { Name = name + suffix }; config.Columns.Add(column); RefreshColumns(column); RefreshSheetViews(); InvalidateConfig("已添加逻辑列。");
        }
        private void RemoveColumn()
        {
            ColumnSpec column = SelectedColumn(); if (column == null) return;
            config.Columns.Remove(column);
            foreach (InputSource input in config.Inputs) foreach (SheetInput sheet in input.Sheets) sheet.Columns.Remove(column.Name);
            foreach (ColumnSpec c in config.Columns) if (c.LatestBy == column.Name) c.LatestBy = "";
            RemoveColumnFilters(config.Filter, column.Name); RefreshColumns(null); RefreshFilters(null); RefreshSheetViews(); InvalidateConfig("已移除逻辑列及其映射和筛选引用。");
        }
        private static void RemoveColumnFilters(FilterNode node, string name)
        {
            if (!node.IsGroup) return;
            foreach (FilterNode child in node.Children.ToList()) { if (!child.IsGroup && child.Column == name) node.Children.Remove(child); else { RemoveColumnFilters(child, name); if (child.IsGroup && child.Children.Count == 0) node.Children.Remove(child); } }
        }
        private void MoveColumn(int delta)
        {
            ColumnSpec column = SelectedColumn(); if (column == null) return; int i = config.Columns.IndexOf(column), n = i + delta; if (n < 0 || n >= config.Columns.Count) return;
            config.Columns.RemoveAt(i); config.Columns.Insert(n, column); RefreshColumns(column); InvalidateConfig("逻辑列顺序已更改。");
        }
        private void RefreshColumns(ColumnSpec selection)
        {
            bool old = loading; loading = true; if (selection == null) selection = SelectedColumn(); columnList.Items.Clear();
            foreach (ColumnSpec c in config.Columns) { int index = columnList.Items.Add(new UiChoice<ColumnSpec>(c, (c.Key ? "◆ " : "   ") + c.Name + "  [" + c.Kind + "]")); if (c == selection) columnList.SelectedIndex = index; }
            if (columnList.SelectedIndex < 0 && columnList.Items.Count > 0) columnList.SelectedIndex = 0;
            ColumnSpec selected = SelectedColumn(); properties.SelectedObject = selected == null ? null : new UiColumnProperties(selected); loading = old;
        }
        private void OnColumnPropertyChanged(object sender, PropertyValueChangedEventArgs e)
        {
            ColumnSpec selected = SelectedColumn(); if (selected == null) return;
            if (e.ChangedItem.PropertyDescriptor.Name == "Name")
            {
                string oldName = Convert.ToString(e.OldValue), newName = selected.Name;
                if (config.Columns.Any(c => c != selected && c.Name == newName)) { selected.Name = oldName; properties.Refresh(); ShowNotice("逻辑列名不能重复。"); return; }
                foreach (InputSource input in config.Inputs) foreach (SheetInput sheet in input.Sheets) if (sheet.Columns.ContainsKey(oldName)) { int index = sheet.Columns[oldName]; sheet.Columns.Remove(oldName); sheet.Columns[newName] = index; }
                foreach (ColumnSpec c in config.Columns) if (c.LatestBy == oldName) c.LatestBy = newName;
                RenameFilter(config.Filter, oldName, newName); RefreshFilters(null); RefreshSheetViews();
            }
            RefreshColumns(selected); InvalidateConfig("列规则已更改，旧结果不可导出。");
        }
        private static void RenameFilter(FilterNode node, string oldName, string newName)
        {
            if (node.IsGroup) foreach (FilterNode child in node.Children) RenameFilter(child, oldName, newName); else if (node.Column == oldName) node.Column = newName;
        }
        private TreeNode MakeFilterNode(FilterNode filter, FilterNode selection, ref TreeNode selected)
        {
            TreeNode node = new TreeNode(UiText.Filter(filter)) { Tag = filter }; if (filter.IsGroup) { node.ForeColor = Color.FromArgb(35, 79, 135); foreach (FilterNode child in filter.Children) node.Nodes.Add(MakeFilterNode(child, selection, ref selected)); }
            if (filter == selection) selected = node; return node;
        }
        private void RefreshFilters(FilterNode selection)
        {
            filterTree.Nodes.Clear(); TreeNode selected = null; filterTree.Nodes.Add(MakeFilterNode(config.Filter, selection, ref selected)); filterTree.ExpandAll(); filterTree.SelectedNode = selected ?? filterTree.Nodes[0];
        }
        private FilterNode TargetGroup()
        {
            TreeNode node = filterTree.SelectedNode; if (node == null) return config.Filter;
            return ((FilterNode)node.Tag).IsGroup ? (FilterNode)node.Tag : (FilterNode)node.Parent.Tag;
        }
        private void AddGroup(bool any) { FilterNode child = new FilterNode { IsGroup = true, Any = any }; TargetGroup().Children.Add(child); RefreshFilters(child); InvalidateConfig("筛选组已添加。"); }
        private void EditCondition(bool edit)
        {
            TreeNode selected = filterTree.SelectedNode; FilterNode current = selected == null ? null : (FilterNode)selected.Tag;
            if (edit && current != null && current.IsGroup) { current.Any = !current.Any; RefreshFilters(current); InvalidateConfig("AND / OR 已切换。"); return; }
            if (config.Columns.Count == 0) { ShowNotice("请先建立逻辑列。"); return; }
            using (UiConditionDialog dialog = new UiConditionDialog(config.Columns, edit ? current : null))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                if (edit && current != null && selected.Parent != null) { FilterNode parent = (FilterNode)selected.Parent.Tag; parent.Children[parent.Children.IndexOf(current)] = dialog.Result; }
                else TargetGroup().Children.Add(dialog.Result);
                RefreshFilters(dialog.Result); InvalidateConfig("筛选条件已更改。");
            }
        }
        private void RemoveFilter()
        {
            TreeNode node = filterTree.SelectedNode; if (node == null) return;
            if (node.Parent == null) { config.Filter.Children.Clear(); config.Filter.Any = false; } else ((FilterNode)node.Parent.Tag).Children.Remove((FilterNode)node.Tag);
            RefreshFilters(null); InvalidateConfig("筛选节点已移除。");
        }
        private void MoveFilter(int delta)
        {
            TreeNode node = filterTree.SelectedNode; if (node == null || node.Parent == null) return; FilterNode child = (FilterNode)node.Tag; List<FilterNode> children = ((FilterNode)node.Parent.Tag).Children;
            int old = children.IndexOf(child), next = old + delta; if (next < 0 || next >= children.Count) return; children.RemoveAt(old); children.Insert(next, child); RefreshFilters(child); InvalidateConfig("筛选顺序已更改。");
        }

        private void NewRule() { if (busy) return; config = new JobConfig(); metadata.Clear(); ClearResults(); LoadConfigIntoControls(); InvalidateConfig("已新建规则。"); }
        private void LoadRule()
        {
            using (OpenFileDialog dialog = new OpenFileDialog { Title = "载入 JSON 规则", Filter = "JSON 规则 (*.json)|*.json|所有文件 (*.*)|*.*" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { JobConfig loaded = ConfigStore.Load(dialog.FileName); config = loaded; metadata.Clear(); ClearResults(); LoadConfigIntoControls(); InvalidateConfig("已载入规则。请预检文件与映射。"); }
                catch (Exception ex) { ShowError("规则载入失败", ex); }
            }
        }
        private void SaveRule()
        {
            using (SaveFileDialog dialog = new SaveFileDialog { Title = "保存 JSON 规则", Filter = "JSON 规则 (*.json)|*.json", DefaultExt = "json", FileName = "整理规则.json" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { CommitEditors(); ConfigStore.Save(dialog.FileName, config); statusLabel.Text = "规则已保存：" + dialog.FileName; } catch (Exception ex) { ShowError("规则保存失败", ex); }
            }
        }
        private void ChooseOutput()
        {
            using (SaveFileDialog dialog = new SaveFileDialog { Title = "选择完整导出路径", Filter = "Excel 工作簿 (*.xlsx)|*.xlsx", DefaultExt = "xlsx", FileName = string.IsNullOrWhiteSpace(config.OutputPath) ? "整理结果.xlsx" : Path.GetFileName(config.OutputPath) })
            {
                if (dialog.ShowDialog(this) == DialogResult.OK) output.Text = Path.GetFullPath(dialog.FileName);
            }
        }
        private void LoadConfigIntoControls()
        {
            loading = true;
            if (config.Inputs == null) config.Inputs = new List<InputSource>(); if (config.Columns == null) config.Columns = new List<ColumnSpec>(); if (config.Filter == null) config.Filter = new FilterNode { IsGroup = true };
            foreach (InputSource input in config.Inputs) { if (input.Sheets == null) input.Sheets = new List<SheetInput>(); foreach (SheetInput sheet in input.Sheets) if (sheet.Columns == null) sheet.Columns = new Dictionary<string, int>(); }
            for (int i = 0; i < mode.Items.Count; i++) if (((UiChoice<TaskMode>)mode.Items[i]).Value == config.Mode) mode.SelectedIndex = i;
            includeEmpty.Checked = config.IncludeEmptyKeys; formulaCache.Checked = config.UseFormulaCache; cleanExport.Checked = config.ExportCleanValues; partial.Checked = config.AllowPartial;
            memory.Value = Math.Max(memory.Minimum, Math.Min(memory.Maximum, config.MemoryBudgetMb)); output.Text = config.OutputPath ?? "";
            RefreshInputs(); RefreshColumns(null); RefreshFilters(null); loading = false; UpdateActions();
        }
        private void CommitEditors() { Validate(); inputGrid.EndEdit(); mappingGrid.EndEdit(); properties.Focus(); run.Focus(); }
        private static JobConfig CopyConfig(JobConfig source) { JavaScriptSerializer json = new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 256 }; return json.Deserialize<JobConfig>(json.Serialize(source)); }
        private void InvalidateConfig(string message)
        {
            if (loading) return; revision++; checkedRevision = -1;
            if (jobResult != null) summary.Text = "【规则已更改，以下旧结果仅供查看，导出已禁用】\r\n" + ResultSummary(jobResult);
            if (message != null) statusLabel.Text = message; UpdateActions();
        }
        private void UpdateActions()
        {
            run.Enabled = !busy && checkedRevision == revision; export.Enabled = !busy && jobResult != null && resultRevision == revision;
            export.Text = jobResult != null && jobResult.Partial ? "导出部分结果" : "导出当前结果";
            resultTools.Enabled = !busy && jobResult != null; pageTools.Enabled = !busy && pager != null;
        }
        private void SetBusy(bool value, string text)
        {
            busy = value; topBar.Enabled = !value; inputsTab.Enabled = !value; columnsTab.Enabled = !value; filtersTab.Enabled = !value; optionsPanel.Enabled = !value; runTools.Enabled = !value;
            cancel.Enabled = value; progressBar.Visible = value;
            if (value) { cancellation = new CancellationTokenSource(); Interlocked.Exchange(ref latestProgress, null); progressTimer.Start(); if (text != null) statusLabel.Text = text; }
            else { DrainProgress(); progressTimer.Stop(); if (cancellation != null) cancellation.Dispose(); cancellation = null; if (text != null) statusLabel.Text = text; }
            UpdateActions();
            if (!value && closeAfterCancel) { closeAfterCancel = false; BeginInvoke((Action)Close); }
        }
        private sealed class UiProgress : IProgress<WorkProgress>
        {
            private readonly Action<WorkProgress> report;
            internal UiProgress(Action<WorkProgress> handler) { report = handler; }
            public void Report(WorkProgress value) { report(value); }
        }
        private IProgress<WorkProgress> ProgressSink() { return new UiProgress(p => Interlocked.Exchange(ref latestProgress, p)); }
        private void DrainProgress()
        {
            WorkProgress p = Interlocked.Exchange(ref latestProgress, null); if (p == null) return;
            statusLabel.Text = p.Stage + " · 已处理 " + p.Processed.ToString("N0") + (p.Total > 0 ? " / 已知总数 " + p.Total.ToString("N0") : " · 总数待定") + " · 问题 " + p.Issues.ToString("N0") + "  " + p.Message;
        }
        private sealed class UiPreflight
        {
            internal readonly List<string> Notes = new List<string>();
            internal readonly List<object[]> Samples = new List<object[]>();
            internal readonly Dictionary<string, WorkbookMetadata> Books = new Dictionary<string, WorkbookMetadata>(StringComparer.OrdinalIgnoreCase);
            internal bool Valid = true;
        }
    }
}

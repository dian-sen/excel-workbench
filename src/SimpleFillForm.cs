using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    /// <summary>Independent values-only lookup/fill UI. Public task methods use the same controls as the buttons.</summary>
    public sealed class SimpleFillForm : Form
    {
        private readonly WorkbookIO io = new WorkbookIO();
        private readonly int uiThread = Thread.CurrentThread.ManagedThreadId;
        private readonly List<SourceEntry> sources = new List<SourceEntry>();
        private readonly List<SimpleFillPlan> deferredPlans = new List<SimpleFillPlan>();
        private readonly TabControl tabs = SimpleUi.Identify(new TabControl(), "FillTabs", "匹配回填配置、结果和帮助");
        private readonly TabPage configPage = SimpleUi.Identify(new TabPage("1  配置任务"), "FillConfigPage", "配置目标和各来源");
        private readonly TabPage resultPage = SimpleUi.Identify(new TabPage("2  预览与统计"), "FillResultPage", "完整统计和前200行审计");
        private readonly TabPage helpPage = SimpleUi.Identify(new TabPage("中文帮助"), "FillHelpPage", "匹配回填步骤与边界");
        private readonly TabControl resultViews = SimpleUi.Identify(new TabControl(), "FillResultViews", "审计或原始错误详情");
        private readonly TabPage auditPage = SimpleUi.Identify(new TabPage("审计与统计"), "FillAuditPage", "完整统计和物理行审计");
        private readonly TabPage errorPage = SimpleUi.Identify(new TabPage("原始错误详情"), "FillErrorPage", "单份完整错误，可复制");
        private readonly TextBox targetPath = SimpleUi.Identify(new TextBox(), "FillTargetFilePath", "表1目标工作簿路径");
        private readonly ComboBox targetSheet = SimpleUi.Combo("FillTargetSheet", "表1目标工作表，单选");
        private readonly NumericUpDown targetHeader = SimpleUi.Header("FillTargetHeaderRow", "目标表头物理行号");
        private readonly ComboBox targetKey = SimpleUi.Combo("FillTargetKey", "目标匹配列");
        private readonly NumericUpDown outputColumn = SimpleUi.Identify(new NumericUpDown(), "FillOutputColumn", "输出物理列，1至256，默认17即Q");
        private readonly TextBox outputHeader = SimpleUi.Identify(new TextBox(), "FillOutputHeader", "新增加列的表头，已有列不改表头");
        private readonly Label outputHint = SimpleUi.Label("FillOutputColumnHint", "默认Q列（第17列）");
        private readonly Label targetHint = SimpleUi.Label("FillTargetHint", "选择目标文件后核对工作表、表头行及匹配列。");
        private readonly DataGridView sourceGrid = SimpleUi.Grid("FillSources", "按顺序勾选参与回填的来源；选中行可独立配置");
        private readonly ComboBox sourceSheet = SimpleUi.Combo("FillSourceSheet", "当前来源工作表");
        private readonly NumericUpDown sourceHeader = SimpleUi.Header("FillSourceHeaderRow", "当前来源的表头物理行号");
        private readonly ComboBox sourceKey = SimpleUi.Combo("FillSourceKey", "当前来源匹配列");
        private readonly ComboBox sourceValue = SimpleUi.Combo("FillSourceValue", "当前来源取值列");
        private readonly CheckBox filterEnabled = SimpleUi.Check("FillFilterEnabled", "开启这一张来源的筛选条件", false);
        private readonly ComboBox filterColumn = SimpleUi.Combo("FillFilterColumn", "当前来源筛选列");
        private readonly ComboBox filterOperator = SimpleUi.Combo("FillFilterOperator", "当前来源筛选操作");
        private readonly TextBox filterValue = SimpleUi.Identify(new TextBox(), "FillFilterValue", "筛选操作数；列表每行一项或用分号分隔");
        private readonly TextBox filterValue2 = SimpleUi.Identify(new TextBox(), "FillFilterValue2", "介于的第二个边界");
        private readonly Label sourceHint = SimpleUi.Label("FillSourceHint", "在上面的来源列表中选择一行，修改只作用于这一张来源。");
        private readonly GroupBox sourceEditor = SimpleUi.Identify(new GroupBox(), "FillSourceEditor", "当前来源独立配置");
        private readonly ComboBox conflict = SimpleUi.Combo("FillConflict", "多条候选的冲突处理");
        private readonly ComboBox write = SimpleUi.Combo("FillWrite", "目标列已有内容时的写入策略");
        private readonly CheckBox trim = SimpleUi.Check("FillTrimEdges", "去首尾空白", true);
        private readonly CheckBox ignoreCase = SimpleUi.Check("FillIgnoreCase", "忽略大小写", true);
        private readonly CheckBox removeInvisible = SimpleUi.Check("FillRemoveInvisible", "去零宽空格 / BOM", false);
        private readonly CheckBox innerWhitespace = SimpleUi.Check("FillIgnoreInnerWhitespace", "忽略内部空白", false);
        private readonly DataGridView preview = SimpleUi.Grid("FillPreviewGrid", "目标物理行、匹配键、原值、候选、状态、来源和匹配数量；最多200行");
        private readonly TextBox report = SimpleUi.Identify(new TextBox(), "FillReport", "覆盖完整任务的统计和警告，可复制");
        private readonly TextBox previewDetail = SimpleUi.Identify(new TextBox(), "FillPreviewDetail", "所选审计行的完整文本，可复制");
        private readonly TextBox errorDetail = SimpleUi.Identify(new TextBox(), "FillErrorDetail", "集中格式化的单份完整异常，可复制");
        private readonly TextBox outputPath = SimpleUi.Identify(new TextBox(), "FillOutputPath", "新结果工作簿保存路径");
        private readonly Label status = SimpleUi.Label("FillStatus", "选择目标和来源 → 预览检查 → 单独导出新工作簿");
        private readonly ProgressBar progress = SimpleUi.Identify(new ProgressBar(), "FillProgress", "匹配回填进度");
        private readonly System.Windows.Forms.Timer progressTimer = new System.Windows.Forms.Timer();
        private readonly BufferedProgress workProgress = new BufferedProgress();
        private readonly Button chooseTarget, addSources, removeSources, moveUp, moveDown, chooseOutput, openOutput, openFolder;
        private readonly Button previewButton, exportButton, cancelButton, closeButton;
        private WorkbookMetadata targetMetadata;
        private SourceEntry editingSource;
        private CancellationTokenSource operationCancellation;
        private Task cleanupTask = Task.FromResult(0);
        private SimpleFillPlan inUsePlan;
        private bool updating = true, busy, closeWhenIdle, disposeWhenIdle, awaitingClose;
        private int configurationVersion, operationSerial;

        public SimpleFillPlan LastPlan { get; private set; }
        public SimpleFillOutcome LastOutcome { get; private set; }
        public string LastError { get; private set; }
        public bool IsBusy { get { return busy || !cleanupTask.IsCompleted; } }
        internal Func<string, string, MessageBoxDefaultButton, DialogResult> ConfirmAction;

        private sealed class SourceEntry
        {
            internal string Path = "", SheetName = "", Error = "";
            internal WorkbookMetadata Metadata;
            internal int HeaderRow = 1, KeyColumn, ValueColumn;
            internal bool Included = true;
            internal SimpleFillFilter Filter = new SimpleFillFilter();
            internal SheetMetadata Selected
            {
                get
                {
                    if (Metadata != null) foreach (SheetMetadata sheet in Metadata.Sheets)
                        if (String.Equals(sheet.Name, SheetName, StringComparison.Ordinal)) return sheet;
                    return null;
                }
            }
        }
        private sealed class BufferedProgress : IProgress<WorkProgress>
        {
            private WorkProgress latest;
            public void Report(WorkProgress value)
            {
                if (value != null) Interlocked.Exchange(ref latest, new WorkProgress { Stage = value.Stage, Processed = value.Processed,
                    Total = value.Total, Issues = value.Issues, Message = value.Message });
            }
            internal WorkProgress Take() { return Interlocked.Exchange(ref latest, null); }
        }
        private sealed class OutputCheck
        {
            internal string Path;
            internal bool Exists;
        }

        public SimpleFillForm()
        {
            Name = "SimpleFillForm"; AccessibleName = "匹配回填（VLOOKUP）"; Text = "匹配回填（VLOOKUP）· 导出新的值工作簿";
            Font = new Font("Microsoft YaHei UI", 9F); BackColor = Color.White;
            AutoScaleDimensions = new SizeF(96F, 96F); AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(960, 640); Size = new Size(1120, 760); StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false; KeyPreview = true; LastError = "";
            TableLayoutPanel body = SimpleUi.Table(1); body.Padding = new Padding(10); body.RowCount = 5;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 45)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 38)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 38)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            Label heading = SimpleUi.Label("FillHeading", "表1保留原行序；用表2各来源的匹配列查找，取值后填入指定物理列。勾选的来源按列表顺序处理。");
            heading.AutoSize = false; heading.Dock = DockStyle.Fill; body.Controls.Add(heading, 0, 0);
            tabs.Dock = DockStyle.Fill; tabs.TabPages.AddRange(new TabPage[] { configPage, resultPage, helpPage }); body.Controls.Add(tabs, 0, 1);
            chooseTarget = SimpleUi.Button("FillChooseTarget", "选择目标文件…", async delegate { await ChooseTargetAsync(); });
            addSources = SimpleUi.Button("FillAddSources", "添加来源文件…", async delegate { await ChooseSourcesAsync(); });
            removeSources = SimpleUi.Button("FillRemoveSources", "移除选中行", delegate { RemoveSelectedSources(); });
            moveUp = SimpleUi.Button("FillMoveUp", "上移", delegate { MoveSources(-1); });
            moveDown = SimpleUi.Button("FillMoveDown", "下移", delegate { MoveSources(1); });
            BuildConfig(); BuildResults(); BuildHelp();
            TableLayoutPanel pathRow = SimpleUi.Table(4);
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < 3; i++) pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outputPath.Dock = DockStyle.Fill; outputPath.Margin = new Padding(3, 7, 3, 3); outputPath.Text = AppWorkspace.CreateOutputPath("匹配回填");
            chooseOutput = SimpleUi.Button("FillChooseOutput", "保存位置…", async delegate { await ChooseOutputAsync(); });
            openOutput = SimpleUi.Button("FillOpenOutput", "打开已导出文件", async delegate { await OpenResultAsync(false); });
            openFolder = SimpleUi.Button("FillOpenFolder", "打开所在目录", async delegate { await OpenResultAsync(true); });
            pathRow.Controls.Add(outputPath, 0, 0); pathRow.Controls.Add(chooseOutput, 1, 0); pathRow.Controls.Add(openOutput, 2, 0); pathRow.Controls.Add(openFolder, 3, 0);
            body.Controls.Add(pathRow, 0, 2);
            TableLayoutPanel statusRow = SimpleUi.Table(2); statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));
            statusRow.RowCount = 1; statusRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            status.AutoSize = false; status.Dock = DockStyle.Fill; status.AutoEllipsis = true; status.TextAlign = ContentAlignment.MiddleLeft; status.Margin = new Padding(3, 1, 3, 1);
            progress.Dock = DockStyle.Fill; progress.Margin = new Padding(3, 5, 3, 5); statusRow.Controls.Add(status, 0, 0); statusRow.Controls.Add(progress, 1, 0); body.Controls.Add(statusRow, 0, 3);
            TableLayoutPanel actions = SimpleUi.Table(5); actions.Name = "FillFixedActions";
            // Allocate the viewport width, rather than laying out the sum of scaled preferred widths.
            foreach (int share in new int[] { 17, 21, 24, 23, 15 }) actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, share));
            closeButton = SimpleUi.Button("FillClose", "关闭", delegate { Close(); });
            cancelButton = SimpleUi.Button("FillCancel", "取消本次工作", delegate { CancelWork(); });
            exportButton = SimpleUi.Button("FillExport", "导出新工作簿", async delegate { await ExportAsync(outputPath.Text); });
            previewButton = SimpleUi.Button("FillPreview", "预览并检查", async delegate { await PreviewAsync(); });
            Button[] fixedButtons = { SimpleUi.Button("FillHelp", "帮助 / F1", delegate { tabs.SelectedTab = helpPage; }), previewButton, exportButton, cancelButton, closeButton };
            for (int i = 0; i < fixedButtons.Length; i++)
            {
                Button button = fixedButtons[i]; button.AutoSize = false; button.MinimumSize = Size.Empty; button.Dock = DockStyle.Fill;
                actions.Controls.Add(button, i, 0);
            }
            body.Controls.Add(actions, 0, 4); Controls.Add(body); AcceptButton = previewButton;
            BindEvents(); progressTimer.Interval = 150; progressTimer.Tick += delegate { PaintProgress(); };
            updating = false; UpdateOutputHint(); RefreshButtons();
        }

        private void BuildConfig()
        {
            configPage.Padding = new Padding(4); configPage.AutoScroll = true;
            TableLayoutPanel content = SimpleUi.Table(1); content.Dock = DockStyle.Top; content.AutoSize = true; content.RowCount = 5;
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 212)); content.RowStyles.Add(new RowStyle(SizeType.Absolute, 284));
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, 266)); content.RowStyles.Add(new RowStyle(SizeType.Absolute, 186)); content.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            GroupBox targetBox = SimpleUi.Identify(new GroupBox(), "FillTargetPanel", "表1 · 目标表（单选工作表）"); targetBox.Text = targetBox.AccessibleName; targetBox.Dock = DockStyle.Fill; targetBox.Padding = new Padding(8);
            TableLayoutPanel targetRows = SimpleUi.Table(1); targetRows.RowCount = 5;
            for (int i = 0; i < 4; i++) targetRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); targetRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            TableLayoutPanel file = SimpleUi.Table(2); file.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); file.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            targetPath.ReadOnly = true; targetPath.Dock = DockStyle.Fill; targetPath.Margin = new Padding(3, 5, 3, 3); file.Controls.Add(targetPath, 0, 0); file.Controls.Add(chooseTarget, 1, 0); targetRows.Controls.Add(file, 0, 0);
            TableLayoutPanel sheet = PairRow("FillTargetSheetLabel", "工作表", targetSheet, "FillTargetHeaderLabel", "表头行", targetHeader, 93);
            targetRows.Controls.Add(sheet, 0, 1);
            TableLayoutPanel key = SimpleUi.Table(2); key.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); key.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            key.Controls.Add(SimpleUi.Label("FillTargetKeyLabel", "目标匹配列"), 0, 0); key.Controls.Add(targetKey, 1, 0); targetRows.Controls.Add(key, 0, 2);
            outputColumn.Minimum = 1; outputColumn.Maximum = 256; outputColumn.Value = 17; outputColumn.Width = 78;
            outputHeader.Text = "回填值"; outputHeader.Dock = DockStyle.Fill;
            TableLayoutPanel output = SimpleUi.Table(5); output.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 83));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 155)); output.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); output.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            output.Controls.Add(SimpleUi.Label("FillOutputColumnLabel", "输出物理列"), 0, 0); output.Controls.Add(outputColumn, 1, 0); output.Controls.Add(outputHint, 2, 0);
            output.Controls.Add(SimpleUi.Label("FillOutputHeaderLabel", "新列表头"), 3, 0); output.Controls.Add(outputHeader, 4, 0); targetRows.Controls.Add(output, 0, 3);
            targetHint.AutoSize = false; targetHint.Dock = DockStyle.Fill; targetHint.AutoEllipsis = false; targetHint.ForeColor = SimpleUi.Muted; targetRows.Controls.Add(targetHint, 0, 4); targetBox.Controls.Add(targetRows); content.Controls.Add(targetBox, 0, 0);
            GroupBox sourceBox = SimpleUi.Identify(new GroupBox(), "FillSourcesPanel", "表2 · 来源列表（勾选参与，按从上到下的顺序）"); sourceBox.Text = sourceBox.AccessibleName; sourceBox.Dock = DockStyle.Fill; sourceBox.Padding = new Padding(8);
            TableLayoutPanel sourceRows = SimpleUi.Table(1); sourceRows.RowCount = 3; sourceRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 36)); sourceRows.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); sourceRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            FlowLayoutPanel tools = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false }; tools.Controls.AddRange(new Control[] { addSources, removeSources, moveUp, moveDown }); sourceRows.Controls.Add(tools, 0, 0);
            sourceGrid.ReadOnly = false; sourceGrid.MultiSelect = true; sourceGrid.EditMode = DataGridViewEditMode.EditOnEnter;
            sourceGrid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "FillSourceEnabled", HeaderText = "参与", Width = 48, ReadOnly = false, SortMode = DataGridViewColumnSortMode.NotSortable });
            SourceColumn("FillSourceFile", "文件（完整路径见悬停）", 0, 35); SourceColumn("FillSourceSheetName", "工作表", 117, 0); SourceColumn("FillSourceHeader", "表头行", 60, 0);
            SourceColumn("FillSourceKeyColumn", "匹配列", 100, 0); SourceColumn("FillSourceValueColumn", "取值列", 100, 0); SourceColumn("FillSourceFilterSummary", "独立筛选 / 状态", 0, 30);
            sourceRows.Controls.Add(sourceGrid, 0, 1);
            Label note = SimpleUi.Label("FillSourcesNotice", "同一文件可添加多张表；勾选来源按列表顺序匹配。" + Environment.NewLine + "Ctrl / Shift 可多选行，再移除或调整顺序。"); note.AutoSize = false; note.Dock = DockStyle.Fill; note.AutoEllipsis = false; sourceRows.Controls.Add(note, 0, 2); sourceBox.Controls.Add(sourceRows); content.Controls.Add(sourceBox, 0, 1);
            sourceEditor.Text = "当前选中来源 · 独立设置匹配 / 取值 / 筛选"; sourceEditor.Dock = DockStyle.Fill; sourceEditor.Padding = new Padding(8);
            TableLayoutPanel editorRows = SimpleUi.Table(1); editorRows.RowCount = 6;
            editorRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 48)); editorRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); editorRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33));
            editorRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 30)); editorRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); editorRows.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            sourceHint.AutoSize = false; sourceHint.Dock = DockStyle.Fill; sourceHint.AutoEllipsis = false; editorRows.Controls.Add(sourceHint, 0, 0);
            editorRows.Controls.Add(PairRow("FillSourceSheetLabel", "工作表", sourceSheet, "FillSourceHeaderLabel", "表头行", sourceHeader, 93), 0, 1);
            editorRows.Controls.Add(PairRow("FillSourceKeyLabel", "匹配列", sourceKey, "FillSourceValueLabel", "取值列", sourceValue, 0), 0, 2); editorRows.Controls.Add(filterEnabled, 0, 3);
            AddFilterOperators(); editorRows.Controls.Add(PairRow("FillFilterColumnLabel", "筛选列", filterColumn, "FillFilterOperatorLabel", "规则", filterOperator, 0), 0, 4);
            TableLayoutPanel operands = SimpleUi.Table(4); operands.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); operands.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65)); operands.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); operands.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));
            filterValue.Multiline = true; filterValue.ScrollBars = ScrollBars.Vertical; filterValue.Dock = DockStyle.Fill; filterValue2.Dock = DockStyle.Fill;
            operands.Controls.Add(SimpleUi.Label("FillFilterValueLabel", "值 / 列表"), 0, 0); operands.Controls.Add(filterValue, 1, 0); operands.Controls.Add(SimpleUi.Label("FillFilterValue2Label", "第二边界"), 2, 0); operands.Controls.Add(filterValue2, 3, 0); editorRows.Controls.Add(operands, 0, 5); sourceEditor.Controls.Add(editorRows); content.Controls.Add(sourceEditor, 0, 2);
            GroupBox policies = SimpleUi.Identify(new GroupBox(), "FillPolicyPanel", "处理策略与比较选项"); policies.Text = policies.AccessibleName; policies.Dock = DockStyle.Fill; policies.Padding = new Padding(8);
            TableLayoutPanel policyRows = SimpleUi.Table(1); policyRows.RowCount = 4;
            policyRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); policyRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); policyRows.RowStyles.Add(new RowStyle(SizeType.Absolute, 68)); policyRows.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            conflict.Items.AddRange(new object[] { "同值才回填；不同值标冲突", "取首条（来源顺序）", "取末条（来源顺序）" }); conflict.SelectedIndex = 0;
            write.Items.AddRange(new object[] { "仅填空白；已有值保留", "覆盖已有安全值" }); write.SelectedIndex = 0;
            policyRows.Controls.Add(LabeledRow("FillConflictLabel", "候选冲突", conflict), 0, 0); policyRows.Controls.Add(LabeledRow("FillWriteLabel", "写入策略", write), 0, 1);
            TableLayoutPanel comparisons = SimpleUi.Table(2); comparisons.RowCount = 2;
            for (int i = 0; i < 2; i++) { comparisons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); comparisons.RowStyles.Add(new RowStyle(SizeType.Percent, 50)); }
            comparisons.Controls.Add(trim, 0, 0); comparisons.Controls.Add(ignoreCase, 1, 0);
            comparisons.Controls.Add(removeInvisible, 0, 1); comparisons.Controls.Add(innerWhitespace, 1, 1); policyRows.Controls.Add(comparisons, 0, 2);
            Label limits = SimpleUi.Label("FillLimits", "目标≤10万行；来源合计≤10万行（筛选前），最多128张。比较规则不改取值原文。"); limits.AutoSize = false; limits.Dock = DockStyle.Fill; limits.AutoEllipsis = false; limits.ForeColor = SimpleUi.Muted; policyRows.Controls.Add(limits, 0, 3); policies.Controls.Add(policyRows); content.Controls.Add(policies, 0, 3);
            Label bounds = SimpleUi.Label("FillBoundaryNotice", "导出目标数据的值并附状态列；不复制其他工作表、公式、宏、图片或原排版。源文件不变。" + Environment.NewLine + "下方操作区固定显示；详细步骤见中文帮助。"); bounds.AutoSize = false; bounds.Dock = DockStyle.Fill; bounds.ForeColor = SimpleUi.Muted; content.Controls.Add(bounds, 0, 4); configPage.Controls.Add(content);
        }
        private static TableLayoutPanel LabeledRow(string name, string text, Control control)
        {
            TableLayoutPanel row = SimpleUi.Table(2); row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); row.Controls.Add(SimpleUi.Label(name, text), 0, 0); row.Controls.Add(control, 1, 0); return row;
        }
        private static TableLayoutPanel PairRow(string firstName, string firstLabel, Control first, string secondName, string secondLabel, Control second, int secondWidth)
        {
            TableLayoutPanel row = SimpleUi.Table(4); row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, secondWidth > 0 ? 100 : 50));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); row.ColumnStyles.Add(secondWidth > 0 ? new ColumnStyle(SizeType.Absolute, secondWidth) : new ColumnStyle(SizeType.Percent, 50));
            row.Controls.Add(SimpleUi.Label(firstName, firstLabel), 0, 0); row.Controls.Add(first, 1, 0); row.Controls.Add(SimpleUi.Label(secondName, secondLabel), 2, 0); row.Controls.Add(second, 3, 0); return row;
        }
        private void SourceColumn(string name, string text, int width, float weight)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn { Name = name, HeaderText = text, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable };
            if (width > 0) column.Width = width; else { column.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; column.FillWeight = weight; column.MinimumWidth = 135; } sourceGrid.Columns.Add(column);
        }
        private void AddFilterOperators()
        {
            filterOperator.Items.AddRange(new object[] { "等于（文字）", "不等于（文字）", "包含", "开头为", "结尾为", "在列表中（每行 / 分号分隔）", "大于（精确数值）", "大于等于（精确数值）", "小于（精确数值）", "小于等于（精确数值）", "介于（含两端，精确数值）", "为空", "不为空" });
            filterOperator.SelectedIndex = (int)FilterOperator.IsNotEmpty;
        }
        private void BuildResults()
        {
            resultViews.Dock = DockStyle.Fill; resultViews.TabPages.AddRange(new TabPage[] { auditPage, errorPage }); resultPage.Controls.Add(resultViews);
            TableLayoutPanel body = SimpleUi.Table(1); body.Padding = new Padding(4); body.RowCount = 3;
            // Even on a small, high-DPI screen all three scrolling result surfaces keep room.
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 30)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 47)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 23));
            ConfigureText(report); report.BackColor = Color.FromArgb(246, 249, 252); report.Text = "请先预览。统计覆盖全部数据；下表仅显示前200条目标物理行审计。"; body.Controls.Add(report, 0, 0);
            PreviewColumn("FillPreviewRowNumber", "目标物理行", 78); PreviewColumn("FillPreviewKey", "匹配值", 135); PreviewColumn("FillPreviewOriginal", "原值", 135); PreviewColumn("FillPreviewProposed", "候选值", 135);
            PreviewColumn("FillPreviewStatus", "状态", 130); PreviewColumn("FillPreviewSource", "来源", 200); PreviewColumn("FillPreviewMatches", "匹配数量", 80);
            body.Controls.Add(preview, 0, 1); ConfigureText(previewDetail); previewDetail.Text = "选中一行可复制完整匹配值、原值、候选、状态和来源。"; body.Controls.Add(previewDetail, 0, 2); auditPage.Controls.Add(body);
            ConfigureText(errorDetail); errorPage.Controls.Add(errorDetail);
        }
        private void PreviewColumn(string name, string caption, int width)
        { preview.Columns.Add(new DataGridViewTextBoxColumn { Name = name, HeaderText = caption, Width = width, SortMode = DataGridViewColumnSortMode.NotSortable }); }
        private static void ConfigureText(TextBox box)
        { box.ReadOnly = true; box.Multiline = true; box.ScrollBars = ScrollBars.Both; box.WordWrap = true; box.Dock = DockStyle.Fill; box.BackColor = Color.White; }
        private void BuildHelp()
        {
            TextBox help = SimpleUi.Identify(new TextBox(), "FillHelpText", "匹配回填中文说明，可复制"); ConfigureText(help); help.BorderStyle = BorderStyle.None;
            help.Text = "匹配回填（VLOOKUP）使用步骤" + Environment.NewLine + Environment.NewLine
                + "1. 在主窗口顶栏点击“匹配回填（VLOOKUP）…”。选择表1目标文件，单选工作表；默认第1行为表头，按实际情况调整。目标匹配列默认A。" + Environment.NewLine
                + "2. 点击“添加来源文件…”，可多选文件。同一工作簿用复选框勾选多张工作表一起添加。每张表是一条独立来源，不要求表头或列数相同。来源列表的“参与”复选框决定是否加入本次处理，可上移、下移调整顺序。" + Environment.NewLine
                + "3. 选中来源行，在下方配置它自己的匹配列、取值列和可关闭的筛选。默认匹配A列，取Q列；不足Q时取最后一列。切换行会保存当前配置。修改来源表头行会重新读取该张表的元数据。筛选仅按数据条件判断，不使用Excel界面可见行 / AutoFilter状态。" + Environment.NewLine
                + "4. 输出物理列默认17（Q），可选1至256。已有列只写数据，不修改原表头；扩展的新列使用填写的新表头，中间空列保留。" + Environment.NewLine
                + "5. 默认多条候选必须原始类型和值相同才写，不同值保留原值并标冲突；可显式选择首条或末条。顺序为来源列表顺序，再按工作表物理行顺序。默认仅填空白，也可覆盖已有值。风险候选不会因选首末条变安全。空候选跳过，不会用于清除目标。" + Environment.NewLine
                + "6. 比较默认去首尾空白、忽略大小写，不去内部空白；可另外去U+200B / U+FEFF、忽略内部Unicode空白（不替代去首尾空白），始终保留ZWJ / ZWNJ。123与数字123.0可匹配；00123不同于123。文字科学计数法按文字，大于15位数字等风险标记需核对。清洗只作用于比较，不改变来源取值原文。" + Environment.NewLine
                + "7. 来源筛选支持等于、不等于、包含、开头、结尾、列表、精确数值大小 / 区间、为空和不为空。列表每行一项，也可用分号分隔；区间填写两个边界。文字规则不隐式转为数字。未知或风险筛选不能当作确定通过；公式、错误和其他风险写入格始终保留并标记。数字0、文字NULL、ZWJ / ZWNJ不是空白。" + Environment.NewLine
                + "8. 点击“预览并检查”，核对完整统计、警告及前200条物理行审计。预览扫描完整任务，表格只显示前200行。修改任何处理配置都必须重新预览；未预览不能导出。" + Environment.NewLine
                + "9. 单独点击“导出新工作簿”。默认保存到程序所在目录的“结果”文件夹；可更改位置。覆盖已有结果须再次确认，默认选“否”，不能覆盖任何导入源文件。导出前重新校验输入，来源变化时须重新预览。取消或失败不删除以前已导出的文件。" + Environment.NewLine
                + "10. 导出后可打开已导出文件或所在目录。取消或关闭会先请求取消，并等待后台安全收尾；请勿强制结束进程。F1返回此帮助。" + Environment.NewLine + Environment.NewLine
                + "输出边界：新建一个“结果”工作表，首行是目标表头，保留全部目标数据行及原行序，追加唯一命名的“回填状态”列。只输出值及支持的数字 / 日期格式，不保留原排版、颜色、其他工作表、公式表达式、宏、图片或图形；公式只使用已有缓存结果，不重新计算，无缓存公式会停止。文本长数字、前导零、以等号开头的文字仍作为文本写出。" + Environment.NewLine
                + "限制：目标最多100000物理数据行；选中来源合计最多100000物理数据行（筛选前，含表内空白），最多128张来源，每表最多256列；索引默认64MiB估算，超限明确停止。旧系统、实际.NET 4.6和原生DPI兼容性以发布验证说明为准。";
            helpPage.Padding = new Padding(12); helpPage.Controls.Add(help);
        }

        private void BindEvents()
        {
            targetPath.TextChanged += delegate { if (!updating) { targetMetadata = null; PopulateTargetColumns(-1); InvalidatePlan(); } };
            targetSheet.SelectedIndexChanged += delegate { if (!updating) { PopulateTargetColumns(0); InvalidatePlan(); } };
            targetHeader.ValueChanged += async delegate
            {
                if (updating) return; string path = targetPath.Text, sheet = Convert.ToString(targetSheet.SelectedItem, CultureInfo.InvariantCulture);
                InvalidatePlan(); if (!busy && !String.IsNullOrWhiteSpace(path)) await LoadTargetAsync(path, sheet, (int)targetHeader.Value);
                else if (busy) { targetMetadata = null; targetKey.Items.Clear(); }
            };
            targetKey.SelectedIndexChanged += delegate { InvalidatePlan(); };
            outputColumn.ValueChanged += delegate { UpdateOutputHint(); InvalidatePlan(); }; outputHeader.TextChanged += delegate { InvalidatePlan(); };
            sourceGrid.CurrentCellDirtyStateChanged += delegate { if (sourceGrid.IsCurrentCellDirty) sourceGrid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            sourceGrid.CellValueChanged += delegate(object sender, DataGridViewCellEventArgs e)
            {
                if (updating || e.RowIndex < 0 || e.ColumnIndex != 0) return; SourceEntry entry = sourceGrid.Rows[e.RowIndex].Tag as SourceEntry;
                if (entry != null) { entry.Included = Convert.ToBoolean(sourceGrid.Rows[e.RowIndex].Cells[0].Value, CultureInfo.InvariantCulture); InvalidatePlan(); }
            };
            sourceGrid.CurrentCellChanged += delegate
            {
                if (updating) return; SaveSourceEditor(); SourceEntry current = sourceGrid.CurrentRow == null ? null : sourceGrid.CurrentRow.Tag as SourceEntry;
                ShowSourceEditor(current); RefreshButtons();
            };
            sourceGrid.SelectionChanged += delegate { if (!updating) RefreshButtons(); };
            sourceSheet.SelectedIndexChanged += delegate
            {
                if (updating || editingSource == null) return;
                SourceEntry entry = editingSource; entry.SheetName = Convert.ToString(sourceSheet.SelectedItem, CultureInfo.InvariantCulture); entry.Error = "";
                SheetMetadata selected = entry.Selected; entry.KeyColumn = selected != null && selected.Headers.Count > 0 ? 0 : -1; entry.ValueColumn = selected == null ? -1 : Math.Min(16, selected.Headers.Count - 1);
                entry.Filter.Column = selected != null && selected.Headers.Count > 0 ? 0 : -1; ShowSourceEditor(entry); UpdateSourceRow(entry); InvalidatePlan();
            };
            sourceHeader.ValueChanged += async delegate { if (!updating && editingSource != null) await ReloadSourceHeaderAsync(editingSource, (int)sourceHeader.Value); };
            sourceKey.SelectedIndexChanged += delegate { SourceConfigurationChanged(); }; sourceValue.SelectedIndexChanged += delegate { SourceConfigurationChanged(); };
            filterEnabled.CheckedChanged += delegate { if (!updating) { UpdateFilterControls(); SourceConfigurationChanged(); } };
            filterColumn.SelectedIndexChanged += delegate { SourceConfigurationChanged(); }; filterOperator.SelectedIndexChanged += delegate { if (!updating) { UpdateFilterControls(); SourceConfigurationChanged(); } };
            filterValue.TextChanged += delegate { SourceConfigurationChanged(); }; filterValue2.TextChanged += delegate { SourceConfigurationChanged(); };
            conflict.SelectedIndexChanged += delegate { InvalidatePlan(); }; write.SelectedIndexChanged += delegate { InvalidatePlan(); };
            trim.CheckedChanged += delegate { InvalidatePlan(); }; ignoreCase.CheckedChanged += delegate { InvalidatePlan(); }; removeInvisible.CheckedChanged += delegate { InvalidatePlan(); }; innerWhitespace.CheckedChanged += delegate { InvalidatePlan(); };
            preview.SelectionChanged += delegate { ShowPreviewDetail(); };
        }
        private void SourceConfigurationChanged()
        { if (!updating) { SaveSourceEditor(); InvalidatePlan(); } }
        private void SaveSourceEditor()
        {
            if (updating || editingSource == null) return;
            editingSource.KeyColumn = sourceKey.SelectedIndex; editingSource.ValueColumn = sourceValue.SelectedIndex;
            editingSource.Filter.Enabled = filterEnabled.Checked; editingSource.Filter.Column = filterColumn.SelectedIndex;
            editingSource.Filter.Operator = (FilterOperator)filterOperator.SelectedIndex; editingSource.Filter.Value = filterValue.Text; editingSource.Filter.Value2 = filterValue2.Text;
            UpdateSourceRow(editingSource);
        }
        private void ShowSourceEditor(SourceEntry entry)
        {
            bool wasUpdating = updating; updating = true;
            try
            {
                editingSource = entry; sourceSheet.Items.Clear(); sourceKey.Items.Clear(); sourceValue.Items.Clear(); filterColumn.Items.Clear();
                if (entry == null)
                {
                    sourceHint.Text = "选择一行来源后，在这里独立配置。"; sourceHeader.Value = 1; filterEnabled.Checked = false; filterValue.Clear(); filterValue2.Clear();
                    filterOperator.SelectedIndex = (int)FilterOperator.IsNotEmpty; return;
                }
                sourceHint.Text = Path.GetFileName(entry.Path) + " · " + entry.SheetName + (String.IsNullOrEmpty(entry.Error) ? "" : Environment.NewLine + "读取失败，请调整表头重试。"); sourceHint.AccessibleDescription = entry.Path;
                if (entry.Metadata != null) foreach (SheetMetadata sheet in entry.Metadata.Sheets) sourceSheet.Items.Add(sheet.Name);
                sourceSheet.SelectedIndex = sourceSheet.Items.IndexOf(entry.SheetName); sourceHeader.Maximum = IsXls(entry.Path) ? 65536 : 1048576; sourceHeader.Value = Math.Min(sourceHeader.Maximum, entry.HeaderRow);
                SheetMetadata selected = entry.Selected; PopulateColumns(sourceKey, selected, entry.KeyColumn); PopulateColumns(sourceValue, selected, entry.ValueColumn); PopulateColumns(filterColumn, selected, entry.Filter.Column);
                filterEnabled.Checked = entry.Filter.Enabled; filterOperator.SelectedIndex = Enum.IsDefined(typeof(FilterOperator), entry.Filter.Operator) ? (int)entry.Filter.Operator : (int)FilterOperator.IsNotEmpty;
                filterValue.Text = entry.Filter.Value ?? ""; filterValue2.Text = entry.Filter.Value2 ?? "";
            }
            finally { updating = wasUpdating; sourceEditor.Enabled = entry != null && !busy; UpdateFilterControls(); }
        }
        private void UpdateFilterControls()
        {
            bool enabled = editingSource != null && filterEnabled.Checked;
            filterColumn.Enabled = enabled; filterOperator.Enabled = enabled;
            FilterOperator op = filterOperator.SelectedIndex >= 0 ? (FilterOperator)filterOperator.SelectedIndex : FilterOperator.IsNotEmpty;
            filterValue.Enabled = enabled && op != FilterOperator.IsEmpty && op != FilterOperator.IsNotEmpty; filterValue2.Enabled = enabled && op == FilterOperator.Between;
        }
        private static void PopulateColumns(ComboBox combo, SheetMetadata sheet, int preferred)
        {
            combo.Items.Clear(); if (sheet != null) for (int i = 0; i < sheet.Headers.Count; i++) combo.Items.Add(SimpleUi.Column(i, sheet.Headers[i]));
            combo.SelectedIndex = preferred >= 0 && preferred < combo.Items.Count ? preferred : (combo.Items.Count > 0 ? 0 : -1);
        }
        private SheetMetadata TargetSelection
        {
            get { return targetMetadata != null && targetSheet.SelectedIndex >= 0 && targetSheet.SelectedIndex < targetMetadata.Sheets.Count ? targetMetadata.Sheets[targetSheet.SelectedIndex] : null; }
        }
        private void PopulateTargetColumns(int preferred)
        {
            bool previous = updating; updating = true;
            try { PopulateColumns(targetKey, TargetSelection, preferred); UpdateOutputHint(); }
            finally { updating = previous; }
        }
        private void UpdateOutputHint()
        {
            int column = (int)outputColumn.Value - 1; SheetMetadata sheet = TargetSelection;
            bool existing = sheet != null && column < sheet.Headers.Count;
            outputHint.Text = SimpleUi.Letter(column) + "列 · " + (existing ? "已有列，表头不变" : "扩展新列"); outputHeader.Enabled = !busy && !existing;
        }
        private static bool IsXls(string path) { return path != null && path.EndsWith(".xls", StringComparison.OrdinalIgnoreCase); }
        private static int SheetIndex(WorkbookMetadata metadata, string name)
        {
            if (metadata == null || metadata.Sheets.Count == 0) throw new InvalidDataException("没有可选择的工作表。");
            if (String.IsNullOrEmpty(name)) return 0;
            for (int i = 0; i < metadata.Sheets.Count; i++) if (String.Equals(metadata.Sheets[i].Name, name, StringComparison.Ordinal)) return i;
            throw new ArgumentException("找不到所选工作表：“" + name + "”。请重新选择。");
        }
        private WorkbookMetadata Inspect(string path, int headerRow, CancellationToken token)
        {
            token.ThrowIfCancellationRequested(); if (String.IsNullOrWhiteSpace(path)) throw new ArgumentException("请选择工作簿文件。");
            string full = Path.GetFullPath(path); AppWorkspace.EnsureDirectories();
            return io.InspectSimple(full, headerRow, 5, AppWorkspace.TempDirectory, token);
        }
        /// <summary>Call on the UI thread; loads metadata into the actual target sheet/key/header controls.</summary>
        public async Task LoadTargetAsync(string path, string sheetName, int headerRow)
        {
            EnsureUiThread(); if (!CanStart()) return; InvalidatePlan();
            int previousKey = String.Equals(targetPath.Text, path, StringComparison.OrdinalIgnoreCase) ? targetKey.SelectedIndex : 0; targetMetadata = null;
            bool previous = updating; updating = true;
            try { targetPath.Text = path ?? ""; targetHeader.Maximum = IsXls(path) ? 65536 : 1048576; targetHeader.Value = Math.Max(1, Math.Min((int)targetHeader.Maximum, headerRow)); targetSheet.Items.Clear(); targetKey.Items.Clear(); }
            finally { updating = previous; }
            int version = configurationVersion, serial; CancellationTokenSource cancellation = BeginOperation("正在读取目标工作簿元数据…", out serial);
            try
            {
                WorkbookMetadata metadata = await Task.Run(delegate { return Inspect(path, headerRow, cancellation.Token); }, cancellation.Token);
                if (!CanAccept(serial, version, cancellation)) return; int selected = SheetIndex(metadata, sheetName);
                updating = true;
                try
                {
                    targetMetadata = metadata; targetPath.Text = metadata.Path;
                    foreach (SheetMetadata sheet in metadata.Sheets) targetSheet.Items.Add(sheet.Name); targetSheet.SelectedIndex = selected; PopulateTargetColumns(previousKey);
                }
                finally { updating = false; }
                targetHint.Text = "已读 " + metadata.Sheets.Count + " 张表；当前共 " + TargetSelection.Headers.Count + " 列，请核对表头和匹配列。"; targetHint.AccessibleDescription = "当前工作表：" + TargetSelection.Name;
                SetStatus("目标已读取；选择来源后可预览。", false);
            }
            catch (OperationCanceledException) { if (IsCurrent(serial)) SetStatus("已取消读取目标。", false); }
            catch (Exception ex) { if (IsCurrent(serial) && version == configurationVersion) ShowError("读取目标未完成", ex); }
            finally { EndOperation(cancellation, serial); }
        }
        /// <summary>Call on the UI thread; adds an independent, checked source row and displays its real editor.</summary>
        public Task AddSourceAsync(string path, string sheetName, int headerRow)
        { EnsureUiThread(); return ImportSourcesAsync(new string[] { path }, sheetName, headerRow, false); }
        private async Task ImportSourcesAsync(string[] paths, string sheetName, int headerRow, bool chooseSheets)
        {
            if (!CanStart()) return; SaveSourceEditor(); InvalidatePlan(); int version = configurationVersion, serial;
            CancellationTokenSource cancellation = BeginOperation("正在读取来源工作簿元数据…", out serial);
            try
            {
                List<WorkbookMetadata> books = await Task.Run(delegate
                {
                    List<WorkbookMetadata> result = new List<WorkbookMetadata>();
                    foreach (string path in paths) { cancellation.Token.ThrowIfCancellationRequested(); result.Add(Inspect(path, headerRow, cancellation.Token)); } return result;
                }, cancellation.Token);
                if (!CanAccept(serial, version, cancellation)) return; List<SourceEntry> additions = new List<SourceEntry>();
                foreach (WorkbookMetadata metadata in books)
                {
                    List<string> names = new List<string>();
                    if (chooseSheets)
                    {
                        using (SourceSheetsDialog dialog = new SourceSheetsDialog(metadata))
                        { if (dialog.ShowDialog(this) != DialogResult.OK) continue; names.AddRange(dialog.SelectedSheets); }
                    }
                    else names.Add(metadata.Sheets[SheetIndex(metadata, sheetName)].Name);
                    if (!CanAccept(serial, version, cancellation)) return;
                    foreach (string name in names)
                    {
                        SheetMetadata sheet = metadata.Sheets[SheetIndex(metadata, name)];
                        additions.Add(new SourceEntry { Path = metadata.Path, Metadata = metadata, SheetName = name, HeaderRow = headerRow,
                            KeyColumn = sheet.Headers.Count > 0 ? 0 : -1, ValueColumn = Math.Min(16, sheet.Headers.Count - 1), Filter = new SimpleFillFilter { Column = sheet.Headers.Count > 0 ? 0 : -1 } });
                    }
                }
                if (sources.Count + additions.Count > 128) throw new ArgumentException("来源列表最多128张工作表，请先移除不需要的来源。");
                sources.AddRange(additions); RefreshSources(additions.Count > 0 ? additions[additions.Count - 1] : editingSource, null);
                SetStatus(additions.Count == 0 ? "未添加来源；现有来源保持不变。" : "已添加 " + additions.Count + " 张独立来源；请逐张核对匹配列、取值列和筛选。", false);
            }
            catch (OperationCanceledException) { if (IsCurrent(serial)) SetStatus("已取消读取来源，现有来源保持不变。", false); }
            catch (Exception ex) { if (IsCurrent(serial) && version == configurationVersion) ShowError("添加来源未完成", ex); }
            finally { EndOperation(cancellation, serial); }
        }
        private async Task ReloadSourceHeaderAsync(SourceEntry entry, int headerRow)
        {
            SaveSourceEditor(); InvalidatePlan(); entry.HeaderRow = headerRow;
            if (!CanStart()) { entry.Metadata = null; entry.Error = "表头已更改，请重新选择来源。"; UpdateSourceRow(entry); return; }
            string path = entry.Path, sheetName = entry.SheetName; entry.Metadata = null; entry.Error = "正在读取…"; UpdateSourceRow(entry);
            int version = configurationVersion, serial; CancellationTokenSource cancellation = BeginOperation("正在按新的表头行重新读取当前来源…", out serial);
            try
            {
                WorkbookMetadata metadata = await Task.Run(delegate { return Inspect(path, headerRow, cancellation.Token); }, cancellation.Token);
                if (!CanAccept(serial, version, cancellation)) { entry.Error = "已取消或配置已更改，请重新设置表头。"; return; } SheetIndex(metadata, sheetName); entry.Metadata = metadata; entry.Error = "";
                SheetMetadata selected = entry.Selected; entry.KeyColumn = Math.Min(entry.KeyColumn, selected.Headers.Count - 1); entry.ValueColumn = Math.Min(entry.ValueColumn, selected.Headers.Count - 1); entry.Filter.Column = Math.Min(entry.Filter.Column, selected.Headers.Count - 1);
                ShowSourceEditor(entry); UpdateSourceRow(entry); SetStatus("来源表头已重新读取；请核对该来源的列配置。", false);
            }
            catch (OperationCanceledException) { entry.Error = "已取消读取，请重新设置表头重试。"; if (IsCurrent(serial)) SetStatus(entry.Error, false); }
            catch (Exception ex) { entry.Error = "读取失败，请调整表头重试。"; if (IsCurrent(serial) && version == configurationVersion) ShowError("读取来源表头未完成", ex); }
            finally { UpdateSourceRow(entry); EndOperation(cancellation, serial); }
        }
        private async Task ChooseTargetAsync()
        {
            if (!CanStart()) return; using (OpenFileDialog dialog = OpenDialog(false))
            { if (dialog.ShowDialog(this) == DialogResult.OK) await LoadTargetAsync(dialog.FileName, null, (int)targetHeader.Value); }
        }
        private async Task ChooseSourcesAsync()
        {
            if (!CanStart()) return; using (OpenFileDialog dialog = OpenDialog(true))
            { if (dialog.ShowDialog(this) == DialogResult.OK) await ImportSourcesAsync(dialog.FileNames, null, 1, true); }
        }
        private static OpenFileDialog OpenDialog(bool multi)
        {
            return new OpenFileDialog { Filter = "Excel 工作簿 (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls", Multiselect = multi, CheckFileExists = true,
                RestoreDirectory = true, Title = multi ? "添加来源（可多选文件，再勾选工作表）" : "选择目标工作簿" };
        }
        private void RefreshSources(SourceEntry current, HashSet<SourceEntry> selection)
        {
            updating = true;
            try
            {
                sourceGrid.Rows.Clear();
                foreach (SourceEntry entry in sources)
                {
                    int index = sourceGrid.Rows.Add(entry.Included, Path.GetFileName(entry.Path), entry.SheetName, entry.HeaderRow, "", "", ""); sourceGrid.Rows[index].Tag = entry; UpdateSourceRow(entry);
                }
                sourceGrid.ClearSelection();
                if (current != null && sources.Contains(current)) sourceGrid.CurrentCell = sourceGrid.Rows[sources.IndexOf(current)].Cells[1];
                else if (sources.Count > 0) { current = sources[0]; sourceGrid.CurrentCell = sourceGrid.Rows[0].Cells[1]; }
                sourceGrid.ClearSelection();
                foreach (DataGridViewRow row in sourceGrid.Rows) row.Selected = selection == null ? Object.ReferenceEquals(row.Tag, current) : selection.Contains(row.Tag as SourceEntry);
            }
            finally { updating = false; }
            ShowSourceEditor(sources.Contains(current) ? current : null); RefreshButtons();
        }
        private void UpdateSourceRow(SourceEntry entry)
        {
            foreach (DataGridViewRow row in sourceGrid.Rows)
            {
                if (!Object.ReferenceEquals(row.Tag, entry)) continue;
                row.Cells[1].Value = Path.GetFileName(entry.Path); row.Cells[2].Value = entry.SheetName; row.Cells[3].Value = entry.HeaderRow;
                row.Cells[4].Value = ColumnText(entry.Selected, entry.KeyColumn); row.Cells[5].Value = ColumnText(entry.Selected, entry.ValueColumn);
                row.Cells[6].Value = !String.IsNullOrEmpty(entry.Error) ? entry.Error : !entry.Filter.Enabled ? "关闭筛选（全部来源行）" : ColumnText(entry.Selected, entry.Filter.Column) + " · " + FilterName(entry.Filter.Operator);
                string tooltip = entry.Path + Environment.NewLine + "工作表：" + entry.SheetName + "；表头行：" + entry.HeaderRow + Environment.NewLine + "筛选值：" + entry.Filter.Value + "；第二边界：" + entry.Filter.Value2;
                foreach (DataGridViewCell cell in row.Cells) cell.ToolTipText = tooltip;
                row.DefaultCellStyle.BackColor = String.IsNullOrEmpty(entry.Error) ? Color.White : Color.FromArgb(255, 242, 228); break;
            }
        }
        private string FilterName(FilterOperator op) { int index = (int)op; return index >= 0 && index < filterOperator.Items.Count ? Convert.ToString(filterOperator.Items[index], CultureInfo.InvariantCulture) : "无效规则"; }
        private static string ColumnText(SheetMetadata sheet, int column) { return sheet != null && column >= 0 && column < sheet.Headers.Count ? SimpleUi.Column(column, sheet.Headers[column]) : "（请选列）"; }
        private HashSet<SourceEntry> SelectedSources()
        {
            HashSet<SourceEntry> result = new HashSet<SourceEntry>(); foreach (DataGridViewRow row in sourceGrid.SelectedRows) { SourceEntry entry = row.Tag as SourceEntry; if (entry != null) result.Add(entry); } return result;
        }
        private void RemoveSelectedSources()
        {
            if (!CanStart()) return; SaveSourceEditor(); HashSet<SourceEntry> selected = SelectedSources(); if (selected.Count == 0) return;
            sources.RemoveAll(delegate(SourceEntry item) { return selected.Contains(item); }); InvalidatePlan(); RefreshSources(null, null);
        }
        private void MoveSources(int direction)
        {
            if (!CanStart()) return; SaveSourceEditor(); HashSet<SourceEntry> selected = SelectedSources(); if (selected.Count == 0) return;
            if (direction < 0)
            {
                for (int i = 1; i < sources.Count; i++) if (selected.Contains(sources[i]) && !selected.Contains(sources[i - 1])) { SourceEntry item = sources[i]; sources[i] = sources[i - 1]; sources[i - 1] = item; }
            }
            else for (int i = sources.Count - 2; i >= 0; i--) if (selected.Contains(sources[i]) && !selected.Contains(sources[i + 1])) { SourceEntry item = sources[i]; sources[i] = sources[i + 1]; sources[i + 1] = item; }
            InvalidatePlan(); RefreshSources(editingSource, selected);
        }

        private void InvalidatePlan()
        {
            if (updating) return; configurationVersion++; RetireCurrentPlan();
            if (busy) CancelWork();
            preview.Rows.Clear(); previewDetail.Clear(); report.Text = "配置已更改，请重新预览。统计覆盖全部数据；审计表只显示前200条目标物理行。";
            SetStatus("配置已更改，请先预览，再导出新工作簿。", false); RefreshButtons();
        }
        private void RetireCurrentPlan()
        { SimpleFillPlan old = LastPlan; LastPlan = null; if (old != null) RetirePlan(old); }
        private void RetirePlan(SimpleFillPlan value)
        {
            if (value == null) return;
            if (Object.ReferenceEquals(value, inUsePlan)) { if (!deferredPlans.Contains(value)) deferredPlans.Add(value); return; }
            cleanupTask = DisposePlanAfterAsync(cleanupTask, value);
        }
        private async Task DisposePlanAfterAsync(Task previous, SimpleFillPlan value)
        {
            await previous;
            try { await Task.Run(delegate { value.Dispose(); }); }
            catch (Exception ex) { if (Alive) ShowError("清理预览缓存未完成", ex); }
            if (Alive) RefreshButtons();
        }
        private SimpleFillRequest SnapshotRequest()
        {
            sourceGrid.EndEdit(); SaveSourceEditor(); SheetMetadata target = TargetSelection;
            if (target == null || targetKey.SelectedIndex < 0 || targetKey.SelectedIndex >= target.Headers.Count) throw new ArgumentException("请先选择有效的目标文件、工作表、表头和匹配列。");
            SimpleFillRequest request = new SimpleFillRequest
            {
                Target = new SimpleSheet { FilePath = targetPath.Text, SheetName = target.Name, HeaderRow = (int)targetHeader.Value, Headers = new List<string>(target.Headers) },
                TargetKeyColumn = targetKey.SelectedIndex, OutputColumn = (int)outputColumn.Value - 1, OutputHeader = outputHeader.Text,
                Conflict = (SimpleFillConflict)conflict.SelectedIndex, Write = (SimpleFillWrite)write.SelectedIndex,
                TrimEdges = trim.Checked, IgnoreCase = ignoreCase.Checked, RemoveInvisible = removeInvisible.Checked, IgnoreInnerWhitespace = innerWhitespace.Checked,
                MaxRows = 100000, MaximumIndexBytes = 64L * 1024L * 1024L, TempDirectory = AppWorkspace.TempDirectory
            };
            foreach (SourceEntry entry in sources)
            {
                if (!entry.Included) continue; SheetMetadata sheet = entry.Selected;
                if (sheet == null || !String.IsNullOrEmpty(entry.Error)) throw new ArgumentException("来源“" + Path.GetFileName(entry.Path) + " / " + entry.SheetName + "”尚未读取成功，请调整表头或重新添加。");
                if (entry.KeyColumn < 0 || entry.KeyColumn >= sheet.Headers.Count || entry.ValueColumn < 0 || entry.ValueColumn >= sheet.Headers.Count) throw new ArgumentException("请为来源“" + entry.SheetName + "”选择匹配列和取值列。");
                if (entry.Filter.Enabled && (entry.Filter.Column < 0 || entry.Filter.Column >= sheet.Headers.Count || !Enum.IsDefined(typeof(FilterOperator), entry.Filter.Operator))) throw new ArgumentException("请为来源“" + entry.SheetName + "”选择有效的筛选列和规则。");
                request.Sources.Add(new SimpleFillSource
                {
                    Sheet = new SimpleSheet { FilePath = entry.Path, SheetName = entry.SheetName, HeaderRow = entry.HeaderRow, Headers = new List<string>(sheet.Headers) },
                    KeyColumn = entry.KeyColumn, ValueColumn = entry.ValueColumn,
                    Filter = new SimpleFillFilter { Enabled = entry.Filter.Enabled, Column = entry.Filter.Column, Operator = entry.Filter.Operator, Value = entry.Filter.Value ?? "", Value2 = entry.Filter.Value2 ?? "" }
                });
            }
            if (request.Sources.Count == 0) throw new ArgumentException("请至少勾选一张参与回填的来源工作表。");
            if (!Enum.IsDefined(typeof(SimpleFillConflict), request.Conflict) || !Enum.IsDefined(typeof(SimpleFillWrite), request.Write)) throw new ArgumentException("请选择有效的冲突及写入策略。");
            return request; // Every mutable sheet/header/filter/list was copied on the UI thread, before Task.Run.
        }
        /// <summary>Runs the real workflow from a deep snapshot of the visible controls.</summary>
        public async Task PreviewAsync()
        {
            EnsureUiThread(); if (!CanStart()) return; SimpleFillRequest request;
            try { request = SnapshotRequest(); }
            catch (Exception ex) { RetireCurrentPlan(); ShowError("不能开始预览", ex); RefreshButtons(); return; }
            RetireCurrentPlan(); preview.Rows.Clear(); previewDetail.Clear(); int version = configurationVersion, serial;
            CancellationTokenSource cancellation = BeginOperation("正在扫描完整目标与所选来源，准备回填审计…", out serial);
            try
            {
                SimpleFillPlan result = await Task.Run(delegate { AppWorkspace.EnsureDirectories(); return new SimpleFillWorkflow().Preview(request, workProgress, cancellation.Token); }, cancellation.Token);
                if (!CanAccept(serial, version, cancellation)) { RetirePlan(result); return; }
                LastPlan = result; RenderPlan(result); SetStatus("预览完成。请核对完整统计和前200行审计，然后单独导出。", false);
            }
            catch (OperationCanceledException) { if (IsCurrent(serial)) SetStatus("已取消预览；以前已导出的文件保持不变。", false); }
            catch (Exception ex) { if (IsCurrent(serial) && version == configurationVersion) ShowError("预览未完成", ex); }
            finally { EndOperation(cancellation, serial); }
        }
        /// <summary>Exports the reviewed frozen plan; existing destinations require a default-No confirmation.</summary>
        public async Task<SimpleFillOutcome> ExportAsync(string outputPath)
        {
            EnsureUiThread(); if (!CanStart()) return null;
            SimpleFillPlan reviewed = LastPlan; if (reviewed == null) { ShowError("不能导出", new InvalidOperationException("请先预览并检查当前配置。")); return null; }
            this.outputPath.Text = outputPath ?? ""; string requestedPath = this.outputPath.Text; List<string> inputs = new List<string>();
            if (!String.IsNullOrEmpty(targetPath.Text)) inputs.Add(targetPath.Text); foreach (SourceEntry entry in sources) inputs.Add(entry.Path);
            int version = configurationVersion, serial; inUsePlan = reviewed;
            CancellationTokenSource cancellation = BeginOperation("正在核验结果路径与源文件保护…", out serial);
            try
            {
                OutputCheck check = await Task.Run(delegate
                {
                    cancellation.Token.ThrowIfCancellationRequested(); AppWorkspace.EnsureDirectories(); string normalized = SimpleFileActions.NormalizeOutputPath(requestedPath);
                    foreach (string input in inputs) { cancellation.Token.ThrowIfCancellationRequested(); if (SimplePathSafety.SamePath(normalized, input)) throw new IOException("结果不能覆盖任何导入的目标或来源文件及其别名，请选择新的 .xlsx 路径。"); }
                    bool exists = false; try { FileAttributes attributes = File.GetAttributes(normalized); exists = true; if ((attributes & FileAttributes.Directory) != 0) throw new IOException("结果路径是文件夹。"); }
                    catch (FileNotFoundException) { } catch (DirectoryNotFoundException) { }
                    return new OutputCheck { Path = normalized, Exists = exists };
                }, cancellation.Token);
                if (!CanAccept(serial, version, cancellation)) { RetireCurrentPlan(); return null; }
                if (check.Exists)
                {
                    string message = "结果文件已经存在：" + Environment.NewLine + check.Path + Environment.NewLine + Environment.NewLine + "是否用当前已预览结果覆盖它？原始目标和来源不会被覆盖。";
                    DialogResult answer = ConfirmAction == null ? MessageBox.Show(this, message, "确认覆盖已有结果", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) : ConfirmAction(message, "确认覆盖已有结果", MessageBoxDefaultButton.Button2);
                    if (answer != DialogResult.Yes) { SetStatus("已取消导出；已有结果保持不变。", false); return null; }
                }
                if (!CanAccept(serial, version, cancellation)) { RetireCurrentPlan(); return null; } this.outputPath.Text = check.Path;
                SimpleFillOutcome result = await Task.Run(delegate { return new SimpleFillWorkflow().Export(reviewed, check.Path, workProgress, cancellation.Token); }, cancellation.Token);
                // A successful Export is a committed file even if Cancel arrived just after the commit.
                LastOutcome = result;
                if (Alive)
                {
                    this.outputPath.Text = result.OutputPath; report.AppendText(Environment.NewLine + Environment.NewLine + "已导出：" + result.OutputPath + Environment.NewLine + result.Summary);
                    tabs.SelectedTab = resultPage; resultViews.SelectedTab = auditPage; SetStatus(version == configurationVersion
                        ? "已导出新工作簿。可打开文件或所在目录；原文件保持原样。"
                        : "预览时的结果已安全导出；当前配置已经更改，须重新预览后才能再次导出。", false);
                }
                return result;
            }
            catch (OperationCanceledException) { RetireCurrentPlan(); if (IsCurrent(serial)) SetStatus("已取消本次导出；以前已导出的文件保持不变。请重新预览。", false); return null; }
            catch (Exception ex) { RetireCurrentPlan(); if (IsCurrent(serial)) ShowError("导出未完成；以前已导出的文件保持不变，请重新预览", ex); return null; }
            finally { inUsePlan = null; EndOperation(cancellation, serial); }
        }
        private void RenderPlan(SimpleFillPlan value)
        {
            StringBuilder text = new StringBuilder(); text.Append("全部目标行：").Append(value.Rows).Append("；全部来源行：").Append(value.SourceRows).Append("；被筛掉：").Append(value.FilteredRows).AppendLine();
            text.Append("拟回填：").Append(value.FilledRows).Append("；保留原值：").Append(value.KeptRows).Append("；未找到：").Append(value.NotFoundRows).Append("；目标空键：").Append(value.EmptyKeyRows)
                .Append("；需核对：").Append(value.ReviewRows).Append("；冲突：").Append(value.ConflictRows).AppendLine();
            text.Append("来源风险行：").Append(value.SourceRiskRows).Append("；来源空值跳过：").Append(value.SourceEmptyValueRows).Append("；来源空键排除：").Append(value.SourceEmptyKeyRows)
                .Append("；耗时：").Append(value.ElapsedSeconds.ToString("F2", CultureInfo.InvariantCulture)).AppendLine(" 秒。");
            text.AppendLine(value.Summary ?? ""); if (value.Warnings != null) foreach (string warning in value.Warnings) text.Append("注意：").AppendLine(warning);
            int shown = value.Preview == null ? 0 : Math.Min(200, value.Preview.Count); text.Append("审计表仅显示前").Append(shown).Append("条目标物理行（最多200）；以上统计覆盖整个任务。未命中、空键、冲突和风险均不擦除原值。"); report.Text = text.ToString();
            preview.Rows.Clear(); if (value.Preview != null) foreach (SimpleFillPreviewRow row in value.Preview)
            {
                if (preview.Rows.Count >= 200) break; int index = preview.Rows.Add(row.RowNumber, Display(row.Key), Display(row.Original), Display(row.Proposed), Display(row.Status), Display(row.Source), row.Matches); preview.Rows[index].Tag = row;
            }
            preview.ClearSelection(); previewDetail.Text = "选择一行可在此复制完整原文与来源。"; tabs.SelectedTab = resultPage; resultViews.SelectedTab = auditPage;
        }
        private static string Display(string text) { text = text ?? ""; return text.Length <= 1024 ? text : text.Substring(0, 1024) + "…（完整内容见下方）"; }
        private void ShowPreviewDetail()
        {
            if (preview.SelectedRows.Count == 0) return; SimpleFillPreviewRow row = preview.SelectedRows[0].Tag as SimpleFillPreviewRow; if (row == null) return;
            previewDetail.Text = "目标物理行：" + row.RowNumber + "；匹配数量：" + row.Matches + Environment.NewLine + "匹配值：" + row.Key + Environment.NewLine + "原值：" + row.Original + Environment.NewLine + "候选：" + row.Proposed + Environment.NewLine + "状态：" + row.Status + Environment.NewLine + "来源：" + row.Source;
        }
        private async Task ChooseOutputAsync()
        {
            if (!CanStart()) return; string selected;
            try
            {
                try { selected = ShowOutputDialog(false); }
                catch (Exception first)
                {
                    if (SimpleFileActions.IsUserCancellation(first)) return;
                    if (!(first is System.ComponentModel.Win32Exception) && !(first is System.Runtime.InteropServices.COMException) && !(first is UnauthorizedAccessException) && !(first is System.Security.SecurityException)) throw;
                    try { selected = ShowOutputDialog(true); }
                    catch (Exception second)
                    { if (SimpleFileActions.IsUserCancellation(second)) return; throw new AggregateException("保存位置对话框无法打开；可以直接输入完整的 .xlsx 路径。", first, second); }
                }
            }
            catch (Exception ex) { if (!SimpleFileActions.IsUserCancellation(ex)) ShowError("选择保存位置未完成", ex); return; }
            if (selected == null) return; int serial;
            CancellationTokenSource cancellation = BeginOperation("正在检查所选结果路径…", out serial);
            try
            {
                string normalized = await Task.Run(delegate { cancellation.Token.ThrowIfCancellationRequested(); return SimpleFileActions.NormalizeOutputPath(selected); }, cancellation.Token);
                if (!IsCurrent(serial) || closeWhenIdle || cancellation.IsCancellationRequested) return;
                outputPath.Text = normalized; SetStatus("结果保存位置已更改；点击导出时将检查源文件保护及已有结果。", false);
            }
            catch (OperationCanceledException) { if (IsCurrent(serial)) SetStatus("已取消选择保存位置，已导出文件保持不变。", false); }
            catch (Exception ex) { if (IsCurrent(serial)) ShowError("检查保存位置未完成", ex); }
            finally { EndOperation(cancellation, serial); }
        }
        private string ShowOutputDialog(bool legacy)
        {
            // A null previous path gives a portable suggestion without the helper's Directory.Exists probes.
            using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(null, "匹配回填", legacy))
            {
                dialog.OverwritePrompt = false; // Export has its own explicit, default-No confirmation.
                return dialog.ShowDialog(this) == DialogResult.OK ? dialog.FileName : null;
            }
        }
        private async Task OpenResultAsync(bool folder)
        {
            if (!CanStart() || LastOutcome == null) return; string saved = LastOutcome.OutputPath; int serial;
            CancellationTokenSource cancellation = BeginOperation(folder ? "正在核验已导出文件所在目录…" : "正在核验已导出文件…", out serial);
            try
            {
                string target = SimpleFileActions.GetOpenTarget(saved, folder); await Task.Run(delegate { cancellation.Token.ThrowIfCancellationRequested(); SimpleFileActions.ValidateOpenTarget(target, folder); }, cancellation.Token);
                if (!IsCurrent(serial) || closeWhenIdle || cancellation.IsCancellationRequested) return;
                using (Process launched = Process.Start(SimpleFileActions.CreateOpenStartInfo(target, folder))) { }
                SetStatus(folder ? "已请求打开结果所在目录。" : "已请求打开结果文件。", false);
            }
            catch (OperationCanceledException) { if (IsCurrent(serial)) SetStatus("已取消打开；已导出的文件保持不变。", false); }
            catch (Exception ex) { if (IsCurrent(serial) && !SimpleFileActions.IsUserCancellation(ex)) ShowError(folder ? "打开目录未完成；已导出文件仍保留" : "打开结果未完成；已导出文件仍保留", ex); }
            finally { EndOperation(cancellation, serial); }
        }
        private CancellationTokenSource BeginOperation(string message, out int serial)
        {
            CancellationTokenSource cancellation = new CancellationTokenSource(); operationCancellation = cancellation; serial = ++operationSerial; busy = true;
            LastError = ""; errorDetail.Clear(); workProgress.Take(); progress.Style = ProgressBarStyle.Marquee; progressTimer.Start(); SetStatus(message, false); RefreshButtons(); return cancellation;
        }
        private void EndOperation(CancellationTokenSource cancellation, int serial)
        {
            if (serial == operationSerial) { operationCancellation = null; busy = false; progressTimer.Stop(); progress.Style = ProgressBarStyle.Blocks; progress.Value = 0; workProgress.Take(); }
            cancellation.Dispose();
            if (inUsePlan == null && deferredPlans.Count > 0) { List<SimpleFillPlan> pending = new List<SimpleFillPlan>(deferredPlans); deferredPlans.Clear(); foreach (SimpleFillPlan plan in pending) RetirePlan(plan); }
            if (Alive) { RefreshButtons(); TryFinishClose(); }
        }
        private bool CanStart() { return Alive && !busy && !closeWhenIdle; }
        private bool IsCurrent(int serial) { return Alive && serial == operationSerial; }
        private bool CanAccept(int serial, int version, CancellationTokenSource cancellation) { return IsCurrent(serial) && !closeWhenIdle && !cancellation.IsCancellationRequested && version == configurationVersion; }
        private void RefreshButtons()
        {
            if (updating || !Alive) return; bool editable = !busy && !closeWhenIdle;
            configPage.Enabled = editable; sourceEditor.Enabled = editable && editingSource != null; outputPath.Enabled = editable; chooseOutput.Enabled = editable;
            previewButton.Enabled = editable; exportButton.Enabled = editable && LastPlan != null; cancelButton.Enabled = busy && operationCancellation != null && !operationCancellation.IsCancellationRequested;
            cancelButton.Text = busy && operationCancellation != null && operationCancellation.IsCancellationRequested ? "正在取消…" : "取消本次工作";
            openOutput.Enabled = editable && LastOutcome != null; openFolder.Enabled = editable && LastOutcome != null;
            removeSources.Enabled = editable && sourceGrid.SelectedRows.Count > 0; moveUp.Enabled = removeSources.Enabled; moveDown.Enabled = removeSources.Enabled;
            UpdateOutputHint(); UpdateFilterControls();
        }
        private void PaintProgress()
        {
            WorkProgress value = workProgress.Take(); if (!busy || value == null || !Alive || (operationCancellation != null && operationCancellation.IsCancellationRequested)) return;
            string message = String.IsNullOrEmpty(value.Message) ? value.Stage : value.Message;
            SetStatus(message + (value.Processed > 0 ? " · 已处理 " + value.Processed + (value.Total > 0 ? " / " + value.Total : "") : ""), false);
            if (value.Total > 0)
            {
                progress.Style = ProgressBarStyle.Blocks; progress.Value = (int)Math.Max(0, Math.Min(100, (double)value.Processed * 100.0 / value.Total));
            }
            else progress.Style = ProgressBarStyle.Marquee;
        }
        private void SetStatus(string message, bool error) { if (Alive) { status.Text = message; status.ForeColor = error ? SimpleUi.Error : SimpleUi.Ink; } }
        private void ShowError(string action, Exception error)
        {
            LastError = AppWorkspace.DescribeAccessFailure(error); if (!Alive) return;
            // The centralized formatter already contains the complete exception chain; never append it again.
            errorDetail.Text = "操作：" + action + Environment.NewLine + LastError; tabs.SelectedTab = resultPage; resultViews.SelectedTab = errorPage; SetStatus(action + "。请查看原始错误详情。", true);
        }
        public void CancelWork()
        {
            EnsureUiThread(); CancellationTokenSource cancellation = operationCancellation;
            if (cancellation != null && !cancellation.IsCancellationRequested) cancellation.Cancel();
            if (busy && Alive) { SetStatus("正在取消，请等待后台关闭文件并完成安全收尾…", false); RefreshButtons(); }
        }
        private bool Alive { get { return !IsDisposed && !Disposing; } }
        private void EnsureUiThread() { if (Thread.CurrentThread.ManagedThreadId != uiThread) throw new InvalidOperationException("请在创建此窗口的界面线程调用操作。"); }
        protected override bool ProcessCmdKey(ref Message message, Keys keyData)
        { if (keyData == Keys.F1) { tabs.SelectedTab = helpPage; return true; } return base.ProcessCmdKey(ref message, keyData); }
        protected override void OnShown(EventArgs e) { base.OnShown(e); SimpleUi.FitToWorkingArea(this); }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            closeWhenIdle = true; CancelWork(); RetireCurrentPlan();
            if (busy || !cleanupTask.IsCompleted) { e.Cancel = true; TryFinishClose(); }
            base.OnFormClosing(e);
        }
        private async void TryFinishClose()
        {
            if (!closeWhenIdle || busy || awaitingClose || !Alive) return; awaitingClose = true;
            try { await cleanupTask; }
            finally { awaitingClose = false; }
            if (!Alive || busy) return;
            if (disposeWhenIdle) Dispose(); else if (IsHandleCreated) BeginInvoke(new Action(Close)); else Close();
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                // A direct Dispose (including a test's using) follows the same safe shutdown as Close.
                closeWhenIdle = true; disposeWhenIdle = true; CancelWork(); RetireCurrentPlan();
                if (busy || !cleanupTask.IsCompleted) { TryFinishClose(); return; }
                progressTimer.Dispose();
            }
            base.Dispose(disposing);
        }

        private sealed class SourceSheetsDialog : Form
        {
            private readonly CheckedListBox sheets = SimpleUi.Identify(new CheckedListBox(), "FillSourceSheets", "勾选同一工作簿中要一起添加的工作表");
            internal List<string> SelectedSheets
            {
                get { List<string> result = new List<string>(); foreach (object item in sheets.CheckedItems) result.Add(Convert.ToString(item, CultureInfo.InvariantCulture)); return result; }
            }
            internal SourceSheetsDialog(WorkbookMetadata metadata)
            {
                Name = "FillSourceSheetsDialog"; AccessibleName = "选择来源工作表"; Text = "勾选来源工作表 · " + Path.GetFileName(metadata.Path);
                Font = new Font("Microsoft YaHei UI", 9F); AutoScaleDimensions = new SizeF(96F, 96F); AutoScaleMode = AutoScaleMode.Dpi;
                MinimumSize = new Size(500, 390); Size = new Size(620, 480); StartPosition = FormStartPosition.CenterParent; ShowInTaskbar = false; MinimizeBox = false;
                TableLayoutPanel body = SimpleUi.Table(1); body.Padding = new Padding(10); body.RowCount = 4;
                body.RowStyles.Add(new RowStyle(SizeType.Absolute, 72)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 41));
                Label hint = SimpleUi.Label("FillSourceSheetsHint", "文件：" + Path.GetFileName(metadata.Path) + Environment.NewLine + "勾选表会分别回填；添加后逐张核对匹配列、取值列和筛选。"); hint.AutoSize = false; hint.Dock = DockStyle.Fill; hint.AutoEllipsis = false; hint.AccessibleDescription = metadata.Path; body.Controls.Add(hint, 0, 0);
                sheets.Dock = DockStyle.Fill; sheets.CheckOnClick = true; sheets.IntegralHeight = false;
                for (int i = 0; i < metadata.Sheets.Count; i++) sheets.Items.Add(metadata.Sheets[i].Name, i == 0); body.Controls.Add(sheets, 0, 1);
                FlowLayoutPanel selection = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
                selection.Controls.Add(SimpleUi.Button("FillSourceSheetsAll", "全选", delegate { for (int i = 0; i < sheets.Items.Count; i++) sheets.SetItemChecked(i, true); }));
                selection.Controls.Add(SimpleUi.Button("FillSourceSheetsNone", "全不选", delegate { for (int i = 0; i < sheets.Items.Count; i++) sheets.SetItemChecked(i, false); })); body.Controls.Add(selection, 0, 2);
                FlowLayoutPanel actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
                Button cancel = SimpleUi.Button("FillSourceSheetsCancel", "取消此文件", null); cancel.DialogResult = DialogResult.Cancel;
                Button add = SimpleUi.Button("FillSourceSheetsAdd", "一起添加勾选表", null); add.DialogResult = DialogResult.OK;
                actions.Controls.AddRange(new Control[] { cancel, add }); body.Controls.Add(actions, 0, 3); Controls.Add(body); CancelButton = cancel; AcceptButton = add;
            }
        }
    }
}

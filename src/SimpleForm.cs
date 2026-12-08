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
    /// <summary>Two everyday workflows. File work happens off the UI thread; each run owns a deep request snapshot.</summary>
    public sealed class SimpleForm : Form
    {
        private readonly WorkbookIO io = new WorkbookIO();
        private readonly SimpleWorkflow workflow = new SimpleWorkflow();
        private readonly TabControl tabs = SimpleUi.Identify(new TabControl(), "SimpleTabs", "选择查重或合并");
        private readonly TabControl workspaceTabs = SimpleUi.Identify(new TabControl(), "SimpleWorkspace", "配置任务或查看结果与详情");
        private readonly TabPage configurationPage = SimpleUi.Identify(new TabPage("1  配置任务"), "ConfigurationPage", "配置查重或合并任务");
        private readonly TabPage resultsPage = SimpleUi.Identify(new TabPage("2  结果与详情"), "ResultsPage", "导出结果和完整错误详情");
        private readonly Label resultsHint = SimpleUi.Label("ResultsHint", "尚无结果。先在“配置任务”中选择文件，再点击底部开始按钮。");
        private readonly Label noResultHint = SimpleUi.Label("NoResultHint", "尚无导出结果。返回“配置任务”，选择文件和列后，使用底部固定的开始按钮。");
        private readonly TabControl resultViews = SimpleUi.Identify(new TabControl(), "ResultViews", "导出预览或完整原始错误");
        private readonly TabPage exportPreviewPage = SimpleUi.Identify(new TabPage("导出预览"), "ExportPreviewPage", "查看已经保存的结果");
        private readonly TabPage rawErrorPage = SimpleUi.Identify(new TabPage("原始错误"), "RawErrorPage", "查看并复制完整错误详情");
        private readonly Label configurationHint = SimpleUi.Label("ConfigurationScrollHint", "配置区域可向下滚动；保存位置和开始按钮始终在窗口底部。按 F1 查看帮助。");
        private SimpleHelpForm helpForm;
        private Button fillButton;
        private readonly SimpleLookupPicker target = new SimpleLookupPicker("Target", "1  要检查的表（导出这张表）");
        private readonly SimpleLookupPicker reference = new SimpleLookupPicker("Reference", "2  对照名单（只用来比较）");
        private readonly List<SimpleMergeEntry> mergeEntries = new List<SimpleMergeEntry>();
        private readonly DataGridView mergeGrid = SimpleUi.Grid("MergeFiles", "待合并文件、工作表及表头检查");
        private readonly DataGridView mergePreview = SimpleUi.Grid("MergePreview", "所选表的原始数据前5行");
        private readonly NumericUpDown mergeHeader = SimpleUi.Header("MergeHeaderRow", "所选表的表头行");
        private readonly Label mergeHint = SimpleUi.Label("MergeChoiceHint", "每个文件只选一张表；如需其他表，可再次添加同一文件。");
        private readonly Label mergeCheck = SimpleUi.Label("MergeHeaderComparison", "请先添加至少两张表。");
        private readonly CheckBox trimEdges = SimpleUi.Check("TrimEdges", "忽略首尾空格", true);
        private readonly CheckBox ignoreCase = SimpleUi.Check("IgnoreCase", "忽略英文字母大小写", true);
        private readonly CheckBox removeInvisible = SimpleUi.Check("RemoveInvisible", "忽略隐藏的空白字符", false);
        private readonly CheckBox ignoreInner = SimpleUi.Check("IgnoreInnerWhitespace", "忽略内容中间的空格和换行", false);
        private readonly CheckBox sortSameFileDuplicates = SimpleUi.Check("SortSameFileDuplicates", "同文件：重复组优先并整行排序", false);
        private readonly Label sortSameFileHint = SimpleUi.Label("SortSameFileHint", "仅同一物理文件可用。同表同列会排除自身命中；不同表或列仍按对照列标记。排序按待查列自身重复组，整行一起移动，其他行保持原序。");
        private readonly TextBox outputPath = SimpleUi.Identify(new TextBox(), "OutputPath", "结果保存位置");
        private readonly Label status = SimpleUi.Label("WorkStatus", "先选文件和比较列，再选择结果保存位置。");
        private readonly TextBox errorDetails = SimpleUi.Identify(new TextBox(), "ErrorDetails", "错误详情和实际路径，可复制");
        private readonly ProgressBar progressBar = SimpleUi.Identify(new ProgressBar(), "WorkProgress", "处理进度");
        private readonly TextBox summary = SimpleUi.Identify(new TextBox(), "ResultSummary", "本次结果和注意事项");
        private readonly DataGridView resultGrid = SimpleUi.Grid("ResultPreview", "导出结果前100行");
        private readonly TableLayoutPanel resultPanel = SimpleUi.Table(1);
        private readonly TableLayoutPanel footer = SimpleUi.Table(1);
        private readonly System.Windows.Forms.Timer progressTimer = new System.Windows.Forms.Timer();
        private readonly ToolTip tips = new ToolTip();
        private Button start, cancel, saveAs, openFile, openFolder, addFiles, removeFile, moveUp, moveDown, addSheet;
        private Button mergeEditHeaders, mergeDeleteTrailingColumns, mergeDataTools;
        private SimpleDataToolsForm dataToolsForm;
        private CancellationTokenSource dataToolsCancellation, sameFileCancellation;
        private string sameFilePair = "";
        private bool sameFileAvailable;
        private int sameFileVersion;
        private CancellationTokenSource headerEditCancellation;
        private FlowLayoutPanel outputTools;
        private CancellationTokenSource runCancellation, mergeLoadCancellation;
        private WorkProgress latestProgress;
        private int loadingCount, mergeLoadVersion, runVersion;
        private bool working, updatingMerge, closeWhenIdle, disposing;
        private string outputMode = "查重";

        public SimpleOutcome LastOutcome { get; private set; }
        public string LastError { get; private set; }
        public bool IsBusy { get { return working || loadingCount > 0; } }
        internal Func<string, string, MessageBoxDefaultButton, DialogResult> ConfirmAction = null;

        public SimpleForm()
        {
            Name = "ExcelWorkbenchSimpleForm"; AccessibleName = "Excel 查重与合并"; Text = "Excel 查重与合并 · 2.5.1";
            Font = new Font("Microsoft YaHei UI", 9F); AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi; MinimumSize = new Size(960, 640);
            Size = new Size(1180, 700); StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(245, 248, 252);
            TableLayoutPanel layout = SimpleUi.Table(1); layout.Padding = new Padding(10, 4, 10, 6);
            layout.RowCount = 3; layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 132));
            Label title = SimpleUi.Label("SimpleTitle", "Excel 查重与合并   ·   结果另存；整理源文件需确认并保留完整备份");
            title.Font = new Font(Font.FontFamily, 11F, FontStyle.Bold); title.Margin = new Padding(4, 9, 3, 3);
            TableLayoutPanel heading = SimpleUi.Table(3); heading.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); heading.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); heading.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            title.AutoSize = false; title.Dock = DockStyle.Fill; title.AutoEllipsis = true;
            fillButton = SimpleUi.Button("OpenFill", "匹配回填（VLOOKUP）…", delegate { OpenFill(); });
            heading.Controls.Add(title, 0, 0); heading.Controls.Add(fillButton, 1, 0);
            heading.Controls.Add(SimpleUi.Button("HelpButton", "帮助 / F1", delegate { ShowHelp(); }), 2, 0);
            layout.Controls.Add(heading, 0, 0);
            tabs.Dock = DockStyle.Fill; tabs.Padding = new Point(20, 6);
            tabs.Controls.Add(BuildLookupTab()); tabs.Controls.Add(BuildMergeTab());
            TableLayoutPanel configuration = SimpleUi.Table(1); configuration.RowCount = 2;
            configuration.RowStyles.Add(new RowStyle(SizeType.Absolute, 25)); configuration.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            configurationHint.AutoSize = false; configurationHint.Dock = DockStyle.Fill; configurationHint.AutoEllipsis = true; configurationHint.ForeColor = SimpleUi.Muted;
            configuration.Controls.Add(configurationHint, 0, 0); configuration.Controls.Add(tabs, 0, 1); configurationPage.Controls.Add(configuration);
            workspaceTabs.Dock = DockStyle.Fill; workspaceTabs.Controls.Add(configurationPage); workspaceTabs.Controls.Add(resultsPage);
            layout.Controls.Add(workspaceTabs, 0, 1); BuildFooter(); layout.Controls.Add(footer, 0, 2);
            KeyPreview = true;
            Controls.Add(layout);
            WirePicker(target, true); WirePicker(reference, false);
            trimEdges.CheckedChanged += delegate { InvalidateResult(); };
            ignoreCase.CheckedChanged += delegate { InvalidateResult(); };
            removeInvisible.CheckedChanged += delegate { InvalidateResult(); };
            ignoreInner.CheckedChanged += delegate { InvalidateResult(); };
            sortSameFileDuplicates.CheckedChanged += delegate { InvalidateResult(); };
            tabs.SelectedIndexChanged += delegate
            {
                if (working) return;
                outputMode = tabs.SelectedIndex == 0 ? "查重" : "合并";
                start.Text = tabs.SelectedIndex == 0 ? "开始查重并导出" : "开始合并并导出";
                InvalidateResult(); RefreshEnabled();
            };
            progressTimer.Interval = 150; progressTimer.Tick += delegate { PaintProgress(); };
            tips.SetToolTip(removeInvisible, "只忽略内容中任何位置的零宽空格和隐藏标记（U+200B、U+FEFF）；不会改动导出的原始内容。");
            tips.SetToolTip(ignoreInner, "只影响比较：例如“张 三”会与“张三”相同。请确认需要后再勾选。");
            tips.SetToolTip(sortSameFileDuplicates, sortSameFileHint.Text);
            tips.SetToolTip(outputPath, "可直接输入完整的 .xlsx 保存路径，或点击选择保存位置；不会修改任何输入文件。");
            InitializeWorkspace(); RefreshEnabled();
        }

        private void InitializeWorkspace()
        {
            try { AppWorkspace.EnsureDirectories(); outputPath.Text = AppWorkspace.CreateOutputPath(outputMode); }
            catch (Exception ex) { ShowError(ex); }
            tips.SetToolTip(outputPath, "默认保存到程序目录下的“结果”文件夹；也可选择你有写入权限的其他位置。输入文件可从其他可读取的位置导入。");
        }
        private void OpenFill()
        {
            if (IsBusy || !Alive) return;
            try
            {
                // The owned window keeps source editing and a frozen fill preview from racing in this app.
                using (SimpleFillForm form = new SimpleFillForm()) form.ShowDialog(this);
            }
            catch (Exception ex) { if (Alive) ShowError(ex); }
        }
        private void ShowHelp()
        {
            if (helpForm == null || helpForm.IsDisposed) helpForm = new SimpleHelpForm();
            if (!helpForm.Visible) helpForm.Show(this); else helpForm.Activate(); 
        }
        protected override bool ProcessCmdKey(ref Message message, Keys keyData)
        {
            if (keyData == Keys.F1) { ShowHelp(); return true; }
            return base.ProcessCmdKey(ref message, keyData);
        }

        private TabPage BuildLookupTab()
        {
            TabPage page = SimpleUi.Identify(new TabPage("查重并标记"), "LookupTab", "查重并标记");
            page.BackColor = Color.White; page.AutoScroll = true; page.Padding = new Padding(5);
            TableLayoutPanel body = SimpleUi.Table(1); body.Dock = DockStyle.Top; body.AutoSize = true;
            body.RowCount = 6; body.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 540));
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize)); body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label example = SimpleUi.Label("LookupExample", "待查表的每一行 → 在对照列找相同内容 → 出现过标记重复");
            example.ForeColor = SimpleUi.Blue; body.Controls.Add(example, 0, 0);
            TableLayoutPanel picks = SimpleUi.Table(2);
            picks.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); picks.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            picks.Controls.Add(target.View, 0, 0); picks.Controls.Add(reference.View, 1, 0); body.Controls.Add(picks, 0, 1);
            FlowLayoutPanel options = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true };
            options.Controls.Add(trimEdges); options.Controls.Add(ignoreCase);
            FlowLayoutPanel more = new FlowLayoutPanel { Name = "MoreComparisonOptions", AccessibleName = "更多比较选项", Dock = DockStyle.Fill, AutoSize = true, Visible = false };
            more.Controls.Add(removeInvisible); more.Controls.Add(ignoreInner);
            Button toggle = SimpleUi.Button("MoreOptions", "更多比较选项 ▾", null);
            toggle.Click += delegate { more.Visible = !more.Visible; toggle.Text = more.Visible ? "收起比较选项 ▴" : "更多比较选项 ▾"; };
            options.Controls.Add(toggle); body.Controls.Add(options, 0, 2); body.Controls.Add(more, 0, 3);
            body.RowStyles.Add(new RowStyle(SizeType.AutoSize)); body.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            sortSameFileDuplicates.Enabled = false; body.Controls.Add(sortSameFileDuplicates, 0, 4);
            sortSameFileHint.AutoSize = false; sortSameFileHint.Height = 39; sortSameFileHint.Dock = DockStyle.Fill; sortSameFileHint.ForeColor = SimpleUi.Muted;
            body.Controls.Add(sortSameFileHint, 0, 5);
            page.Controls.Add(body); return page;
        }

        private TabPage BuildMergeTab()
        {
            TabPage page = SimpleUi.Identify(new TabPage("合并多个表"), "MergeTab", "合并多个表");
            page.BackColor = Color.White; page.AutoScroll = true; page.Padding = new Padding(8);
            TableLayoutPanel body = SimpleUi.Table(1); body.Dock = DockStyle.Top; body.AutoSize = true; body.RowCount = 8;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 28)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 140)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 46)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 23));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 115));
            body.Controls.Add(SimpleUi.Label("MergeExample", "1  添加文件 → 2  确认工作表和表头一致 → 按下方顺序接在一起"), 0, 0);
            FlowLayoutPanel tools = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
            addFiles = SimpleUi.Button("MergeAddFiles", "添加文件…", async delegate { await ChooseMergeFilesAsync(); });
            addSheet = SimpleUi.Button("MergeAddSheet", "同一文件的其他表", delegate { AddSelectedSheet(); });
            removeFile = SimpleUi.Button("MergeRemove", "移除", delegate { RemoveSelected(); });
            moveUp = SimpleUi.Button("MergeMoveUp", "上移", delegate { MoveSelected(-1); });
            moveDown = SimpleUi.Button("MergeMoveDown", "下移", delegate { MoveSelected(1); });
            tools.Controls.AddRange(new Control[] { addFiles, addSheet, removeFile, moveUp, moveDown }); body.Controls.Add(tools, 0, 1);
            mergeGrid.ReadOnly = false; mergeGrid.EditMode = DataGridViewEditMode.EditOnEnter;
            mergeGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "MergeOrder", HeaderText = "顺序", Width = 48, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            mergeGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "MergeFile", HeaderText = "文件", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, FillWeight = 33, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            mergeGrid.Columns.Add(new DataGridViewComboBoxColumn { Name = "MergeSheet", HeaderText = "只合并这张工作表（可更换）", Width = 220, DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton, FlatStyle = FlatStyle.Flat, SortMode = DataGridViewColumnSortMode.NotSortable });
            mergeGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "MergeHeader", HeaderText = "表头行", Width = 64, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            mergeGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "MergeCheck", HeaderText = "与第一张表比较", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, FillWeight = 42, ReadOnly = true, SortMode = DataGridViewColumnSortMode.NotSortable });
            mergeGrid.CurrentCellDirtyStateChanged += delegate { if (mergeGrid.IsCurrentCellDirty) mergeGrid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            mergeGrid.CellValueChanged += MergeSheetChanged;
            mergeGrid.SelectionChanged += delegate { if (!updatingMerge) ShowMergeSelection(); };
            mergeGrid.DataError += delegate(object sender, DataGridViewDataErrorEventArgs e) { e.ThrowException = false; e.Cancel = true; };
            body.Controls.Add(mergeGrid, 0, 2);
            FlowLayoutPanel selected = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
            selected.Controls.Add(SimpleUi.Label("MergeHeaderLabel", "所选表：表头在第")); selected.Controls.Add(mergeHeader);
            selected.Controls.Add(SimpleUi.Label("MergeHeaderSuffix", "行"));
            mergeHeader.ValueChanged += async delegate
            {
                if (updatingMerge || working) return;
                SimpleMergeEntry entry = SelectedMerge();
                if (entry != null) await ReloadMergeEntryAsync(entry, (int)mergeHeader.Value);
            };
            mergeEditHeaders = SimpleUi.Button("MergeEditHeaders", "编辑 / 插入表头…", async delegate { await EditHeadersAsync(null, SelectedMerge(), false); });
            mergeDeleteTrailingColumns = SimpleUi.Button("MergeDeleteTrailingColumns", "删除后续无表头列…", async delegate { await EditHeadersAsync(null, SelectedMerge(), true); });
            selected.Controls.Add(mergeEditHeaders); selected.Controls.Add(mergeDeleteTrailingColumns);
            body.Controls.Add(selected, 0, 3);
            FlowLayoutPanel dataTools = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
            mergeDataTools = SimpleUi.Button("MergeDataTools", "整理列数据…", async delegate { await OpenDataToolsAsync(null, SelectedMerge()); });
            dataTools.Controls.Add(mergeDataTools); dataTools.Controls.Add(SimpleUi.Label("MergeDataToolsHint", "整理当前选中表：补齐两列 / 日期转换；成功后刷新同文件全部导入项。"));
            body.Controls.Add(dataTools, 0, 4);
            mergeCheck.AutoSize = false; mergeCheck.Dock = DockStyle.Fill; mergeCheck.AutoEllipsis = true;
            body.Controls.Add(mergeCheck, 0, 5);
            mergeHint.AutoSize = false; mergeHint.AutoEllipsis = true; mergeHint.Dock = DockStyle.Fill; mergeHint.ForeColor = SimpleUi.Muted;
            body.Controls.Add(mergeHint, 0, 6); body.Controls.Add(mergePreview, 0, 7);
            page.Controls.Add(body); return page;
        }

        private void BuildFooter()
        {
            footer.AutoSize = false; footer.Dock = DockStyle.Fill; footer.Padding = new Padding(2, 5, 2, 0);
            footer.RowCount = 4;
            footer.RowStyles.Add(new RowStyle(SizeType.Absolute, 36)); footer.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            footer.RowStyles.Add(new RowStyle(SizeType.Absolute, 43)); footer.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            TableLayoutPanel outputLine = SimpleUi.Table(3); outputLine.AutoSize = false; outputLine.RowCount = 1; outputLine.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            outputLine.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outputLine.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); outputLine.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outputLine.Controls.Add(SimpleUi.Label("OutputLabel", "3  结果保存到"), 0, 0);
            outputPath.ReadOnly = false; outputPath.Dock = DockStyle.Fill; outputPath.Margin = new Padding(3, 6, 3, 3);
            outputPath.TextChanged += delegate { InvalidateResult(); RefreshEnabled(); };
            outputLine.Controls.Add(outputPath, 1, 0);
            saveAs = SimpleUi.Button("ChooseOutput", "选择保存位置…", delegate { ChooseOutput(); });
            outputLine.Controls.Add(saveAs, 2, 0); footer.Controls.Add(outputLine, 0, 0);
            Label disclosure = SimpleUi.Label("OutputDisclosure", "默认存入程序的“结果”文件夹；查重/合并另存，不改源文件。输出格式与排序说明见帮助。");
            disclosure.AutoSize = false; disclosure.Dock = DockStyle.Fill; disclosure.AutoEllipsis = true; disclosure.ForeColor = SimpleUi.Muted; disclosure.Margin = new Padding(3, 1, 3, 3);
            tips.SetToolTip(disclosure, "程序目录：" + AppWorkspace.BaseDirectory + Environment.NewLine + "结果目录：" + AppWorkspace.ResultsDirectory + Environment.NewLine + "工作目录：" + AppWorkspace.TempDirectory + Environment.NewLine + "结果保留数据与数字/日期格式；公式使用已有结果，不复制原排版或图片。默认保持行序，仅显式同文件排序会整行重排。");
            footer.Controls.Add(disclosure, 0, 1);
            TableLayoutPanel actions = SimpleUi.Table(3); actions.AutoSize = false; actions.RowCount = 1; actions.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); actions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            start = SimpleUi.Button("StartSimple", "开始查重并导出", async delegate { await StartFromControlsAsync(); });
            start.Font = new Font(Font, FontStyle.Bold); start.MinimumSize = new Size(184, 35);
            start.BackColor = SimpleUi.Blue; start.ForeColor = Color.White; start.FlatStyle = FlatStyle.Flat; start.FlatAppearance.BorderSize = 0;
            cancel = SimpleUi.Button("CancelSimple", "取消", delegate { CancelAll(); });
            actions.Controls.Add(start, 0, 0); actions.Controls.Add(cancel, 1, 0);
            status.AutoSize = false; status.Dock = DockStyle.Fill; status.AutoEllipsis = true; status.TextAlign = ContentAlignment.MiddleLeft;
            actions.Controls.Add(status, 2, 0); footer.Controls.Add(actions, 0, 2);
            progressBar.Dock = DockStyle.Fill; progressBar.Height = 6; progressBar.Margin = new Padding(3, 1, 3, 4);
            footer.Controls.Add(progressBar, 0, 3);
            errorDetails.ReadOnly = true; errorDetails.Multiline = true; errorDetails.ScrollBars = ScrollBars.Vertical;
            errorDetails.Dock = DockStyle.Fill; errorDetails.Height = 68; errorDetails.Visible = false;
            errorDetails.ForeColor = SimpleUi.Error; errorDetails.BackColor = Color.White;
            TableLayoutPanel resultArea = SimpleUi.Table(1); resultArea.RowCount = 2;
            resultArea.RowStyles.Add(new RowStyle(SizeType.Absolute, 28)); resultArea.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            resultsHint.AutoSize = false; resultsHint.Dock = DockStyle.Fill; resultsHint.AutoEllipsis = true; resultsHint.ForeColor = SimpleUi.Muted;
            resultArea.Controls.Add(resultsHint, 0, 0); resultViews.Dock = DockStyle.Fill;
            resultViews.TabPages.Add(exportPreviewPage); resultViews.TabPages.Add(rawErrorPage); resultArea.Controls.Add(resultViews, 0, 1); resultsPage.Controls.Add(resultArea);
            noResultHint.AutoSize = false; noResultHint.Dock = DockStyle.Fill; noResultHint.TextAlign = ContentAlignment.TopLeft; exportPreviewPage.Controls.Add(noResultHint);
            TableLayoutPanel errorPanel = SimpleUi.Table(1); errorPanel.RowCount = 2;
            errorPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 24)); errorPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            errorPanel.Controls.Add(SimpleUi.Label("ErrorDetailsLabel", "完整原始错误及路径（可复制）；处理后返回“配置任务”重试。"), 0, 0);
            errorPanel.Controls.Add(errorDetails, 0, 1); rawErrorPage.Controls.Add(errorPanel);
            resultPanel.Name = "ResultPanel"; resultPanel.AccessibleName = "本次导出结果";
            resultPanel.Visible = false; resultPanel.RowCount = 3;
            resultPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 70)); resultPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 36)); resultPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            summary.ReadOnly = true; summary.Multiline = true; summary.ScrollBars = ScrollBars.Vertical;
            summary.Dock = DockStyle.Fill; summary.BackColor = Color.FromArgb(245, 248, 252); summary.BorderStyle = BorderStyle.None;
            resultPanel.Controls.Add(summary, 0, 0);
            outputTools = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = false };
            openFile = SimpleUi.Button("OpenResultFile", "打开结果文件", delegate { OpenResult(false); });
            openFolder = SimpleUi.Button("OpenResultFolder", "打开所在文件夹", delegate { OpenResult(true); });
            outputTools.Controls.Add(openFile); outputTools.Controls.Add(openFolder);
            outputTools.Controls.Add(SimpleUi.Label("ResultPreviewLabel", "只预览前100行；完整结果已保存。"));
            resultPanel.Controls.Add(outputTools, 0, 1); resultPanel.Controls.Add(resultGrid, 0, 2);
            exportPreviewPage.Controls.Add(resultPanel); resultPanel.BringToFront();
        }

        private void WirePicker(SimpleLookupPicker picker, bool isTarget)
        {
            picker.Choose.Click += async delegate
            {
                using (OpenFileDialog dialog = OpenDialog(false))
                    if (dialog.ShowDialog(this) == DialogResult.OK) await LoadLookupFileAsync(isTarget, dialog.FileName);
            };
            picker.HeaderEdit.Click += async delegate { await EditHeadersAsync(picker, null, false); };
            picker.DeleteTrailingColumns.Click += async delegate { await EditHeadersAsync(picker, null, true); };
            picker.DataTools.Click += async delegate { await OpenDataToolsAsync(picker, null); };
            picker.Sheet.SelectedIndexChanged += delegate
            {
                if (picker.Updating) return;
                PopulateColumns(picker, -1); InvalidateResult(); RefreshEnabled();
            };
            picker.Column.SelectedIndexChanged += delegate
            {
                if (picker.Updating) return;
                ShowColumnValues(picker); InvalidateResult(); RefreshEnabled();
            };
            picker.HeaderRow.ValueChanged += async delegate
            {
                if (!picker.Updating && !string.IsNullOrEmpty(picker.FilePath)) await LoadLookupFileAsync(isTarget, picker.FilePath);
            };
        }

        /// <summary>Actual file-picker handler without a dialog. Call on the form's UI thread.</summary>
        public async Task LoadLookupFileAsync(bool isTarget, string path)
        {
            EnsureUiThread(); if (working || disposing || headerEditCancellation != null || dataToolsCancellation != null) return;
            SimpleLookupPicker picker = isTarget ? target : reference;
            if (picker.Cancellation != null) picker.Cancellation.Cancel();
            CancellationTokenSource source = new CancellationTokenSource(); picker.Cancellation = source;
            int version = ++picker.Version, header = (int)picker.HeaderRow.Value;
            string previousSheet = picker.Selected == null ? "" : picker.Selected.Name;
            int previousColumn = picker.Column.SelectedIndex;
            picker.FilePath = path; picker.PathBox.Text = path; tips.SetToolTip(picker.PathBox, path); picker.Metadata = null;
            picker.Updating = true; picker.Sheet.Items.Clear(); picker.Column.Items.Clear(); picker.Updating = false;
            picker.Preview.Rows.Clear(); picker.Preview.Columns.Clear(); picker.Values.Clear();
            picker.Hint.Text = "正在读取工作表…"; InvalidateResult(); BeginRead("正在读取工作表…");
            try
            {
                WorkbookMetadata metadata = await Task.Run(delegate { return io.InspectSimple(path, header, 5, source.Token); }, source.Token);
                if (!Alive || picker.Version != version || source.IsCancellationRequested) return;
                picker.Metadata = metadata; picker.Updating = true;
                foreach (SheetMetadata sheet in metadata.Sheets) picker.Sheet.Items.Add(sheet.Name);
                int index = picker.Sheet.Items.IndexOf(previousSheet); picker.Sheet.SelectedIndex = index >= 0 ? index : (metadata.Sheets.Count > 0 ? 0 : -1);
                picker.Updating = false; PopulateColumns(picker, previousColumn);
                picker.Hint.Text = metadata.Sheets.Count > 1 ? "共 " + metadata.Sheets.Count + " 张表；请确认所选工作表。" : "预览前 5 行；完整数据都会保留。";
                if (picker.Selected != null && picker.Selected.Headers.Count == 0) picker.Hint.Text = "这一行没有表头，请确认上方的表头行。";
                SetStatus("文件已读取，请确认工作表和比较列。", false);
            }
            catch (OperationCanceledException)
            {
                if (Alive && picker.Version == version) { picker.Hint.Text = "已取消读取，可重新选择文件。"; SetStatus("已取消读取。", false); }
            }
            catch (Exception ex)
            {
                if (Alive && picker.Version == version) { picker.Hint.Text = "未能读取，请重新选择文件或表头行。"; ShowError(ex); }
            }
            finally
            {
                if (picker.Version == version) picker.Cancellation = null;
                source.Dispose(); EndRead();
            }
        }

        private void PopulateColumns(SimpleLookupPicker picker, int preferred)
        {
            SheetMetadata sheet = picker.Selected; picker.Updating = true; picker.Column.Items.Clear();
            if (sheet != null)
            {
                for (int i = 0; i < sheet.Headers.Count; i++) picker.Column.Items.Add(SimpleUi.Column(i, sheet.Headers[i]));
                if (picker.Column.Items.Count > 0) picker.Column.SelectedIndex = preferred >= 0 && preferred < picker.Column.Items.Count ? preferred : 0;
                SimpleUi.FillPreview(picker.Preview, sheet.Headers, SimpleUi.Preview(sheet), (int)picker.HeaderRow.Value + 1);
            }
            else { picker.Preview.Rows.Clear(); picker.Preview.Columns.Clear(); }
            picker.Updating = false; ShowColumnValues(picker);
        }
        private void ShowColumnValues(SimpleLookupPicker picker)
        {
            SheetMetadata sheet = picker.Selected; int col = picker.Column.SelectedIndex;
            if (sheet == null || col < 0) { picker.Values.Clear(); return; }
            List<string[]> rows = SimpleUi.Preview(sheet); StringBuilder text = new StringBuilder();
            for (int i = 0; i < Math.Min(5, rows.Count); i++)
            {
                if (i > 0) text.AppendLine();
                string value = col < rows[i].Length ? rows[i][col] : "";
                text.Append("第").Append((int)picker.HeaderRow.Value + i + 1).Append("行：").Append(string.IsNullOrEmpty(value) ? "（空白）" : value.Replace(((char)13).ToString(), " ").Replace(((char)10).ToString(), " "));
            }
            picker.Values.Text = text.Length == 0 ? "此表头后没有可预览的数据。" : text.ToString();
            tips.SetToolTip(picker.Values, picker.Values.Text + Environment.NewLine + "完整前5行内容在下方表格；摘要不另设滚动条。");
        }

        private static OpenFileDialog OpenDialog(bool multi)
        {
            return new OpenFileDialog { Filter = "Excel 文件 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm", Multiselect = multi,
                CheckFileExists = true, Title = multi ? "选择要合并的文件（可多选）" : "选择 Excel 文件", RestoreDirectory = true };
        }
        private async Task ChooseMergeFilesAsync()
        {
            using (OpenFileDialog dialog = OpenDialog(true))
                if (dialog.ShowDialog(this) == DialogResult.OK) await LoadMergeFilesAsync(dialog.FileNames);
        }

        /// <summary>Actual multi-file handler, preserving one selected sheet per file and file order.</summary>
        public async Task LoadMergeFilesAsync(string[] paths)
        {
            EnsureUiThread(); if (working || disposing || headerEditCancellation != null || dataToolsCancellation != null || paths == null || paths.Length == 0) return;
            string[] snapshot = (string[])paths.Clone();
            if (mergeLoadCancellation != null) mergeLoadCancellation.Cancel();
            CancellationTokenSource source = new CancellationTokenSource(); mergeLoadCancellation = source;
            int version = ++mergeLoadVersion;
            SimpleSheet baseline = mergeEntries.Count > 0 ? mergeEntries[0].Selection() : null;
            InvalidateResult(); BeginRead("正在读取 " + snapshot.Length + " 个文件…");
            try
            {
                List<SimpleMergeEntry> loaded = await Task.Run(delegate
                {
                    List<SimpleMergeEntry> list = new List<SimpleMergeEntry>(); SimpleSheet first = baseline;
                    foreach (string path in snapshot)
                    {
                        source.Token.ThrowIfCancellationRequested();
                        SimpleMergeEntry entry = new SimpleMergeEntry { FilePath = path, HeaderRow = first == null ? 1 : first.HeaderRow };
                        try
                        {
                            entry.Metadata = io.InspectSimple(path, entry.HeaderRow, 5, source.Token);
                            entry.SheetName = MatchSheet(entry.Metadata, first);
                            if (first == null) first = entry.Selection();
                        }
                        catch (OperationCanceledException) { throw; }
                        catch (Exception ex) { entry.Error = FriendlyError(ex); }
                        list.Add(entry);
                    }
                    return list;
                }, source.Token);
                if (!Alive || version != mergeLoadVersion || source.IsCancellationRequested) return;
                mergeEntries.AddRange(loaded); RenderMergeGrid(loaded.Count > 0 ? loaded[0] : null);
                SetStatus("文件已添加：请确认每个文件的工作表，并检查表头提示。", false);
            }
            catch (OperationCanceledException) { if (Alive && version == mergeLoadVersion) SetStatus("已取消添加，本次文件没有加入列表。", false); }
            catch (Exception ex) { if (Alive && version == mergeLoadVersion) ShowError(ex); }
            finally { if (version == mergeLoadVersion) mergeLoadCancellation = null; source.Dispose(); EndRead(); }
        }
        private static string MatchSheet(WorkbookMetadata metadata, SimpleSheet first)
        {
            if (metadata.Sheets.Count == 0) return "";
            if (first != null)
            {
                foreach (SheetMetadata sheet in metadata.Sheets)
                    if (sheet.Name == first.SheetName && SimpleUi.CompareHeaders(first.Headers, sheet.Headers).Length == 0) return sheet.Name;
                foreach (SheetMetadata sheet in metadata.Sheets)
                    if (SimpleUi.CompareHeaders(first.Headers, sheet.Headers).Length == 0) return sheet.Name;
                foreach (SheetMetadata sheet in metadata.Sheets) if (sheet.Name == first.SheetName) return sheet.Name;
            }
            return metadata.Sheets[0].Name;
        }
        private SimpleMergeEntry SelectedMerge()
        {
            return mergeGrid.CurrentRow == null ? null : mergeGrid.CurrentRow.Tag as SimpleMergeEntry;
        }
        private void RenderMergeGrid(SimpleMergeEntry selected)
        {
            updatingMerge = true;
            try
            {
                mergeGrid.Rows.Clear();
                for (int i = 0; i < mergeEntries.Count; i++)
                {
                    SimpleMergeEntry entry = mergeEntries[i]; int rowIndex = mergeGrid.Rows.Add(); DataGridViewRow row = mergeGrid.Rows[rowIndex]; row.Tag = entry;
                    row.Cells[0].Value = i + 1; row.Cells[1].Value = Path.GetFileName(entry.FilePath); row.Cells[1].ToolTipText = entry.FilePath;
                    DataGridViewComboBoxCell cell = (DataGridViewComboBoxCell)row.Cells[2];
                    if (entry.Metadata != null) foreach (SheetMetadata sheet in entry.Metadata.Sheets) cell.Items.Add(sheet.Name);
                    if (cell.Items.Contains(entry.SheetName)) cell.Value = entry.SheetName;
                    cell.ReadOnly = entry.Metadata == null || entry.Loading;
                    row.Cells[3].Value = entry.HeaderRow;
                    if (entry == selected) mergeGrid.CurrentCell = row.Cells[1];
                }
            }
            finally { updatingMerge = false; }
            UpdateMergeComparison(); ShowMergeSelection(); RefreshEnabled();
        }
        private void MergeSheetChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (updatingMerge || working || e.RowIndex < 0 || e.ColumnIndex != 2) return;
            SimpleMergeEntry entry = mergeGrid.Rows[e.RowIndex].Tag as SimpleMergeEntry;
            if (entry == null) return;
            entry.SheetName = Convert.ToString(mergeGrid.Rows[e.RowIndex].Cells[2].Value, CultureInfo.InvariantCulture);
            InvalidateResult(); UpdateMergeComparison(); ShowMergeSelection(); RefreshEnabled();
        }
        private async Task ReloadMergeEntryAsync(SimpleMergeEntry entry, int header)
        {
            if (entry.Cancellation != null) entry.Cancellation.Cancel();
            CancellationTokenSource source = new CancellationTokenSource(); entry.Cancellation = source;
            int version = ++entry.Version; string name = entry.SheetName, path = entry.FilePath;
            entry.HeaderRow = header; entry.Loading = true; entry.Error = "";
            InvalidateResult(); BeginRead("正在重新读取所选表的表头…"); UpdateMergeComparison();
            try
            {
                WorkbookMetadata metadata = await Task.Run(delegate { return io.InspectSimple(path, header, 5, source.Token); }, source.Token);
                if (!Alive || entry.Version != version || source.IsCancellationRequested || !mergeEntries.Contains(entry)) return;
                entry.Metadata = metadata; entry.SheetName = name;
                if (entry.Selected == null) entry.SheetName = metadata.Sheets.Count > 0 ? metadata.Sheets[0].Name : "";
            }
            catch (OperationCanceledException) { if (Alive && entry.Version == version) entry.Error = "已取消读取，请重新设置表头行或重新添加文件。"; }
            catch (Exception ex) { if (Alive && entry.Version == version) { entry.Error = FriendlyError(ex); ShowError(ex); } }
            finally
            {
                if (entry.Version == version) { entry.Cancellation = null; entry.Loading = false; if (Alive) RenderMergeGrid(entry); }
                source.Dispose(); EndRead();
            }
        }
        private void ShowMergeSelection()
        {
            SimpleMergeEntry entry = SelectedMerge(); updatingMerge = true;
            try { mergeHeader.Value = entry == null ? 1 : entry.HeaderRow; }
            finally { updatingMerge = false; }
            SheetMetadata sheet = entry == null ? null : entry.Selected;
            if (sheet != null) SimpleUi.FillPreview(mergePreview, sheet.Headers, SimpleUi.Preview(sheet), entry.HeaderRow + 1);
            else { mergePreview.Rows.Clear(); mergePreview.Columns.Clear(); }
            mergeHint.Text = entry != null && entry.Metadata != null && entry.Metadata.Sheets.Count > 1
                ? "这个文件有 " + entry.Metadata.Sheets.Count + " 张表：上方只选了一张；请确认，或点“同一文件的其他表”。"
                : "预览所选表的前 5 行；所有原始列和中间空白行都会按顺序保留。";
            RefreshEnabled();
        }
        private string EntryIssue(int index)
        {
            SimpleMergeEntry entry = mergeEntries[index];
            if (entry.Loading) return "正在读取表头…";
            if (!string.IsNullOrEmpty(entry.Error)) return entry.Error;
            if (entry.Selected == null) return "请选择一张工作表。";
            if (entry.Selected.Headers.Count == 0) return "没有读到表头，请修改表头行。";
            if (index == 0) return "";
            SheetMetadata first = mergeEntries[0].Selected;
            if (first == null || mergeEntries[0].Error.Length > 0 || mergeEntries[0].Loading) return "请先确认第一张表的表头。";
            return SimpleUi.CompareHeaders(first.Headers, entry.Selected.Headers);
        }
        private void UpdateMergeComparison()
        {
            string firstBad = "";
            for (int i = 0; i < mergeEntries.Count; i++)
            {
                string issue = EntryIssue(i);
                if (i < mergeGrid.Rows.Count)
                {
                    DataGridViewCell cell = mergeGrid.Rows[i].Cells[4];
                    cell.Value = issue.Length == 0 ? (i == 0 ? "第一张表：以此表头为准" : "通过 ✓（清洗后相同）") : "失败：" + issue;
                    cell.ToolTipText = Convert.ToString(cell.Value, CultureInfo.InvariantCulture);
                    cell.Style.ForeColor = issue.Length == 0 ? Color.FromArgb(43, 109, 68) : SimpleUi.Error;
                }
                if (firstBad.Length == 0 && issue.Length > 0) firstBad = "第 " + (i + 1) + " 张表：" + issue;
            }
            mergeCheck.Text = firstBad.Length > 0 ? "清洗后表头检查失败 — " + firstBad + "。请编辑列名或调整表头行，再检查。"
                : mergeEntries.Count < 2 ? "请添加至少两张表；同一个文件可以选不同工作表。"
                : "清洗后表头检查通过：列数、列名和顺序一致（保留大小写）。按上方顺序合并，只保留第一张表清洗不可见字符后的表头。";
            mergeCheck.ForeColor = firstBad.Length == 0 ? SimpleUi.Ink : SimpleUi.Error; tips.SetToolTip(mergeCheck, mergeCheck.Text);
        }
        private void AddSelectedSheet()
        {
            SimpleMergeEntry entry = SelectedMerge(); if (entry == null || entry.Metadata == null || IsBusy) return;
            string name = entry.SheetName;
            for (int i = 0; i < entry.Metadata.Sheets.Count; i++)
                if (entry.Metadata.Sheets[i].Name == name) { name = entry.Metadata.Sheets[(i + 1) % entry.Metadata.Sheets.Count].Name; break; }
            SimpleMergeEntry copy = new SimpleMergeEntry { FilePath = entry.FilePath, Metadata = entry.Metadata, HeaderRow = entry.HeaderRow, SheetName = name };
            mergeEntries.Insert(mergeEntries.IndexOf(entry) + 1, copy); InvalidateResult(); RenderMergeGrid(copy);
        }
        private void RemoveSelected()
        {
            SimpleMergeEntry entry = SelectedMerge(); if (entry == null || IsBusy) return;
            int index = mergeEntries.IndexOf(entry); mergeEntries.Remove(entry); InvalidateResult();
            RenderMergeGrid(mergeEntries.Count > 0 ? mergeEntries[Math.Min(index, mergeEntries.Count - 1)] : null);
        }
        private void MoveSelected(int direction)
        {
            SimpleMergeEntry entry = SelectedMerge(); if (entry == null || IsBusy) return;
            int index = mergeEntries.IndexOf(entry), next = index + direction;
            if (next < 0 || next >= mergeEntries.Count) return;
            mergeEntries.RemoveAt(index); mergeEntries.Insert(next, entry); InvalidateResult(); RenderMergeGrid(entry);
        }

        private sealed class HeaderReloadItem
        {
            internal SimpleLookupPicker Picker;
            internal SimpleMergeEntry Entry;
            internal SimpleSheet Selected;
            internal int Column;
            internal int HeaderRow;
            internal bool Affected;
            internal WorkbookMetadata Metadata;
            internal string Error;
        }

        private static void MarkAffectedImports(SimpleSheet selected, IList<HeaderReloadItem> items, CancellationToken token)
        {
            foreach (HeaderReloadItem item in items)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    item.Affected = string.Equals(Path.GetFullPath(item.Selected.FilePath), Path.GetFullPath(selected.FilePath), StringComparison.OrdinalIgnoreCase) || SimplePathSafety.SamePath(item.Selected.FilePath, selected.FilePath);
                }
                catch (IOException) { /* An unrelated stale import must not block the selected source. */ }
                catch (ArgumentException) { }
                catch (NotSupportedException) { }
            }
        }

        private async Task OpenDataToolsAsync(SimpleLookupPicker picker, SimpleMergeEntry entry)
        {
            EnsureUiThread(); if (IsBusy || disposing) return;
            SimpleSheet selected = picker != null ? picker.Selection() : entry == null ? null : entry.Selection();
            if (selected == null) { SetStatus("请先选择文件和工作表，再整理列数据。", true); return; }
            selected = SimpleUi.CopySheet(selected);
            List<HeaderReloadItem> reload = CaptureHeaderSelections();
            CancellationTokenSource source = new CancellationTokenSource(); dataToolsCancellation = source;
            BeginRead("正在准备列数据工具，源文件尚未修改…");
            try
            {
                await Task.Run(delegate { MarkAffectedImports(selected, reload, source.Token); }, source.Token);
                if (!Alive || source.IsCancellationRequested || closeWhenIdle) return;
                using (SimpleDataToolsForm dialog = new SimpleDataToolsForm(io, selected))
                {
                    dialog.ConfirmAction = ConfirmAction;
                    TaskCompletionSource<bool> closed = new TaskCompletionSource<bool>();
                    dialog.FormClosed += delegate { closed.TrySetResult(true); };
                    dialog.SaveCompletedAsync = async delegate(SimpleDataEditOutcome outcome)
                    {
                        if (!Alive) return;
                        InvalidateResult(); SetStatus("源列数据已保存，正在刷新同一文件的全部已导入项…", false);
                        await ReloadSourceFileAsync(selected, null, reload, false);
                        if (Alive) SetStatus("源列数据已保存并刷新。完整备份：" + outcome.BackupPath + Environment.NewLine + "请确认比较列后再导出。", false);
                    };
                    dataToolsForm = dialog; dialog.Show(this);
                    SetStatus("列数据工具已打开；在子窗口预览、检查并确认。主窗“取消”可安全关闭工具。", false);
                    await closed.Task;
                }
            }
            catch (OperationCanceledException) { if (Alive) SetStatus("已取消打开列数据工具，源文件保持原样。", false); }
            catch (Exception ex) { if (Alive) ShowError(ex); }
            finally
            {
                dataToolsForm = null; if (dataToolsCancellation == source) dataToolsCancellation = null;
                source.Dispose(); EndRead();
            }
        }

        private List<HeaderReloadItem> CaptureHeaderSelections()
        {
            List<HeaderReloadItem> items = new List<HeaderReloadItem>();
            foreach (SimpleLookupPicker picker in new SimpleLookupPicker[] { target, reference })
            {
                if (string.IsNullOrEmpty(picker.FilePath)) continue;
                SimpleSheet selected = picker.Selection() ?? new SimpleSheet { FilePath = picker.FilePath, HeaderRow = (int)picker.HeaderRow.Value };
                items.Add(new HeaderReloadItem { Picker = picker, Selected = SimpleUi.CopySheet(selected), Column = picker.Column.SelectedIndex });
            }
            foreach (SimpleMergeEntry entry in mergeEntries)
            {
                SimpleSheet selected = entry.Selection() ?? new SimpleSheet { FilePath = entry.FilePath, SheetName = entry.SheetName, HeaderRow = entry.HeaderRow };
                items.Add(new HeaderReloadItem { Entry = entry, Selected = SimpleUi.CopySheet(selected) });
            }
            return items;
        }

        private async Task EditHeadersAsync(SimpleLookupPicker picker, SimpleMergeEntry entry, bool deleteOnly)
        {
            EnsureUiThread(); if (IsBusy || disposing) return;
            SimpleSheet selected = picker != null ? picker.Selection() : entry == null ? null : entry.Selection();
            if (selected == null) { SetStatus("请先选择文件和工作表，再编辑表头。", true); return; }
            selected = SimpleUi.CopySheet(selected);
            int importedHeaderRow = selected.HeaderRow;
            List<string> names; bool insertHeader, deleteColumns;
            using (SimpleHeaderDialog dialog = new SimpleHeaderDialog(selected, deleteOnly))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                selected.HeaderRow = dialog.HeaderRow; names = dialog.Headers;
                insertHeader = dialog.InsertHeader; deleteColumns = dialog.DeleteTrailingBlankColumns;
            }
            if (!insertHeader && !deleteColumns && ExactHeaderNames(selected.Headers, names))
            { SetStatus("列名没有更改，源文件保持原样。", false); return; }
            List<HeaderReloadItem> reload = CaptureHeaderSelections();
            CancellationTokenSource source = new CancellationTokenSource(); headerEditCancellation = source;
            SimpleHeaderEditOutcome saved = null;
            BeginRead("正在检查表头修改范围，尚未写入源文件…");
            try
            {
                SimpleHeaderEditPlan plan = await Task.Run(delegate
                {
                    MarkAffectedImports(selected, reload, source.Token);
                    if (insertHeader && selected.HeaderRow != importedHeaderRow)
                    {
                        WorkbookMetadata atPosition = io.InspectSimple(selected.FilePath, selected.HeaderRow, 0, source.Token);
                        SheetMetadata original = null;
                        foreach (SheetMetadata sheet in atPosition.Sheets)
                            if (string.Equals(sheet.Name, selected.SheetName, StringComparison.Ordinal)) { original = sheet; break; }
                        if (original == null) throw new IOException("找不到所选工作表，请重新导入后再插入表头。");
                        selected.Headers = new List<string>(original.Headers);
                    }
                    return io.PreviewSimpleHeaderEdit(selected, names, insertHeader, deleteColumns, source.Token);
                }, source.Token);
                if (!Alive || source.IsCancellationRequested || closeWhenIdle) return;
                if (deleteOnly && plan.DeletedColumns == 0)
                { SetStatus("没有发现需要删除的后续无表头列，源文件保持原样。", false); return; }
                if (!insertHeader && plan.DeletedColumns == 0 && ExactHeaderNames(selected.Headers, plan.Headers))
                { SetStatus("列名和列范围没有更改，源文件保持原样。", false); return; }
                StringBuilder details = new StringBuilder();
                details.Append("源文件：").Append(plan.FilePath).AppendLine().Append("工作表：").Append(selected.SheetName).AppendLine();
                details.Append(insertHeader ? "插入表头到第 " : "编辑表头第 ").Append(plan.HeaderRow).Append(" 行；保存后共 ").Append(plan.Headers.Count).AppendLine(" 列。");
                if (insertHeader || plan.DeletedColumns > 0) details.Append(insertHeader ? "将下移的已存储行数：" : "删除列中有内容的行数：").Append(plan.AffectedRows).AppendLine(" 行。");
                if (insertHeader) details.AppendLine("该行及后面的原有行会下移一行。");
                if (plan.DeletedColumns > 0)
                    details.Append("将删除 ").Append(SimpleUi.Letter(plan.FirstDeletedColumn - 1)).Append(" 至 ").Append(SimpleUi.Letter(plan.FirstDeletedColumn + plan.DeletedColumns - 2)).Append(" 列，共 ").Append(plan.DeletedColumns).AppendLine(" 列；这些列中的数据也会删除。");
                else if (deleteColumns) details.AppendLine("没有发现需要删除的后续无表头列。");
                foreach (string warning in WorkbookIO.GetSimpleHeaderEditWarnings(plan))
                    details.Append("注意：").AppendLine(warning);
                details.AppendLine("将先验证临时副本，再安全写回并保留修改前文件的完整备份；提交前取消不改变源文件。");
                details.Append("确认后将刷新同一源文件的全部已导入项。是否继续？");
                if (MessageBox.Show(this, details.ToString(), "确认修改源表头（先备份）", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                { SetStatus("已取消修改，源文件及原有选择保持不变。", false); return; }
                source.Token.ThrowIfCancellationRequested();
                SetStatus("正在备份并保存源表头，请稍候…", false);
                saved = await Task.Run(delegate { return io.EditSimpleHeaders(plan, source.Token); }, source.Token);
                // After the atomic source commit, finish refreshing even if Cancel was pressed.
                InvalidateResult(); SetStatus("源表头已保存，正在刷新同一文件的全部已导入项…", false);
                await ReloadEditedFileAsync(selected, saved, reload);
                if (!Alive) return;
                string completion = "源表头已保存；" + (saved.DeletedColumns > 0 ? "已删除后续无表头列 " + saved.DeletedColumns + " 列。" : "未删除数据列。") + Environment.NewLine + "备份：" + saved.BackupPath;
                SetStatus(completion + Environment.NewLine + "已重新读取，请确认比较列和表头检查后再导出。", false);
            }
            catch (OperationCanceledException)
            { if (Alive) SetStatus("已取消表头修改；未保存的修改和原有选择保持不变。", false); }
            catch (Exception ex)
            {
                if (Alive)
                {
                    if (saved == null) ShowError(ex);
                    else { LastError = "源表头已保存，但刷新未完成。备份：" + saved.BackupPath + Environment.NewLine + FriendlyError(ex); SetStatus(LastError, true); }
                }
            }
            finally { if (headerEditCancellation == source) headerEditCancellation = null; source.Dispose(); EndRead(); }
        }

        private static bool ExactHeaderNames(IList<string> first, IList<string> second)
        {
            if (first.Count != second.Count) return false;
            for (int i = 0; i < first.Count; i++) if (!string.Equals(first[i], second[i], StringComparison.Ordinal)) return false;
            return true;
        }

        private async Task ReloadEditedFileAsync(SimpleSheet selected, SimpleHeaderEditOutcome saved, List<HeaderReloadItem> items)
        {
            await ReloadSourceFileAsync(selected, saved.HeaderRow, items, true);
        }

        private async Task ReloadSourceFileAsync(SimpleSheet selected, int? editedHeaderRow, List<HeaderReloadItem> items, bool headersChanged)
        {
            await Task.Run(delegate
            {
                Dictionary<int, WorkbookMetadata> cache = new Dictionary<int, WorkbookMetadata>();
                foreach (HeaderReloadItem item in items)
                {
                    if (!item.Affected) continue;
                    item.HeaderRow = editedHeaderRow.HasValue && string.Equals(item.Selected.SheetName, selected.SheetName, StringComparison.Ordinal) ? editedHeaderRow.Value : item.Selected.HeaderRow;
                    try
                    {
                        WorkbookMetadata metadata;
                        if (!cache.TryGetValue(item.HeaderRow, out metadata))
                        { metadata = io.InspectSimple(item.Selected.FilePath, item.HeaderRow, 5, CancellationToken.None); cache.Add(item.HeaderRow, metadata); }
                        item.Metadata = metadata;
                    }
                    catch (Exception ex) { item.Error = FriendlyError(ex); }
                }
            });
            if (!Alive) return;
            string failure = ""; SimpleMergeEntry current = SelectedMerge();
            foreach (HeaderReloadItem item in items)
            {
                if (!item.Affected) continue;
                if (!string.IsNullOrEmpty(item.Error)) failure = item.Error;
                if (item.Picker != null)
                {
                    SimpleLookupPicker picker = item.Picker; picker.Updating = true;
                    try
                    {
                        picker.Metadata = item.Metadata; picker.HeaderRow.Value = item.HeaderRow; picker.Sheet.Items.Clear();
                        if (item.Metadata != null) foreach (SheetMetadata sheet in item.Metadata.Sheets) picker.Sheet.Items.Add(sheet.Name);
                        int index = picker.Sheet.Items.IndexOf(item.Selected.SheetName); picker.Sheet.SelectedIndex = index >= 0 ? index : picker.Sheet.Items.Count > 0 ? 0 : -1;
                    }
                    finally { picker.Updating = false; }
                    PopulateColumns(picker, item.Column);
                    picker.Hint.Text = item.Error == null ? (headersChanged ? "源表头已更新，已刷新列名；请确认比较列。" : "源列数据已更新，已刷新预览；请确认比较列。") : "源文件已保存，重新读取失败，请重新选择此文件。";
                }
                else if (item.Entry != null && mergeEntries.Contains(item.Entry))
                {
                    item.Entry.Metadata = item.Metadata; item.Entry.HeaderRow = item.HeaderRow; item.Entry.SheetName = item.Selected.SheetName;
                    item.Entry.Error = item.Error ?? "";
                }
            }
            sameFilePair = ""; RenderMergeGrid(current);
            if (failure.Length > 0) throw new IOException("请重新选择刚才修改的文件后再运行。" + Environment.NewLine + failure);
        }

        private void ChooseOutput()
        {
            if (IsBusy) return;
            try
            {
                string selected = SimpleFileActions.ChooseOutputPath(this, outputPath.Text, outputMode);
                if (selected == null) return; // Cancel/refused elevation does not change the path or report a permission error.
                outputPath.Text = selected; InvalidateResult(); RefreshEnabled(); LastError = "";
                SetStatus("保存位置已选好，确认后点击“" + start.Text + "”。", false);
            }
            catch (Exception ex)
            {
                LastError = SimpleFileActions.DescribeFailure("选择保存位置", outputPath.Text, ex);
                SetStatus("无法选择此位置；可输入有写入权限的 .xlsx 路径。详见“结果与详情”的原始错误。", true);
                errorDetails.Text = ErrorDetailsText(LastError, ex);
            }
        }
        private SimpleRequest RequestFromControls()
        {
            SimpleRequest request = new SimpleRequest { Mode = tabs.SelectedIndex == 0 ? SimpleMode.Lookup : SimpleMode.Append,
                Target = target.Selection(), Reference = reference.Selection(), TargetColumn = target.Column.SelectedIndex,
                ReferenceColumn = reference.Column.SelectedIndex, TrimEdges = trimEdges.Checked, IgnoreCase = ignoreCase.Checked,
                RemoveInvisible = removeInvisible.Checked, IgnoreInnerWhitespace = ignoreInner.Checked,
                SortSameFileDuplicates = sortSameFileDuplicates.Checked && sameFileAvailable, OutputPath = outputPath.Text };
            foreach (SimpleMergeEntry entry in mergeEntries) request.Sheets.Add(entry.Selection());
            return request;
        }
        private async Task StartFromControlsAsync()
        {
            if (IsBusy) return;
            try
            {
                SimpleRequest request = RequestFromControls(); CheckRequest(request);
                bool exists; BeginRead("正在检查保存位置…");
                try { exists = await Task.Run(delegate { return File.Exists(request.OutputPath); }); }
                finally { EndRead(); }
                if (!Alive || closeWhenIdle) return;
                if (exists && MessageBox.Show(this, "这个位置已有同名结果。要用本次结果替换它吗？输入的原文件不会改动。", "确认替换结果",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                { SetStatus("已保留原有结果，请选择其他保存位置后再开始。", false); return; }
                await ExecuteAsync(request);
            }
            catch (Exception ex) { if (Alive) ShowError(ex); }
        }
        private static void CheckSheet(SimpleSheet sheet, string title)
        {
            if (sheet == null || string.IsNullOrWhiteSpace(sheet.FilePath) || string.IsNullOrEmpty(sheet.SheetName)) throw new ArgumentException("请先选择" + title + "的文件和工作表。");
            if (sheet.Headers == null || sheet.Headers.Count == 0) throw new ArgumentException(title + "没有读到表头，请检查表头行。");
            if (sheet.HeaderRow < 1 || sheet.HeaderRow > 1048576) throw new ArgumentException("表头行应在 1 到 1048576 之间。");
        }
        private static void CheckRequest(SimpleRequest request)
        {
            request.OutputPath = SimpleFileActions.NormalizeOutputPath(request.OutputPath);
            List<SimpleSheet> inputs = new List<SimpleSheet>();
            if (request.Mode == SimpleMode.Lookup)
            {
                CheckSheet(request.Target, "要检查的表"); CheckSheet(request.Reference, "对照名单");
                if (request.TargetColumn < 0 || request.TargetColumn >= request.Target.Headers.Count || request.ReferenceColumn < 0 || request.ReferenceColumn >= request.Reference.Headers.Count)
                    throw new ArgumentException("请在两张表中各选一列用来比较。");
                inputs.Add(request.Target); inputs.Add(request.Reference);
            }
            else if (request.Mode == SimpleMode.Append)
            {
                if (request.Sheets.Count < 2) throw new ArgumentException("请先添加至少两张需要合并的表。");
                for (int i = 0; i < request.Sheets.Count; i++)
                {
                    CheckSheet(request.Sheets[i], "第 " + (i + 1) + " 张表"); inputs.Add(request.Sheets[i]);
                    string issue = SimpleUi.CompareHeaders(request.Sheets[0].Headers, request.Sheets[i].Headers);
                    if (issue.Length > 0) throw new ArgumentException("第 " + (i + 1) + " 张表的表头不一致：" + issue + "。请先修改，未开始合并。");
                }
            }
            else throw new ArgumentException("请选择查重或合并。");
            string destination = Path.GetFullPath(request.OutputPath);
            foreach (SimpleSheet sheet in inputs)
                if (string.Equals(destination, Path.GetFullPath(sheet.FilePath), StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("结果不能覆盖原文件，请换一个保存位置或文件名。");
        }

        /// <summary>Actual start handler without dialogs. Returns null on cancellation/error, with LastError displayed in the form.</summary>
        public async Task<SimpleOutcome> ExecuteAsync(SimpleRequest request)
        {
            EnsureUiThread(); if (disposing) return null;
            if (IsBusy) { ShowError(new InvalidOperationException("还有文件正在读取或处理，请等待完成或先取消。")); return null; }
            SimpleRequest snapshot;
            try { snapshot = SimpleUi.Snapshot(request); CheckRequest(snapshot); }
            catch (Exception ex) { ShowError(ex); return null; }
            InvalidateResult(); outputPath.Text = snapshot.OutputPath; LastError = "";
            CancellationTokenSource source = new CancellationTokenSource(); runCancellation = source;
            int version = ++runVersion; working = true; latestProgress = null;
            SetStatus("正在准备数据，请稍候…", false); progressBar.Style = ProgressBarStyle.Marquee;
            RefreshEnabled(); progressTimer.Start();
            Progress<WorkProgress> progress = new Progress<WorkProgress>(delegate(WorkProgress value)
            {
                if (Alive && working && runVersion == version) latestProgress = value;
            });
            try
            {
                SimpleOutcome outcome = await Task.Run(delegate { return workflow.Run(snapshot, progress, source.Token); }, source.Token);
                if (!Alive || runVersion != version) return null;
                LastOutcome = outcome; ShowOutcome(outcome, snapshot.Mode); SetStatus("已完成，结果已保存。原文件没有改动。", false);
                return outcome;
            }
            catch (OperationCanceledException) { if (Alive) SetStatus("已取消。本次没有生成新的完整结果，原文件没有改动。", false); return null; }
            catch (Exception ex) { if (Alive) ShowError(ex); return null; }
            finally
            {
                runVersion++; working = false; runCancellation = null; source.Dispose();
                if (Alive) { progressTimer.Stop(); latestProgress = null; progressBar.Style = ProgressBarStyle.Blocks; progressBar.Value = LastOutcome == null ? 0 : 100; RefreshEnabled(); CloseIfReady(); }
            }
        }
        private void ShowOutcome(SimpleOutcome outcome, SimpleMode mode)
        {
            if (outcome == null) throw new InvalidOperationException("没有收到可用结果，请重新执行。");
            string counts = mode == SimpleMode.Lookup
                ? string.Format(CultureInfo.CurrentCulture, "共 {0:N0} 行 · 重复 {1:N0} 行 · 未重复 {2:N0} 行 · 空白 {3:N0} 行 · 需核验 {4:N0} 行", outcome.Rows, outcome.DuplicateRows, outcome.UniqueRows, outcome.EmptyRows, outcome.ReviewRows)
                : string.Format(CultureInfo.CurrentCulture, "合并完成，共 {0:N0} 行；全部原始列和行顺序已保留。", outcome.Rows);
            summary.Text = counts + (string.IsNullOrWhiteSpace(outcome.Summary) ? "" : "  " + outcome.Summary);
            if (outcome.Warnings != null && outcome.Warnings.Count > 0) summary.AppendText(Environment.NewLine + "请注意：" + string.Join("；", outcome.Warnings.ToArray()));
            List<string[]> rows = new List<string[]>();
            if (outcome.Preview != null) for (int i = 0; i < Math.Min(100, outcome.Preview.Count); i++) rows.Add(outcome.Preview[i]);
            SimpleUi.FillPreview(resultGrid, outcome.Headers, rows, 2); noResultHint.Visible = false; resultPanel.Visible = true; resultPanel.BringToFront();
            resultsHint.Text = "已保存：" + outcome.OutputPath; tips.SetToolTip(resultsHint, resultsHint.Text);
            resultViews.SelectedTab = exportPreviewPage; workspaceTabs.SelectedTab = resultsPage;
        }
        private void PaintProgress()
        {
            WorkProgress progress = latestProgress; if (!working || progress == null) return;
            string stage = string.IsNullOrWhiteSpace(progress.Stage) ? "正在处理" : progress.Stage;
            if (stage.IndexOf("read", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在读取数据";
            else if (stage.IndexOf("export", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在保存结果";
            else if (stage.IndexOf("verify", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在检查保存结果";
            else if (stage.IndexOf("index", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在准备对照名单";
            else if (stage.IndexOf("lookup", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在查重";
            else if (stage.IndexOf("append", StringComparison.OrdinalIgnoreCase) >= 0) stage = "正在合并";
            string count = progress.Total > 0 ? " · " + progress.Processed.ToString("N0") + " / " + progress.Total.ToString("N0") + " 行" : " · 已处理 " + progress.Processed.ToString("N0") + " 行";
            SetStatus(stage + count + (string.IsNullOrEmpty(progress.Message) ? "" : " · " + progress.Message), false);
            if (progress.Total > 0)
            {
                progressBar.Style = ProgressBarStyle.Blocks;
                progressBar.Value = (int)Math.Max(0, Math.Min(100, 100.0 * progress.Processed / progress.Total));
            }
            else progressBar.Style = ProgressBarStyle.Marquee;
        }

        private void BeginRead(string text)
        {
            loadingCount++; LastError = ""; SetStatus(text, false); progressBar.Style = ProgressBarStyle.Marquee; RefreshEnabled();
        }
        private void EndRead()
        {
            loadingCount = Math.Max(0, loadingCount - 1);
            if (!Alive) return;
            if (loadingCount == 0 && !working) { progressBar.Style = ProgressBarStyle.Blocks; progressBar.Value = 0; }
            RefreshEnabled(); CloseIfReady();
        }
        private void InvalidateResult()
        {
            if (working) return;
            LastOutcome = null; resultPanel.Visible = false; noResultHint.Visible = true; resultGrid.Rows.Clear(); resultGrid.Columns.Clear();
            summary.Clear(); resultsHint.Text = "配置已更改；旧预览已清除。完成后会自动显示新的结果。";
            if (openFile != null) { openFile.Enabled = false; openFolder.Enabled = false; }
        }
        private void RefreshEnabled()
        {
            if (!Alive || start == null) return;
            bool idle = !IsBusy; tabs.Enabled = idle; saveAs.Enabled = idle; outputPath.ReadOnly = !idle;
            if (fillButton != null) fillButton.Enabled = idle;
            bool ready = tabs.SelectedIndex == 0
                ? target.Selected != null && reference.Selected != null && target.Column.SelectedIndex >= 0 && reference.Column.SelectedIndex >= 0
                : MergeReady();
            start.Enabled = idle && ready && !string.IsNullOrWhiteSpace(outputPath.Text);
            cancel.Enabled = IsBusy; cancel.Text = "取消";
            SimpleMergeEntry selected = SelectedMerge();
            addFiles.Enabled = idle; addSheet.Enabled = idle && selected != null && selected.Metadata != null && selected.Metadata.Sheets.Count > 1;
            removeFile.Enabled = idle && selected != null; moveUp.Enabled = idle && selected != null && mergeEntries.IndexOf(selected) > 0;
            moveDown.Enabled = idle && selected != null && mergeEntries.IndexOf(selected) < mergeEntries.Count - 1;
            mergeHeader.Enabled = idle && selected != null;
            mergeEditHeaders.Enabled = idle && selected != null && selected.Selected != null;
            mergeDeleteTrailingColumns.Enabled = mergeEditHeaders.Enabled; mergeDataTools.Enabled = mergeEditHeaders.Enabled;
            target.HeaderEdit.Enabled = idle && target.Selected != null; target.DeleteTrailingColumns.Enabled = target.HeaderEdit.Enabled;
            reference.HeaderEdit.Enabled = idle && reference.Selected != null; reference.DeleteTrailingColumns.Enabled = reference.HeaderEdit.Enabled;
            target.DataTools.Enabled = target.HeaderEdit.Enabled; reference.DataTools.Enabled = reference.HeaderEdit.Enabled;
            RefreshSameFileOption(); sortSameFileDuplicates.Enabled = idle && sameFileAvailable;
            openFile.Enabled = idle && LastOutcome != null; openFolder.Enabled = openFile.Enabled;
        }
        private async void RefreshSameFileOption()
        {
            string first = target.Selected == null ? "" : target.FilePath, second = reference.Selected == null ? "" : reference.FilePath;
            string pair = first.Length == 0 || second.Length == 0 ? "" : first + "\n" + second + "\n" + target.Version + ":" + reference.Version;
            if (string.Equals(pair, sameFilePair, StringComparison.Ordinal)) return;
            sameFilePair = pair; sameFileAvailable = false; sortSameFileDuplicates.Enabled = false;
            int version = ++sameFileVersion;
            if (sameFileCancellation != null) sameFileCancellation.Cancel();
            if (pair.Length == 0) { sortSameFileDuplicates.Checked = false; return; }
            CancellationTokenSource source = new CancellationTokenSource(); sameFileCancellation = source;
            tips.SetToolTip(sortSameFileDuplicates, "正在后台确认两侧是否为同一物理文件…");
            bool same = false;
            try
            {
                same = await Task.Run(delegate { source.Token.ThrowIfCancellationRequested(); return SimplePathSafety.SamePath(first, second); }, source.Token);
                if (!Alive || version != sameFileVersion || source.IsCancellationRequested) return;
                sameFileAvailable = same;
                if (!same) sortSameFileDuplicates.Checked = false;
                sortSameFileDuplicates.Enabled = !IsBusy && same;
                tips.SetToolTip(sortSameFileDuplicates, same ? sortSameFileHint.Text : "两侧未确认是同一物理文件，不能启用整行排序。" + Environment.NewLine + sortSameFileHint.Text);
            }
            catch (OperationCanceledException) { }
            catch (Exception)
            {
                if (Alive && version == sameFileVersion)
                {
                    sameFileAvailable = false; sortSameFileDuplicates.Checked = false; sortSameFileDuplicates.Enabled = false;
                    tips.SetToolTip(sortSameFileDuplicates, "无法确认源文件身份，请重新导入两侧文件后再选择同文件排序。");
                }
            }
            finally { if (sameFileCancellation == source) sameFileCancellation = null; source.Dispose(); }
        }

        private bool MergeReady()
        {
            if (mergeEntries.Count < 2) return false;
            for (int i = 0; i < mergeEntries.Count; i++) if (EntryIssue(i).Length > 0) return false;
            return true;
        }
        private void CancelAll()
        {
            if (headerEditCancellation != null) headerEditCancellation.Cancel();
            if (dataToolsCancellation != null) dataToolsCancellation.Cancel();
            if (dataToolsForm != null && !dataToolsForm.IsDisposed) dataToolsForm.RequestCancelAndClose();
            if (runCancellation != null) runCancellation.Cancel();
            if (target.Cancellation != null) target.Cancellation.Cancel();
            if (reference.Cancellation != null) reference.Cancellation.Cancel();
            if (mergeLoadCancellation != null) mergeLoadCancellation.Cancel();
            foreach (SimpleMergeEntry entry in mergeEntries) if (entry.Cancellation != null) entry.Cancellation.Cancel();
            if (Alive && IsBusy) { cancel.Enabled = false; cancel.Text = "正在取消…"; SetStatus("正在取消，请等文件安全关闭…", false); }
        }
        private void SetStatus(string text, bool error)
        {
            if (!Alive) return;
            status.Text = text; status.ForeColor = error ? SimpleUi.Error : SimpleUi.Ink; tips.SetToolTip(status, text);
            errorDetails.Text = error ? text : ""; errorDetails.Visible = error;
            if (error)
            {
                resultsHint.Text = "操作未完成：请查看完整原始错误，处理后返回“配置任务”重试。";
                resultViews.SelectedTab = rawErrorPage; workspaceTabs.SelectedTab = resultsPage;
            }
        }
        private void ShowError(Exception ex)
        {
            LastError = FriendlyError(ex); SetStatus("未完成：" + LastError, true);
            errorDetails.Text = ErrorDetailsText(LastError, ex);
        }
        private static string FriendlyError(Exception ex)
        {
            bool missing = false; string unsupported = null;
            Queue<Exception> causes = new Queue<Exception>(); if (ex != null) causes.Enqueue(ex);
            while (causes.Count > 0)
            {
                Exception cause = causes.Dequeue(); TemporaryStorageException temporary = cause as TemporaryStorageException;
                if (temporary != null) return temporary.Message;
                if (cause is FileNotFoundException || cause is DirectoryNotFoundException) missing = true;
                if (unsupported == null && cause is NotSupportedException) unsupported = cause.Message;
                AggregateException aggregate = cause as AggregateException;
                if (aggregate != null) foreach (Exception inner in aggregate.InnerExceptions) causes.Enqueue(inner);
                else if (cause.InnerException != null) causes.Enqueue(cause.InnerException);
            }
            if (missing && !AppWorkspace.IsWorkspaceFailure(ex) && !AppWorkspace.IsAccessFailure(ex))
                return "找不到文件或文件夹，请重新选择。";
            if (unsupported != null && !AppWorkspace.IsWorkspaceFailure(ex) && !AppWorkspace.IsAccessFailure(ex))
                return "当前操作暂不支持：" + unsupported;
            return AppWorkspace.DescribeAccessFailure(ex);
        }
        private static string ErrorDetailsText(string description, Exception ex)
        {
            string raw = AppWorkspace.DescribeFailureDetails(ex);
            if (String.IsNullOrEmpty(description)) return raw;
            // Permission helpers already include the complete raw block. Do not append it twice.
            if (description.IndexOf(raw, StringComparison.Ordinal) >= 0) return description;
            return description + Environment.NewLine + raw;
        }
        private async void OpenResult(bool folder)
        {
            SimpleOutcome outcome = LastOutcome; if (outcome == null || IsBusy) return;
            string action = folder ? "打开所在文件夹" : "打开结果文件";
            string path = outcome.OutputPath;
            try
            {
                string openTarget = SimpleFileActions.GetOpenTarget(path, folder);
                await Task.Run(delegate { SimpleFileActions.ValidateOpenTarget(openTarget, folder); });
                if (!Alive) return;
                // The continuation runs on the WinForms STA thread. ShellExecute may use COM
                // handlers and must not run inside Task.Run's MTA worker thread.
                using (Process launched = Process.Start(SimpleFileActions.CreateOpenStartInfo(openTarget, folder))) { }
                LastError = "";
                SetStatus(folder ? "已请求打开所在文件夹，结果文件仍已保存。" : "已请求打开结果文件。", false);
            }
            catch (Exception ex)
            {
                if (!Alive || SimpleFileActions.IsUserCancellation(ex)) return;
                LastError = SimpleFileActions.DescribeFailure(action, path, ex);
                SetStatus(action + "未完成，已保存的结果不受影响。请查看“结果与详情”的原始错误，或复制路径手动打开。", true);
                errorDetails.Text = ErrorDetailsText(LastError, ex);
            }
        }
        private bool Alive { get { return !disposing && !IsDisposed && !Disposing; } }
        private void EnsureUiThread()
        {
            if (InvokeRequired) throw new InvalidOperationException("请在界面线程调用此操作。");
        }
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e); SimpleUi.FitToWorkingArea(this);
        }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (IsBusy && !disposing)
            {
                e.Cancel = true;
                if (!closeWhenIdle && MessageBox.Show(this, "还在读取或处理文件。要取消本次操作并关闭吗？源文件若已安全保存，会保留完整备份。", "取消并关闭", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
                { closeWhenIdle = true; CancelAll(); }
            }
            base.OnFormClosing(e);
        }
        private void CloseIfReady()
        {
            if (closeWhenIdle && !IsBusy && Alive && IsHandleCreated) BeginInvoke(new Action(Close));
        }
        protected override void Dispose(bool value)
        {
            if (value && !disposing)
            {
                CancelAll(); disposing = true; if (sameFileCancellation != null) sameFileCancellation.Cancel(); progressTimer.Dispose(); tips.Dispose();
            }
            base.Dispose(value);
        }
    }
}

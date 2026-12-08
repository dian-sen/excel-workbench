using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    /// <summary>Source edits always use the exact, reviewed plan; all workbook work runs on a worker.</summary>
    public sealed class SimpleDataToolsForm : Form
    {
        private readonly WorkbookIO io;
        private readonly Font partialNoticeFont;
        private readonly SimpleSheet selected;
        private readonly TabControl modes = SimpleUi.Identify(new TabControl(), "DataToolsTabs", "补齐两列或日期转换");
        private readonly TabControl dataWorkspace = SimpleUi.Identify(new TabControl(), "DataWorkspace", "规则设置或预览详情");
        private readonly TabPage rulePage = SimpleUi.Identify(new TabPage("1  选择规则"), "DataRulePage", "选择列和处理规则");
        private readonly TabPage previewPage = SimpleUi.Identify(new TabPage("2  预览与详情"), "DataPreviewPage", "核对全部计数和前后预览");
        private SimpleHelpForm helpForm;
        private readonly ComboBox columnA = SimpleUi.Combo("DataFillColumnA", "补齐列A");
        private readonly ComboBox columnB = SimpleUi.Combo("DataFillColumnB", "补齐列B");
        private readonly ComboBox dateColumn = SimpleUi.Combo("DataDateColumn", "日期所在列");
        private readonly ComboBox dateLayout = SimpleUi.Combo("DataDateLayout", "七位数字日期的布局");
        private readonly NumericUpDown defaultYear = SimpleUi.Identify(new NumericUpDown(), "DataDateDefaultYear", "缺少年份时使用的年份");
        private readonly NumericUpDown twoDigitYearBase = SimpleUi.Identify(new NumericUpDown(), "DataDateTwoDigitYearBase", "两位年份基数，整百1900至9900");
        private readonly CheckBox allowPartial = SimpleUi.Check("DataAllowPartial", "允许仅处理有效项（异常原文保持不变）", false);
        private readonly Label strictNotice = SimpleUi.Label("DataStrictNotice", "严格模式：任何异常都会阻止写回；先检查原文和行号，再决定是否允许部分处理。");
        private readonly DataGridView preview = SimpleUi.Grid("DataToolsPreview", "原行号、原文、处理结果和异常；最多200项");
        private readonly TextBox report = SimpleUi.Identify(new TextBox(), "DataToolsReport", "完整统计、处理说明和备份位置，可复制");
        private readonly TextBox detail = SimpleUi.Identify(new TextBox(), "DataToolsPreviewDetail", "所选预览项的完整原文和结果，可复制");
        private readonly Label workStatus = SimpleUi.Label("DataToolsStatus", "1 选择列和规则 → 2 预览检查 → 3 确认写回源文件");
        private readonly ProgressBar progressBar = SimpleUi.Identify(new ProgressBar(), "DataToolsProgress", "列数据处理进度");
        private readonly System.Windows.Forms.Timer progressTimer = new System.Windows.Forms.Timer();
        private readonly Button previewButton, applyButton, cancelButton, closeButton;
        private readonly DataProgress dataProgress = new DataProgress();
        private CancellationTokenSource operationCancellation;
        private SimpleDataEditRequest previewRequest;
        private SimpleDataEditPlan plan;
        private bool busy, initializing = true, closeWhenIdle, committed;

        public SimpleDataEditOutcome SavedOutcome { get; private set; }
        public bool IsBusy { get { return busy; } }
        public event EventHandler Saved;
        internal Func<SimpleDataEditOutcome, Task> SaveCompletedAsync;
        internal Func<string, string, MessageBoxDefaultButton, DialogResult> ConfirmAction;

        private sealed class DataProgress : IProgress<WorkProgress>
        {
            private WorkProgress latest;
            public void Report(WorkProgress value)
            {
                if (value == null) return;
                Interlocked.Exchange(ref latest, new WorkProgress { Stage = value.Stage, Processed = value.Processed,
                    Total = value.Total, Issues = value.Issues, Message = value.Message });
            }
            internal WorkProgress Take() { return Interlocked.Exchange(ref latest, null); }
        }

        public SimpleDataToolsForm(WorkbookIO workbookIo, SimpleSheet sheet)
        {
            if (workbookIo == null) throw new ArgumentNullException("workbookIo");
            if (sheet == null) throw new ArgumentNullException("sheet");
            io = workbookIo; selected = SimpleUi.CopySheet(sheet);
            Name = "SimpleDataToolsForm"; AccessibleName = "整理所选表的列数据"; Text = "整理列数据 · 补齐两列 / 日期转换";
            Font = new Font("Microsoft YaHei UI", 9F); partialNoticeFont = new Font(Font, FontStyle.Bold);
            AutoScaleDimensions = new SizeF(96F, 96F); AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(960, 640); Size = new Size(1080, 700); StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false; ShowInTaskbar = false; BackColor = Color.White; KeyPreview = true;
            TableLayoutPanel body = SimpleUi.Table(1); body.Padding = new Padding(10); body.RowCount = 5;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 60)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 55)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 28)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            TextBox source = SimpleUi.Identify(new TextBox(), "DataToolsSource", "所选源文件、工作表和表头行");
            ConfigureText(source); source.WordWrap = false; source.ScrollBars = ScrollBars.Horizontal; source.BorderStyle = BorderStyle.None;
            source.Text = "所选源文件：" + selected.FilePath + Environment.NewLine + "工作表：" + selected.SheetName + "；表头第 " + selected.HeaderRow + " 行。只处理表头后数据，不移动行或修改列名。"; body.Controls.Add(source, 0, 0);
            TableLayoutPanel safety = SimpleUi.Table(1); safety.RowCount = 2;
            safety.RowStyles.Add(new RowStyle(SizeType.Absolute, 28)); safety.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            safety.Controls.Add(allowPartial, 0, 0); strictNotice.AutoSize = false; strictNotice.Dock = DockStyle.Fill; strictNotice.AutoEllipsis = true;
            strictNotice.ForeColor = SimpleUi.Error; safety.Controls.Add(strictNotice, 0, 1); body.Controls.Add(safety, 0, 1);
            dataWorkspace.Dock = DockStyle.Fill; dataWorkspace.TabPages.Add(rulePage); dataWorkspace.TabPages.Add(previewPage); body.Controls.Add(dataWorkspace, 0, 2);
            rulePage.AutoScroll = true; rulePage.Padding = new Padding(4);
            TableLayoutPanel rules = SimpleUi.Table(1); rules.Dock = DockStyle.Top; rules.AutoSize = true; rules.RowCount = 3;
            rules.RowStyles.Add(new RowStyle(SizeType.Absolute, 27)); rules.RowStyles.Add(new RowStyle(SizeType.Absolute, 177)); rules.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            Label ruleHint = SimpleUi.Label("DataRulesScrollHint", "规则可向下滚动；检查后自动切换到预览页。底部的预览、写回和关闭按钮始终可见。");
            ruleHint.AutoSize = false; ruleHint.Dock = DockStyle.Fill; ruleHint.AutoEllipsis = true; ruleHint.ForeColor = SimpleUi.Muted; rules.Controls.Add(ruleHint, 0, 0);
            modes.Dock = DockStyle.Fill; modes.Controls.Add(BuildFillTab()); modes.Controls.Add(BuildDateTab()); rules.Controls.Add(modes, 0, 1);
            Label bounds = SimpleUi.Label("DataRulesLimits", "默认最多检查100000行。保留异常原文，不猜测；按 F1 查看例子及备份说明。"); bounds.AutoSize = false; bounds.Dock = DockStyle.Fill; rules.Controls.Add(bounds, 0, 2); rulePage.Controls.Add(rules);
            TableLayoutPanel previewBody = SimpleUi.Table(1); previewBody.RowCount = 4;
            previewBody.RowStyles.Add(new RowStyle(SizeType.Absolute, 27)); previewBody.RowStyles.Add(new RowStyle(SizeType.Absolute, 89)); previewBody.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); previewBody.RowStyles.Add(new RowStyle(SizeType.Absolute, 86));
            Label previewHint = SimpleUi.Label("DataPreviewHint", "先看全部统计，再核对表格；选一行可在下方复制完整原文。完整统计/备份位置可滚动查看。");
            previewHint.AutoSize = false; previewHint.Dock = DockStyle.Fill; previewHint.AutoEllipsis = true; previewHint.ForeColor = SimpleUi.Muted; previewBody.Controls.Add(previewHint, 0, 0);
            ConfigureText(report); report.BackColor = Color.FromArgb(246, 249, 252); report.Text = "统计覆盖全部数据；下表最多200个变更或异常项。无变更时不写回、不创建备份。"; previewBody.Controls.Add(report, 0, 1);
            AddPreviewColumn("DataPreviewRow", "原行号", 64, 0); AddPreviewColumn("DataPreviewColumn", "列", 70, 0);
            AddPreviewColumn("DataPreviewBefore", "处理前（原文）", 0, 30); AddPreviewColumn("DataPreviewAfter", "处理后", 0, 30);
            AddPreviewColumn("DataPreviewAction", "处理", 110, 0); AddPreviewColumn("DataPreviewProblem", "异常 / 保留原因", 0, 34);
            preview.DefaultCellStyle.WrapMode = DataGridViewTriState.True; preview.RowTemplate.Height = 38;
            preview.SelectionChanged += delegate { ShowPreviewDetail(); }; previewBody.Controls.Add(preview, 0, 2);
            ConfigureText(detail); detail.Text = "选择上方一项，可在这里复制完整原文、结果和异常说明。"; previewBody.Controls.Add(detail, 0, 3); previewPage.Controls.Add(previewBody);
            TableLayoutPanel progress = SimpleUi.Table(2); progress.RowCount = 1; progress.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            progress.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); progress.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 135));
            workStatus.AutoSize = false; workStatus.Dock = DockStyle.Fill; workStatus.AutoEllipsis = true; workStatus.Margin = new Padding(3, 2, 3, 2); workStatus.TextAlign = ContentAlignment.MiddleLeft;
            progressBar.Dock = DockStyle.Fill; progressBar.Margin = new Padding(3, 5, 3, 5);
            progress.Controls.Add(workStatus, 0, 0); progress.Controls.Add(progressBar, 1, 0); body.Controls.Add(progress, 0, 3);
            FlowLayoutPanel actions = new FlowLayoutPanel { Name = "DataFixedActions", Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            closeButton = SimpleUi.Button("DataToolsClose", "关闭", delegate { Close(); }); cancelButton = SimpleUi.Button("DataToolsCancel", "取消本次处理", delegate { CancelPending(); });
            applyButton = SimpleUi.Button("DataToolsApply", "确认写回源文件…", async delegate { await ApplyAsync(); }); previewButton = SimpleUi.Button("DataToolsPreviewButton", "预览并检查", async delegate { await PreviewAsync(); });
            actions.Controls.AddRange(new Control[] { closeButton, cancelButton, applyButton, previewButton, SimpleUi.Button("DataHelpButton", "帮助 / F1", delegate { ShowHelp(); }) }); body.Controls.Add(actions, 0, 4);
            Controls.Add(body); AcceptButton = previewButton;
            modes.SelectedIndexChanged += delegate { InvalidatePlan(); };
            columnA.SelectedIndexChanged += delegate { InvalidatePlan(); }; columnB.SelectedIndexChanged += delegate { InvalidatePlan(); };
            dateColumn.SelectedIndexChanged += delegate { InvalidatePlan(); }; dateLayout.SelectedIndexChanged += delegate { InvalidatePlan(); };
            defaultYear.ValueChanged += delegate { InvalidatePlan(); }; twoDigitYearBase.ValueChanged += delegate { InvalidatePlan(); }; allowPartial.CheckedChanged += delegate { InvalidatePlan(); };
            progressTimer.Interval = 150; progressTimer.Tick += delegate { PaintProgress(); };
            initializing = false; RefreshButtons();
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
        private static void ConfigureText(TextBox box)
        {
            box.ReadOnly = true; box.Multiline = true; box.ScrollBars = ScrollBars.Vertical; box.Dock = DockStyle.Fill;
            box.BackColor = Color.White; box.WordWrap = true;
        }
        private TabPage BuildFillTab()
        {
            TabPage page = SimpleUi.Identify(new TabPage("补齐两列"), "DataFillTab", "同一行两列相互补齐");
            page.BackColor = Color.White; page.Padding = new Padding(6);
            TableLayoutPanel body = SimpleUi.Table(1); body.RowCount = 3;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 33)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            body.Controls.Add(SimpleUi.Label("DataFillInstruction", "逐行检查同一工作表的两列：只有一侧为空时，把另一侧的原值补到空白侧。"), 0, 0);
            TableLayoutPanel columns = SimpleUi.Table(4);
            columns.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); columns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            columns.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); columns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            PopulateColumns(columnA, 0); PopulateColumns(columnB, 1);
            columns.Controls.Add(SimpleUi.Label("DataFillColumnALabel", "列 A"), 0, 0); columns.Controls.Add(columnA, 1, 0);
            columns.Controls.Add(SimpleUi.Label("DataFillColumnBLabel", "列 B"), 2, 0); columns.Controls.Add(columnB, 3, 0); body.Controls.Add(columns, 0, 1);
            Label help = SimpleUi.Label("DataFillRule", "不覆盖两侧已有内容；安全单元格可能调整显示格式。两侧都空时不改。全空白或不可见文本算空白；公式、数字0和文字NULL不是空白。风险项会显示在预览里，严格模式阻止写回。");
            help.AutoSize = false; help.Dock = DockStyle.Fill; help.ForeColor = SimpleUi.Muted; body.Controls.Add(help, 0, 2);
            page.Controls.Add(body); return page;
        }
        private TabPage BuildDateTab()
        {
            TabPage page = SimpleUi.Identify(new TabPage("日期转换"), "DataDateTab", "检查并统一一列日期");
            page.BackColor = Color.White; page.Padding = new Padding(6);
            TableLayoutPanel body = SimpleUi.Table(1); body.RowCount = 4;
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 32)); body.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 32)); body.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            TableLayoutPanel columns = SimpleUi.Table(2); columns.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); columns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            PopulateColumns(dateColumn, 0); columns.Controls.Add(SimpleUi.Label("DataDateColumnLabel", "日期列"), 0, 0); columns.Controls.Add(dateColumn, 1, 0); body.Controls.Add(columns, 0, 0);
            int currentYear = DateTime.Today.Year, maximumYear = Math.Min(9999, currentYear + 5);
            defaultYear.Minimum = 1900; defaultYear.Maximum = maximumYear; defaultYear.Value = Math.Max(1900, currentYear); defaultYear.Width = 83;
            FlowLayoutPanel years = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            years.Controls.Add(SimpleUi.Label("DataDateYearLabel", "缺少年份时用")); years.Controls.Add(defaultYear);
            years.Controls.Add(SimpleUi.Label("DataDateBaseLabel", "年；两位年份基数"));
            twoDigitYearBase.Minimum = 1900; twoDigitYearBase.Maximum = 9900; twoDigitYearBase.Increment = 100; twoDigitYearBase.Value = 2000; twoDigitYearBase.Width = 83;
            years.Controls.Add(twoDigitYearBase);
            years.Controls.Add(SimpleUi.Label("DataDateYearRange", "（须整百；结果范围1900–" + maximumYear + "）")); body.Controls.Add(years, 0, 1);
            TableLayoutPanel layout = SimpleUi.Table(2); layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            dateLayout.Items.AddRange(new object[] { "Auto · 自动判断（有歧义时列为异常）", "YyyyMdd · 2026123 按 2026-1-23", "YyyyMMd · 2026123 按 2026-12-3" }); dateLayout.SelectedIndex = 0;
            layout.Controls.Add(SimpleUi.Label("DataDateLayoutLabel", "七位数字日期"), 0, 0); layout.Controls.Add(dateLayout, 1, 0); body.Controls.Add(layout, 0, 2);
            Label help = SimpleUi.Label("DataDateRule", "两位年份按“基数 + YY”解释，再检查合法范围。空白保持空白；无法确定、越界或不安全的内容会显示原文和行号，不猜测转换。");
            help.AutoSize = false; help.Dock = DockStyle.Fill; help.ForeColor = SimpleUi.Muted; body.Controls.Add(help, 0, 3); page.Controls.Add(body); return page;
        }
        private void PopulateColumns(ComboBox combo, int preferred)
        {
            for (int i = 0; i < selected.Headers.Count; i++) combo.Items.Add(SimpleUi.Column(i, selected.Headers[i]));
            combo.SelectedIndex = preferred >= 0 && preferred < combo.Items.Count ? preferred : -1;
        }
        private void AddPreviewColumn(string name, string caption, int width, float weight)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn { Name = name, HeaderText = caption, SortMode = DataGridViewColumnSortMode.NotSortable };
            if (width > 0) column.Width = width;
            else { column.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; column.FillWeight = weight; column.MinimumWidth = 95; }
            preview.Columns.Add(column);
        }
        private void InvalidatePlan()
        {
            if (initializing || committed) return;
            plan = null; previewRequest = null; preview.Rows.Clear(); detail.Clear();
            report.Text = "参数已更改，请重新预览。统计覆盖全部数据，表格最多显示前200个变更或异常项。";
            dataWorkspace.SelectedTab = rulePage;
            UpdateStrictNotice(0); SetStatus("请先点击“预览并检查”，再确认写回。", false); RefreshButtons();
        }
        private SimpleDataEditRequest SnapshotRequest()
        {
            bool dates = modes.SelectedIndex == 1;
            int first = dates ? dateColumn.SelectedIndex : columnA.SelectedIndex, second = columnB.SelectedIndex;
            if (first < 0 || first >= selected.Headers.Count) throw new ArgumentException(dates ? "请选择日期所在列。" : "请选择要补齐的列 A。");
            if (!dates && (second < 0 || second >= selected.Headers.Count || first == second)) throw new ArgumentException("请在同一工作表选择两个不同的列，用来相互补齐。");
            if (dates && ((int)twoDigitYearBase.Value % 100 != 0)) throw new ArgumentException("两位年份基数必须是1900至9900之间的整百值，例如1900或2000。");
            return new SimpleDataEditRequest { Sheet = SimpleUi.CopySheet(selected), Mode = dates ? SimpleDataEditMode.ConvertDates : SimpleDataEditMode.FillBlanks,
                ColumnA = first, ColumnB = dates ? -1 : second, AllowPartial = allowPartial.Checked, MaxRows = 100000,
                Dates = new SimpleDateOptions { DefaultYear = (int)defaultYear.Value, MinimumYear = 1900,
                    MaximumYear = Math.Min(9999, DateTime.Today.Year + 5), TwoDigitYearBase = (int)twoDigitYearBase.Value,
                    SevenDigitLayout = (SimpleSevenDigitDateLayout)Math.Max(0, dateLayout.SelectedIndex) } };
        }
        private async Task PreviewAsync()
        {
            if (busy || committed || closeWhenIdle || !Alive) return;
            SimpleDataEditRequest request;
            try { request = SnapshotRequest(); }
            catch (Exception ex) { SetStatus(ex.Message, true); return; }
            plan = null; previewRequest = null; preview.Rows.Clear(); detail.Clear();
            CancellationTokenSource source = new CancellationTokenSource(); operationCancellation = source; SetBusy(true);
            SetStatus("正在检查完整数据，尚未修改源文件…", false);
            try
            {
                SimpleDataEditPlan result = await Task.Run(delegate { return io.PreviewSimpleDataEdit(request, dataProgress, source.Token); }, source.Token);
                if (!Alive || closeWhenIdle || source.IsCancellationRequested) return;
                plan = result; previewRequest = request; RenderPlan(result);
                SetStatus(!result.CanApply ? "有异常或不安全内容，当前规则不能写回。请检查原文和行号。" : result.ChangedCells == 0 ? "没有需要修改的内容，源文件保持原样。" : "检查完成。请核对前后结果，再点击“确认写回源文件…”。", !result.CanApply);
            }
            catch (OperationCanceledException) { if (Alive) SetStatus("已取消检查，源文件保持原样。", false); }
            catch (Exception ex) { if (Alive) { report.Text = AppWorkspace.DescribeAccessFailure(ex); dataWorkspace.SelectedTab = previewPage; SetStatus("检查未完成，请查看预览页的完整错误。", true); } }
            finally { operationCancellation = null; source.Dispose(); SetBusy(false); }
        }
        private async Task ApplyAsync()
        {
            SimpleDataEditPlan reviewed = plan; SimpleDataEditRequest request = previewRequest;
            if (busy || committed || closeWhenIdle || !Alive || reviewed == null || request == null) return;
            if (!reviewed.CanApply || (!request.AllowPartial && reviewed.IssueCells > 0)) { SetStatus("严格模式发现异常，不能写回。请重新检查或明确选择仅处理有效项。", true); return; }
            if (reviewed.ChangedCells == 0) { SetStatus("没有需要修改的内容，源文件保持原样，也不创建备份。", false); return; }
            StringBuilder confirmation = new StringBuilder();
            confirmation.Append("源文件：").Append(selected.FilePath).AppendLine().Append("工作表：").Append(selected.SheetName).AppendLine();
            confirmation.Append("操作：").Append(request.Mode == SimpleDataEditMode.FillBlanks ? "同一行两列相互补齐" : "日期转换").Append("；列：").Append(SimpleUi.Letter(request.ColumnA));
            if (request.Mode == SimpleDataEditMode.FillBlanks) confirmation.Append(" 和 ").Append(SimpleUi.Letter(request.ColumnB));
            confirmation.AppendLine().Append("已检查 ").Append(reviewed.Rows).Append(" 行，将修改 ").Append(reviewed.ChangedCells).AppendLine(" 个单元格。");
            if (request.AllowPartial) confirmation.Append("【仅处理有效项】异常 ").Append(reviewed.IssueCells).AppendLine(" 项全部保留原文，不会自动补全或猜测。请确认可接受部分处理。");
            else confirmation.AppendLine("严格模式：所有非空内容已通过本次检查。");
            confirmation.AppendLine("表格最多预览200项；以上计数覆盖全部读取的数据。");
            confirmation.AppendLine("将先验证临时副本，安全写回时同时保留修改前文件的完整备份；提交前取消不改变源文件。");
            confirmation.Append("保存后刷新同一文件的全部已导入项。是否继续？");
            DialogResult confirmed = ConfirmAction == null
                ? MessageBox.Show(this, confirmation.ToString(), "确认整理源列数据（保留备份）", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2)
                : ConfirmAction(confirmation.ToString(), "确认整理源列数据（保留备份）", MessageBoxDefaultButton.Button2);
            if (confirmed != DialogResult.Yes)
            { SetStatus("已取消写回，源文件保持原样。", false); return; }
            if (!Alive || closeWhenIdle) return;
            CancellationTokenSource source = new CancellationTokenSource(); operationCancellation = source; SetBusy(true);
            SetStatus("正在验证并安全保存源数据，请稍候…", false);
            try
            {
                SimpleDataEditOutcome result = await Task.Run(delegate { return io.EditSimpleData(reviewed, dataProgress, source.Token); }, source.Token);
                SavedOutcome = result; committed = result.ChangedCells > 0; plan = null; previewRequest = null;
                if (committed && SaveCompletedAsync != null) await SaveCompletedAsync(result);
                if (!Alive) return;
                RenderPlan(result);
                report.AppendText(Environment.NewLine + (committed ? "源文件已保存。完整备份：" + result.BackupPath : "没有需要修改的内容；未写回，也未创建备份。"));
                SetStatus(committed ? "已保存并刷新。请复制上方备份位置，然后点击“完成并返回”。" : "源文件保持原样。", false);
                EventHandler handler = Saved; if (committed && handler != null) handler(this, EventArgs.Empty);
            }
            catch (OperationCanceledException) { if (Alive) SetStatus("已取消写回；未提交的修改不会改变源文件。", false); }
            catch (Exception ex)
            {
                plan = null; previewRequest = null;
                if (Alive)
                {
                    report.Text = SavedOutcome != null && committed ? "源文件已保存，后续刷新未完成。完整备份：" + SavedOutcome.BackupPath + Environment.NewLine + AppWorkspace.DescribeAccessFailure(ex) : AppWorkspace.DescribeAccessFailure(ex);
                    dataWorkspace.SelectedTab = previewPage;
                    SetStatus(committed ? "源文件已保存，请按上方说明重新导入；不要重复写回。" : "写回未完成，请重新预览后再试。", true);
                }
            }
            finally { operationCancellation = null; source.Dispose(); SetBusy(false); }
        }
        private void RenderPlan(SimpleDataEditPlan value)
        {
            StringBuilder text = new StringBuilder();
            text.Append("检查行数：").Append(value.Rows).Append("；变更单元格：").Append(value.ChangedCells).Append("；补齐：").Append(value.FilledCells)
                .Append("；日期/格式：").Append(value.FormattedCells).Append("；空白行：").Append(value.BlankRows).Append("；未变行：").Append(value.UnchangedRows).Append("；异常项：").Append(value.IssueCells).AppendLine();
            text.AppendLine(value.Summary ?? "");
            foreach (string warning in value.Warnings) text.Append("注意：").AppendLine(warning);
            text.Append("下表展示 ").Append(Math.Min(200, value.Preview.Count)).Append(" 项，最多200项；原行号是源工作表的实际行号。更多变更或异常未全部显示，统计已计入。");
            report.Text = text.ToString(); preview.Rows.Clear(); dataWorkspace.SelectedTab = previewPage;
            foreach (SimpleDataEditPreviewRow item in value.Preview)
            {
                if (preview.Rows.Count >= 200) break;
                int index = preview.Rows.Add(item.RowNumber, SimpleUi.Letter(item.ColumnIndex), Display(item.Before), Display(item.After), Display(item.Action), Display(item.Problem));
                preview.Rows[index].Tag = item;
                if (!string.IsNullOrEmpty(item.Problem)) preview.Rows[index].DefaultCellStyle.BackColor = Color.FromArgb(255, 242, 228);
            }
            preview.ClearSelection(); detail.Text = "选择上方一项，可查看并复制完整原文、结果和异常说明。"; UpdateStrictNotice(value.IssueCells);
        }
        private static string Display(string value)
        { value = value ?? ""; return value.Length <= 1024 ? value : value.Substring(0, 1024) + "…（完整原文见下方）"; }
        private void ShowPreviewDetail()
        {
            if (preview.SelectedRows.Count == 0) return;
            SimpleDataEditPreviewRow item = preview.SelectedRows[0].Tag as SimpleDataEditPreviewRow; if (item == null) return;
            detail.Text = "原行号：" + item.RowNumber + "；列：" + SimpleUi.Letter(item.ColumnIndex) + "；处理：" + item.Action + Environment.NewLine
                + "处理前（完整原文）：" + item.Before + Environment.NewLine + "处理后：" + item.After + Environment.NewLine + "异常 / 保留原因：" + item.Problem;
        }
        private void UpdateStrictNotice(long issues)
        {
            strictNotice.Text = allowPartial.Checked ? "【部分处理已开启】只处理能确定的有效项，异常 " + issues + " 项保留原文；请核对保留项后再确认写回。"
                : "严格模式：任何异常都会阻止写回；先检查原文和行号，再决定是否允许部分处理。";
            strictNotice.Font = allowPartial.Checked ? partialNoticeFont : Font;
            strictNotice.BackColor = allowPartial.Checked ? Color.FromArgb(255, 242, 228) : Color.White;
        }
        private void SetBusy(bool value)
        {
            busy = value; dataProgress.Take();
            if (!Alive) return;
            progressBar.Style = value ? ProgressBarStyle.Marquee : ProgressBarStyle.Blocks; if (!value) progressBar.Value = 0;
            if (value) progressTimer.Start(); else progressTimer.Stop(); RefreshButtons();
            if (!value && closeWhenIdle && IsHandleCreated) BeginInvoke(new Action(Close));
        }
        private void RefreshButtons()
        {
            if (initializing || !Alive) return;
            modes.Enabled = !busy && !committed; allowPartial.Enabled = !busy && !committed;
            previewButton.Enabled = !busy && !committed;
            applyButton.Enabled = !busy && !committed && plan != null && plan.CanApply && plan.ChangedCells > 0 && (allowPartial.Checked || plan.IssueCells == 0);
            cancelButton.Enabled = busy; closeButton.Text = committed ? "完成并返回" : "关闭";
            if (committed) AcceptButton = closeButton;
        }
        private void PaintProgress()
        {
            WorkProgress value = dataProgress.Take(); if (!busy || value == null || !Alive) return;
            string count = value.Processed > 0 ? " · 已处理 " + value.Processed + (value.Total > 0 ? " / " + value.Total : "") : "";
            SetStatus((string.IsNullOrEmpty(value.Message) ? value.Stage : value.Message) + count, false);
        }
        private void SetStatus(string text, bool error)
        { if (Alive) { workStatus.Text = text; workStatus.ForeColor = error ? SimpleUi.Error : SimpleUi.Ink; } }
        public void CancelPending()
        { if (operationCancellation != null) { operationCancellation.Cancel(); if (Alive) SetStatus("正在取消，请等待文件安全关闭…", false); } }
        public void RequestCancelAndClose()
        { closeWhenIdle = true; CancelPending(); if (!busy && Alive) Close(); }
        private bool Alive { get { return !IsDisposed && !Disposing; } }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (busy) { e.Cancel = true; closeWhenIdle = true; CancelPending(); }
            base.OnFormClosing(e);
        }
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e); SimpleUi.FitToWorkingArea(this);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { CancelPending(); progressTimer.Dispose(); if (partialNoticeFont != null) partialNoticeFont.Dispose(); }
            base.Dispose(disposing);
        }
    }
}

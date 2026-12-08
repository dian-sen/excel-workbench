using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Opt-in STA tests of real 2.3 forms, handlers and workbook commits. Confirmation is injected; no native dialogs.</summary>
    public static class SimpleDataUIWorkflowTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static int checks, confirmations;
        private static void Check(bool value, string message)
        {
            checks++;
            if (!value) throw new InvalidOperationException("SimpleDataUIWorkflowTests: " + message);
        }
        private static T Named<T>(Control owner, string name) where T : Control
        {
            Control[] found = owner.Controls.Find(name, true);
            if (found.Length != 1) throw new InvalidOperationException("Missing or duplicated control: " + name);
            return (T)found[0];
        }
        private static T Field<T>(object owner, string name)
        {
            FieldInfo field = owner.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
            if (field == null) throw new InvalidOperationException("Missing actual UI field: " + name);
            return (T)field.GetValue(owner);
        }
        private static object Call(object owner, string name, params object[] args)
        {
            MethodInfo method = owner.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic);
            if (method == null) throw new InvalidOperationException("Missing actual UI handler: " + name);
            try { return method.Invoke(owner, args); }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }
        private static void Click(Control owner, string name)
        {
            Button button = Named<Button>(owner, name);
            Check(button.Enabled, name + " enabled for its real Click event");
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, new object[] { EventArgs.Empty });
        }
        private static async Task Until(Func<bool> completed, string reason)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (!completed() && clock.ElapsedMilliseconds < 30000) await Task.Delay(10);
            Check(completed(), reason + " without blocking the STA message loop");
        }
        private static async Task<SimpleDataToolsForm> Open(SimpleForm main, string button)
        {
            Click(main, button);
            await Until(delegate { return Field<SimpleDataToolsForm>(main, "dataToolsForm") != null; }, "actual owner opens data tools");
            SimpleDataToolsForm child = Field<SimpleDataToolsForm>(main, "dataToolsForm");
            child.ShowInTaskbar = false; child.Opacity = 0;
            Check(child.Owner == main && !child.Modal && main.IsBusy, "owned modeless tools keep main busy for their entire lifetime");
            Check(child.ConfirmAction != null && child.SaveCompletedAsync != null, "owner supplies confirmation and real source-refresh callback");
            return child;
        }
        private static async Task Preview(SimpleDataToolsForm child)
        {
            Click(child, "DataToolsPreviewButton");
            Check(child.IsBusy, "preview starts a real background operation before returning");
            Check(!Named<TabControl>(child, "DataToolsTabs").Enabled && Named<Button>(child, "DataToolsCancel").Enabled,
                "settings disabled while preview cancellation remains available");
            await Until(delegate { return !child.IsBusy; }, "preview reaches idle");
        }
        private static async Task Close(SimpleForm main, SimpleDataToolsForm child)
        {
            Click(child, "DataToolsClose");
            await Until(delegate { return child.IsDisposed && !main.IsBusy; }, "closing tools releases owner lifecycle");
        }
        public static void Run()
        {
            checks = confirmations = 0;
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "suite requires an STA caller");
            string directory = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "ExcelWorkbench-DataUI-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(directory);
            Exception failure = null; bool safeToRemove = false; int heartbeatTicks = 0;
            Application.EnableVisualStyles();
            using (SimpleForm main = new SimpleForm())
            using (System.Windows.Forms.Timer heartbeat = new System.Windows.Forms.Timer())
            {
                main.ShowInTaskbar = false; main.Opacity = 0;
                heartbeat.Interval = 10; heartbeat.Tick += delegate { heartbeatTicks++; };
                main.Shown += async delegate
                {
                    heartbeat.Start();
                    try
                    {
                        Check(main.ConfirmAction == null, "production confirmation defaults to native handling, not automatic Yes");
                        string a = Path.Combine(directory, "列数据源.xlsx"), b = Path.Combine(directory, "其他来源.xlsx");
                        string headers = Row(1, "左值", "右值", "日期", "备注");
                        string body = headers + Row(2, "00123", "", "2026-12-03", "第2行") + Row(3, "", "乙", "2026123", "第3行")
                            + Row(4, "保留A", "保留B", "不是日期", "第4行") + Row(5, "", "", "", "只保留备注")
                            + Row(6, "NULL", "", "2026-12-04", "第6行");
                        Xlsx(a, new string[] { "主表", "附表" }, new string[] { body, headers + Row(2, "附表原值", "原样", "2026-12-05", "旁表") });
                        Xlsx(b, new string[] { "主表" }, new string[] { headers + Row(2, "其他来源", "原样", "2026-12-06", "旁文件") });
                        await FillAndRefresh(main, directory, a, b);
                        await Dates(main, directory, a);
                        await BoundedPreview(main, directory);
                        await CancelAndClose(main, a);
                        await CloseAfterCommit(main, directory);
                        await SortingOption(main, directory);
                        Check(heartbeatTicks > 0, "STA heartbeat runs while actual asynchronous handlers execute");

                    }
                    catch (Exception ex) { failure = ex; }
                    // C#5 does not allow await inside catch/finally. Quiesce workers before disposing test fixtures.
                    try
                    {
                        Call(main, "CancelAll");
                        await Until(delegate { return !main.IsBusy; }, "cleanup reaches idle");
                    }
                    catch (Exception ex) { if (failure == null) failure = ex; }
                    heartbeat.Stop(); safeToRemove = !main.IsBusy;
                    if (safeToRemove) main.Close(); else { main.Dispose(); Application.ExitThread(); }
                };
                Application.Run(main);
            }
            if (safeToRemove && directory == Path.GetFullPath(directory) && Path.GetFileName(directory).StartsWith("ExcelWorkbench-DataUI-", StringComparison.Ordinal))
            {
                try { Directory.Delete(directory, true); }
                catch (IOException) { Console.WriteLine("Data UI fixture retained: " + directory); }
                catch (UnauthorizedAccessException) { Console.WriteLine("Data UI fixture retained: " + directory); }
            }
            else Console.WriteLine("Data UI fixture retained until source IO is idle: " + directory);
            if (failure != null) throw failure;
            Console.WriteLine("SimpleDataUIWorkflowTests PASS assertions=" + checks + "; confirmations=" + confirmations
                + "; real fill/date previews, default-No refusal, invalidated plans, real backup commit and all same-source imports refreshed, strict/partial handling, cancellation/close before and after commit, same-file sort flag; heartbeatTicks=" + heartbeatTicks
                + " (synthetic XLSX only; no native-dialog, manual visual, scale or latency acceptance)");
        }
        private static async Task FillAndRefresh(SimpleForm main, string directory, string a, string b)
        {
            await main.LoadLookupFileAsync(true, a); await main.LoadLookupFileAsync(false, a);
            Named<ComboBox>(main, "TargetColumn").SelectedIndex = 1; Named<ComboBox>(main, "ReferenceColumn").SelectedIndex = 0;
            await main.LoadMergeFilesAsync(new string[] { a, b });
            List<SimpleMergeEntry> entries = Field<List<SimpleMergeEntry>>(main, "mergeEntries");
            Call(main, "RenderMergeGrid", entries[0]); Call(main, "AddSelectedSheet");
            Check(entries.Count == 3 && entries[1].SheetName == "附表", "same source can have target, reference and multiple imported merge sheets");
            SimpleLookupPicker target = Field<SimpleLookupPicker>(main, "target"), reference = Field<SimpleLookupPicker>(main, "reference");
            WorkbookMetadata targetBefore = target.Metadata, referenceBefore = reference.Metadata, mergeBefore = entries[0].Metadata, otherBefore = entries[2].Metadata;
            byte[] original = File.ReadAllBytes(a), otherOriginal = File.ReadAllBytes(b);
            Named<TextBox>(main, "OutputPath").Text = Path.Combine(directory, "整理前查重.xlsx");
            await (Task)Call(main, "StartFromControlsAsync");
            SimpleOutcome prior = main.LastOutcome;
            Check(prior != null && File.Exists(prior.OutputPath), "a real prior result exists before editing source data");
            DialogResult response = DialogResult.No; string prompt = "";
            main.ConfirmAction = delegate(string text, string title, MessageBoxDefaultButton defaultButton)
            {
                confirmations++; prompt = text;
                Check(defaultButton == MessageBoxDefaultButton.Button2, "source-edit confirmation defaults to No");
                Check(text.Contains(a) && text.Contains("主表") && text.Contains("A 和 B") && text.Contains("200") && text.Contains("备份"), "confirmation identifies reviewed file, sheet, columns, preview bound and backup");
                return response;
            };
            SimpleDataToolsForm child = await Open(main, "TargetDataTools");
            Check(Named<TabControl>(child, "DataToolsTabs").SelectedIndex == 0, "two-column fill is the initial mode");
            Check(Named<ComboBox>(child, "DataFillColumnA").Items.Count == 4 && Named<ComboBox>(child, "DataFillColumnA").SelectedIndex == 0
                && Named<ComboBox>(child, "DataFillColumnB").SelectedIndex == 1, "fill choices preserve physical column positions");
            Check(!Named<CheckBox>(child, "DataAllowPartial").Checked && !Named<Button>(child, "DataToolsApply").Enabled, "strict mode and preview-before-write are the defaults");
            await Preview(child);
            SimpleDataEditPlan plan = Field<SimpleDataEditPlan>(child, "plan");
            Check(plan != null && plan.CanApply && plan.FilledCells == 3 && plan.IssueCells == 0, "real fill preview counts bidirectional holes, including literal NULL as data");
            DataGridView grid = Named<DataGridView>(child, "DataToolsPreview");
            bool rightFilled = false, leftFilled = false;
            foreach (DataGridViewRow row in grid.Rows)
            {
                SimpleDataEditPreviewRow item = row.Tag as SimpleDataEditPreviewRow;
                if (item != null && item.RowNumber == 2 && item.ColumnIndex == 1 && item.Before == "" && item.After == "00123") rightFilled = true;
                if (item != null && item.RowNumber == 3 && item.ColumnIndex == 0 && item.Before == "" && item.After == "乙") leftFilled = true;
            }
            Check(rightFilled && leftFilled, "rendered preview has original physical row numbers, both directions and exact leading zeros");
            Check(Equal(original, File.ReadAllBytes(a)) && Backups(a).Length == 0, "preview reads source without writing or backing it up");
            int beforeNo = confirmations; Click(child, "DataToolsApply");
            Check(confirmations == beforeNo + 1 && prompt.Contains("严格模式"), "actual Apply handler asks the injected default-No confirmation");
            Check(child.SavedOutcome == null && !child.IsBusy && Equal(original, File.ReadAllBytes(a)) && Backups(a).Length == 0, "No cancels writing and creates no backup");
            Check(Object.ReferenceEquals(prior, main.LastOutcome), "refusing source commit retains the existing displayed result");
            Named<ComboBox>(child, "DataFillColumnB").SelectedIndex = 0;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null && grid.Rows.Count == 0 && !Named<Button>(child, "DataToolsApply").Enabled,
                "changing a selected column removes the reviewed plan and preview");
            await (Task)Call(child, "ApplyAsync");
            Check(confirmations == beforeNo + 1 && Equal(original, File.ReadAllBytes(a)), "invalidated plan cannot reach confirmation or write");
            await (Task)Call(child, "PreviewAsync");
            Check(!child.IsBusy && Named<Label>(child, "DataToolsStatus").Text.Contains("不同"), "same-column fill is rejected by the real settings handler");
            Named<ComboBox>(child, "DataFillColumnB").SelectedIndex = 1; await Preview(child);
            Named<CheckBox>(child, "DataAllowPartial").Checked = true;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null && !Named<Button>(child, "DataToolsApply").Enabled, "partial-mode change also invalidates prior approval");
            Named<CheckBox>(child, "DataAllowPartial").Checked = false; await Preview(child);
            response = DialogResult.Yes; int savedEvents = 0; child.Saved += delegate { savedEvents++; };
            Click(child, "DataToolsApply");
            Check(child.IsBusy && main.IsBusy, "real commit retains both child operation and parent lifecycle");
            await Until(delegate { return !child.IsBusy; }, "commit and real owner refresh finish");
            SimpleDataEditOutcome saved = child.SavedOutcome;
            Check(saved != null && saved.ChangedCells > 0 && savedEvents == 1, "real successful commit reports exactly one Saved event");
            Check(!Equal(original, File.ReadAllBytes(a)) && File.Exists(saved.BackupPath) && Equal(original, File.ReadAllBytes(saved.BackupPath)), "atomic source replacement retains a complete byte-exact backup");
            Check(Backups(a).Length == 1 && Directory.GetFiles(directory, "." + Path.GetFileName(a) + ".data-*").Length == 0, "commit leaves one backup and no temporary replacement file");
            Check(main.LastOutcome == null && Named<DataGridView>(main, "ResultPreview").Rows.Count == 0, "successful source commit clears the old output preview");
            Check(!Object.ReferenceEquals(targetBefore, target.Metadata) && !Object.ReferenceEquals(referenceBefore, reference.Metadata)
                && !Object.ReferenceEquals(mergeBefore, entries[0].Metadata) && !Object.ReferenceEquals(mergeBefore, entries[1].Metadata), "all target, reference and merge selections of that source reload metadata");
            Check(Object.ReferenceEquals(otherBefore, entries[2].Metadata) && Equal(otherOriginal, File.ReadAllBytes(b)), "unrelated imported source remains unchanged");
            Check(target.Column.SelectedIndex == 1 && reference.Column.SelectedIndex == 0 && entries[1].SheetName == "附表", "refresh preserves chosen columns and other sheet selections");
            Check(target.Preview.Rows[0].Cells[2].Value.ToString() == "00123" && reference.Preview.Rows[1].Cells[1].Value.ToString() == "乙", "both main previews display freshly filled source values");
            Check(entries[0].Selected.Preview[0][1].Raw == "00123" && entries[1].Selected.Preview[0][0].Raw == "附表原值", "merge metadata refresh includes edited and unedited sheets of the same source");
            Check(Named<TextBox>(child, "DataToolsReport").Text.Contains(saved.BackupPath) && !Named<Button>(child, "DataToolsApply").Enabled
                && Named<Button>(child, "DataToolsClose").Text == "完成并返回", "committed form exposes its backup and prevents repeated writes");
            await (Task)Call(child, "ApplyAsync"); Check(Backups(a).Length == 1 && savedEvents == 1, "second Apply after commit cannot replace source again");
            await Close(main, child);
        }
        private static async Task Dates(SimpleForm main, string directory, string a)
        {
            DialogResult response = DialogResult.No; string prompt = "";
            main.ConfirmAction = delegate(string text, string title, MessageBoxDefaultButton defaultButton)
            { confirmations++; prompt = text; Check(defaultButton == MessageBoxDefaultButton.Button2, "date commit also defaults to No"); return response; };
            SimpleDataToolsForm child = await Open(main, "ReferenceDataTools");
            TabControl modes = Named<TabControl>(child, "DataToolsTabs"); modes.SelectedIndex = 1;
            ComboBox column = Named<ComboBox>(child, "DataDateColumn"), layout = Named<ComboBox>(child, "DataDateLayout");
            column.SelectedIndex = 2; Named<NumericUpDown>(child, "DataDateDefaultYear").Value = 2024;
            Named<NumericUpDown>(child, "DataDateTwoDigitYearBase").Value = 1900;
            Check(layout.SelectedIndex == 0 && layout.Items.Count == 3 && !Named<CheckBox>(child, "DataAllowPartial").Checked, "date ambiguity layouts are explicit and strict by default");
            SimpleDataEditRequest selected = (SimpleDataEditRequest)Call(child, "SnapshotRequest");
            Check(selected.Mode == SimpleDataEditMode.ConvertDates && selected.ColumnA == 2 && selected.ColumnB == -1 && selected.Dates.DefaultYear == 2024
                && selected.Dates.TwoDigitYearBase == 1900, "real date controls capture chosen physical column and independent year settings");
            byte[] original = File.ReadAllBytes(a); int backups = Backups(a).Length; await Preview(child);
            SimpleDataEditPlan strict = Field<SimpleDataEditPlan>(child, "plan");
            Check(strict != null && strict.IssueCells >= 2 && !strict.CanApply && !Named<Button>(child, "DataToolsApply").Enabled, "ambiguous seven-digit and invalid dates block strict Apply");
            int asked = confirmations; await (Task)Call(child, "ApplyAsync");
            Check(confirmations == asked && Equal(original, File.ReadAllBytes(a)), "strict rejected plan never reaches confirmation or writes");
            layout.SelectedIndex = 2;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null && Named<DataGridView>(child, "DataToolsPreview").Rows.Count == 0, "date layout change invalidates old plan");
            Named<CheckBox>(child, "DataAllowPartial").Checked = true; await Preview(child);
            SimpleDataEditPlan partial = Field<SimpleDataEditPlan>(child, "plan");
            Check(partial != null && partial.CanApply && partial.IssueCells == 1 && partial.ChangedCells == 3 && Named<Button>(child, "DataToolsApply").Enabled,
                "explicit layout and partial consent allow only three valid dates");
            Check(Named<Label>(child, "DataStrictNotice").Text.Contains("部分处理") && Named<Label>(child, "DataStrictNotice").Text.Contains("1"), "partial-processing warning is visible with issue count");
            Named<NumericUpDown>(child, "DataDateDefaultYear").Value = 2025;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null && !Named<Button>(child, "DataToolsApply").Enabled, "default-year change invalidates old reviewed date plan");
            await Preview(child); Named<NumericUpDown>(child, "DataDateTwoDigitYearBase").Value = 2000;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null, "two-digit-year-base change invalidates prior date approval");
            await Preview(child); column.SelectedIndex = 0;
            Check(Field<SimpleDataEditPlan>(child, "plan") == null, "changing the date column removes stale plan");
            column.SelectedIndex = 2; await Preview(child);
            Click(child, "DataToolsApply");
            Check(prompt.Contains("仅处理有效项") && prompt.Contains("异常 1") && Equal(original, File.ReadAllBytes(a)) && Backups(a).Length == backups, "No on partial date confirmation preserves source and previous backups");
            response = DialogResult.Yes; Click(child, "DataToolsApply"); await Until(delegate { return !child.IsBusy; }, "real date commit and reload finish");
            SimpleDataEditOutcome saved = child.SavedOutcome;
            Check(saved != null && saved.IssueCells == 1 && Equal(original, File.ReadAllBytes(saved.BackupPath)) && Backups(a).Length == backups + 1,
                "partial date commit retains a separate complete backup");
            XmlDocument sheet = Sheet(a, 1);
            Check(CellText(sheet, "C4") == "不是日期" && CellText(sheet, "A2") == "00123" && CellText(sheet, "B2") == "00123"
                && CellText(sheet, "D5") == "只保留备注", "invalid dates and nonselected cells retain exact source values");
            Check(NumericCell(sheet, "C2", new DateTime(2026, 12, 3)) && NumericCell(sheet, "C3", new DateTime(2026, 12, 3))
                && NumericCell(sheet, "C6", new DateTime(2026, 12, 4)), "valid date texts become native Excel numeric dates using selected seven-digit layout");
            Check(Field<SimpleLookupPicker>(main, "reference").Selected.Preview[0][2].Raw != "2026-12-03", "actual owner reload replaces old date text metadata");
            await Close(main, child);
        }
        private static async Task BoundedPreview(SimpleForm main, string directory)
        {
            string path = Path.Combine(directory, "预览上限.xlsx"), longText = new string('错', 1500);
            StringBuilder body = new StringBuilder(Row(1, "日期", "备注") + Row(2, "2026-12-03", "有效"));
            for (int row = 3; row <= 207; row++) body.Append(Row(row, row == 3 ? longText : "无效日期" + row, "只读"));
            Xlsx(path, new string[] { "主表" }, new string[] { body.ToString() });
            await main.LoadLookupFileAsync(false, path); byte[] original = File.ReadAllBytes(path);
            main.ConfirmAction = delegate { throw new InvalidOperationException("Bounded preview must never request a source write."); };
            SimpleDataToolsForm child = await Open(main, "ReferenceDataTools"); Named<TabControl>(child, "DataToolsTabs").SelectedIndex = 1;
            await Preview(child); SimpleDataEditPlan plan = Field<SimpleDataEditPlan>(child, "plan"); DataGridView grid = Named<DataGridView>(child, "DataToolsPreview");
            Check(plan != null && plan.Rows == 206 && plan.IssueCells == 205 && plan.Preview.Count == 200 && grid.Rows.Count == 200, "preview bound is 200 while real counts include every row and issue");
            Check(Named<TextBox>(child, "DataToolsReport").Text.Contains("206") && Named<TextBox>(child, "DataToolsReport").Text.Contains("205"), "full counts remain visible outside the bounded grid");
            int selected = -1;
            foreach (DataGridViewRow row in grid.Rows) if (((SimpleDataEditPreviewRow)row.Tag).RowNumber == 3) selected = row.Index;
            Check(selected >= 0, "original row 3 appears among actual issue previews");
            grid.ClearSelection(); grid.CurrentCell = grid.Rows[selected].Cells[0]; grid.Rows[selected].Selected = true;
            Check(Convert.ToString(grid.Rows[selected].Cells[2].Value, CultureInfo.InvariantCulture).Length < longText.Length
                && Named<TextBox>(child, "DataToolsPreviewDetail").Text.Contains(longText), "bounded cell display retains complete original text in the copyable detail field");
            Check(Equal(original, File.ReadAllBytes(path)) && Backups(path).Length == 0, "bounded preview remains read-only");
            await Close(main, child);
        }
        private static async Task CancelAndClose(SimpleForm main, string a)
        {
            await main.LoadLookupFileAsync(true, a); byte[] original = File.ReadAllBytes(a); int backupCount = Backups(a).Length;
            main.ConfirmAction = delegate { throw new InvalidOperationException("Cancellation test must never confirm a write."); };
            SimpleDataToolsForm child = await Open(main, "TargetDataTools");
            Task pending = (Task)Call(child, "PreviewAsync"); Check(child.IsBusy, "actual preview is busy before cancellation");
            Click(child, "DataToolsCancel"); await pending;
            Check(!child.IsBusy && Field<SimpleDataEditPlan>(child, "plan") == null && !Named<Button>(child, "DataToolsApply").Enabled && main.IsBusy,
                "cancelled preview cannot publish a stale plan while the owner still tracks its open child");
            Check(Equal(original, File.ReadAllBytes(a)) && Backups(a).Length == backupCount, "cancelled preview leaves source and existing backups unchanged");
            pending = (Task)Call(child, "PreviewAsync"); child.Close();
            Check(child.IsBusy && !child.IsDisposed, "busy close is deferred until cancellation releases source work");
            await pending; await Until(delegate { return child.IsDisposed && !main.IsBusy; }, "deferred busy close completes safely");
            child = await Open(main, "TargetDataTools"); pending = (Task)Call(child, "PreviewAsync"); Click(main, "CancelSimple");
            await pending; await Until(delegate { return child.IsDisposed && !main.IsBusy; }, "main Cancel reaches actual child cancellation and closes it");
            Check(Equal(original, File.ReadAllBytes(a)) && Backups(a).Length == backupCount && Field<SimpleDataToolsForm>(main, "dataToolsForm") == null,
                "all cancel and close paths quiesce and clear child ownership without source writes");
        }
        private static async Task CloseAfterCommit(SimpleForm main, string directory)
        {
            string path = Path.Combine(directory, "提交后关闭.xlsx");
            Xlsx(path, new string[] { "主表" }, new string[] { Row(1, "左值", "右值") + Row(2, "原值", "") + Row(3, "", "另一值") });
            byte[] original = File.ReadAllBytes(path);
            await main.LoadLookupFileAsync(true, path); await main.LoadLookupFileAsync(false, path);
            SimpleLookupPicker target = Field<SimpleLookupPicker>(main, "target"), reference = Field<SimpleLookupPicker>(main, "reference");
            WorkbookMetadata oldTarget = target.Metadata, oldReference = reference.Metadata;
            main.ConfirmAction = delegate(string text, string title, MessageBoxDefaultButton defaultButton)
            { confirmations++; Check(defaultButton == MessageBoxDefaultButton.Button2, "post-commit-close fixture still uses default-No confirmation"); return DialogResult.Yes; };
            SimpleDataToolsForm child = await Open(main, "TargetDataTools"); await Preview(child);
            bool closedWhileRefreshing = false, deferred = false; Label status = Named<Label>(main, "WorkStatus");
            EventHandler closeOnCommittedRefresh = delegate
            {
                if (closedWhileRefreshing || !status.Text.StartsWith("源列数据已保存，正在刷新", StringComparison.Ordinal)) return;
                closedWhileRefreshing = true;
                child.Close();
                deferred = child.IsBusy && !child.IsDisposed && main.IsBusy;
            };
            // Observe the real owner's post-commit status; keep its real SaveCompletedAsync callback intact.
            status.TextChanged += closeOnCommittedRefresh;
            Task save = (Task)Call(child, "ApplyAsync"); await save;
            status.TextChanged -= closeOnCommittedRefresh;
            await Until(delegate { return child.IsDisposed && !main.IsBusy; }, "post-commit close waits for the real source refresh");
            SimpleDataEditOutcome saved = child.SavedOutcome;
            Check(closedWhileRefreshing && deferred, "close during committed refresh defers disposal until worker and refresh finish");
            Check(saved != null && Backups(path).Length == 1 && Equal(original, File.ReadAllBytes(saved.BackupPath)), "late cancellation retains committed values and complete original backup");
            Check(!Object.ReferenceEquals(oldTarget, target.Metadata) && !Object.ReferenceEquals(oldReference, reference.Metadata)
                && target.Selected.Preview[0][1].Raw == "原值" && reference.Selected.Preview[1][0].Raw == "另一值", "refresh completes for both actual imports even when close cancels the committed operation token");
            Check(Field<SimpleDataToolsForm>(main, "dataToolsForm") == null, "post-commit close releases parent ownership after refresh");
        }
        private static async Task SortingOption(SimpleForm main, string directory)
        {
            string a = Path.Combine(directory, "排序同文件.xlsx"), b = Path.Combine(directory, "排序其他文件.xlsx");
            string body = Row(1, "编号", "原行") + Row(2, "K", "1") + Row(3, "仅一次", "2") + Row(4, "K", "3");
            Xlsx(a, new string[] { "主表", "对照" }, new string[] { body, Row(1, "编号", "原行") + Row(2, "K", "来源") });
            Xlsx(b, new string[] { "主表" }, new string[] { body }); byte[] original = File.ReadAllBytes(a);
            await main.LoadLookupFileAsync(true, a); await main.LoadLookupFileAsync(false, a);
            Named<ComboBox>(main, "ReferenceSheet").SelectedItem = "对照";
            Named<ComboBox>(main, "TargetColumn").SelectedIndex = 0; Named<ComboBox>(main, "ReferenceColumn").SelectedIndex = 0;
            CheckBox sort = Named<CheckBox>(main, "SortSameFileDuplicates");
            await Until(delegate { return sort.Enabled; }, "same physical workbook enables sorting after background identity check");
            Check(!sort.Checked && Named<Label>(main, "SortSameFileHint").Text.Contains("整行"), "same-file sort remains opt-in with whole-row explanation");
            Named<TextBox>(main, "OutputPath").Text = Path.Combine(directory, "排序关闭结果.xlsx"); await (Task)Call(main, "StartFromControlsAsync");
            Check(main.LastOutcome != null && main.LastOutcome.Preview[1][1] == "2", "unchecked UI preserves original row order through actual workflow");
            sort.Checked = true;
            Check(main.LastOutcome == null && Named<DataGridView>(main, "ResultPreview").Rows.Count == 0, "sort checkbox event invalidates previous result");
            SimpleRequest selected = (SimpleRequest)Call(main, "RequestFromControls");
            Check(selected.SortSameFileDuplicates && SimpleUi.Snapshot(selected).SortSameFileDuplicates, "checked option reaches actual request and deep UI snapshot");
            Named<TextBox>(main, "OutputPath").Text = Path.Combine(directory, "排序开启结果.xlsx"); await (Task)Call(main, "StartFromControlsAsync");
            Check(main.LastOutcome != null && main.LastOutcome.Preview[0][1] == "1" && main.LastOutcome.Preview[1][1] == "3" && main.LastOutcome.Preview[2][1] == "2",
                "real UI-to-workflow flag moves whole repeated rows together in stable order");
            Check(main.LastOutcome.Summary.Contains("重复组") && Equal(original, File.ReadAllBytes(a)), "sorted export explains its semantics and preserves source bytes");
            await main.LoadLookupFileAsync(false, b);
            await Until(delegate { return !sort.Enabled && !sort.Checked && Field<CancellationTokenSource>(main, "sameFileCancellation") == null; }, "cross-file identity result clears and disables sort checkbox");
            Check(!((SimpleRequest)Call(main, "RequestFromControls")).SortSameFileDuplicates, "cross-file selection cannot leak stale checked flag into request");
            // Exercise stale completions with real overlapping file-load handlers, without native file dialogs.
            Task stale = main.LoadLookupFileAsync(false, a), latest = main.LoadLookupFileAsync(false, b); await Task.WhenAll(stale, latest);
            await Until(delegate { return Field<CancellationTokenSource>(main, "sameFileCancellation") == null; }, "overlapping identity checks finish");
            Check(Named<TextBox>(main, "ReferenceFilePath").Text == b && !sort.Enabled && !sort.Checked, "late same-file result cannot re-enable sort for latest cross-file import");
        }
        private static string[] Backups(string path)
        { return Directory.GetFiles(Path.GetDirectoryName(path), Path.GetFileName(path) + ".data-backup-*.bak"); }
        private static bool Equal(byte[] left, byte[] right)
        {
            if (left.Length != right.Length) return false;
            for (int i = 0; i < left.Length; i++) if (left[i] != right[i]) return false;
            return true;
        }
        private static XmlDocument Sheet(string path, int number)
        {
            XmlDocument doc = new XmlDocument { XmlResolver = null };
            using (FileStream input = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(input, ZipArchiveMode.Read))
            using (Stream xml = zip.GetEntry("xl/worksheets/sheet" + number + ".xml").Open()) doc.Load(xml);
            return doc;
        }
        private static XmlElement Cell(XmlDocument sheet, string address)
        { return sheet.SelectSingleNode("//*[local-name()='c' and @r='" + address + "']") as XmlElement; }
        private static string CellText(XmlDocument sheet, string address)
        {
            XmlElement cell = Cell(sheet, address); if (cell == null) return "";
            XmlNode text = cell.SelectSingleNode("*[local-name()='is']/*[local-name()='t']");
            return text == null ? "" : text.InnerText;
        }
        private static bool NumericCell(XmlDocument sheet, string address, DateTime expected)
        {
            XmlElement cell = Cell(sheet, address); if (cell == null || cell.GetAttribute("t") == "inlineStr") return false;
            XmlNode value = cell.SelectSingleNode("*[local-name()='v']"); double serial;
            return value != null && Double.TryParse(value.InnerText, NumberStyles.Float, CultureInfo.InvariantCulture, out serial)
                && serial == (expected - new DateTime(1899, 12, 30)).TotalDays;
        }
        private static string Row(int row, params string[] values)
        {
            StringBuilder xml = new StringBuilder("<row r='" + row + "'>");
            for (int column = 0; column < values.Length; column++)
                if (values[column].Length > 0) xml.Append("<c r='").Append(SimpleUi.Letter(column)).Append(row).Append("' s='1' t='inlineStr'><is><t xml:space='preserve'>").Append(Escape(values[column])).Append("</t></is></c>");
            return xml.Append("</row>").ToString();
        }
        private static string Escape(string text)
        { return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace(((char)34).ToString(), "&quot;").Replace("'", "&apos;"); }
        private static void ZipText(ZipArchive zip, string path, string content)
        { using (Stream output = zip.CreateEntry(path).Open()) using (StreamWriter writer = new StreamWriter(output, new UTF8Encoding(false))) writer.Write(content); }
        private static void Xlsx(string path, string[] names, string[] bodies)
        {
            using (FileStream output = new FileStream(path, FileMode.CreateNew, FileAccess.Write)) using (ZipArchive zip = new ZipArchive(output, ZipArchiveMode.Create))
            {
                StringBuilder types = new StringBuilder("<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/>");
                StringBuilder book = new StringBuilder("<workbook xmlns='" + Ns + "' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets>"), rels = new StringBuilder("<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>");
                for (int i = 0; i < names.Length; i++)
                {
                    string n = (i + 1).ToString(CultureInfo.InvariantCulture);
                    types.Append("<Override PartName='/xl/worksheets/sheet" + n + ".xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>");
                    book.Append("<sheet name='" + Escape(names[i]) + "' sheetId='" + n + "' r:id='s" + n + "'/>");
                    rels.Append("<Relationship Id='s" + n + "' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet" + n + ".xml'/>");
                    ZipText(zip, "xl/worksheets/sheet" + n + ".xml", "<worksheet xmlns='" + Ns + "'><sheetData>" + bodies[i] + "</sheetData></worksheet>");
                }
                rels.Append("<Relationship Id='styles' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles' Target='styles.xml'/>");
                ZipText(zip, "[Content_Types].xml", types.Append("</Types>").ToString());
                ZipText(zip, "xl/workbook.xml", book.Append("</sheets></workbook>").ToString());
                ZipText(zip, "xl/_rels/workbook.xml.rels", rels.Append("</Relationships>").ToString());
                ZipText(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='root' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
                ZipText(zip, "xl/styles.xml", "<styleSheet xmlns='" + Ns + "'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts><fills count='2'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill></fills><borders count='1'><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='2'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/><xf numFmtId='49' fontId='0' fillId='0' borderId='0' xfId='0' applyNumberFormat='1'/></cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>");
            }
        }
    }
}


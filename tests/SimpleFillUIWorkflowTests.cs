using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Opt-in real STA controls and message pump; synthetic inputs and independent ZIP/XML output oracle only.</summary>
    public static class SimpleFillUIWorkflowTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static int checks, ticks, busyTicks;
        private static readonly List<SimpleFillForm> windows = new List<SimpleFillForm>();
        private static readonly List<Font> probeFonts = new List<Font>();

        private static void Check(bool condition, string message)
        {
            checks++;
            if (!condition) throw new InvalidOperationException("SimpleFillUIWorkflowTests: " + message);
        }
        private static T Named<T>(Control root, string name) where T : Control
        {
            Control[] found = root.Controls.Find(name, true);
            Check(found.Length == 1 && found[0] is T, "one correctly typed named control: " + name);
            return (T)found[0];
        }
        private static void Click(Control root, string name)
        {
            Button button = Named<Button>(root, name);
            Check(button.Enabled && button.Visible, name + " is available for its real Click handler");
            button.PerformClick();
        }
        private static object Call(object instance, string name, params object[] arguments)
        {
            MethodInfo method = instance.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic);
            Check(method != null, "test observes existing handler " + name);
            try { return method.Invoke(instance, arguments); }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }
        private static async Task Until(Func<bool> ready, string reason)
        {
            // This is a deadlock watchdog, not a throughput, latency or wall-clock SLA assertion.
            Stopwatch watchdog = Stopwatch.StartNew();
            while (!ready() && watchdog.Elapsed < TimeSpan.FromMinutes(2)) await Task.Delay(10);
            Check(ready(), reason + " reached completion on the live STA pump (deadlock watchdog)");
        }
        private static Task Idle(SimpleFillForm form)
        { return Until(delegate { return !form.IsBusy; }, "fill work and asynchronous cache cleanup"); }
        private static string CacheOf(SimpleFillPlan plan)
        {
            FieldInfo field = typeof(SimpleFillPlan).GetField("WorkDirectory", BindingFlags.Instance | BindingFlags.NonPublic);
            Check(plan != null && field != null, "preview has an observable engine cache directory");
            string path = (string)field.GetValue(plan);
            Check(!String.IsNullOrEmpty(path), "preview cache path is not empty"); return path;
        }
        private static async Task Invalidate(SimpleFillForm form, Action edit, string reason)
        {
            SimpleFillPlan old = form.LastPlan; Check(old != null, reason + " begins with a real preview");
            string cache = CacheOf(old); edit();
            Check(form.LastPlan == null && !Named<Button>(form, "FillExport").Enabled, reason + " immediately invalidates export");
            Check(Named<DataGridView>(form, "FillPreviewGrid").Rows.Count == 0, reason + " clears stale visible audit");
            await Idle(form); Check(!Directory.Exists(cache), reason + " releases only its old preview cache");
        }
        private static async Task Preview(SimpleFillForm form)
        {
            await Idle(form); Task operation = form.PreviewAsync();
            Check(form.IsBusy, "PreviewAsync returns control while workbook work is outstanding");
            Check(!Named<Button>(form, "FillPreview").Enabled && !Named<Button>(form, "FillExport").Enabled && Named<Button>(form, "FillCancel").Enabled, "preview has one active operation with cancel available");
            await operation; await Idle(form);
            Check(form.LastPlan != null && String.IsNullOrEmpty(form.LastError), "real preview succeeds: " + form.LastError);
            Check(Named<Button>(form, "FillPreview").Enabled && Named<Button>(form, "FillExport").Enabled && !Named<Button>(form, "FillCancel").Enabled, "buttons recover after preview");
        }
        private static void ConfigureSource(SimpleFillForm form, int row, int key, int value, bool filter, int column, FilterOperator op, string operand, string operand2)
        {
            SelectSource(form, row);
            Named<ComboBox>(form, "FillSourceKey").SelectedIndex = key;
            Named<ComboBox>(form, "FillSourceValue").SelectedIndex = value;
            Named<CheckBox>(form, "FillFilterEnabled").Checked = filter;
            Named<ComboBox>(form, "FillFilterColumn").SelectedIndex = column;
            Named<ComboBox>(form, "FillFilterOperator").SelectedIndex = (int)op;
            Named<TextBox>(form, "FillFilterValue").Text = operand;
            Named<TextBox>(form, "FillFilterValue2").Text = operand2;
        }
        private static void SelectSource(SimpleFillForm form, int row)
        {
            DataGridView grid = Named<DataGridView>(form, "FillSources");
            Check(row >= 0 && row < grid.Rows.Count, "source row exists");
            grid.EndEdit(); grid.ClearSelection(); grid.CurrentCell = grid.Rows[row].Cells[1]; grid.Rows[row].Selected = true;
        }
        private static void IncludeSource(SimpleFillForm form, int row, bool included)
        {
            DataGridView grid = Named<DataGridView>(form, "FillSources");
            Check(grid.Columns["FillSourceEnabled"] is DataGridViewCheckBoxColumn, "source inclusion is a real checkbox column");
            grid.Rows[row].Cells["FillSourceEnabled"].Value = included; grid.EndEdit();
            Check(Convert.ToBoolean(grid.Rows[row].Cells["FillSourceEnabled"].Value, Inv) == included, "source checkbox stores requested inclusion");
        }
        private static void SelectConfig(SimpleFillForm form)
        { Named<TabControl>(form, "FillTabs").SelectedTab = Named<TabPage>(form, "FillConfigPage"); }

        public static void Run()
        {
            checks = ticks = busyTicks = 0; windows.Clear(); probeFonts.Clear();
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "suite requires STA");
            string root = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "ExcelWorkbench-FillUI-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(root);
            Exception failure = null; bool safeToRemove = false; Data data = null;
            Application.EnableVisualStyles();
            using (SimpleForm main = new SimpleForm())
            using (System.Windows.Forms.Timer heartbeat = new System.Windows.Forms.Timer())
            {
                main.ShowInTaskbar = false; main.Opacity = 0;
                heartbeat.Interval = 10;
                heartbeat.Tick += delegate
                {
                    ticks++;
                    foreach (SimpleFillForm window in windows) if (!window.IsDisposed && window.IsBusy) { busyTicks++; break; }
                };
                main.Shown += async delegate
                {
                    heartbeat.Start();
                    try
                    {
                        data = await Task.Run(delegate { return MakeData(root); });
                        await MainEntrance(main, data);
                        Check(ticks > 0, "real Windows Forms heartbeat ran while the suite yielded to asynchronous work");
                        data.AssertInputs();
                    }
                    catch (Exception ex) { failure = ex; }
                    // C#5: awaited shutdown is intentionally outside catch/finally.
                    try
                    {
                        foreach (SimpleFillForm window in windows)
                        {
                            if (window.IsDisposed) continue;
                            window.CancelWork(); await Idle(window); window.Close();
                            await Until(delegate { return window.IsDisposed || !window.Visible; }, "owned test window close");
                            if (!window.IsDisposed) window.Dispose();
                        }
                        Call(main, "CancelAll"); await Until(delegate { return !main.IsBusy; }, "main operation shutdown");
                        safeToRemove = !main.IsBusy;
                        foreach (SimpleFillForm window in windows) safeToRemove = safeToRemove && !window.IsBusy && window.IsDisposed;
                        if (data != null) data.AssertInputs();
                    }
                    catch (Exception ex) { if (failure == null) failure = ex; }
                    heartbeat.Stop();
                    if (main.IsBusy) { main.Dispose(); Application.ExitThread(); } else main.Close();
                };
                Application.Run(main);
            }
            foreach (Font font in probeFonts) font.Dispose(); probeFonts.Clear();
            if (safeToRemove && root == Path.GetFullPath(root) && Path.GetFileName(root).StartsWith("ExcelWorkbench-FillUI-", StringComparison.Ordinal))
            {
                try { Directory.Delete(root, true); }
                catch (IOException) { Console.WriteLine("Fill UI synthetic fixtures retained: " + root); }
                catch (UnauthorizedAccessException) { Console.WriteLine("Fill UI synthetic fixtures retained: " + root); }
            }
            else Console.WriteLine("Fill UI synthetic fixtures retained because shutdown was not proven idle: " + root);
            if (failure != null) throw failure;
            Console.WriteLine("SimpleFillUIWorkflowTests PASS assertions=" + checks.ToString(Inv) + "; actual owned modal entry, controls/PreviewAsync/ExportAsync, independent complete ZIP/XML oracle, 200-row audit/full summary, source SHA/mtime, cancellation/failure/close, simulated 100/125/150/200% layout; heartbeat=" + ticks.ToString(Inv) + ", busyHeartbeat=" + busyTicks.ToString(Inv) + ". Not native-DPI, manual visual, file-dialog or latency acceptance.");
        }
        private static async Task MainEntrance(SimpleForm main, Data data)
        {
            TabControl oldTabs = Named<TabControl>(main, "SimpleTabs");
            Check(oldTabs.TabPages.Count == 2 && oldTabs.TabPages[0].Text == "查重并标记" && oldTabs.TabPages[1].Text == "合并多个表", "two original workflows remain unchanged");
            Button open = Named<Button>(main, "OpenFill"); Check(open.Enabled, "idle main window enables standalone fill entry");
            Task load = main.LoadLookupFileAsync(true, data.Target);
            Check(main.IsBusy && !open.Enabled, "main metadata load disables OpenFill without another modal operation");
            await load; await Until(delegate { return !main.IsBusy; }, "main metadata load");
            Check(open.Enabled && String.IsNullOrEmpty(main.LastError), "OpenFill recovers when main becomes idle");
            main.Size = new Size(960, 640); main.PerformLayout(); Inside(main, open, "main topbar fill entry at minimum size");
            main.Size = new Size(1024, 768); main.PerformLayout(); Inside(main, open, "main topbar fill entry at 1024x768");
            Exception modalFailure = null; SimpleFillForm opened = null;
            TaskCompletionSource<bool> complete = new TaskCompletionSource<bool>();
            using (System.Windows.Forms.Timer discover = new System.Windows.Forms.Timer())
            {
                discover.Interval = 10;
                discover.Tick += async delegate
                {
                    SimpleFillForm current = null;
                    foreach (Form candidate in Application.OpenForms)
                    {
                        SimpleFillForm fill = candidate as SimpleFillForm;
                        if (fill != null && fill.Owner == main) { current = fill; break; }
                    }
                    if (current == null) return;
                    discover.Stop(); opened = current; windows.Add(current); current.Opacity = 0;
                    try
                    {
                        Check(current.Modal && current.Visible && current.Owner == main, "actual OpenFill Click creates an owned ShowDialog window");
                        await Workflows(current, data);
                        await CancellationAndFailures(current, data);
                        await CloseDuringWork(current, data);
                        ProbeLayouts(current);
                    }
                    catch (Exception ex) { modalFailure = ex; }
                    try { current.CancelWork(); await Idle(current); current.Close(); }
                    catch (Exception ex) { if (modalFailure == null) modalFailure = ex; }
                    complete.TrySetResult(true);
                };
                discover.Start(); Click(main, "OpenFill");
                Check(opened != null, "the real modal entry was observed on the STA timer");
                await complete.Task;
            }
            if (modalFailure != null) throw modalFailure;
            Check(opened.IsDisposed && !main.IsDisposed && open.Enabled, "using ShowDialog disposes fill and returns to the usable main window");
            Check(oldTabs.TabPages.Count == 2, "fill window does not replace either original workflow tab");
        }
        private static async Task Workflows(SimpleFillForm form, Data data)
        {
            Check(form.MinimumSize == new Size(960, 640), "fill window has the agreed minimum size");
            Check(Named<NumericUpDown>(form, "FillOutputColumn").Value == 17, "physical output default is one-based Q");
            Check(Named<ComboBox>(form, "FillConflict").SelectedIndex == (int)SimpleFillConflict.RequireSameValue && Named<ComboBox>(form, "FillWrite").SelectedIndex == (int)SimpleFillWrite.OnlyEmpty, "safe conflict and only-empty defaults");
            Check(Named<CheckBox>(form, "FillTrimEdges").Checked && Named<CheckBox>(form, "FillIgnoreCase").Checked && !Named<CheckBox>(form, "FillRemoveInvisible").Checked && !Named<CheckBox>(form, "FillIgnoreInnerWhitespace").Checked, "all four comparison defaults are explicit");
            Check(form.LastPlan == null && !Named<Button>(form, "FillExport").Enabled, "new window cannot export an unreviewed configuration");
            string never = Path.Combine(data.Root, "before-preview.xlsx");
            Check(await form.ExportAsync(never) == null && !File.Exists(never), "public export refuses before preview and creates no target");
            SelectConfig(form);
            await form.LoadTargetAsync(data.Target, "目标", 2); await Idle(form);
            Check(Named<TextBox>(form, "FillTargetFilePath").Text == data.Target && Named<NumericUpDown>(form, "FillTargetHeaderRow").Value == 2, "explicit target file and non-first header row reach actual controls");
            ComboBox targetSheet = Named<ComboBox>(form, "FillTargetSheet");
            Check(targetSheet.Items.Count == 2 && Convert.ToString(targetSheet.SelectedItem, Inv) == "目标", "target selects named sheet rather than first sheet");
            targetSheet.SelectedItem = "备用";
            Check(Named<ComboBox>(form, "FillTargetKey").Items.Count == 2, "actual target sheet change reloads its physical columns");
            targetSheet.SelectedItem = "目标"; Named<ComboBox>(form, "FillTargetKey").SelectedIndex = 0;
            Named<NumericUpDown>(form, "FillTargetHeaderRow").Value = 1; await Idle(form);
            Check(Named<ComboBox>(form, "FillTargetKey").Items[0].ToString().Contains("目标说明"), "target header control performs a real metadata reload");
            Named<NumericUpDown>(form, "FillTargetHeaderRow").Value = 2; await Idle(form);
            Named<ComboBox>(form, "FillTargetKey").SelectedIndex = 0;
            await form.AddSourceAsync(data.Sources, "第一", 2); await Idle(form);
            ConfigureSource(form, 0, 1, 2, true, 3, FilterOperator.Equal, "yes", "unused-first");
            await form.AddSourceAsync(data.Sources, "第二", 2); await Idle(form);
            ConfigureSource(form, 1, 2, 0, true, 1, FilterOperator.Between, "10", "20");
            await form.AddSourceAsync(data.Excluded, "排除", 2); await Idle(form);
            ConfigureSource(form, 2, 0, 1, false, 0, FilterOperator.IsNotEmpty, "unused-third", "");
            IncludeSource(form, 2, false);
            DataGridView sources = Named<DataGridView>(form, "FillSources");
            Check(sources.RowCount == 3 && sources.Columns.Contains("FillSourceKeyColumn") && sources.Columns.Contains("FillSourceValueColumn"), "three independent source rows include physical key/value summaries");
            SelectSource(form, 0);
            Check(Named<ComboBox>(form, "FillSourceKey").SelectedIndex == 1 && Named<ComboBox>(form, "FillSourceValue").SelectedIndex == 2 && Named<CheckBox>(form, "FillFilterEnabled").Checked && Named<TextBox>(form, "FillFilterValue").Text == "yes", "first source mappings and filter survive switching to other rows");
            Check(Convert.ToString(sources.Rows[0].Cells["FillSourceKeyColumn"].Value, Inv).Contains("B") && Convert.ToString(sources.Rows[0].Cells["FillSourceValueColumn"].Value, Inv).Contains("C"), "source summaries follow actual B/C selection");
            SelectSource(form, 1);
            Check(Named<ComboBox>(form, "FillSourceKey").SelectedIndex == 2 && Named<ComboBox>(form, "FillSourceValue").SelectedIndex == 0 && Named<ComboBox>(form, "FillFilterOperator").SelectedIndex == (int)FilterOperator.Between && Named<TextBox>(form, "FillFilterValue2").Text == "20", "second sheet retains its distinct C/A mapping and both numeric filter bounds");
            Named<NumericUpDown>(form, "FillSourceHeaderRow").Value = 1; await Idle(form);
            Check(Named<ComboBox>(form, "FillSourceKey").Items[0].ToString().Contains("来源二说明"), "selected source header control really reloads metadata");
            Named<NumericUpDown>(form, "FillSourceHeaderRow").Value = 2; await Idle(form);
            ConfigureSource(form, 1, 2, 0, true, 1, FilterOperator.Between, "10", "20");
            SelectSource(form, 0); ComboBox sourceSheet = Named<ComboBox>(form, "FillSourceSheet");
            sourceSheet.SelectedItem = "第二";
            Check(Named<ComboBox>(form, "FillSourceKey").Items.Count == 3, "source sheet selector changes only the selected row");
            sourceSheet.SelectedItem = "第一";
            ConfigureSource(form, 0, 1, 2, true, 3, FilterOperator.Equal, "yes", "unused-first");
            SelectSource(form, 1);
            Check(Convert.ToString(Named<ComboBox>(form, "FillSourceSheet").SelectedItem, Inv) == "第二" && Named<ComboBox>(form, "FillSourceKey").SelectedIndex == 2 && Named<TextBox>(form, "FillFilterValue2").Text == "20", "same workbook's other source remains independently configured");
            Named<TextBox>(form, "FillOutputHeader").Text = "回填结果";
            string qPath = Path.Combine(data.Root, "q-result.xlsx"); Named<TextBox>(form, "FillOutputPath").Text = qPath;
            Check(!File.Exists(qPath), "choosing output path does not create a result");
            await Preview(form); AssertPlan(form, data, 16, SimpleFillConflict.RequireSameValue, SimpleFillWrite.OnlyEmpty, false, false);
            Check(!File.Exists(qPath) && form.LastOutcome == null, "full preview and 200-row audit do not export implicitly");
            SimpleFillOutcome q = await form.ExportAsync(qPath); await Idle(form);
            Check(q != null && q.Rows == data.TargetRows.Count && form.LastOutcome == q && File.Exists(qPath), "explicit ExportAsync publishes full real workbook and outcome");
            VerifyWorkbook(qPath, data, 16, SimpleFillConflict.RequireSameValue, SimpleFillWrite.OnlyEmpty, false, false);
            Stamp savedQ = new Stamp(qPath);
            await Invalidate(form, delegate { IncludeSource(form, 2, true); }, "including the third source");
            Check(await form.ExportAsync(never) == null && !File.Exists(never), "configuration change cannot export the old plan through the public API");
            await Preview(form);
            Check(form.LastPlan.SourceRows == data.SourceRows + 2 && form.LastPlan.Preview[4].Proposed == "must-not-fill", "checkbox inclusion changes the real engine's full source count and NO candidate");
            await Invalidate(form, delegate { IncludeSource(form, 2, false); }, "excluding the third source again");
            await Preview(form); AssertPlan(form, data, 16, SimpleFillConflict.RequireSameValue, SimpleFillWrite.OnlyEmpty, false, false); savedQ.AssertSame();
            SelectConfig(form);
            await Invalidate(form, delegate { Named<NumericUpDown>(form, "FillOutputColumn").Value = 2; }, "changing physical output to existing B");
            Named<ComboBox>(form, "FillConflict").SelectedIndex = (int)SimpleFillConflict.First;
            Check(!Named<TextBox>(form, "FillOutputHeader").Enabled, "existing physical column keeps its original header");
            await Preview(form); AssertPlan(form, data, 1, SimpleFillConflict.First, SimpleFillWrite.OnlyEmpty, false, false);
            string firstPath = Path.Combine(data.Root, "first-only-empty.xlsx");
            Check(await form.ExportAsync(firstPath) != null, "first candidate plus OnlyEmpty exports"); await Idle(form);
            VerifyWorkbook(firstPath, data, 1, SimpleFillConflict.First, SimpleFillWrite.OnlyEmpty, false, false);
            SelectConfig(form);
            await Invalidate(form, delegate { Named<ComboBox>(form, "FillWrite").SelectedIndex = (int)SimpleFillWrite.Overwrite; }, "switching OnlyEmpty to Overwrite");
            Named<ComboBox>(form, "FillConflict").SelectedIndex = (int)SimpleFillConflict.Last;
            Named<CheckBox>(form, "FillRemoveInvisible").Checked = true; Named<CheckBox>(form, "FillIgnoreInnerWhitespace").Checked = true;
            await Preview(form); AssertPlan(form, data, 1, SimpleFillConflict.Last, SimpleFillWrite.Overwrite, true, true);
            string lastPath = Path.Combine(data.Root, "last-overwrite.xlsx");
            SimpleFillOutcome last = await form.ExportAsync(lastPath); await Idle(form);
            Check(last != null && last.OutputPath == lastPath, "last candidate and explicit overwrite export separately");
            VerifyWorkbook(lastPath, data, 1, SimpleFillConflict.Last, SimpleFillWrite.Overwrite, true, true);
            data.Saved = new Stamp(lastPath); data.SavedOutcome = last;
            SelectConfig(form);
            await Invalidate(form, delegate { Named<CheckBox>(form, "FillTrimEdges").Checked = false; }, "changing edge trimming");
            await Preview(form);
            Check(form.LastPlan.Preview[0].Status == "未找到" && form.LastPlan.Preview[0].Matches == 0, "disabling edge trim preserves edge whitespace even while inner cleanup stays enabled");
            Check(form.LastPlan.Preview[7].Status == "已回填" && form.LastPlan.Preview[7].Proposed == "joined", "inner cleanup still matches the separate I N row through real controls");
            await Invalidate(form, delegate { Named<CheckBox>(form, "FillTrimEdges").Checked = true; Named<CheckBox>(form, "FillIgnoreCase").Checked = false; }, "changing ordinal case comparison");
            await Preview(form); Check(form.LastPlan.Preview[0].Proposed == " first-A ", "case-sensitive lookup no longer accepts the later uppercase A1 source");
            await Invalidate(form, delegate { Named<CheckBox>(form, "FillIgnoreCase").Checked = true; }, "restoring case-insensitive matching");
            await Preview(form);
            SelectConfig(form); SelectSource(form, 1);
            await Invalidate(form, delegate { Named<TextBox>(form, "FillFilterValue2").Text = "19"; }, "editing the selected source's second filter bound");
            await Preview(form); Check(form.LastPlan.Preview[2].Status == "未找到", "Between upper-bound control excludes C3 at exactly 20");
            SelectConfig(form); SelectSource(form, 1);
            await Invalidate(form, delegate { Named<TextBox>(form, "FillFilterValue2").Text = "20"; }, "restoring the independent filter upper bound");
            await Preview(form);
            SelectConfig(form); SelectSource(form, 0);
            await Invalidate(form, delegate { Named<CheckBox>(form, "FillFilterEnabled").Checked = false; }, "disabling the first source filter");
            await Preview(form); Check(form.LastPlan.FilteredRows == 1 && form.LastPlan.Preview[2].Matches == 2, "filter checkbox changes participating rows before matching");
            SelectConfig(form); SelectSource(form, 0);
            await Invalidate(form, delegate { Named<CheckBox>(form, "FillFilterEnabled").Checked = true; }, "restoring source filtering");
            await Preview(form); AssertPlan(form, data, 1, SimpleFillConflict.Last, SimpleFillWrite.Overwrite, true, true);
            Check(Object.ReferenceEquals(form.LastOutcome, last), "new previews retain the last independently saved outcome");
            savedQ.AssertSame(); data.Saved.AssertSame(); data.AssertInputs();
        }
        private static void AssertPlan(SimpleFillForm form, Data data, int output, SimpleFillConflict conflict, SimpleFillWrite write, bool invisible, bool inner)
        {
            SimpleFillPlan plan = form.LastPlan; Check(plan != null, "real engine plan present");
            Check(plan.Rows == data.TargetRows.Count && plan.SourceRows == data.SourceRows && plan.FilteredRows == 2, "full row/source/filter counts are independent of the 200-row preview");
            Check(plan.Preview.Count == 200 && Named<DataGridView>(form, "FillPreviewGrid").Rows.Count == 200, "both model and visible audit are bounded to first 200 rows");
            Check(plan.SourceEmptyValueRows == 1 && plan.SourceEmptyKeyRows == 0 && plan.SourceRiskRows == 0, "empty source value is skipped without inventing risk or keys");
            long filled = 0, kept = 0, missing = 0, empty = 0, conflicts = 0;
            for (int i = 0; i < data.TargetRows.Count; i++)
            {
                string status = ExpectedStatus(i, output, conflict, write, invisible, inner);
                if (status == "已回填") filled++; else if (status == "保留原值") kept++; else if (status == "未找到") missing++; else if (status == "空键") empty++; else if (status == "冲突") conflicts++;
                if (i < 200) Check(plan.Preview[i].RowNumber == i + 3 && plan.Preview[i].Key == data.TargetRows[i][0] && plan.Preview[i].Status == status, "audit retains target physical row, raw key and independently expected status at " + i.ToString(Inv));
            }
            Check(plan.FilledRows == filled && plan.KeptRows == kept && plan.NotFoundRows == missing && plan.EmptyKeyRows == empty && plan.ConflictRows == conflicts && plan.ReviewRows == 0, "all status totals cover the full target rather than only the displayed audit");
            string report = Named<TextBox>(form, "FillReport").Text;
            Check(report.Contains("全部目标行：" + data.TargetRows.Count.ToString(Inv)) && report.Contains("全部来源行：" + data.SourceRows.ToString(Inv)) && report.Contains("200"), "copyable report exposes full totals and preview limit");
        }
        private static async Task CancellationAndFailures(SimpleFillForm form, Data data)
        {
            string cancelledPath = Path.Combine(data.Root, "cancelled.xlsx"); Named<TextBox>(form, "FillOutputPath").Text = cancelledPath;
            string previousCache = CacheOf(form.LastPlan); Task preview = form.PreviewAsync();
            Check(form.IsBusy, "preview enters busy synchronously");
            int beforeSources = Named<DataGridView>(form, "FillSources").Rows.Count;
            Task duplicate = form.PreviewAsync(); Task duplicateSource = form.AddSourceAsync(data.Excluded, "排除", 2);
            Task duplicateTarget = form.LoadTargetAsync(Path.Combine(data.Root, "busy-must-not-load.xlsx"), "", 1);
            Task<SimpleFillOutcome> duplicateExport = form.ExportAsync(cancelledPath);
            Check(duplicate.IsCompleted && duplicateSource.IsCompleted && duplicateTarget.IsCompleted && duplicateExport.IsCompleted && duplicateExport.Result == null, "busy public calls do not queue a second read, preview or export");
            Click(form, "FillCancel"); await preview; await Idle(form);
            Check(form.LastPlan == null && !Directory.Exists(previousCache) && !File.Exists(cancelledPath), "cancelled preview retires old plan/cache and publishes no result");
            Check(Named<DataGridView>(form, "FillSources").Rows.Count == beforeSources && Named<TextBox>(form, "FillTargetFilePath").Text == data.Target, "busy reentry does not mutate target or source configuration");
            Check(Named<Button>(form, "FillPreview").Enabled && Named<TabPage>(form, "FillConfigPage").Enabled && !Named<Button>(form, "FillCancel").Enabled, "cancel safely restores usable controls");
            Check(Object.ReferenceEquals(form.LastOutcome, data.SavedOutcome), "cancel does not forget the previously committed result"); data.Saved.AssertSame();
            await Preview(form); string exportCache = CacheOf(form.LastPlan);
            bool cancellationReached = false;
            form.ConfirmAction = delegate(string message, string title, MessageBoxDefaultButton button)
            {
                Check(form.IsBusy && button == MessageBoxDefaultButton.Button2, "cancel executes at the actual precommit confirmation boundary");
                cancellationReached = true; form.CancelWork(); return DialogResult.Yes;
            };
            Check(await form.ExportAsync(data.Saved.Path) == null && cancellationReached, "cancel before commit releases export without touching the existing destination"); await Idle(form);
            Check(form.LastPlan == null && !Directory.Exists(exportCache), "cancelled export invalidates and releases its preview cache");
            data.Saved.AssertSame();
            await Preview(form);
            int confirmations = 0;
            form.ConfirmAction = delegate(string message, string title, MessageBoxDefaultButton button)
            { confirmations++; Check(button == MessageBoxDefaultButton.Button2 && message.Contains(data.Saved.Path), "existing-result confirmation defaults to No and identifies exact destination"); return DialogResult.No; };
            Check(await form.ExportAsync(data.Saved.Path) == null, "declining overwrite leaves the existing output alone"); await Idle(form);
            Check(confirmations == 1, "one overwrite confirmation for one attempt"); data.Saved.AssertSame();
            form.ConfirmAction = delegate(string message, string title, MessageBoxDefaultButton button)
            { Check(button == MessageBoxDefaultButton.Button2, "failure-path overwrite still defaults to No"); return DialogResult.Yes; };
            if (form.LastPlan == null) await Preview(form);
            string failingCache = CacheOf(form.LastPlan);
            using (FileStream held = new FileStream(data.Saved.Path, FileMode.Open, FileAccess.Read, FileShare.None))
                Check(await form.ExportAsync(data.Saved.Path) == null, "real exclusive file lock prevents replacing an earlier exported result");
            await Idle(form); data.Saved.AssertSame();
            Check(form.LastPlan == null && !Directory.Exists(failingCache), "failed export frees preview state and cache");
            RawError(form, "IOException", null);
            Check(Named<Button>(form, "FillPreview").Enabled && !Named<Button>(form, "FillCancel").Enabled, "file-access failure leaves controls usable");
            string missing = Path.Combine(data.Root, "missing-input.xlsx"); await form.LoadTargetAsync(missing, "目标", 2); await Idle(form);
            Check(Named<ComboBox>(form, "FillTargetSheet").Items.Count == 0 && form.LastPlan == null && !Named<Button>(form, "FillExport").Enabled, "missing target clears stale metadata and export plan");
            RawError(form, "FileNotFoundException", "0x80070002");
            // A deterministic access-denied chain supplements the real sharing violation above; no ACLs are changed.
            Call(form, "ShowError", "synthetic access presentation", new IOException("OuterAccessMarker", new UnauthorizedAccessException("DeniedAccessMarker")));
            RawError(form, "UnauthorizedAccessException", "0x80070005");
            string detail = Named<TextBox>(form, "FillErrorDetail").Text;
            Check(Count(detail, "OuterAccessMarker") == 1 && Count(detail, "DeniedAccessMarker") == 1, "outer and inner raw exception messages are not repeated");
            Check(Object.ReferenceEquals(form.LastOutcome, data.SavedOutcome), "missing/access failures retain the old saved outcome"); data.Saved.AssertSame();
            await form.LoadTargetAsync(data.Target, "目标", 2); await Idle(form); Named<ComboBox>(form, "FillTargetKey").SelectedIndex = 0;
            await Preview(form); Check(Named<TextBox>(form, "FillErrorDetail").Text.Length == 0 && String.IsNullOrEmpty(form.LastError), "successful retry clears stale error details");
            data.AssertInputs();
        }
        private static void RawError(SimpleFillForm form, string type, string code)
        {
            TextBox details = Named<TextBox>(form, "FillErrorDetail"); string text = details.Text;
            Check(details.ReadOnly && details.Multiline && text.Contains(type) && text.Contains("HResult=0x"), "copyable original error preserves actual exception type and HRESULT");
            Check(Count(text, "程序所在路径：") == 1 && Count(text, "原始详情：") == 1, "exactly one raw detail and program-path block");
            if (code != null) Check(text.Contains("HResult=" + code), "original HRESULT survives presentation: " + code);
            Check(!String.IsNullOrEmpty(form.LastError) && text.Contains(form.LastError), "LastError and visible detail describe the same failure");
        }
        private static async Task CloseDuringWork(SimpleFillForm owner, Data data)
        {
            using (SimpleFillForm form = NewWindow(owner))
            {
                await form.LoadTargetAsync(data.Target, "目标", 2); await form.AddSourceAsync(data.Sources, "第一", 2);
                ConfigureSource(form, 0, 1, 2, true, 3, FilterOperator.Equal, "yes", ""); await Preview(form);
                string cache = CacheOf(form.LastPlan); bool closeReached = false;
                form.ConfirmAction = delegate(string message, string title, MessageBoxDefaultButton button)
                {
                    Check(form.IsBusy && button == MessageBoxDefaultButton.Button2, "close executes while the real export awaits precommit confirmation");
                    closeReached = true; form.Close(); return DialogResult.Yes;
                };
                Check(await form.ExportAsync(data.Saved.Path) == null && closeReached, "close during precommit export cancels it");
                await Until(delegate { return (form.IsDisposed || !form.Visible) && !form.IsBusy; }, "close waits for task and cache cleanup");
                Check(form.LastPlan == null && !Directory.Exists(cache), "closing cancels uncommitted output and removes its cache");
                data.Saved.AssertSame();
                Check(!owner.IsDisposed && owner.Visible, "closing secondary fill does not close its owner");
            }
            data.Saved.AssertSame(); data.AssertInputs();
        }
        private static SimpleFillForm NewWindow(Form owner)
        {
            SimpleFillForm form = new SimpleFillForm(); windows.Add(form); form.Opacity = 0; form.ShowInTaskbar = false; form.Show(owner); return form;
        }
        private static void ProbeLayouts(Form owner)
        {
            foreach (float factor in new float[] { 1F, 1.25F, 1.5F, 2F })
            using (SimpleFillForm form = NewWindow(owner))
            {
                Check(form.MinimumSize == new Size(960, 640), "fresh fill window minimum before synthetic scaling");
                form.AutoScaleMode = AutoScaleMode.None;
                List<KeyValuePair<Control, Font>> originals = new List<KeyValuePair<Control, Font>>();
                foreach (Control control in All(form)) originals.Add(new KeyValuePair<Control, Font>(control, control.Font));
                if (factor != 1F)
                {
                    foreach (KeyValuePair<Control, Font> item in originals)
                    {
                        Font font = new Font(item.Value.FontFamily, item.Value.SizeInPoints * factor, item.Value.Style);
                        probeFonts.Add(font); item.Key.Font = font;
                    }
                    form.Scale(new SizeF(factor, factor));
                }
                // Keep each physical viewport fixed while scaling font/layout; this does not change the OS DPI.
                form.MinimumSize = new Size(400, 300);
                foreach (Size size in new Size[] { new Size(960, 640), new Size(1024, 768) })
                {
                    form.Size = size; SelectConfig(form); Settle(form); FixedButtons(form);
                    TabPage config = Named<TabPage>(form, "FillConfigPage");
                    Check(config.AutoScroll, "one configuration page provides scrolling at reduced viewports");
                    config.ScrollControlIntoView(Named<CheckBox>(form, "FillIgnoreInnerWhitespace")); Settle(form);
                    Inside(form, Named<CheckBox>(form, "FillIgnoreInnerWhitespace"), "bottom comparison option reachable by configuration scrolling"); FixedButtons(form);
                    Named<TabControl>(form, "FillTabs").SelectedTab = Named<TabPage>(form, "FillResultPage");
                    Named<TabControl>(form, "FillResultViews").SelectedTab = Named<TabPage>(form, "FillAuditPage"); Settle(form); FixedButtons(form);
                    Inside(form, Named<TextBox>(form, "FillReport"), "full summary remains in result viewport");
                    Inside(form, Named<DataGridView>(form, "FillPreviewGrid"), "audit grid remains in result viewport");
                    Call(form, "ShowError", "layout error", new IOException(new string('错', 1800), new UnauthorizedAccessException("LayoutAccessMarker")));
                    Settle(form); FixedButtons(form); Inside(form, Named<TextBox>(form, "FillErrorDetail"), "long error remains copyable in bounded result view");
                    Console.WriteLine("Fill layout PASS {0}x{1}, synthetic font/layout scale={2}% (not native DPI)", size.Width, size.Height, (int)(factor * 100));
                }
                form.Close();
            }
        }
        private static void FixedButtons(Form form)
        {
            foreach (string name in new string[] { "FillPreview", "FillExport", "FillCancel", "FillClose" }) Inside(form, Named<Button>(form, name), name);
            Inside(form, Named<TextBox>(form, "FillOutputPath"), "output destination");
            Inside(form, Named<Label>(form, "FillStatus"), "operation status");
            Inside(form, Named<ProgressBar>(form, "FillProgress"), "operation progress");
        }
        private static void Inside(Form form, Control control, string reason)
        {
            Rectangle rectangle = form.RectangleToClient(control.RectangleToScreen(control.ClientRectangle)); Rectangle visible = form.ClientRectangle;
            for (Control parent = control.Parent; parent != null && parent != form; parent = parent.Parent)
                visible = Rectangle.Intersect(visible, form.RectangleToClient(parent.RectangleToScreen(parent.ClientRectangle)));
            Check(control.Visible && rectangle.Width > 0 && rectangle.Height > 0 && visible.Contains(rectangle), reason + " is completely inside parent viewports: " + rectangle + " available=" + visible);
        }
        private static void Settle(Form form) { form.PerformLayout(); Application.DoEvents(); form.PerformLayout(); }
        private static IEnumerable<Control> All(Control root)
        { yield return root; foreach (Control child in root.Controls) foreach (Control nested in All(child)) yield return nested; }
        private static int Count(string text, string value)
        { int count = 0, next = 0; while ((next = text.IndexOf(value, next, StringComparison.Ordinal)) >= 0) { count++; next += value.Length; } return count; }

        private sealed class Data
        {
            internal string Root, Target, Sources, Excluded;
            internal readonly string[] Headers = { "编号", "已有", "备注", "回填状态" };
            internal readonly List<string[]> TargetRows = new List<string[]>();
            internal readonly List<Stamp> Inputs = new List<Stamp>();
            internal long SourceRows;
            internal Stamp Saved;
            internal SimpleFillOutcome SavedOutcome;
            internal void AssertInputs() { foreach (Stamp input in Inputs) input.AssertSame(); }
        }
        private sealed class Stamp
        {
            internal readonly string Path;
            private readonly string hash;
            private readonly DateTime modified;
            internal Stamp(string path) { Path = path; hash = Hash(path); modified = File.GetLastWriteTimeUtc(path); }
            internal void AssertSame()
            {
                Check(File.Exists(Path) && Hash(Path) == hash, "SHA256 unchanged: " + System.IO.Path.GetFileName(Path));
                Check(File.GetLastWriteTimeUtc(Path) == modified, "mtime unchanged: " + System.IO.Path.GetFileName(Path));
            }
        }
        private static string Hash(string path)
        { using (SHA256 sha = SHA256.Create()) using (Stream stream = File.OpenRead(path)) return BitConverter.ToString(sha.ComputeHash(stream)); }
        private static Data MakeData(string root)
        {
            Data data = new Data { Root = root, Target = Path.Combine(root, "target.xlsx"), Sources = Path.Combine(root, "two-sheets.xlsx"), Excluded = Path.Combine(root, "unchecked.xlsx") };
            string[] keys = { " a1 ", "B2", "C3", "D4", "NO", "", "cl​ean", "I N", "00123", "DUP", "TEXT", "LONG" };
            for (int i = 0; i < keys.Length; i++) data.TargetRows.Add(new string[] { keys[i], i == 1 ? "旧B" : i == 3 ? " \t " : i == 4 ? "保持" : i == 5 ? "空键原值" : "", "备注-" + i.ToString(Inv), "原状态-" + i.ToString(Inv) });
            List<string[]> first = new List<string[]> {
                new[] { "1", "a1", " first-A ", "yes" }, new[] { "2", "B2", "new-B-first", "yes" }, new[] { "3", "C3", "filtered-C", "no" },
                new[] { "4", "D4", "new-D", "yes" }, new[] { "5", "clean", "cleaned", "yes" }, new[] { "6", "IN", "joined", "yes" },
                new[] { "7", "00123", "leading", "yes" }, new[] { "8", "DUP", "repeat", "yes" }, new[] { "9", "DUP", "repeat", "yes" },
                new[] { "10", "TEXT", "=1+2", "yes" }, new[] { "11", "LONG", "12345678901234567890", "yes" }, new[] { "12", "NO", "", "yes" }
            };
            for (int i = 0; i < 199; i++)
            {
                string suffix = i.ToString(Inv), key = "TAIL-" + suffix;
                data.TargetRows.Add(new string[] { key, "", "尾备注-" + suffix, "尾状态-" + suffix });
                first.Add(new string[] { suffix, key, "tail-value-" + suffix, "yes" });
            }
            List<string[]> second = new List<string[]> { new[] { "last-A", "12", "A1" }, new[] { "from-C", "20", "C3" }, new[] { "new-B-last", "10", "B2" }, new[] { "filtered-NO", "30", "NO" } };
            WriteBook(data.Target, new string[] { "备用", "目标" }, new string[] { "备用说明", "目标说明" }, new string[][] { new[] { "其他键", "其他值" }, data.Headers }, new List<string[]>[] { new List<string[]> { new[] { "UNUSED", "不得导出" } }, data.TargetRows });
            WriteBook(data.Sources, new string[] { "第一", "第二" }, new string[] { "来源一说明", "来源二说明" }, new string[][] { new[] { "序", "键", "值", "标志" }, new[] { "取值", "数值条件", "键" } }, new List<string[]>[] { first, second });
            WriteBook(data.Excluded, new string[] { "排除" }, new string[] { "排除说明" }, new string[][] { new[] { "键", "值" } }, new List<string[]>[] { new List<string[]> { new[] { "a1", "excluded-A" }, new[] { "NO", "must-not-fill" } } });
            data.SourceRows = first.Count + second.Count;
            data.Inputs.Add(new Stamp(data.Target)); data.Inputs.Add(new Stamp(data.Sources)); data.Inputs.Add(new Stamp(data.Excluded)); return data;
        }
        private static string ExpectedStatus(int index, int output, SimpleFillConflict conflict, SimpleFillWrite write, bool invisible, bool inner)
        {
            if (index == 5) return "空键";
            if (index == 4 || (index == 6 && !invisible) || (index == 7 && !inner)) return "未找到";
            if ((index == 0 || index == 1) && conflict == SimpleFillConflict.RequireSameValue) return "冲突";
            if (output == 1 && index == 1 && write == SimpleFillWrite.OnlyEmpty) return "保留原值";
            return "已回填";
        }
        private static string Candidate(int index, SimpleFillConflict conflict)
        {
            if (index == 0) return conflict == SimpleFillConflict.Last ? "last-A" : " first-A ";
            if (index == 1) return conflict == SimpleFillConflict.Last ? "new-B-last" : "new-B-first";
            string[] values = { "from-C", "new-D", "", "", "cleaned", "joined", "leading", "repeat", "=1+2", "12345678901234567890" };
            return index < 12 ? values[index - 2] : "tail-value-" + (index - 12).ToString(Inv);
        }
        private static void VerifyWorkbook(string path, Data data, int output, SimpleFillConflict conflict, SimpleFillWrite write, bool invisible, bool inner)
        {
            using (FileStream stream = File.OpenRead(path))
            using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                XmlDocument book = LoadPart(zip, "xl/workbook.xml"); XmlNamespaceManager bm = Namespaces(book);
                XmlNodeList sheets = book.SelectNodes("/m:workbook/m:sheets/m:sheet", bm);
                Check(sheets.Count == 1 && ((XmlElement)sheets[0]).GetAttribute("name") == "结果", "output has exactly one values sheet named 结果");
                string id = ((XmlElement)sheets[0]).GetAttribute("id", RelNs); XmlDocument relations = LoadPart(zip, "xl/_rels/workbook.xml.rels");
                string part = null;
                foreach (XmlElement relation in relations.DocumentElement.ChildNodes)
                    if (relation.GetAttribute("Id") == id)
                    {
                        Check(relation.GetAttribute("TargetMode") != "External", "output worksheet is an internal part");
                        part = new Uri(new Uri("http://fixture/xl/workbook.xml"), relation.GetAttribute("Target")).AbsolutePath.TrimStart('/');
                    }
                Check(part != null, "workbook relationship resolves actual output worksheet");
                List<string> shared = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null)
                {
                    XmlDocument strings = LoadPart(zip, "xl/sharedStrings.xml"); XmlNamespaceManager sm = Namespaces(strings);
                    foreach (XmlNode item in strings.SelectNodes("/m:sst/m:si", sm)) shared.Add(TextNodes(item, sm));
                }
                XmlDocument sheet = LoadPart(zip, part); XmlNamespaceManager manager = Namespaces(sheet);
                XmlNodeList rows = sheet.SelectNodes("/m:worksheet/m:sheetData/m:row", manager);
                Check(rows.Count == data.TargetRows.Count + 1, "independent XML sees every data row, including beyond preview cap");
                int columns = Math.Max(data.Headers.Length, output + 1) + 1;
                string[] headers = new string[columns];
                for (int r = 0; r < rows.Count; r++)
                {
                    XmlElement row = (XmlElement)rows[r]; Check(row.GetAttribute("r") == (r + 1).ToString(Inv), "output preserves target order with one exported header row");
                    Dictionary<int, XmlElement> cells = new Dictionary<int, XmlElement>();
                    foreach (XmlElement cell in row.SelectNodes("m:c", manager))
                    {
                        int c = Column(cell.GetAttribute("r"), r + 1);
                        Check(c >= 0 && c < columns && !cells.ContainsKey(c), "output cell has one valid physical address");
                        Check(cell.SelectSingleNode("m:f", manager) == null, "values-only output contains no executable formula"); cells.Add(c, cell);
                    }
                    for (int c = 0; c < columns; c++)
                    {
                        XmlElement cell; cells.TryGetValue(c, out cell); string actual = ReadCell(cell, shared, manager);
                        if (r == 0)
                        {
                            headers[c] = actual;
                            if (c < data.Headers.Length) Check(actual == data.Headers[c], "original header preserved at physical column " + c.ToString(Inv));
                            else if (c == output) Check(actual == "回填结果", "new Q header uses the actual output-header control");
                            else if (c < columns - 1) Check(actual == "", "intervening expanded columns have empty headers");
                            continue;
                        }
                        int index = r - 1; string status = ExpectedStatus(index, output, conflict, write, invisible, inner);
                        string expected = c < data.Headers.Length ? data.TargetRows[index][c] : "";
                        if (c == output && status == "已回填") expected = Candidate(index, conflict);
                        if (c == columns - 1) expected = status;
                        Check(actual == expected, "independent output cell " + Address(c, r + 1) + " matches original value / selected candidate / status");
                        if (expected.Length > 0)
                            Check(cell != null && (cell.GetAttribute("t") == "inlineStr" || cell.GetAttribute("t") == "s" || cell.GetAttribute("t") == "str"), "text fixtures, leading zeros, long digits and formula-like text remain string cells");
                    }
                }
                string statusHeader = headers[columns - 1]; Check(statusHeader.StartsWith("回填状态", StringComparison.Ordinal), "one status column appended after physical result columns");
                for (int c = 0; c < columns - 1; c++) Check(headers[c] != statusHeader, "appended status header is unique even when input already has 回填状态");
            }
        }
        private static XmlDocument LoadPart(ZipArchive zip, string part)
        {
            ZipArchiveEntry entry = zip.GetEntry(part); Check(entry != null, "required output part exists: " + part);
            XmlDocument document = new XmlDocument(); document.XmlResolver = null;
            using (Stream stream = entry.Open())
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) document.Load(reader);
            return document;
        }
        private static XmlNamespaceManager Namespaces(XmlDocument document)
        { XmlNamespaceManager manager = new XmlNamespaceManager(document.NameTable); manager.AddNamespace("m", Ns); return manager; }
        private static string TextNodes(XmlNode element, XmlNamespaceManager manager)
        { StringBuilder text = new StringBuilder(); foreach (XmlNode node in element.SelectNodes(".//m:t", manager)) text.Append(node.InnerText); return text.ToString(); }
        private static string ReadCell(XmlElement cell, List<string> shared, XmlNamespaceManager manager)
        {
            if (cell == null) return ""; string type = cell.GetAttribute("t");
            if (type == "inlineStr") return TextNodes(cell, manager);
            XmlNode value = cell.SelectSingleNode("m:v", manager); string raw = value == null ? "" : value.InnerText;
            if (type == "s") { int index = Int32.Parse(raw, Inv); Check(index >= 0 && index < shared.Count, "shared string index in range"); return shared[index]; }
            return raw;
        }
        private static int Column(string address, int row)
        {
            int index = 0, n = 0;
            while (n < address.Length && address[n] >= 'A' && address[n] <= 'Z') { index = index * 26 + address[n] - 'A' + 1; n++; }
            Check(n > 0 && address.Substring(n) == row.ToString(Inv), "cell address row agrees with its physical row"); return index - 1;
        }
        private static string Address(int column, int row)
        {
            string letters = ""; int c = column + 1;
            while (c > 0) { c--; letters = ((char)('A' + c % 26)).ToString() + letters; c /= 26; }
            return letters + row.ToString(Inv);
        }
        private static string Xml(string text)
        { return (text ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;").Replace("\t", "&#9;").Replace("\r", "&#13;").Replace("\n", "&#10;"); }
        private static string Row(int row, string[] values)
        {
            StringBuilder text = new StringBuilder(); text.Append("<row r=\"").Append(row.ToString(Inv)).Append("\">");
            for (int c = 0; c < values.Length; c++) text.Append("<c r=\"").Append(Address(c, row)).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(Xml(values[c])).Append("</t></is></c>");
            return text.Append("</row>").ToString();
        }
        private static void WriteText(ZipArchive zip, string path, string text)
        { using (Stream stream = zip.CreateEntry(path).Open()) using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(text); }
        private static void WriteBook(string path, string[] names, string[] notices, string[][] headers, List<string[]>[] sheets)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                StringBuilder types = new StringBuilder("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
                StringBuilder book = new StringBuilder("<workbook xmlns=\"" + Ns + "\" xmlns:r=\"" + RelNs + "\"><sheets>");
                StringBuilder relations = new StringBuilder("<Relationships xmlns=\"" + PackageNs + "\">");
                for (int i = 0; i < names.Length; i++)
                {
                    string id = (i + 1).ToString(Inv), part = "xl/worksheets/sheet" + id + ".xml";
                    types.Append("<Override PartName=\"/").Append(part).Append("\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    book.Append("<sheet name=\"").Append(Xml(names[i])).Append("\" sheetId=\"").Append(id).Append("\" r:id=\"s").Append(id).Append("\"/>");
                    relations.Append("<Relationship Id=\"s").Append(id).Append("\" Type=\"").Append(RelNs).Append("/worksheet\" Target=\"worksheets/sheet").Append(id).Append(".xml\"/>");
                    StringBuilder sheet = new StringBuilder("<worksheet xmlns=\"" + Ns + "\"><sheetData>");
                    sheet.Append(Row(1, new string[] { notices[i] })).Append(Row(2, headers[i]));
                    for (int r = 0; r < sheets[i].Count; r++) sheet.Append(Row(r + 3, sheets[i][r]));
                    WriteText(zip, part, sheet.Append("</sheetData></worksheet>").ToString());
                }
                WriteText(zip, "[Content_Types].xml", types.Append("</Types>").ToString());
                WriteText(zip, "xl/workbook.xml", book.Append("</sheets></workbook>").ToString());
                WriteText(zip, "xl/_rels/workbook.xml.rels", relations.Append("</Relationships>").ToString());
                WriteText(zip, "_rels/.rels", "<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"root\" Type=\"" + RelNs + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            }
        }
    }
}

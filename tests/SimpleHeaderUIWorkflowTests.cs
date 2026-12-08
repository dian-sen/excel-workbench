using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Opt-in real source-header UI/IO tests. Native responses are limited to this STA thread's owned confirmation window.</summary>
    public static class SimpleHeaderUIWorkflowTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static int checks, ioTicks, previewTicks, saveTicks, refreshTicks;
        private static bool measuring;

        private static void Check(bool condition, string message)
        {
            checks++;
            if (!condition) throw new InvalidOperationException("SimpleHeaderUIWorkflowTests: " + message);
        }
        private static T Named<T>(Control root, string name) where T : Control
        {
            Control[] found = root.Controls.Find(name, true);
            if (found.Length != 1) throw new InvalidOperationException("Missing or duplicate UI control: " + name);
            return (T)found[0];
        }
        private static T Field<T>(object owner, string name)
        {
            FieldInfo field = owner.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic);
            if (field == null) throw new InvalidOperationException("Missing UI field: " + name);
            return (T)field.GetValue(owner);
        }
        private static object Call(SimpleForm form, string name, params object[] arguments)
        {
            MethodInfo method = typeof(SimpleForm).GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic);
            if (method == null) throw new InvalidOperationException("Missing UI method: " + name);
            try { return method.Invoke(form, arguments); }
            catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }
        private static void Click(Control root, string name)
        {
            Button button = Named<Button>(root, name);
            Check(button.Enabled, name + " is enabled for the real Click event");
            // Invoke only the actual control's event, never a replacement workflow or a stub.
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, new object[] { EventArgs.Empty });
        }
        private static async Task Idle(SimpleForm form)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (form.IsBusy && clock.ElapsedMilliseconds < 60000) await Task.Delay(10);
            Check(!form.IsBusy, "source operation reaches idle while the STA message loop keeps running");
        }

        public static void Run()
        {
            checks = ioTicks = previewTicks = saveTicks = refreshTicks = 0; measuring = false;
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "Run requires an STA caller");
            string directory = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "ExcelWorkbench-HeaderUI-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(directory);
            Exception failure = null; bool safeToRemove = false;
            Application.EnableVisualStyles();
            using (SimpleForm form = new SimpleForm())
            using (System.Windows.Forms.Timer heartbeat = new System.Windows.Forms.Timer())
            {
                form.ShowInTaskbar = false; form.Opacity = 0;
                heartbeat.Interval = 10;
                heartbeat.Tick += delegate
                {
                    if (!measuring || !form.IsBusy || !Native.IsWindowEnabled(form.Handle)) return;
                    foreach (Form open in Application.OpenForms) if (open != form && open.Modal) return;
                    string stage = Named<Label>(form, "WorkStatus").Text;
                    if (stage.StartsWith("正在检查表头修改范围", StringComparison.Ordinal)) { previewTicks++; ioTicks++; }
                    else if (stage.StartsWith("正在备份并保存源表头", StringComparison.Ordinal)) { saveTicks++; ioTicks++; }
                    else if (stage.StartsWith("源表头已保存，正在刷新", StringComparison.Ordinal)) { refreshTicks++; ioTicks++; }
                };
                form.Shown += async delegate
                {
                    heartbeat.Start();
                    try
                    {
                        DialogContract(form, directory);
                        ComparisonContract();
                        await EditCancelAndRefresh(form, directory);
                        await InsertFirstDataRow(form, directory);
                        await DeleteTail(form, directory);
                        await ResponsiveAndCancelled(form, directory);
                        Console.WriteLine("SimpleHeaderUIWorkflowTests PASS assertions=" + checks + "; real owned editor/Yes-No confirmation, raw names, changed insert position, first-row retention, source/backup bytes, same-file target-reference-merge refresh, tail deletion and cancellation; nonmodalIOHeartbeat=" + ioTicks + " (preview=" + previewTicks + ", save=" + saveTicks + ", refresh=" + refreshTicks + "). Not manual visual/DPI/latency acceptance.");
                    }
                    catch (Exception ex) { failure = ex; }
                    // C#5: await is deliberately outside catch/finally.
                    try { Call(form, "CancelAll"); await Idle(form); }
                    catch (Exception ex) { if (failure == null) failure = ex; }
                    heartbeat.Stop(); measuring = false; safeToRemove = !form.IsBusy;
                    if (safeToRemove) form.Close(); else { form.Dispose(); Application.ExitThread(); }
                };
                Application.Run(form);
            }
            // Remove only the exact unique test-owned directory, and never while source work is still running.
            if (safeToRemove && string.Equals(directory, Path.GetFullPath(directory), StringComparison.OrdinalIgnoreCase) &&
                Path.GetFileName(directory).StartsWith("ExcelWorkbench-HeaderUI-", StringComparison.Ordinal))
            {
                try { Directory.Delete(directory, true); }
                catch (IOException) { Console.WriteLine("Header UI fixture retained: " + directory); }
                catch (UnauthorizedAccessException) { Console.WriteLine("Header UI fixture retained: " + directory); }
            }
            else Console.WriteLine("Header UI fixture retained because IO did not reach idle: " + directory);
            if (failure != null) throw failure;
        }

        private static void DialogContract(SimpleForm owner, string directory)
        {
            SimpleSheet selected = new SimpleSheet { FilePath = Path.Combine(directory, "dialog.xlsx"), SheetName = "主表", HeaderRow = 3,
                Headers = new List<string>(new string[] { " 编 号\u200B ", "", "姓名", "姓名" }) };
            using (SimpleHeaderDialog dialog = new SimpleHeaderDialog(selected, false))
            {
                dialog.CreateControl(); dialog.PerformLayout();
                DataGridView grid = Named<DataGridView>(dialog, "HeaderColumns");
                Check(grid.Rows.Count == 4 && grid.Columns["HeaderImportedName"].ReadOnly && !grid.Columns["HeaderEditedName"].ReadOnly, "raw imported names are displayed beside editable names");
                Check(Convert.ToString(grid.Rows[0].Cells[1].Value, CultureInfo.InvariantCulture) == selected.Headers[0], "imported whitespace/zero-width characters remain raw");
                Check(dialog.Headers[1] == "" && dialog.Headers[2] == dialog.Headers[3], "middle blanks and duplicate names remain editable, not silently normalized");
                Check(!Named<CheckBox>(dialog, "HeaderDeleteTrailingColumns").Checked, "destructive deletion is opt-in by default");
                Named<RadioButton>(dialog, "HeaderInsertRow").Checked = true;
                Named<NumericUpDown>(dialog, "HeaderInsertRowNumber").Value = 2;
                Check(dialog.InsertHeader && dialog.HeaderRow == 2 && Named<NumericUpDown>(dialog, "HeaderInsertRowNumber").Enabled, "insert mode enables a freely chosen row");
                Check(dialog.AutoScaleMode == AutoScaleMode.Dpi && dialog.AutoScaleDimensions.Width > 0, "header dialog declares a DPI scaling baseline");
                Named<CheckBox>(dialog, "HeaderDeleteTrailingColumns").Checked = true;
                Check(dialog.DeleteTrailingBlankColumns, "combined deletion option is exposed");
            }
            selected.FilePath = Path.Combine(directory, "dialog.xls");
            using (SimpleHeaderDialog dialog = new SimpleHeaderDialog(selected, true))
            {
                Check(dialog.DeleteTrailingBlankColumns && !dialog.InsertHeader, "delete-only mode fixes the requested operation");
                Check(Named<DataGridView>(dialog, "HeaderColumns").ReadOnly && !Named<Button>(dialog, "HeaderAddColumn").Enabled, "delete-only mode cannot accidentally edit or append names");
                Check(!Named<RadioButton>(dialog, "HeaderEditExisting").Enabled && !Named<RadioButton>(dialog, "HeaderInsertRow").Enabled, "delete-only mode cannot insert a row");
                Check(Named<NumericUpDown>(dialog, "HeaderInsertRowNumber").Maximum == 65536, "XLS insertion is bounded by the format's physical row limit");
            }
            Console.WriteLine("SimpleHeaderUIWorkflowTests dialog-contract PASS");
        }
        private static void ComparisonContract()
        {
            string[] expected = { " 编 号\u200B ", "姓名\uFEFF", "", "姓名" };
            Check(SimpleUi.CompareHeaders(expected, new string[] { "编号", "姓 名", "", "姓名" }) == "", "merge comparison removes invisible/whitespace characters without changing physical order");
            Check(SimpleUi.CompareHeaders(new string[] { "ABC" }, new string[] { "abc" }).Length > 0, "merge header comparison preserves visible case");
            Check(SimpleUi.CompareHeaders(new string[] { "A", "B" }, new string[] { "B", "A" }).Length > 0, "merge comparison preserves column order");
            Check(SimpleUi.CompareHeaders(new string[] { "A", "" }, new string[] { "A" }).Length > 0, "merge comparison preserves physical column count");
            Check(SimpleUi.CompareHeaders(new string[] { "A\u200D" }, new string[] { "A" }).Length > 0, "semantic ZWJ is not over-cleaned");
        }
        private static async Task Import(SimpleForm form, string path, int mergeCopies)
        {
            Named<TabControl>(form, "SimpleTabs").SelectedIndex = 0;
            Field<List<SimpleMergeEntry>>(form, "mergeEntries").Clear(); Call(form, "RenderMergeGrid", new object[] { null });
            foreach (SimpleLookupPicker picker in new SimpleLookupPicker[] { Field<SimpleLookupPicker>(form, "target"), Field<SimpleLookupPicker>(form, "reference") })
            {
                picker.Updating = true;
                try { picker.HeaderRow.Value = 1; picker.Column.SelectedIndex = -1; }
                finally { picker.Updating = false; }
            }
            await form.LoadLookupFileAsync(true, path); await form.LoadLookupFileAsync(false, path);
            string[] paths = new string[mergeCopies]; for (int i = 0; i < paths.Length; i++) paths[i] = path;
            if (paths.Length > 0) await form.LoadMergeFilesAsync(paths);
            Check(form.LastError.Length == 0 && Field<SimpleLookupPicker>(form, "target").Selected != null && Field<SimpleLookupPicker>(form, "reference").Selected != null, "real WorkbookIO populated both lookup imports");
        }
        private static void SetNames(SimpleHeaderDialog dialog, string[] names)
        {
            DataGridView grid = Named<DataGridView>(dialog, "HeaderColumns");
            while (grid.Rows.Count < names.Length) { Named<Button>(dialog, "HeaderAddColumn").PerformClick(); grid.EndEdit(); }
            Check(grid.Rows.Count == names.Length, "dialog preserves the requested physical width");
            for (int i = 0; i < names.Length; i++) grid.Rows[i].Cells[2].Value = names[i];
            // Leave a real TextBox edit pending: production Apply must commit it with EndEdit().
            grid.CurrentCell = grid.Rows[0].Cells[2];
            Check(grid.BeginEdit(true), "editable header enters native DataGridView editing");
            TextBox editor = grid.EditingControl as TextBox;
            Check(editor != null, "native cell editor is available"); editor.Text = names[0];
        }
        private static async Task<ModalDriver> Edit(SimpleForm form, string button, string path, byte[] original,
            Action<SimpleHeaderDialog> configure, bool confirm, bool cancelEditor, bool cancelPreview)
        {
            ModalDriver driver = new ModalDriver(form, path, original, configure, confirm, cancelEditor, cancelPreview);
            try
            {
                driver.Start(); Click(form, button); await Idle(form);
                driver.ThrowIfFailed(); Check(driver.EditorCount == 1, "actual header entry opened exactly one owned editor");
                Check(Named<TabControl>(form, "SimpleTabs").Enabled && !Named<Button>(form, "CancelSimple").Enabled, "controls recover after the header operation");
                return driver;
            }
            finally { driver.Dispose(); }
        }
        private static string Backup(SimpleForm form, byte[] original)
        {
            string text = Named<Label>(form, "WorkStatus").Text; string marker = "备份：";
            int start = text.IndexOf(marker, StringComparison.Ordinal);
            Check(start >= 0, "successful source edit visibly reports the backup path");
            string path = text.Substring(start + marker.Length).Split(new char[] { '\r', '\n' })[0];
            Check(File.Exists(path) && Equal(original, File.ReadAllBytes(path)), "reported backup is byte-for-byte the pre-edit source");
            return path;
        }
        private static void Refreshed(SimpleForm form, int headerRow, string[] names, int targetColumn, int referenceColumn)
        {
            SimpleLookupPicker target = Field<SimpleLookupPicker>(form, "target"), reference = Field<SimpleLookupPicker>(form, "reference");
            Check((int)target.HeaderRow.Value == headerRow && (int)reference.HeaderRow.Value == headerRow, "both lookup header-row selections refresh after source editing");
            Check(NamesEqual(target.Selected.Headers, names) && NamesEqual(reference.Selected.Headers, names), "both lookup imports show exact newly saved raw names");
            Check(target.Column.SelectedIndex == targetColumn && reference.Column.SelectedIndex == referenceColumn, "physical comparison-column choices survive refresh");
            foreach (SimpleMergeEntry entry in Field<List<SimpleMergeEntry>>(form, "mergeEntries"))
                if (entry.SheetName == "主表" && string.Equals(entry.FilePath, target.FilePath, StringComparison.OrdinalIgnoreCase))
                    Check(entry.HeaderRow == headerRow && entry.Error.Length == 0 && NamesEqual(entry.Selected.Headers, names), "each same-file/same-sheet merge entry refreshes");
        }
        private static async Task EditCancelAndRefresh(SimpleForm form, string directory)
        {
            string path = Path.Combine(directory, "source.xlsx"), cleanPath = Path.Combine(directory, "clean.xlsx");
            string[] old = { "编 号\u200B", "姓名\uFEFF", "", "备注" };
            Xlsx(path, new string[] { "主表", "其他表" }, new string[] { Row(1, old) + Row(2, "A1", "张三", "空列数据", "附注") + Row(3, "A2", "李四", "", "保留"), Row(1, "其他编号", "其他姓名") + Row(2, "O1", "另一表") });
            Xlsx(cleanPath, new string[] { "主表" }, new string[] { Row(1, "编号", "姓名", "", "备注") + Row(2, "C1", "王五", "", "来源") });
            await Import(form, path, 2); await form.LoadMergeFilesAsync(new string[] { cleanPath });
            DataGridView merge = Named<DataGridView>(form, "MergeFiles");
            Check(Convert.ToString(merge.Rows[2].Cells[4].Value, CultureInfo.InvariantCulture).StartsWith("通过", StringComparison.Ordinal), "cleaned-but-not-raw-equal imported headers visibly pass");
            Check(Named<Label>(form, "MergeHeaderComparison").Text.StartsWith("清洗后表头检查通过", StringComparison.Ordinal), "overall cleaned header pass is user-visible");
            SimpleLookupPicker target = Field<SimpleLookupPicker>(form, "target"), reference = Field<SimpleLookupPicker>(form, "reference");
            target.Column.SelectedIndex = 1; reference.Column.SelectedIndex = 3;
            List<SimpleMergeEntry> entries = Field<List<SimpleMergeEntry>>(form, "mergeEntries");
            SimpleMergeEntry other = new SimpleMergeEntry { FilePath = path, Metadata = entries[0].Metadata, SheetName = "其他表", HeaderRow = 1 };
            entries.Add(other); Call(form, "RenderMergeGrid", entries[0]);
            Check(Named<Label>(form, "MergeHeaderComparison").Text.StartsWith("清洗后表头检查失败", StringComparison.Ordinal), "visible mismatch makes the overall merge check fail");
            string[] names = { " 编 号\u200B ", " 姓名\uFEFF ", "", "备注" };
            byte[] original = File.ReadAllBytes(path); int files = Directory.GetFiles(directory).Length;
            ModalDriver cancelled = await Edit(form, "TargetEditHeaders", path, original, delegate(SimpleHeaderDialog d) { SetNames(d, names); }, false, true, false);
            Check(cancelled.ConfirmationCount == 0 && Equal(original, File.ReadAllBytes(path)) && Directory.GetFiles(directory).Length == files, "cancelling the editor writes no source or backup");
            Refreshed(form, 1, old, 1, 3);
            ModalDriver rejected = await Edit(form, "ReferenceEditHeaders", path, original, delegate(SimpleHeaderDialog d) { SetNames(d, names); }, false, false, false);
            Check(rejected.ConfirmationCount == 1 && rejected.DefaultWasNo && Equal(original, File.ReadAllBytes(path)) && Directory.GetFiles(directory).Length == files, "No at the real default-No confirmation leaves source and selections intact");
            Refreshed(form, 1, old, 1, 3);
            ModalDriver accepted = await Edit(form, "TargetEditHeaders", path, original, delegate(SimpleHeaderDialog d) { SetNames(d, names); }, true, false, false);
            Check(accepted.ConfirmationCount == 1 && accepted.DefaultWasNo, "rename was explicitly confirmed on the owned native dialog");
            Backup(form, original); Refreshed(form, 1, names, 1, 3);
            Check(Cell(path, 1, "A1") == names[0] && Cell(path, 1, "B1") == names[1] && Cell(path, 1, "C2") == "空列数据", "rename preserves raw names and the blank-middle-column data");
            Check(other.HeaderRow == 1 && other.Selected.Headers[0] == "其他编号" && Cell(path, 2, "A2") == "O1", "other-sheet imports retain their selected row and contents");
            byte[] beforeInsert = File.ReadAllBytes(path);
            string[] inserted = { "新 编号\u200B", "姓名", "", "备注" };
            ModalDriver insertion = await Edit(form, "TargetEditHeaders", path, beforeInsert, delegate(SimpleHeaderDialog d)
            {
                Named<RadioButton>(d, "HeaderInsertRow").Checked = true; Named<NumericUpDown>(d, "HeaderInsertRowNumber").Value = 2; SetNames(d, inserted);
            }, true, false, false);
            Check(insertion.ConfirmationText.Contains("第 2 行") && insertion.ConfirmationText.Contains("下移"), "confirmation describes the changed insertion position and shifted rows");
            Backup(form, beforeInsert); Refreshed(form, 2, inserted, 1, 3);
            Check(Cell(path, 1, "A1") == names[0] && Cell(path, 1, "A2") == inserted[0] && Cell(path, 1, "A3") == "A1" && Cell(path, 1, "A4") == "A2", "changing insert row preserves original first row and shifts all following data exactly once");
            Check(other.HeaderRow == 1 && other.Selected.Headers[0] == "其他编号", "other sheet is not moved to the inserted sheet's new header row");
            Console.WriteLine("SimpleHeaderUIWorkflowTests cancel-rename-changed-row-refresh PASS");
        }
        private static async Task InsertFirstDataRow(SimpleForm form, string directory)
        {
            string path = Path.Combine(directory, "no-header.xlsx");
            Xlsx(path, new string[] { "主表" }, new string[] { Row(1, "原第一行", "第一项") + Row(2, "原第二行", "第二项") });
            await Import(form, path, 2); byte[] original = File.ReadAllBytes(path); string[] names = { "编号", "说明" };
            await Edit(form, "TargetEditHeaders", path, original, delegate(SimpleHeaderDialog d) { Named<RadioButton>(d, "HeaderInsertRow").Checked = true; SetNames(d, names); }, true, false, false);
            Backup(form, original); Refreshed(form, 1, names, 0, 0);
            Check(Cell(path, 1, "A1") == "编号" && Cell(path, 1, "A2") == "原第一行" && Cell(path, 1, "A3") == "原第二行", "inserting at row 1 retains the formerly imported first data row");
        }
        private static async Task DeleteTail(SimpleForm form, string directory)
        {
            string path = Path.Combine(directory, "tail.xlsx"); string[] names = { "编号", "姓名", "", "备注" };
            Xlsx(path, new string[] { "主表" }, new string[] { Row(1, names) + Row(2, "A1", "张三", "中间空列保留", "附注", "", "后续列危险数据") });
            await Import(form, path, 2); byte[] original = File.ReadAllBytes(path); int files = Directory.GetFiles(directory).Length;
            ModalDriver rejected = await Edit(form, "TargetDeleteTrailingColumns", path, original, null, false, false, false);
            Check(rejected.ConfirmationText.Contains("E 至 F 列") && rejected.ConfirmationText.Contains("数据也会删除"), "destructive confirmation exposes the precise trailing column range and data-loss warning");
            Check(Equal(original, File.ReadAllBytes(path)) && Directory.GetFiles(directory).Length == files, "rejecting tail deletion changes neither source nor backup directory");
            await Edit(form, "ReferenceDeleteTrailingColumns", path, original, null, true, false, false);
            Backup(form, original); Refreshed(form, 1, names, 0, 0);
            Check(Cell(path, 1, "C2") == "中间空列保留" && !HasCell(path, 1, "E2") && !HasCell(path, 1, "F2"), "delete-only removes only trailing headerless columns, not middle blanks");
            byte[] cleaned = File.ReadAllBytes(path); files = Directory.GetFiles(directory).Length;
            ModalDriver noOp = await Edit(form, "TargetDeleteTrailingColumns", path, cleaned, null, true, false, false);
            Check(noOp.ConfirmationCount == 0 && Equal(cleaned, File.ReadAllBytes(path)) && Directory.GetFiles(directory).Length == files, "tail-delete no-op does not ask for destructive confirmation or create a backup");
            Console.WriteLine("SimpleHeaderUIWorkflowTests tail-delete-confirmation PASS");
        }
        private static async Task ResponsiveAndCancelled(SimpleForm form, string directory)
        {
            string path = Path.Combine(directory, "heartbeat.xlsx");
            await Task.Run(delegate
            {
                StringBuilder body = new StringBuilder(Row(1, "编号", "姓名", "", "备注"));
                for (int row = 2; row <= 18002; row++) body.Append(Row(row, "ID-" + row.ToString(CultureInfo.InvariantCulture), "姓名-" + row.ToString(CultureInfo.InvariantCulture), "空列中的原始内容", "必须保留的长说明"));
                Xlsx(path, new string[] { "主表" }, new string[] { body.ToString() });
            });
            await Import(form, path, 2); byte[] original = File.ReadAllBytes(path); string[] names = { "编号\u200B", "姓名", "", "备注" };
            int before = ioTicks; measuring = true;
            await Edit(form, "TargetEditHeaders", path, original, delegate(SimpleHeaderDialog d) { SetNames(d, names); }, true, false, false);
            measuring = false;
            Check(ioTicks > before, "heartbeat runs during real nonmodal source IO, excluding all editor/confirmation loops");
            Backup(form, original); Refreshed(form, 1, names, 0, 0);
            byte[] beforeCancel = File.ReadAllBytes(path); int files = Directory.GetFiles(directory).Length;
            measuring = true;
            ModalDriver cancelled = await Edit(form, "TargetEditHeaders", path, beforeCancel, delegate(SimpleHeaderDialog d) { SetNames(d, new string[] { "不会保存", "姓名", "", "备注" }); }, false, false, true);
            measuring = false;
            Check(cancelled.CancelIssued, "actual CancelSimple event cancels an active preflight worker");
            Check(Equal(beforeCancel, File.ReadAllBytes(path)) && Directory.GetFiles(directory).Length == files, "worker cancellation before confirmation preserves exact source bytes and creates no backup");
            Refreshed(form, 1, names, 0, 0);
            Console.WriteLine("SimpleHeaderUIWorkflowTests nonmodal-heartbeat-worker-cancel PASS");
        }

        private sealed class ModalDriver : IDisposable
        {
            private readonly SimpleForm owner;
            private readonly string path;
            private readonly byte[] original;
            private readonly Action<SimpleHeaderDialog> configure;
            private readonly bool confirm, cancelEditor, cancelPreview;
            private readonly uint threadId;
            private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
            private readonly Stopwatch clock = new Stopwatch();
            private Exception failure;
            internal int EditorCount, ConfirmationCount;
            internal bool DefaultWasNo, CancelIssued;
            internal string ConfirmationText = "";
            internal ModalDriver(SimpleForm owner, string path, byte[] original, Action<SimpleHeaderDialog> configure, bool confirm, bool cancelEditor, bool cancelPreview)
            {
                this.owner = owner; this.path = path; this.original = original; this.configure = configure;
                this.confirm = confirm; this.cancelEditor = cancelEditor; this.cancelPreview = cancelPreview; threadId = Native.GetCurrentThreadId();
                timer.Interval = 10; timer.Tick += Tick;
            }
            internal void Start() { clock.Start(); timer.Start(); }
            private SimpleHeaderDialog Editor()
            {
                foreach (Form form in Application.OpenForms)
                {
                    SimpleHeaderDialog editor = form as SimpleHeaderDialog;
                    if (editor != null && editor.Owner == owner && editor.Modal && editor.Visible) return editor;
                }
                return null;
            }
            private void Tick(object sender, EventArgs args)
            {
                try
                {
                    if (clock.ElapsedMilliseconds > 55000 && failure == null) failure = new TimeoutException("Owned header UI operation exceeded 55 seconds");
                    SimpleHeaderDialog editor = Editor();
                    if (editor != null)
                    {
                        if (failure != null) { editor.DialogResult = DialogResult.Cancel; return; }
                        if (EditorCount == 0)
                        {
                            EditorCount++; editor.Opacity = 0;
                            if (configure != null) configure(editor);
                            if (cancelEditor) Named<Button>(editor, "HeaderEditCancel").PerformClick();
                            else Named<Button>(editor, "HeaderEditApply").PerformClick();
                        }
                        return;
                    }
                    if (cancelPreview && !CancelIssued && owner.IsBusy && Named<Label>(owner, "WorkStatus").Text.StartsWith("正在检查表头修改范围", StringComparison.Ordinal))
                    { CancelIssued = true; Click(owner, "CancelSimple"); }
                    IntPtr window = Native.FindConfirmation(threadId, owner.Handle);
                    if (window != IntPtr.Zero && ConfirmationCount == 0)
                    {
                        ConfirmationCount++; ConfirmationText = Native.ReadDialogText(window);
                        Check(ConfirmationText.Contains(path) && ConfirmationText.Contains("先") && ConfirmationText.Contains("备份"), "real confirmation identifies the source and backup requirement");
                        Check(Equal(original, File.ReadAllBytes(path)), "real preview has not modified the source before confirmation");
                        DefaultWasNo = Native.DefaultButton(window) == 7;
                        Check(DefaultWasNo, "native destructive confirmation defaults to No");
                        Native.Respond(window, confirm && failure == null && !cancelPreview ? 6 : 7);
                    }
                    if (failure != null && owner.IsBusy) Call(owner, "CancelAll");
                }
                catch (Exception ex)
                {
                    failure = ex;
                    SimpleHeaderDialog editor = Editor(); if (editor != null) editor.DialogResult = DialogResult.Cancel;
                    IntPtr window = Native.FindConfirmation(threadId, owner.Handle); if (window != IntPtr.Zero) Native.Respond(window, 7);
                    if (owner.IsBusy) Call(owner, "CancelAll");
                }
            }
            internal void ThrowIfFailed() { if (failure != null) throw failure; }
            public void Dispose() { timer.Stop(); timer.Dispose(); clock.Stop(); }
        }
        private static class Native
        {
            private delegate bool EnumWindow(IntPtr window, IntPtr state);
            [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint thread, EnumWindow callback, IntPtr state);
            [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr window, EnumWindow callback, IntPtr state);
            [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr window, StringBuilder text, int count);
            [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder text, int count);
            [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
            [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);
            [DllImport("user32.dll")] private static extern IntPtr GetDlgItem(IntPtr window, int identifier);
            [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
            [DllImport("user32.dll", SetLastError = true)] private static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
            [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(IntPtr window);
            [DllImport("kernel32.dll")] internal static extern uint GetCurrentThreadId();
            private static string Text(IntPtr window, bool className)
            {
                StringBuilder text = new StringBuilder(8192);
                if (className) GetClassName(window, text, text.Capacity); else GetWindowText(window, text, text.Capacity);
                return text.ToString();
            }
            internal static IntPtr FindConfirmation(uint threadId, IntPtr owner)
            {
                IntPtr found = IntPtr.Zero; uint ourProcess = (uint)Process.GetCurrentProcess().Id;
                EnumThreadWindows(threadId, delegate(IntPtr window, IntPtr state)
                {
                    uint process; uint thread = GetWindowThreadProcessId(window, out process);
                    if (thread == threadId && process == ourProcess && GetWindow(window, 4) == owner && Text(window, true) == "#32770" &&
                        Text(window, false) == "确认修改源表头（先备份）" && GetDlgItem(window, 6) != IntPtr.Zero && GetDlgItem(window, 7) != IntPtr.Zero) found = window;
                    return true;
                }, IntPtr.Zero);
                return found;
            }
            internal static string ReadDialogText(IntPtr window)
            {
                StringBuilder text = new StringBuilder();
                EnumChildWindows(window, delegate(IntPtr child, IntPtr state) { if (Text(child, true) == "Static") text.AppendLine(Text(child, false)); return true; }, IntPtr.Zero);
                return text.ToString();
            }
            internal static int DefaultButton(IntPtr window) { return (int)(SendMessage(window, 0x0400, IntPtr.Zero, IntPtr.Zero).ToInt64() & 0xffff); }
            internal static void Respond(IntPtr window, int identifier)
            {
                if (identifier != 6 && identifier != 7) throw new InvalidOperationException("Only Yes/No are permitted for the test-owned confirmation");
                IntPtr button = GetDlgItem(window, identifier);
                if (button == IntPtr.Zero || !PostMessage(window, 0x0111, new IntPtr(identifier), button)) throw new InvalidOperationException("Could not respond to test-owned header confirmation: " + Marshal.GetLastWin32Error());
            }
        }

        private static bool NamesEqual(IList<string> actual, IList<string> expected)
        {
            if (actual == null || actual.Count != expected.Count) return false;
            for (int i = 0; i < actual.Count; i++) if (!string.Equals(actual[i], expected[i], StringComparison.Ordinal)) return false;
            return true;
        }
        private static bool Equal(byte[] first, byte[] second)
        {
            if (first.Length != second.Length) return false;
            for (int i = 0; i < first.Length; i++) if (first[i] != second[i]) return false;
            return true;
        }
        private static string Xml(string value) { return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;"); }
        private static string Row(int index, params string[] values)
        {
            StringBuilder text = new StringBuilder("<row r=\"").Append(index).Append("\">");
            for (int i = 0; i < values.Length; i++) text.Append("<c r=\"").Append(SimpleUi.Letter(i)).Append(index).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(Xml(values[i])).Append("</t></is></c>");
            return text.Append("</row>").ToString();
        }
        private static void ZipText(ZipArchive archive, string path, string text)
        {
            using (Stream stream = archive.CreateEntry(path).Open())
            using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(text);
        }
        private static void Xlsx(string path, string[] names, string[] bodies)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Create))
            {
                StringBuilder types = new StringBuilder("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
                StringBuilder workbook = new StringBuilder("<workbook xmlns=\"" + Ns + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
                StringBuilder relations = new StringBuilder("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                for (int i = 0; i < names.Length; i++)
                {
                    string number = (i + 1).ToString(CultureInfo.InvariantCulture);
                    types.Append("<Override PartName=\"/xl/worksheets/sheet" + number + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    workbook.Append("<sheet name=\"" + Xml(names[i]) + "\" sheetId=\"" + number + "\" r:id=\"s" + number + "\"/>");
                    relations.Append("<Relationship Id=\"s" + number + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet" + number + ".xml\"/>");
                    ZipText(archive, "xl/worksheets/sheet" + number + ".xml", "<worksheet xmlns=\"" + Ns + "\"><sheetData>" + bodies[i] + "</sheetData></worksheet>");
                }
                ZipText(archive, "[Content_Types].xml", types.Append("</Types>").ToString());
                ZipText(archive, "xl/workbook.xml", workbook.Append("</sheets></workbook>").ToString());
                ZipText(archive, "xl/_rels/workbook.xml.rels", relations.Append("</Relationships>").ToString());
                ZipText(archive, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"root\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            }
        }
        private static XmlNode ReadCell(string path, int sheetNumber, string address)
        {
            XmlDocument xml = new XmlDocument(); xml.XmlResolver = null;
            using (ZipArchive archive = ZipFile.OpenRead(path))
            using (Stream stream = archive.GetEntry("xl/worksheets/sheet" + sheetNumber.ToString(CultureInfo.InvariantCulture) + ".xml").Open()) xml.Load(stream);
            XmlNamespaceManager namespaces = new XmlNamespaceManager(xml.NameTable); namespaces.AddNamespace("s", Ns);
            return xml.SelectSingleNode("/s:worksheet/s:sheetData/s:row/s:c[@r='" + address + "']", namespaces);
        }
        private static string Cell(string path, int sheet, string address)
        {
            XmlNode cell = ReadCell(path, sheet, address); if (cell == null) return "";
            StringBuilder text = new StringBuilder();
            foreach (XmlNode child in cell.ChildNodes) if (child.LocalName == "is" || child.LocalName == "v") text.Append(child.InnerText);
            return text.ToString();
        }
        private static bool HasCell(string path, int sheet, string address) { return ReadCell(path, sheet, address) != null; }
    }
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    /// <summary>Opt-in real handlers on an STA message loop. No file dialogs, modal errors or manual-UI claims.</summary>
    public static class SimpleUIWorkflowTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static int checks;
        private static void Check(bool value, string message)
        {
            checks++;
            if (!value) throw new Exception("SimpleUIWorkflowTests: " + message);
        }
        private static T Control<T>(SimpleForm form, string name) where T : System.Windows.Forms.Control
        {
            System.Windows.Forms.Control[] found = form.Controls.Find(name, true);
            if (found.Length != 1) throw new Exception("Control not found or duplicated: " + name);
            return (T)found[0];
        }
        private static object Call(SimpleForm form, string name, params object[] args)
        {
            return form.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(form, args);
        }
        private static void Click(SimpleForm form, string name)
        {
            Button button = Control<Button>(form, name);
            Check(button.Enabled, name + " enabled before invoking actual Click handler");
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, new object[] { EventArgs.Empty });
        }
        private static async Task Idle(SimpleForm form)
        {
            DateTime deadline = DateTime.UtcNow.AddSeconds(30);
            while (form.IsBusy && DateTime.UtcNow < deadline) await Task.Delay(10);
            Check(!form.IsBusy, "operation completed without blocking the STA message loop");
        }
        public static void Run()
        {
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "suite requires STA");
            checks = 0;
            string directory = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-SimpleUI-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            Exception failure = null;
            int ticks = 0;
            Application.EnableVisualStyles();
            using (SimpleForm form = new SimpleForm())
            using (System.Windows.Forms.Timer heartbeat = new System.Windows.Forms.Timer())
            {
                form.ShowInTaskbar = false; form.Opacity = 0;
                heartbeat.Interval = 10; heartbeat.Tick += delegate { ticks++; };
                form.Shown += async delegate
                {
                    heartbeat.Start();
                    try
                    {
                        string a = Path.Combine(directory, "甲.xlsx"), b = Path.Combine(directory, "乙.xlsx");
                        string main = Row(1, "编号", "姓名", "", "姓名") + Row(2, " A1 ", "张三", "原值", "副本一")
                            + Row(4, "b2", "李四", "", "副本二") + Row(5, "", "空值", "", "尾");
                        string reference = Row(1, "编号", "名称", "", "名称") + Row(2, "a1", "对照", "", "来源") + Row(3, "z9", "其他", "", "来源");
                        Xlsx(a, new string[] { "主表", "对照" }, new string[] { main, reference });
                        Xlsx(b, new string[] { "说明", "主表" }, new string[] { Row(1, "说明") + Row(2, "不合并此表"), Row(1, "编号", "姓名", "", "姓名") + Row(2, "c3", "王五", "", "副本三") });
                        byte[] originalA = File.ReadAllBytes(a), originalB = File.ReadAllBytes(b);
                        await Lookup(form, directory, a, b);
                        await Merge(form, directory, a, b);
                        await FailureAndCancellation(form, directory, a);
                        Check(Equal(originalA, File.ReadAllBytes(a)) && Equal(originalB, File.ReadAllBytes(b)), "both input workbooks remain byte-for-byte unchanged");
                        Check(ticks > 0, "UI heartbeat ran while asynchronous handlers were active");
                        Console.WriteLine("SimpleUIWorkflowTests PASS: " + checks + " assertions; real lookup/merge/export/reopen, stale-load rejection, selections, header validation, request snapshot, cancellation, input preservation; heartbeatTicks=" + ticks + " (not native-dialog, visual or latency acceptance)");
                    }
                    catch (Exception ex) { failure = ex; }
                    // C#5 does not permit await in catch/finally: finish the async wait after the test catch.
                    try
                    {
                        Call(form, "CancelAll");
                        await Idle(form);
                    }
                    catch (Exception ex) { if (failure == null) failure = ex; }
                    finally
                    {
                        heartbeat.Stop();
                        // Never close a busy form through its user-confirmation path during a test failure.
                        if (form.IsBusy) { form.Dispose(); Application.ExitThread(); }
                        else form.Close();
                    }
                };
                Application.Run(form);
            }
            try { Directory.Delete(directory, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            if (failure != null) throw failure;
        }
        private static async Task Lookup(SimpleForm form, string directory, string a, string b)
        {
            TabControl tabs = Control<TabControl>(form, "SimpleTabs");
            Check(tabs.TabPages.Count == 2 && tabs.TabPages[0].Text == "查重并标记" && tabs.TabPages[1].Text == "合并多个表", "only two plain-language tabs");
            Check(Control<CheckBox>(form, "TrimEdges").Checked && Control<CheckBox>(form, "IgnoreCase").Checked, "safe comparison defaults selected");
            Check(!Control<CheckBox>(form, "RemoveInvisible").Checked && !Control<CheckBox>(form, "IgnoreInnerWhitespace").Checked, "extra comparison changes opt in");
            Check(!Control<FlowLayoutPanel>(form, "MoreComparisonOptions").Visible, "extra comparison controls initially collapsed");
            Check(form.MinimumSize == new Size(960, 640), "minimum window size contract");
            Check(Control<NumericUpDown>(form, "TargetHeaderRow").Value == 1, "header defaults to first row");
            Task oldLoad = form.LoadLookupFileAsync(true, a);
            Task newLoad = form.LoadLookupFileAsync(true, b);
            await Task.WhenAll(oldLoad, newLoad);
            Check(Control<TextBox>(form, "TargetFilePath").Text == b && Control<ComboBox>(form, "TargetSheet").Items[0].ToString() == "说明", "newest file selection wins over a stale result");
            await form.LoadLookupFileAsync(true, a);
            await form.LoadLookupFileAsync(false, a);
            Control<ComboBox>(form, "TargetSheet").SelectedItem = "主表";
            Control<ComboBox>(form, "ReferenceSheet").SelectedItem = "对照";
            ComboBox cols = Control<ComboBox>(form, "TargetColumn");
            Check(cols.Items.Count == 4 && cols.Items[0].ToString() == "A列 · 编号", "column choices retain physical positions and clear labels");
            Check(cols.Items[2].ToString().Contains("空表头") && cols.Items[3].ToString() == "D列 · 姓名", "blank and duplicate headers remain independently selectable");
            DataGridView inputPreview = Control<DataGridView>(form, "TargetRowsPreview");
            Check(inputPreview.RowCount == 4 && inputPreview.ColumnCount == 5, "preview retains all columns and physical interior blank row");
            Check(Convert.ToInt32(inputPreview.Rows[1].Cells[0].Value) == 3 && Convert.ToString(inputPreview.Rows[1].Cells[1].Value) == "", "sparse row preview shows correct physical row number");
            Check(Control<Label>(form, "TargetHint").Text.Contains("2 张"), "multi-sheet workbook explicitly asks the user to confirm");
            cols.SelectedIndex = 3;
            Check(Control<TextBox>(form, "TargetColumnPreview").Text.Contains("副本一"), "chosen-column five-value preview responds to real selection event");
            cols.SelectedIndex = 0;
            NumericUpDown header = Control<NumericUpDown>(form, "TargetHeaderRow");
            header.Value = 2; await Idle(form);
            Check(cols.Items[0].ToString().Contains(" A1 "), "header-row change reloads actual workbook metadata");
            header.Value = 1; await Idle(form);
            Control<TextBox>(form, "OutputPath").Text = Path.Combine(directory, "查重结果.xlsx");
            Call(form, "RefreshEnabled");
            Check(Control<Button>(form, "StartSimple").Enabled, "file, sheet and column choices enable one-step export");
            Task run = (Task)Call(form, "StartFromControlsAsync");
            Check(form.IsBusy && !tabs.Enabled && Control<Button>(form, "CancelSimple").Enabled, "inputs disabled but cancellation remains available during work");
            await run;
            SimpleOutcome outcome = form.LastOutcome;
            Check(outcome != null && outcome.Rows == 4 && outcome.DuplicateRows == 1, "actual lookup marks one matching target row and preserves four physical rows");
            Check(outcome.Headers.Count == 5 && outcome.Headers[2] == "" && outcome.Headers[3] == "姓名", "lookup adds one flag column without renaming original headers");
            Check(Control<DataGridView>(form, "ResultPreview").RowCount == 4 && Control<Button>(form, "OpenResultFile").Enabled, "completed result preview and open-result action available");
            WorkbookMetadata reopened = new WorkbookIO().InspectSimple(outcome.OutputPath, 1, 5, CancellationToken.None);
            Check(reopened.Sheets.Count == 1 && reopened.Sheets[0].Headers.Count == 5, "lookup result is a real single-sheet workbook");
            Check(reopened.Sheets[0].Preview[0][0].Raw == " A1 " && reopened.Sheets[0].Preview[2][0].Raw == "b2", "normalization does not alter original output values or order");
            SimpleRequest snapshot = (SimpleRequest)Call(form, "RequestFromControls");
            snapshot.OutputPath = Path.Combine(directory, "snapshot.xlsx"); snapshot.TempDirectory = directory;
            Task<SimpleOutcome> snapshotRun = form.ExecuteAsync(snapshot);
            snapshot.OutputPath = Path.Combine(directory, "mutated-must-not-exist.xlsx"); snapshot.TargetColumn = 3;
            snapshot.Target.Headers[0] = "外部修改"; snapshot.Reference.FilePath = "missing.xlsx";
            SimpleOutcome snapshotOutcome = await snapshotRun;
            Check(snapshotOutcome != null && snapshotOutcome.Headers[0] == "编号" && File.Exists(Path.Combine(directory, "snapshot.xlsx")) && !File.Exists(snapshot.OutputPath), "worker owns an immutable deep snapshot of request and nested selections");
        }
        private static async Task Merge(SimpleForm form, string directory, string a, string b)
        {
            Control<TabControl>(form, "SimpleTabs").SelectedIndex = 1;
            Check(Control<Button>(form, "StartSimple").Text == "开始合并并导出", "primary action follows selected workflow");
            await form.LoadMergeFilesAsync(new string[] { a, b });
            DataGridView grid = Control<DataGridView>(form, "MergeFiles");
            Check(grid.RowCount == 2 && Convert.ToString(grid.Rows[1].Cells[2].Value) == "主表", "one entry per file and matching header/sheet selected instead of blindly selecting every sheet");
            Check(Control<Label>(form, "MergeHeaderComparison").Text.Contains("检查通过"), "strict automatic header comparison visible");
            grid.CurrentCell = grid.Rows[1].Cells[1];
            grid.Rows[1].Cells[2].Value = "说明";
            Check(Control<Label>(form, "MergeHeaderComparison").Text.Contains("A列") && !Control<Button>(form, "StartSimple").Enabled, "first bad column clearly disables a mismatched merge");
            SimpleRequest bad = (SimpleRequest)Call(form, "RequestFromControls"); bad.OutputPath = Path.Combine(directory, "must-not-merge.xlsx");
            Check(await form.ExecuteAsync(bad) == null && form.LastError.Contains("表头不一致") && !File.Exists(bad.OutputPath), "strict mismatch aborts before processing without modal errors");
            grid.Rows[1].Cells[2].Value = "主表";
            Click(form, "MergeMoveUp");
            Check(Convert.ToString(grid.Rows[0].Cells[1].Value) == Path.GetFileName(b), "real up action changes merge order");
            Click(form, "MergeMoveDown");
            Check(Convert.ToString(grid.Rows[0].Cells[1].Value) == Path.GetFileName(a), "real down action restores merge order");
            grid.CurrentCell = grid.Rows[0].Cells[1];
            Click(form, "MergeAddSheet");
            Check(grid.RowCount == 3 && Convert.ToString(grid.Rows[1].Cells[2].Value) == "对照", "same file can be added again with a different sheet");
            Click(form, "MergeRemove");
            Check(grid.RowCount == 2 && Control<Label>(form, "MergeHeaderComparison").Text.Contains("检查通过"), "remove action updates validation immediately");
            Control<TextBox>(form, "OutputPath").Text = Path.Combine(directory, "合并结果.xlsx");
            await (Task)Call(form, "StartFromControlsAsync");
            SimpleOutcome result = form.LastOutcome;
            Check(result != null && result.Rows == 5 && result.Headers.Count == 4, "merge preserves physical rows and original columns with no flags or deduplication");
            WorkbookMetadata reopened = new WorkbookIO().InspectSimple(result.OutputPath, 1, 5, CancellationToken.None);
            Check(reopened.Sheets.Count == 1 && reopened.Sheets[0].Preview.Count == 5, "merge output reopens as one sheet with one header");
            Check(reopened.Sheets[0].Preview[0][0].Raw == " A1 " && reopened.Sheets[0].Preview[4][0].Raw == "c3", "merge output follows displayed file order");
        }
        private static async Task FailureAndCancellation(SimpleForm form, string directory, string a)
        {
            Control<TabControl>(form, "SimpleTabs").SelectedIndex = 0;
            SimpleRequest invalid = (SimpleRequest)Call(form, "RequestFromControls"); invalid.OutputPath = a;
            Check(await form.ExecuteAsync(invalid) == null && form.LastError.Contains("覆盖"), "cannot overwrite an input workbook");
            await form.LoadLookupFileAsync(true, Path.Combine(directory, "missing.xlsx"));
            Check(form.LastError == "找不到文件或文件夹，请重新选择。", "wrapped missing-file error gives a plain actionable message: " + form.LastError);
            Check(!Control<Button>(form, "StartSimple").Enabled && Control<ComboBox>(form, "TargetSheet").Items.Count == 0, "missing file clears stale selection and leaves run disabled");
            Check(Control<Label>(form, "WorkStatus").Text == "未完成：" + form.LastError, "plain missing-file message is displayed inline");
            await form.LoadLookupFileAsync(true, Path.Combine(directory, "missing-folder", "book.xlsx"));
            Check(form.LastError == "找不到文件或文件夹，请重新选择。" && !Control<Button>(form, "StartSimple").Enabled, "wrapped missing-directory error is also actionable and disabled");
            string cancelInput = Path.Combine(directory, "cancel-input.xlsx");
            await Task.Run(delegate
            {
                StringBuilder body = new StringBuilder(Row(1, "编号", "姓名", "", "姓名"));
                for (int i = 2; i <= 2050; i++) body.Append(Row(i, "A" + i.ToString(CultureInfo.InvariantCulture), "取消检查", "保留原始内容", "不应发布"));
                Xlsx(cancelInput, new string[] { "主表" }, new string[] { body.ToString() });
            });
            await form.LoadLookupFileAsync(true, cancelInput);
            SimpleRequest cancelRequest = (SimpleRequest)Call(form, "RequestFromControls"); cancelRequest.OutputPath = Path.Combine(directory, "cancelled.xlsx");
            Task<SimpleOutcome> running = form.ExecuteAsync(cancelRequest);
            Click(form, "CancelSimple");
            SimpleOutcome cancelled = await running;
            Check(cancelled == null && !File.Exists(cancelRequest.OutputPath) && !form.IsBusy, "cancel handler exits safely without publishing a partial result");
            Check(Control<TabControl>(form, "SimpleTabs").Enabled && !Control<Button>(form, "CancelSimple").Enabled, "controls recover after cancellation");
        }
        private static bool Equal(byte[] a, byte[] b)
        {
            if (a.Length != b.Length) return false;
            for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) return false;
            return true;
        }
        private static string Xml(string value)
        {
            return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }
        private static string Row(int row, params string[] values)
        {
            StringBuilder xml = new StringBuilder(); xml.Append("<row r=\"").Append(row).Append("\">");
            for (int i = 0; i < values.Length; i++) xml.Append("<c r=\"").Append((char)('A' + i)).Append(row).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(Xml(values[i])).Append("</t></is></c>");
            return xml.Append("</row>").ToString();
        }
        private static void ZipText(ZipArchive archive, string path, string content)
        {
            using (Stream stream = archive.CreateEntry(path).Open())
            using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(content);
        }
        private static void Xlsx(string path, string[] names, string[] bodies)
        {
            using (FileStream file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Create))
            {
                StringBuilder types = new StringBuilder("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
                StringBuilder workbook = new StringBuilder("<workbook xmlns=\"" + Ns + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
                StringBuilder relations = new StringBuilder("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                for (int i = 0; i < names.Length; i++)
                {
                    string n = (i + 1).ToString(CultureInfo.InvariantCulture);
                    types.Append("<Override PartName=\"/xl/worksheets/sheet" + n + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    workbook.Append("<sheet name=\"" + Xml(names[i]) + "\" sheetId=\"" + n + "\" r:id=\"s" + n + "\"/>");
                    relations.Append("<Relationship Id=\"s" + n + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet" + n + ".xml\"/>");
                    ZipText(archive, "xl/worksheets/sheet" + n + ".xml", "<worksheet xmlns=\"" + Ns + "\"><sheetData>" + bodies[i] + "</sheetData></worksheet>");
                }
                ZipText(archive, "[Content_Types].xml", types.Append("</Types>").ToString());
                ZipText(archive, "xl/workbook.xml", workbook.Append("</sheets></workbook>").ToString());
                ZipText(archive, "xl/_rels/workbook.xml.rels", relations.Append("</Relationships>").ToString());
                ZipText(archive, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"root\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            }
        }
    }
}

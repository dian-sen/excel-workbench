using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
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
    /// <summary>Opt-in real STA usability checks. DPI probes scale fonts and layout; they are not a change to Windows DPI or manual visual acceptance.</summary>
    public static class SimpleUsabilityUIWorkflowTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static int checks, heartbeatTicks, confirmations;
        private static readonly List<Font> probeFonts = new List<Font>();
        private static void Check(bool value, string message)
        {
            checks++; if (!value) throw new InvalidOperationException("SimpleUsabilityUIWorkflowTests: " + message);
        }
        private static T Named<T>(Control owner, string name) where T : Control
        {
            Control[] found = owner.Controls.Find(name, true);
            if (found.Length != 1) throw new InvalidOperationException("Missing or duplicate control: " + name);
            return (T)found[0];
        }
        private static T Field<T>(object owner, string name)
        {
            return (T)owner.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(owner);
        }
        private static object Call(object owner, string name, params object[] args)
        {
            MethodInfo method = owner.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic);
            try { return method.Invoke(owner, args); } catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
        }
        private static void Click(Control owner, string name)
        {
            Button button = Named<Button>(owner, name);
            Check(button.Enabled, name + " enabled for actual Click event");
            typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(button, new object[] { EventArgs.Empty });
        }
        private static async Task Until(Func<bool> ready, string reason)
        {
            DateTime end = DateTime.UtcNow.AddSeconds(30);
            while (!ready() && DateTime.UtcNow < end) await Task.Delay(10);
            Check(ready(), reason + " completed on a live STA message loop");
        }
        private static void Inside(Form form, Control control, string reason)
        {
            Rectangle rectangle = form.RectangleToClient(control.RectangleToScreen(control.ClientRectangle));
            Rectangle visible = form.ClientRectangle;
            for (Control parent = control.Parent; parent != null && parent != form; parent = parent.Parent)
                visible = Rectangle.Intersect(visible, form.RectangleToClient(parent.RectangleToScreen(parent.ClientRectangle)));
            Check(control.Visible && rectangle.Width > 0 && rectangle.Height > 0 && visible.Contains(rectangle), reason + " visible inside all parent viewports (" + rectangle + "; available " + visible + ")");
        }
        private static void FixedMain(SimpleForm form)
        {
            Inside(form, Named<TextBox>(form, "OutputPath"), "output path");
            Inside(form, Named<Button>(form, "ChooseOutput"), "choose output");
            Inside(form, Named<Button>(form, "StartSimple"), "start");
            Inside(form, Named<Button>(form, "CancelSimple"), "cancel");
            Inside(form, Named<Label>(form, "WorkStatus"), "status");
            Inside(form, Named<ProgressBar>(form, "WorkProgress"), "progress");
            Inside(form, Named<Button>(form, "HelpButton"), "help");
        }
        private static void FixedData(SimpleDataToolsForm form)
        {
            foreach (string name in new string[] { "DataToolsPreviewButton", "DataToolsApply", "DataToolsCancel", "DataToolsClose", "DataHelpButton" })
                Inside(form, Named<Button>(form, name), name);
            Inside(form, Named<Label>(form, "DataToolsStatus"), "data status");
            Inside(form, Named<ProgressBar>(form, "DataToolsProgress"), "data progress");
        }
        private static void Help(Form owner, string button)
        {
            Console.WriteLine("Help stage: click " + button); Click(owner, button); Console.WriteLine("Help stage: created");
            SimpleHelpForm help = Field<SimpleHelpForm>(owner, "helpForm"); help.Opacity = 0;
            Check(help.Owner == owner && help.Visible && !help.Modal, "help is an owned modeless offline form");
            ListBox topics = Named<ListBox>(help, "HelpTopics"); RichTextBox text = Named<RichTextBox>(help, "HelpContent");
            Check(topics.Items.Count == 6 && text.ReadOnly && !text.DetectUrls, "six offline topics, copyable plain text and no web navigation");
            Console.WriteLine("Help stage: reading topics"); StringBuilder all = new StringBuilder();
            for (int i = 0; i < topics.Items.Count; i++) { topics.SelectedIndex = i; all.AppendLine(text.Text); Check(text.Text.Length > 60, "help topic contains actual steps " + i); }
            foreach (string token in new string[] { "表头", "备份", "补齐", "2026123", "整行", "结果", "工作目录", "程序所在路径", "不会自动" })
                Check(all.ToString().Contains(token), "offline help covers " + token);
            Inside(help, Named<Button>(help, "HelpClose"), "help close");
            Console.WriteLine("Help stage: F1 existing"); bool handled = (bool)Call(owner, "ProcessCmdKey", new Message(), Keys.F1);
            Check(handled && Object.ReferenceEquals(help, Field<SimpleHelpForm>(owner, "helpForm")), "F1 reuses actual help form");
            Console.WriteLine("Help stage: close"); help.Close(); Check(help.IsDisposed, "help close does not close owner");
            Console.WriteLine("Help stage: F1 reopen"); Check((bool)Call(owner, "ProcessCmdKey", new Message(), Keys.F1), "F1 reopens disposed help");
            SimpleHelpForm reopened = Field<SimpleHelpForm>(owner, "helpForm"); reopened.Opacity = 0; reopened.Close();
        }
        private static void ScaleProbe(Form form, float scale)
        {
            form.AutoScaleMode = AutoScaleMode.None;
            if (scale != 1F)
            {
                List<KeyValuePair<Control, Font>> fonts = new List<KeyValuePair<Control, Font>>();
                foreach (Control control in All(form)) fonts.Add(new KeyValuePair<Control, Font>(control, control.Font));
                foreach (KeyValuePair<Control, Font> item in fonts)
                {
                    Font font = new Font(item.Value.FontFamily, item.Value.SizeInPoints * scale, item.Value.Style);
                    probeFonts.Add(font); item.Key.Font = font;
                }
                form.Scale(new SizeF(scale, scale));
            }
            form.MinimumSize = new Size(400, 300);
        }
        private static IEnumerable<Control> All(Control root)
        {
            yield return root;
            foreach (Control child in root.Controls) foreach (Control node in All(child)) yield return node;
        }
        private static void Settle(Form form) { form.PerformLayout(); Application.DoEvents(); form.PerformLayout(); }
        private static void Capture(Form form, string name)
        {
            string directory = Environment.GetEnvironmentVariable("EXCEL_WORKBENCH_UI_CAPTURE");
            if (String.IsNullOrEmpty(directory)) return;
            directory = Path.GetFullPath(directory); Directory.CreateDirectory(directory);
            using (Bitmap bitmap = new Bitmap(form.Width, form.Height))
            { form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(directory, name + ".png"), ImageFormat.Png); }
        }
        private static void ProbeLayouts(SimpleForm owner, SimpleOutcome result, SimpleSheet sheet)
        {
            Size[] sizes = new Size[] { new Size(960, 640), new Size(1180, 700), new Size(1366, 768) };
            foreach (float scale in new float[] { 1F, 1.25F, 1.5F })
            {
                using (SimpleForm form = new SimpleForm())
                {
                    form.ShowInTaskbar = false; form.Opacity = 0; form.Show(owner); ScaleProbe(form, scale);
                    TabControl workspace = Named<TabControl>(form, "SimpleWorkspace"); TabControl modes = Named<TabControl>(form, "SimpleTabs");
                    Check(workspace.TabPages.Count == 2 && modes.TabPages.Count == 2, "two original flows retained inside explicit config/results pages");
                    Check(!form.AutoScroll && !Named<TabPage>(form, "ConfigurationPage").AutoScroll && Named<TabPage>(form, "LookupTab").AutoScroll, "only lookup page owns configuration scrolling");
                    foreach (string prefix in new string[] { "Target", "Reference" })
                    {
                        TextBox values = Named<TextBox>(form, prefix + "ColumnPreview");
                        Check(values.Multiline && values.ScrollBars == ScrollBars.None && values.ReadOnly, "five-line comparison preview has no nested scrolling");
                    }
                    foreach (Size size in sizes)
                    {
                        form.Size = size; workspace.SelectedTab = Named<TabPage>(form, "ConfigurationPage"); modes.SelectedIndex = 0; Settle(form); FixedMain(form);
                        Control more = Named<Button>(form, "MoreOptions"); Named<TabPage>(form, "LookupTab").ScrollControlIntoView(more); Settle(form); Inside(form, more, "lookup bottom options reachable by one scroll");
                        modes.SelectedIndex = 1; Settle(form); TabPage merge = Named<TabPage>(form, "MergeTab"); merge.ScrollControlIntoView(Named<Button>(form, "MergeDeleteTrailingColumns")); Settle(form);
                        Inside(form, Named<Button>(form, "MergeEditHeaders"), "merge edit headers"); Inside(form, Named<Button>(form, "MergeDeleteTrailingColumns"), "merge tail deletion"); FixedMain(form);
                        int footerHeight = Field<TableLayoutPanel>(form, "footer").Height;
                        Call(form, "ShowOutcome", result, SimpleMode.Lookup); Settle(form);
                        Check(workspace.SelectedTab.Name == "ResultsPage" && Named<TabControl>(form, "ResultViews").SelectedTab.Name == "ExportPreviewPage", "saved result automatically selects preview page");
                        FixedMain(form); Inside(form, Named<TextBox>(form, "ResultSummary"), "result statistics"); Inside(form, Named<DataGridView>(form, "ResultPreview"), "result preview");
                        Inside(form, Named<Button>(form, "OpenResultFile"), "open saved result");
                        Check(Field<TableLayoutPanel>(form, "footer").Height == footerHeight, "long result summary does not enlarge footer");
                        Check(!Named<Label>(form, "NoResultHint").Visible, "empty hint cannot cover saved result");
                        Capture(form, "main-result-" + size.Width + "x" + size.Height + "-scale" + (int)(scale * 100));
                        Call(form, "ShowError", new IOException(new String('错', 1200) + " D:/被拒绝/输入.xlsx", new UnauthorizedAccessException("AccessDeniedMarker"))); Settle(form);
                        Check(Named<TabControl>(form, "ResultViews").SelectedTab.Name == "RawErrorPage", "errors automatically select original-error page");
                        TextBox error = Named<TextBox>(form, "ErrorDetails"); Inside(form, error, "full original error area");
                        Check(error.Text.Contains("AccessDeniedMarker") && error.Text.Contains(AppWorkspace.BaseDirectory) && error.Text.Contains("程序所在路径"), "full original access exception and portable path retained"); FixedMain(form);
                        Console.WriteLine("Layout PASS main {0}x{1} scale={2}% (simulated font/layout)", size.Width, size.Height, (int)(scale * 100));
                    }
                    form.Close();
                }
                using (SimpleDataToolsForm form = new SimpleDataToolsForm(new WorkbookIO(), sheet))
                {
                    form.Opacity = 0; form.Show(owner); ScaleProbe(form, scale);
                    foreach (Size size in sizes)
                    {
                        form.Size = size; Named<TabControl>(form, "DataWorkspace").SelectedTab = Named<TabPage>(form, "DataRulePage"); Named<TabControl>(form, "DataToolsTabs").SelectedIndex = 1; Settle(form); FixedData(form);
                        TabPage rules = Named<TabPage>(form, "DataRulePage"); rules.ScrollControlIntoView(Named<NumericUpDown>(form, "DataDateTwoDigitYearBase")); Settle(form);
                        Inside(form, Named<NumericUpDown>(form, "DataDateDefaultYear"), "date default year"); Inside(form, Named<NumericUpDown>(form, "DataDateTwoDigitYearBase"), "two-digit base");
                        Named<TabControl>(form, "DataWorkspace").SelectedTab = Named<TabPage>(form, "DataPreviewPage"); Settle(form); FixedData(form);
                        Inside(form, Named<TextBox>(form, "DataToolsReport"), "complete data statistics"); Inside(form, Named<TextBox>(form, "DataToolsPreviewDetail"), "complete selected original text"); Inside(form, Named<DataGridView>(form, "DataToolsPreview"), "before/after grid");
                        Check(!form.AutoScroll && rules.AutoScroll && !Named<TabPage>(form, "DataPreviewPage").AutoScroll, "data fixed buttons outside the one rule-page scrollbar");
                        Capture(form, "data-preview-" + size.Width + "x" + size.Height + "-scale" + (int)(scale * 100));
                        Console.WriteLine("Layout PASS data {0}x{1} scale={2}% (simulated font/layout)", size.Width, size.Height, (int)(scale * 100));
                    }
                    form.Close();
                }
            }
        }
        public static void Run()
        {
            checks = heartbeatTicks = confirmations = 0;
            Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "suite requires STA");
            Console.WriteLine("Usability stage: initialize");
            AppWorkspace.EnsureDirectories();
            string directory = Path.Combine(AppWorkspace.TempDirectory, "ExcelWorkbench-Usability-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
            Exception failure = null; Application.EnableVisualStyles();
            using (SimpleForm main = new SimpleForm())
            using (System.Windows.Forms.Timer heartbeat = new System.Windows.Forms.Timer())
            {
                main.ShowInTaskbar = false; main.Opacity = 0;
                heartbeat.Interval = 10; heartbeat.Tick += delegate { heartbeatTicks++; };
                main.ConfirmAction = delegate(string text, string title, MessageBoxDefaultButton button)
                { confirmations++; Check(button == MessageBoxDefaultButton.Button2, "source write confirmation defaults to No"); return DialogResult.No; };
                main.Shown += async delegate
                {
                    Console.WriteLine("Usability stage: shown"); heartbeat.Start();
                    try
                    {
                        Check(Directory.Exists(AppWorkspace.ResultsDirectory) && Directory.Exists(AppWorkspace.TempDirectory), "startup creates portable result and temporary folders");
                        Check(Path.GetDirectoryName(Named<TextBox>(main, "OutputPath").Text) == AppWorkspace.ResultsDirectory, "startup default output belongs to portable results folder");
                        Console.WriteLine("Usability stage: main help"); Help(main, "HelpButton"); Console.WriteLine("Usability stage: create source");
                        string source = Path.Combine(directory, "外部只读输入.xlsx"), output = Path.Combine(directory, "导出.xlsx"), longValue = "异常原文-" + new String('长', 400);
                        Xlsx(source, Row(1, "编号", "日期/备用", "备注") + Row(2, "A1", "", "备注") + Row(3, "", "2026123", "备注") + Row(4, "B2", "2026-12-06", "备注") + Row(5, "C3", longValue, "备注") + Row(6, "A1", "0", "备注"));
                        byte[] original = File.ReadAllBytes(source); File.SetAttributes(source, File.GetAttributes(source) | FileAttributes.ReadOnly);
                        await main.LoadLookupFileAsync(true, source); await main.LoadLookupFileAsync(false, source); Console.WriteLine("Usability stage: imports complete");
                        await Until(delegate { return Named<CheckBox>(main, "SortSameFileDuplicates").Enabled; }, "same physical file detected asynchronously");
                        Check(!Named<CheckBox>(main, "SortSameFileDuplicates").Checked, "whole-row sorting remains explicit default off");
                        TextBox values = Named<TextBox>(main, "TargetColumnPreview"); Check(values.Lines.Length == 5 && values.Text.Contains("（空白）"), "five physical preview rows including blanks visible in read-only no-scroll text");
                        SimpleLookupPicker picker = Field<SimpleLookupPicker>(main, "target");
                        SimpleRequest request = new SimpleRequest { Target = picker.Selection(), Reference = Field<SimpleLookupPicker>(main, "reference").Selection(), TargetColumn = 0, ReferenceColumn = 0, OutputPath = output, TempDirectory = directory };
                        Console.WriteLine("Usability stage: export"); SimpleOutcome result = await main.ExecuteAsync(request); Check(result != null && File.Exists(output), "real lookup exports an external read-only source");
                        Check(Named<TabControl>(main, "SimpleWorkspace").SelectedTab.Name == "ResultsPage", "real export automatically shows result page");
                        Check(Named<Label>(main, "ResultsHint").Text.Contains(output) && Named<TextBox>(main, "OutputPath").Text == output, "saved-path hint and copyable footer preserve actual output path");
                        FixedMain(main);
                        File.SetAttributes(source, FileAttributes.Normal);
                        Named<TabControl>(main, "SimpleWorkspace").SelectedTab = Named<TabPage>(main, "ConfigurationPage");
                        Console.WriteLine("Usability stage: open data"); Click(main, "TargetDataTools"); await Until(delegate { return Field<SimpleDataToolsForm>(main, "dataToolsForm") != null; }, "real data entry opens child");
                        SimpleDataToolsForm child = Field<SimpleDataToolsForm>(main, "dataToolsForm"); child.Opacity = 0;
                        Check(child.Owner == main && main.IsBusy, "owned data child retains main busy contract"); Help(child, "DataHelpButton");
                        Click(child, "DataToolsPreviewButton"); await Until(delegate { return !child.IsBusy; }, "real fill preview");
                        Click(child, "DataToolsApply");
                        Check(confirmations == 1 && !child.IsBusy && Equal(original, File.ReadAllBytes(source)), "default-No source confirmation preserves exact bytes and does not start commit");
                        Named<TabControl>(child, "DataToolsTabs").SelectedIndex = 1; Named<ComboBox>(child, "DataDateColumn").SelectedIndex = 1;
                        Click(child, "DataToolsPreviewButton"); await Until(delegate { return !child.IsBusy; }, "real date preview");
                        Check(Named<TabControl>(child, "DataWorkspace").SelectedTab.Name == "DataPreviewPage", "preview auto-selects details");
                        Check(!Named<Button>(child, "DataToolsApply").Enabled, "strict ambiguous or invalid date blocks source write");
                        DataGridView grid = Named<DataGridView>(child, "DataToolsPreview"); bool found = false;
                        foreach (DataGridViewRow row in grid.Rows) if (Convert.ToString(row.Cells[2].Value, CultureInfo.InvariantCulture) == longValue) { grid.CurrentCell = row.Cells[2]; found = true; break; }
                        Check(found && Named<TextBox>(child, "DataToolsPreviewDetail").Text.Contains(longValue), "full long original preserved and copyable below preview grid");
                        Check(Named<TextBox>(child, "DataToolsReport").Text.Contains("异常") && Named<Label>(child, "DataPreviewHint").Text.Contains("完整"), "count and visible full-details hint"); FixedData(child);
                        Click(child, "DataToolsClose"); await Until(delegate { return child.IsDisposed && !main.IsBusy; }, "child close safely releases main");
                        Check(Equal(original, File.ReadAllBytes(source)), "preview and help leave external input bytes unchanged");
                        TemporaryStorageException temporary = new TemporaryStorageException("缓存路径-不代表源文件权限", new UnauthorizedAccessException("cache denied"));
                        MethodInfo friendly = typeof(SimpleForm).GetMethod("FriendlyError", BindingFlags.Static | BindingFlags.NonPublic);
                        Check((string)friendly.Invoke(null, new object[] { new AggregateException(new UnauthorizedAccessException("outer", temporary)) }) == temporary.Message, "cache error retains priority over wrapped source access denial");
                        Exception unsupported = new IOException("检查源工作簿失败", new NotSupportedException("mc:AlternateContent 扩展结构暂不支持安全删除；源文件尚未保存。"));
                        Call(main, "ShowError", unsupported);
                        Check(main.LastError.StartsWith("当前操作暂不支持：", StringComparison.Ordinal) && Named<Label>(main, "WorkStatus").Text.Contains("mc:AlternateContent"), "real error handler displays specific unsupported structure");
                        string rawError = Named<TextBox>(main, "ErrorDetails").Text;
                        Check(rawError.IndexOf("原始详情：", StringComparison.Ordinal) >= 0 && rawError.IndexOf("原始详情：", StringComparison.Ordinal) == rawError.LastIndexOf("原始详情：", StringComparison.Ordinal) && rawError.Contains("HResult=0x80131515"), "original raw error appears once and retains unsupported code");
                        Check(Named<TabControl>(main, "SimpleWorkspace").SelectedTab.Name == "ResultsPage" && Named<TabControl>(main, "ResultViews").SelectedTab.Name == "RawErrorPage", "unsupported error opens visible copyable raw details");
                        Call(main, "ShowError", new UnauthorizedAccessException("权限测试原文")); rawError = Named<TextBox>(main, "ErrorDetails").Text;
                        Check(rawError.IndexOf("原始详情：", StringComparison.Ordinal) >= 0 && rawError.IndexOf("原始详情：", StringComparison.Ordinal) == rawError.LastIndexOf("原始详情：", StringComparison.Ordinal) && rawError.Contains("权限测试原文"), "permission details are not duplicated in the actual UI");
                        Exception cacheWriteError = AppTemp.ExplainWriteFailure(new UnauthorizedAccessException("实际缓存写入拒绝测试"), Path.Combine(directory, "not-created-cache"));
                        Call(main, "ShowError", cacheWriteError); rawError = Named<TextBox>(main, "ErrorDetails").Text;
                        Check(main.LastError == cacheWriteError.Message && !main.LastError.Contains("请将所操作的文件移动"), "actual cache writer wrapper keeps program relocation context in the UI");
                        Check(rawError.IndexOf("原始详情：", StringComparison.Ordinal) >= 0 && rawError.IndexOf("原始详情：", StringComparison.Ordinal) == rawError.LastIndexOf("原始详情：", StringComparison.Ordinal) && rawError.IndexOf("程序所在路径：", StringComparison.Ordinal) >= 0 && rawError.IndexOf("程序所在路径：", StringComparison.Ordinal) == rawError.LastIndexOf("程序所在路径：", StringComparison.Ordinal) && rawError.Contains("实际缓存写入拒绝测试") && rawError.IndexOf("HResult=0x80070005", StringComparison.Ordinal) >= 0 && rawError.IndexOf("HResult=0x80070005", StringComparison.Ordinal) == rawError.LastIndexOf("HResult=0x80070005", StringComparison.Ordinal), "actual cache writer error has one full raw block, code and program path");
                        Check(Equal(original, File.ReadAllBytes(source)), "presentation failures do not alter source bytes");
                        result.Summary += Environment.NewLine + new String('统', 2000); result.Warnings.Add(new String('注', 2000));
                        Console.WriteLine("Usability stage: layout probes"); ProbeLayouts(main, result, picker.Selection());
                        Check(heartbeatTicks > 0, "STA heartbeat continues during real operations and page navigation");
                        Console.WriteLine("SimpleUsabilityUIWorkflowTests PASS: " + checks + " assertions; real read-only import/export/date-preview, offline button/F1 help, unchanged source, result/error navigation, fixed actions at 960x640/1180x700/1366x768 with simulated 100/125/150% font/layout scaling; heartbeat=" + heartbeatTicks + "; not manual visual or native Windows-DPI acceptance");
                    }
                    catch (Exception ex) { failure = ex; Console.Error.WriteLine("Usability failure after " + checks + " assertions: " + ex.GetType().FullName + " " + ex.Message); }
                    try { Call(main, "CancelAll"); await Until(delegate { return !main.IsBusy; }, "cleanup idle"); }
                    catch (Exception ex) { if (failure == null) failure = ex; }
                    finally
                    {
                        heartbeat.Stop(); if (main.IsBusy) { main.Dispose(); Application.ExitThread(); } else main.Close();
                    }
                };
                Console.WriteLine("Usability stage: run message loop"); Application.Run(main); Console.WriteLine("Usability stage: loop returned");
            }
            foreach (Font font in probeFonts) font.Dispose(); probeFonts.Clear();
            foreach (string file in Directory.GetFiles(directory)) File.SetAttributes(file, FileAttributes.Normal);
            try { Directory.Delete(directory, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            if (failure != null) throw failure;
        }
        private static bool Equal(byte[] first, byte[] second)
        {
            if (first.Length != second.Length) return false; for (int i = 0; i < first.Length; i++) if (first[i] != second[i]) return false; return true;
        }
        private static string Xml(string value) { return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace(((char)34).ToString(), "&quot;"); }
        private static string Row(int number, params string[] values)
        {
            StringBuilder row = new StringBuilder("<row r='" + number + "'>");
            for (int i = 0; i < values.Length; i++) row.Append("<c r='").Append((char)('A' + i)).Append(number).Append("' t='inlineStr'><is><t xml:space='preserve'>").Append(Xml(values[i])).Append("</t></is></c>");
            return row.Append("</row>").ToString();
        }
        private static void ZipText(ZipArchive zip, string name, string text)
        { using (Stream stream = zip.CreateEntry(name).Open()) using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(text); }
        private static void Xlsx(string path, string rows)
        {
            using (FileStream file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                ZipText(zip, "[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/></Types>");
                ZipText(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='root' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>");
                ZipText(zip, "xl/workbook.xml", "<workbook xmlns='" + Ns + "' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets><sheet name='数据' sheetId='1' r:id='s1'/></sheets></workbook>");
                ZipText(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='s1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/></Relationships>");
                ZipText(zip, "xl/worksheets/sheet1.xml", "<worksheet xmlns='" + Ns + "'><sheetData>" + rows + "</sheetData></worksheet>");
            }
        }
    }
}

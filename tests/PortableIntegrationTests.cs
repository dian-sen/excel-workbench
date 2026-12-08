using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    // Integration only: reuse the test package builder/direct XML reader, never a production mapper.
    public static class PortableIntegrationTests
    {
        private static int checks;
        private static readonly CancellationToken None = CancellationToken.None;

        private static void Check(bool value, string why)
        { checks++; if (!value) throw new InvalidDataException("PortableIntegrationTests: " + why); }

        public static void Run()
        {
            string root = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "PI-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            AppDomain domain = null;
            try
            {
                // Keep both the application base and loader inputs as absolute local physical paths.
                // Load-by-identity avoids LoadFrom turning a Windows path outside the child base into a file URI.
                Assembly executing = Assembly.GetExecutingAssembly();
                string sourceAssembly = Path.GetFullPath(executing.Location);
                string localAssembly = Path.Combine(root, Path.GetFileName(sourceAssembly));
                File.Copy(sourceAssembly, localAssembly, false);
                foreach (string dependency in Directory.GetFiles(Path.GetDirectoryName(sourceAssembly), "*.dll", SearchOption.TopDirectoryOnly))
                    if (!SamePath(dependency, sourceAssembly)) File.Copy(dependency, Path.Combine(root, Path.GetFileName(dependency)), false);
                if (File.Exists(sourceAssembly + ".config")) File.Copy(sourceAssembly + ".config", localAssembly + ".config", false);
                // No changes to TEMP, the process working directory, ACLs, or host security settings.
                domain = AppDomain.CreateDomain("PortableIntegrationTests-" + Guid.NewGuid().ToString("N"), null,
                    new AppDomainSetup { ApplicationBase = Path.GetFullPath(root), ConfigurationFile = localAssembly + ".config" });
                IsolatedSuite suite = (IsolatedSuite)domain.CreateInstanceAndUnwrap(
                    executing.FullName, typeof(IsolatedSuite).FullName);
                int count = suite.Execute(root);
                Console.WriteLine("PortableIntegrationTests PASS assertions=" + count.ToString(CultureInfo.InvariantCulture) +
                    "; real OOXML, exact backups, isolated application workspace, pager disposal/cancellation");
            }
            finally
            {
                try { if (domain != null) AppDomain.Unload(domain); }
                finally { Directory.Delete(root, true); }
            }
        }

        public sealed class IsolatedSuite : MarshalByRefObject
        {
            public override object InitializeLifetimeService() { return null; }
            public int Execute(string root)
            {
                checks = 0;
                Check(SamePath(AppDomain.CurrentDomain.BaseDirectory, root), "child application base is the unique fixture root");
                LateHeaders(root, false);
                LateHeaders(root, true);
                StaleHeaders(root);
                EngineWorkspace(root);
                FilteredPager(root);
                return checks;
            }
        }

        private static bool SamePath(string a, string b)
        { return String.Equals(Path.GetFullPath(a).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), Path.GetFullPath(b).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), StringComparison.OrdinalIgnoreCase); }

        private static string CasePath(string root, string name)
        { string directory = Path.Combine(root, "fixtures", name); Directory.CreateDirectory(directory); return Path.Combine(directory, "source.xlsx"); }

        private static void WriteLateWorkbook(string path, bool epoch)
        {
            DataEditFixture.Write(path, epoch, true,
                DataEditFixture.S("数据", new[] { "左列", "右列", "保持" },
                    DataEditFixture.R(2, DataEditFixture.T("alpha"), null, DataEditFixture.T("untouched row two")),
                    DataEditFixture.R(3, null, DataEditFixture.T("beta"), DataEditFixture.T("untouched row three")),
                    DataEditFixture.R(257, null, null, DataEditFixture.T("late keep one"), DataEditFixture.T("260120"), DataEditFixture.T("000001234567890123456789")),
                    DataEditFixture.R(258, null, null, DataEditFixture.T("late keep two"), DataEditFixture.T("1.20"), DataEditFixture.F("1+2", "3"))),
                DataEditFixture.Other());
        }

        private static SimpleSheet InspectFive(string path)
        {
            Dictionary<string, byte[]> parts = DataEditFixture.Parts(path);
            XmlDocument raw = DataEditFixture.Document(parts["xl/worksheets/sheet1.xml"]);
            XmlNodeList cells = raw.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row'][@r='1']/*[local-name()='c']");
            Check(cells.Count == 3, "fixture has exactly three actual header cells, not five padded XML cells");
            WorkbookMetadata book = new WorkbookIO().InspectSimple(path, 1, 5, None);
            SheetMetadata sheet = book.Sheets.Single(s => s.Name == "数据");
            Check(sheet.Headers.SequenceEqual(new[] { "左列", "右列", "保持", "", "" }), "real inspection discovers late D/E and pads exact empty headers");
            Check(sheet.RowHint >= 258 && sheet.Preview.Count > 0, "late data is outside the small initial preview but included in inspection");
            Check(sheet.Preview.All(row => row.Count == 5), "earlier preview rows expand to the discovered physical width");
            return new SimpleSheet { FilePath = path, SheetName = "数据", HeaderRow = 1, Headers = new List<string>(sheet.Headers) };
        }

        private static SimpleDataEditRequest Request(SimpleSheet sheet, SimpleDataEditMode mode, int a, int b)
        {
            return new SimpleDataEditRequest { Sheet = sheet, Mode = mode, ColumnA = a, ColumnB = b,
                Dates = new SimpleDateOptions { DefaultYear = 2026, MinimumYear = 1900, MaximumYear = 2031, TwoDigitYearBase = 2000 } };
        }

        private static SimpleDataEditPlan ReadOnlyPreview(SimpleDataEditRequest request)
        {
            string path = request.Sheet.FilePath, directory = Path.GetDirectoryName(path);
            byte[] before = File.ReadAllBytes(path); DateTime stamp = File.GetLastWriteTimeUtc(path);
            string[] entries = DataEditFixture.Entries(directory);
            SimpleDataEditPlan plan = new WorkbookIO().PreviewSimpleDataEdit(request, null, None);
            Check(before.SequenceEqual(File.ReadAllBytes(path)), "preview leaves all source bytes unchanged");
            Check(stamp == File.GetLastWriteTimeUtc(path), "preview leaves source modification time unchanged");
            Check(entries.SequenceEqual(DataEditFixture.Entries(directory)), "preview creates no backup or adjacent staging files");
            return plan;
        }

        private static void ExactBackup(string path, SimpleDataEditOutcome result, byte[] before)
        {
            Check(!String.IsNullOrEmpty(result.BackupPath) && File.Exists(result.BackupPath), "commit creates a real backup");
            Check(SamePath(Path.GetDirectoryName(result.BackupPath), Path.GetDirectoryName(path)), "backup is adjacent to its own source");
            Check(before.SequenceEqual(File.ReadAllBytes(result.BackupPath)), "backup equals every original file byte");
        }

        private static void PreserveUnselected(Dictionary<string, byte[]> before, string path, params int[] selected)
        {
            Dictionary<string, byte[]> after = DataEditFixture.Parts(path);
            Check(before.Keys.OrderBy(x => x, StringComparer.Ordinal).SequenceEqual(after.Keys.OrderBy(x => x, StringComparer.Ordinal)), "package part names remain intact");
            foreach (string key in before.Keys)
                if (key != "xl/worksheets/sheet1.xml" && key != "xl/styles.xml")
                    Check(before[key].SequenceEqual(after[key]), "unrelated ZIP part remains byte-exact: " + key);
            DataEditFixture.Table oldSheet = DataEditFixture.ReadPart(before, 1), newSheet = DataEditFixture.ReadPart(after, 1);
            Check(oldSheet.Rows.Keys.OrderBy(x => x).SequenceEqual(newSheet.Rows.Keys.OrderBy(x => x)), "physical rows remain intact");
            foreach (int row in oldSheet.Rows.Keys)
            {
                IEnumerable<int> columns = oldSheet.Rows[row].Keys.Union(newSheet.Rows[row].Keys);
                foreach (int column in columns)
                    if (row == 1 || !selected.Contains(column))
                        Check(DataEditFixture.Signature(oldSheet.At(row, column).Xml) == DataEditFixture.Signature(newSheet.At(row, column).Xml), "unselected XML cell remains exact at " + row + "/" + column);
            }
            XmlDocument oldStyles = DataEditFixture.Document(before["xl/styles.xml"]), newStyles = DataEditFixture.Document(after["xl/styles.xml"]);
            XmlNodeList oldXfs = oldStyles.SelectNodes("//*[local-name()='cellXfs']/*"), newXfs = newStyles.SelectNodes("//*[local-name()='cellXfs']/*");
            Check(newXfs.Count >= oldXfs.Count, "new styles append to existing definitions");
            for (int i = 0; i < oldXfs.Count; i++) Check(DataEditFixture.Signature(oldXfs[i]) == DataEditFixture.Signature(newXfs[i]), "existing style index retains exact meaning");
        }

        private static void LateHeaders(string root, bool epoch)
        {
            string path = CasePath(root, epoch ? "late-1904" : "late-1900"); WriteLateWorkbook(path, epoch);
            SimpleSheet sheet = InspectFive(path);
            byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> originalParts = DataEditFixture.Parts(path);
            SimpleDataEditPlan fill = ReadOnlyPreview(Request(sheet, SimpleDataEditMode.FillBlanks, 0, 1));
            Check(fill.CanApply && fill.IssueCells == 0 && fill.FilledCells == 2, "five-column selection allows exact bidirectional A/B fill");
            Check(fill.Rows == 4, "preview counts four physical data rows including the late tail");
            SimpleDataEditOutcome filled = new WorkbookIO().EditSimpleData(fill, null, None);
            ExactBackup(path, filled, original); PreserveUnselected(originalParts, path, 0, 1);
            DataEditFixture.Table table = DataEditFixture.Read(path, 1);
            Check(table.At(2, 0).Raw == "alpha" && table.At(2, 1).Raw == "alpha" && table.At(3, 0).Raw == "beta" && table.At(3, 1).Raw == "beta", "fill writes the independently expected two values");
            byte[] beforeDates = File.ReadAllBytes(path); Dictionary<string, byte[]> beforeDateParts = DataEditFixture.Parts(path);
            // Reuse the original five-column selection: neither edit fabricates D1/E1 headers.
            SimpleDataEditPlan dates = ReadOnlyPreview(Request(sheet, SimpleDataEditMode.ConvertDates, 3, 0));
            Check(dates.CanApply && dates.IssueCells == 0 && dates.ChangedCells == 2, "date conversion accepts the originally headless physical D column");
            SimpleDataEditOutcome converted = new WorkbookIO().EditSimpleData(dates, null, None);
            ExactBackup(path, converted, beforeDates); PreserveUnselected(beforeDateParts, path, 3);
            Check(original.SequenceEqual(File.ReadAllBytes(filled.BackupPath)), "second commit preserves the first complete backup");
            table = DataEditFixture.Read(path, 1);
            foreach (int row in new[] { 257, 258 })
            {
                Check(table.At(row, 3).Kind == "Number" && table.At(row, 3).Raw == (epoch ? "44580" : "46042"), "date output is the literal expected native serial for the original epoch");
                Check(table.At(row, 3).Format == "yyyy-mm-dd", "date output uses the required native display format");
            }
            Check(table.Date1904 == epoch && table.At(257, 4).Raw == "000001234567890123456789", "epoch and unrelated long text ID survive both writes");
            Check(table.At(258, 4).Formula == "1+2" && table.At(258, 4).Raw == "3", "unselected tail formula and cached value survive");
            Console.WriteLine("PortableIntegrationTests late-headers-" + (epoch ? "1904" : "1900") + " PASS");
        }

        private static void MutateHeader(string path, string address, string value)
        {
            Dictionary<string, byte[]> parts = DataEditFixture.Parts(path);
            XmlDocument doc = DataEditFixture.Document(parts["xl/worksheets/sheet1.xml"]);
            XmlElement header = (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row'][@r='1']");
            XmlElement cell = (XmlElement)header.SelectSingleNode("*[local-name()='c'][@r='" + address + "']");
            if (cell == null) { cell = doc.CreateElement("c", DataEditFixture.Ns); cell.SetAttribute("r", address); header.AppendChild(cell); }
            cell.RemoveAll(); cell.SetAttribute("r", address); cell.SetAttribute("t", "inlineStr");
            XmlElement inline = doc.CreateElement("is", DataEditFixture.Ns), text = doc.CreateElement("t", DataEditFixture.Ns);
            text.InnerText = value; inline.AppendChild(text); cell.AppendChild(inline);
            parts["xl/worksheets/sheet1.xml"] = new UTF8Encoding(false).GetBytes(doc.OuterXml);
            DataEditFixture.WriteParts(path, parts);
        }

        private static void RejectUnchanged(string path, Action action, string messageFragment)
        {
            byte[] before = File.ReadAllBytes(path); DateTime stamp = File.GetLastWriteTimeUtc(path);
            string[] entries = DataEditFixture.Entries(Path.GetDirectoryName(path)); Exception failure = null;
            try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure != null && failure.Message.IndexOf(messageFragment, StringComparison.Ordinal) >= 0, "stale operation rejects for its specific source/header reason");
            Check(before.SequenceEqual(File.ReadAllBytes(path)) && stamp == File.GetLastWriteTimeUtc(path), "stale rejection never changes source bytes or timestamp");
            Check(entries.SequenceEqual(DataEditFixture.Entries(Path.GetDirectoryName(path))), "stale rejection creates neither backup nor staging leftovers");
        }

        private static void StaleHeaders(string root)
        {
            foreach (string address in new[] { "B1", "D1", "F1" })
            {
                string path = CasePath(root, "stale-" + address); WriteLateWorkbook(path, false);
                SimpleSheet sheet = InspectFive(path); SimpleDataEditRequest request = Request(sheet, SimpleDataEditMode.FillBlanks, 0, 1);
                SimpleDataEditPlan confirmed = ReadOnlyPreview(request);
                MutateHeader(path, address, "changed real header");
                RejectUnchanged(path, delegate { new WorkbookIO().PreviewSimpleDataEdit(request, null, None); }, "表头");
                RejectUnchanged(path, delegate { new WorkbookIO().EditSimpleData(confirmed, null, None); }, "源文件");
            }
            Console.WriteLine("PortableIntegrationTests stale-real-and-padded-headers PASS");
        }

        private static JobConfig EngineConfig(string source, string root, string temporary)
        {
            SheetInput sheet = new SheetInput { Name = "engine" }; sheet.Columns.Add("Name", 0);
            InputSource input = new InputSource { Path = source }; input.Sheets.Add(sheet);
            JobConfig config = new JobConfig { Mode = TaskMode.Append, MemoryBudgetMb = 8, TempDirectory = temporary, OutputPath = Path.Combine(root, "unused-output.xlsx") };
            config.Inputs.Add(input); config.Columns.Add(new ColumnSpec { Name = "Name", Kind = ColumnKind.Text });
            return config;
        }

        private static void EngineWorkspace(string root)
        {
            string path = CasePath(root, "engine");
            DataEditFixture.Write(path, false, false, DataEditFixture.S("engine", new[] { "Name" }, DataEditFixture.R(2, DataEditFixture.T("portable-sentinel"))));
            string expected = Path.Combine(root, "工作目录");
            JobConfig defaults = EngineConfig(path, root, ""); JobResult first = new Engine(new WorkbookIO()).Run(defaults, null, None);
            Check(SamePath(Path.GetDirectoryName(first.WorkDirectory), expected), "Engine default is application-base/工作目录 regardless of process TEMP");
            Check(Path.GetFileName(first.WorkDirectory).StartsWith("ExcelWorkbench-", StringComparison.Ordinal), "Engine allocates a unique prefixed child");
            Check(first.InputRows == 1 && first.OutputRows == 1 && File.Exists(first.ResultRowsPath), "real default-workspace engine run reads and emits the fixture row");
            Check(DiskRows.Read(first.ResultRowsPath).Single().Contains("portable-sentinel"), "engine output retains the independently specified payload");
            string explicitParent = Path.Combine(root, "explicit-cache"); Directory.CreateDirectory(explicitParent);
            string sentinel = Path.Combine(explicitParent, "keep.txt"); File.WriteAllText(sentinel, "keep explicit parent", Encoding.UTF8);
            JobConfig explicitConfig = EngineConfig(path, root, explicitParent); JobResult second = new Engine(new WorkbookIO()).Run(explicitConfig, null, None);
            Check(explicitConfig.TempDirectory == explicitParent && SamePath(Path.GetDirectoryName(second.WorkDirectory), explicitParent), "explicit TempDirectory is honored without rewriting its configured value");
            Check(second.WorkDirectory != first.WorkDirectory && Directory.Exists(first.WorkDirectory), "separate engine calls keep distinct existing work directories");
            Check(second.InputRows == 1 && second.OutputRows == 1 && File.ReadAllText(sentinel, Encoding.UTF8) == "keep explicit parent", "explicit run keeps its parent and unrelated owned sentinel intact");
            Console.WriteLine("PortableIntegrationTests engine-default-and-explicit-workspace PASS");
        }

        private static string[] Entries(string directory)
        { return Directory.Exists(directory) ? Directory.GetFileSystemEntries(directory).OrderBy(x => x, StringComparer.Ordinal).ToArray() : new string[0]; }

        private static string CreatedPagerDirectory(string workspace, string[] before)
        {
            string[] added = Entries(workspace).Except(before, StringComparer.Ordinal).ToArray();
            Check(added.Length == 1 && Directory.Exists(added[0]), "pager creates one unique owned child directory");
            Check(Path.GetFileName(added[0]).StartsWith("ExcelWorkbench-UI-", StringComparison.Ordinal) && File.Exists(Path.Combine(added[0], "filtered.rows")), "filtered.rows is inside its unique application workspace child");
            return added[0];
        }

        private static void FilteredPager(string root)
        {
            string directory = Path.Combine(root, "fixtures", "pager"); Directory.CreateDirectory(directory);
            string rowsPath = Path.Combine(directory, "input.rows"), workspace = Path.Combine(root, "工作目录");
            List<string[]> expected = new List<string[]>();
            using (BinaryWriter writer = new BinaryWriter(File.Create(rowsPath), new UTF8Encoding(false)))
                for (int i = 0; i < 2003; i++)
                {
                    string[] row = { "r" + i.ToString("D4", CultureInfo.InvariantCulture), i % 3 == 0 ? "Alpha payload" : i % 3 == 1 ? "beta payload" : "xxALPHAyy", i % 2 == 0 ? "ok" : "skip" };
                    writer.Write(3); foreach (string cell in row) writer.Write(cell);
                    // Independent fixture membership, not the production string/filter predicate.
                    if (i % 2 == 0 && (i % 3 == 0 || i % 3 == 2)) expected.Add(row);
                }
            byte[] source = File.ReadAllBytes(rowsPath); Directory.CreateDirectory(workspace);
            string sentinel = Path.Combine(workspace, "portable-keep.txt"); File.WriteAllText(sentinel, "keep pager sibling", Encoding.UTF8);
            string[] baseline = Entries(workspace); UiFilteredPager first = null, second = null;
            string firstDirectory = null, secondDirectory = null;
            try
            {
                first = UiFilteredPager.Create(rowsPath, "aLpHa", 2, "OK", None, null);
                firstDirectory = CreatedPagerDirectory(workspace, baseline);
                Check(first.Count == expected.Count && expected.Count > 600, "keyword/status conjunction is case-insensitive and spans three index blocks");
                List<string[]> actual = new List<string[]>();
                for (int page = 0; page * 137 < expected.Count; page++) actual.AddRange(first.GetPage(page, 137));
                Check(actual.Count == expected.Count, "all filtered pages have the expected total");
                for (int i = 0; i < expected.Count; i++) Check(expected[i].SequenceEqual(actual[i]), "filtered row order/payload remains exact across block boundaries");
                Check(first.GetPage(100, 137).Length == 0, "page beyond filtered result is empty");
                string[] withFirst = Entries(workspace);
                second = UiFilteredPager.Create(rowsPath, "R000", -1, "", None, null);
                secondDirectory = CreatedPagerDirectory(workspace, withFirst);
                Check(firstDirectory != secondDirectory && second.Count == 10, "concurrent pager uses a different folder and matches keyword in another field");
                first.Dispose(); first = null;
                Check(!Directory.Exists(firstDirectory) && File.Exists(Path.Combine(secondDirectory, "filtered.rows")), "Dispose removes only its own cache file and unique folder");
                second.Dispose(); second = null;
                Check(baseline.SequenceEqual(Entries(workspace)), "disposing all successful pagers restores the exact workspace entries");
            }
            finally { if (first != null) first.Dispose(); if (second != null) second.Dispose(); }
            string cancelledDirectory = null; bool observed = false, cancelled = false;
            using (CancellationTokenSource cancellation = new CancellationTokenSource())
            {
                UiFilteredPager unexpected = null;
                try
                {
                    unexpected = UiFilteredPager.Create(rowsPath, "alpha", 2, "ok", cancellation.Token, delegate(long scanned, long kept)
                    {
                        if (scanned >= 512)
                        {
                            string[] added = Entries(workspace).Except(baseline, StringComparer.Ordinal).ToArray();
                            observed = added.Length == 1 && Directory.Exists(added[0]) && File.Exists(Path.Combine(added[0], "filtered.rows"));
                            if (added.Length == 1) cancelledDirectory = added[0];
                            cancellation.Cancel();
                        }
                    });
                }
                catch (OperationCanceledException) { cancelled = true; }
                finally { if (unexpected != null) unexpected.Dispose(); }
            }
            Check(observed && cancelled, "cancellation occurs after the actual unique cache was created and 512 rows scanned");
            Check(cancelledDirectory != null && !Directory.Exists(cancelledDirectory) && baseline.SequenceEqual(Entries(workspace)), "cancelled scan deletes its cache and unique folder without touching siblings");
            bool missing = false;
            try { using (UiFilteredPager pager = UiFilteredPager.Create(Path.Combine(directory, "missing.rows"), "", -1, "", None, null)) { } }
            catch (FileNotFoundException) { missing = true; }
            Check(missing && baseline.SequenceEqual(Entries(workspace)), "input-open failure also removes the allocated unique folder");
            Check(source.SequenceEqual(File.ReadAllBytes(rowsPath)) && File.ReadAllText(sentinel, Encoding.UTF8) == "keep pager sibling", "pager never changes source rows or unrelated sibling data");
            Console.WriteLine("PortableIntegrationTests filtered-pager-keyword-dispose-cancel-failure PASS");
        }
    }
}

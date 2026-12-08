using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Real shared-string OOXML regression tests; never modify ACLs or machine/user environment.</summary>
    public static class TemporaryStorageTests
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string ContentNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string SheetName = "数据";
        private static readonly string[] Headers = { "ID", "说明" };
        private static readonly string[][] ReferenceRows = { new[] { "A", "参照甲" }, new[] { "B", "参照乙" } };
        private static readonly string[][] TargetRows = { new[] { "A", "首行 & <保留>" }, new[] { "C", "不重复" }, new[] { "B", "末行" }, new[] { "A", "重复值保留" } };
        private static readonly CancellationToken None = CancellationToken.None;
        private static int checks;

        public static void Run()
        {
            checks = 0;
            // Do not call Path.GetTempPath to create the test root: it is the condition under test.
            string root = Path.Combine(Directory.GetCurrentDirectory(), "ts-" + Guid.NewGuid().ToString("N"));
            string savedTemp = Environment.GetEnvironmentVariable("TEMP", EnvironmentVariableTarget.Process);
            string savedTmp = Environment.GetEnvironmentVariable("TMP", EnvironmentVariableTarget.Process);
            try
            {
                Directory.CreateDirectory(root);
                string reference = Path.Combine(root, "reference.xlsx"), target = Path.Combine(root, "target.xlsx");
                WriteSharedBook(reference, ReferenceRows); WriteSharedBook(target, TargetRows);
                byte[] referenceBefore = File.ReadAllBytes(reference), targetBefore = File.ReadAllBytes(target);
                RequireSharedStrings(reference); RequireSharedStrings(target);
                CandidateDirectories(root);

                string blocked = Path.Combine(root, "ordinary-file-blocking-temp");
                File.WriteAllText(blocked, "private TEMP/TMP blocker", new UTF8Encoding(false));
                byte[] blockerBefore = File.ReadAllBytes(blocked);
                Environment.SetEnvironmentVariable("TEMP", blocked, EnvironmentVariableTarget.Process);
                Environment.SetEnvironmentVariable("TMP", blocked, EnvironmentVariableTarget.Process);
                Check(SamePath(Path.GetTempPath(), blocked), "process TEMP/TMP must resolve to this test's ordinary file");
                Check(File.Exists(blocked) && !Directory.Exists(blocked), "blocked temporary root is a private ordinary file");

                InspectDefault(reference, ReferenceRows); InspectDefault(target, TargetRows);
                DefaultWorkflows(root, reference, target);
                ExplicitDirectory(root, target);
                ExplicitFailure(root, reference, target, blocked);
                SourceAccessMessage(target);
                EqualBytes(File.ReadAllBytes(reference), referenceBefore, "reference workbook remains byte-for-byte unchanged");
                EqualBytes(File.ReadAllBytes(target), targetBefore, "target workbook remains byte-for-byte unchanged");
                EqualBytes(File.ReadAllBytes(blocked), blockerBefore, "invalid TEMP/TMP file is not modified or replaced");
            }
            finally
            {
                // Each restoration and cleanup is attempted even if an earlier restoration fails.
                try { Environment.SetEnvironmentVariable("TEMP", savedTemp, EnvironmentVariableTarget.Process); }
                finally
                {
                    try { Environment.SetEnvironmentVariable("TMP", savedTmp, EnvironmentVariableTarget.Process); }
                    finally { if (Directory.Exists(root)) Directory.Delete(root, true); }
                }
            }
            Check(Environment.GetEnvironmentVariable("TEMP", EnvironmentVariableTarget.Process) == savedTemp, "TEMP restored after suite");
            Check(Environment.GetEnvironmentVariable("TMP", EnvironmentVariableTarget.Process) == savedTmp, "TMP restored after suite");
            Check(!Directory.Exists(root), "suite GUID directory removed");
            Console.WriteLine("TemporaryStorageTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + " (sharedStrings, invalid process TEMP/TMP, fallback, complete exports and messages)");
        }

        private static void Check(bool condition, string reason)
        { checks++; if (!condition) throw new InvalidOperationException("TemporaryStorageTests: " + reason); }

        private static T MustThrow<T>(Action action, string reason) where T : Exception
        {
            try { action(); }
            catch (T ex) { checks++; return ex; }
            throw new InvalidOperationException("TemporaryStorageTests: expected " + typeof(T).Name + ": " + reason);
        }

        private static bool SamePath(string left, string right)
        {
            return String.Equals(Path.GetFullPath(left).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar),
                Path.GetFullPath(right).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), StringComparison.OrdinalIgnoreCase);
        }

        private static void EqualBytes(byte[] actual, byte[] expected, string reason)
        {
            Check(actual.Length == expected.Length, reason + " length");
            for (int i = 0; i < actual.Length; i++)
                if (actual[i] != expected[i]) throw new InvalidOperationException("TemporaryStorageTests: " + reason + " byte " + i.ToString(CultureInfo.InvariantCulture));
            checks++;
        }

        private static void EqualValues(IList<string> actual, IList<string> expected, string reason)
        {
            Check(actual.Count == expected.Count, reason + " width");
            for (int i = 0; i < expected.Count; i++) Check(actual[i] == expected[i], reason + " column " + (i + 1).ToString(CultureInfo.InvariantCulture));
        }

        private static SimpleSheet Select(string path)
        { return new SimpleSheet { FilePath = path, SheetName = SheetName, HeaderRow = 1, Headers = new List<string>(Headers) }; }

        private static SimpleRequest Lookup(string output, string reference, string target)
        {
            return new SimpleRequest { Mode = SimpleMode.Lookup, Reference = Select(reference), Target = Select(target),
                ReferenceColumn = 0, TargetColumn = 0, OutputPath = output, TempDirectory = "" };
        }

        private static SimpleRequest Append(string output, string reference, string target)
        {
            SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append, OutputPath = output, TempDirectory = "" };
            request.Sheets.Add(Select(target)); request.Sheets.Add(Select(reference)); return request;
        }

        private static void CandidateDirectories(string root)
        {
            string firstBad = Path.Combine(root, "candidate-file-one"), secondBad = Path.Combine(root, "candidate-file-two");
            File.WriteAllText(firstBad, "first blocker"); File.WriteAllText(secondBad, "second blocker");
            string good = Path.Combine(root, "candidate-writable"), unused = Path.Combine(root, "candidate-not-needed");
            string first = AppTemp.CreateDirectoryFromCandidates(new[] { firstBad, good, unused }, "regression-");
            string second = AppTemp.CreateDirectoryFromCandidates(new[] { firstBad, good, unused }, "regression-");
            Check(SamePath(Path.GetDirectoryName(first), good) && SamePath(Path.GetDirectoryName(second), good), "bad first candidate falls back to first writable parent");
            Check(!SamePath(first, second), "each helper invocation creates a unique directory");
            Check(Path.GetFileName(first).StartsWith("regression-", StringComparison.Ordinal), "helper retains caller prefix");
            Check(!Directory.Exists(unused), "candidate search stops after first writable parent");
            Check(Directory.GetFileSystemEntries(first).Length == 0 && Directory.GetFileSystemEntries(second).Length == 0, "write/read probe leaves no files behind");
            string probe = Path.Combine(first, "test-write-read"); File.WriteAllText(probe, "usable");
            Check(File.ReadAllText(probe) == "usable", "returned directory is actually readable and writable");
            Directory.Delete(first, true); Directory.Delete(second, true);
            Check(File.ReadAllText(firstBad) == "first blocker" && File.ReadAllText(secondBad) == "second blocker", "candidate blockers remain unchanged");

            TemporaryStorageException error = MustThrow<TemporaryStorageException>(delegate
            { AppTemp.CreateDirectoryFromCandidates(new[] { firstBad, secondBad }, "all-fail-"); }, "all candidates unavailable");
            Check(error is IOException && error.InnerException != null, "all-failed helper retains IOException type and original cause");
            Check(error.Message.Contains(firstBad) && error.Message.Contains(secondBad), "all-failed error names every attempted cache location");
            Check(error.Message.IndexOf(firstBad, StringComparison.Ordinal) < error.Message.IndexOf(secondBad, StringComparison.Ordinal), "all-failed error preserves candidate order");
            CacheMessage(error, firstBad);
        }

        private static void InspectDefault(string path, string[][] expected)
        {
            WorkbookMetadata metadata = new WorkbookIO().InspectSimple(path, 1, 20, None);
            Check(metadata.Sheets.Count == 1 && metadata.Sheets[0].Name == SheetName, "default inspection discovers real sheet with bad TEMP/TMP");
            EqualValues(metadata.Sheets[0].Headers, Headers, "default shared-string headers");
            Check(metadata.Sheets[0].Preview.Count == expected.Length, "default inspection returns requested data preview");
            for (int r = 0; r < expected.Length; r++)
            {
                List<CellData> row = metadata.Sheets[0].Preview[r]; Check(row.Count == Headers.Length, "preview width");
                for (int c = 0; c < Headers.Length; c++) Check(row[c].Kind == "Text" && row[c].Raw == expected[r][c], "preview resolves shared-string values");
            }
        }

        private static void DefaultWorkflows(string root, string reference, string target)
        {
            string[] lookupHeaders = { Headers[0], Headers[1], "查重结果" };
            string[][] lookupRows = { new[] { "A", TargetRows[0][1], "重复" }, new[] { "C", TargetRows[1][1], "未重复" },
                new[] { "B", TargetRows[2][1], "重复" }, new[] { "A", TargetRows[3][1], "重复" } };
            SimpleRequest lookup = Lookup(Path.Combine(root, "default-lookup.xlsx"), reference, target);
            Check(lookup.TempDirectory == "", "lookup exercises empty TempDirectory");
            SimpleOutcome marked = new SimpleWorkflow().Run(lookup, null, None);
            Check(marked.Rows == 4 && marked.DuplicateRows == 3 && marked.UniqueRows == 1 && marked.EmptyRows == 0 && marked.ReviewRows == 0, "lookup classification succeeds with invalid system temp root");
            EqualValues(marked.Headers, lookupHeaders, "lookup output headers");
            VerifyPreview(marked, lookupRows); VerifyExport(lookup.OutputPath, lookupHeaders, lookupRows);

            SimpleRequest append = Append(Path.Combine(root, "default-append.xlsx"), reference, target);
            Check(append.TempDirectory == "", "append exercises empty TempDirectory");
            SimpleOutcome combined = new SimpleWorkflow().Run(append, null, None);
            string[][] appended = { TargetRows[0], TargetRows[1], TargetRows[2], TargetRows[3], ReferenceRows[0], ReferenceRows[1] };
            Check(combined.Rows == appended.Length && combined.DuplicateRows == 0 && combined.ReviewRows == 0, "append preserves all rows including duplicates");
            EqualValues(combined.Headers, Headers, "append output headers");
            VerifyPreview(combined, appended); VerifyExport(append.OutputPath, Headers, appended);
        }

        private static void VerifyPreview(SimpleOutcome outcome, string[][] expected)
        {
            Check(outcome.Preview.Count == expected.Length, "workflow returns complete small preview");
            for (int r = 0; r < expected.Length; r++) EqualValues(outcome.Preview[r], expected[r], "workflow preview row " + r.ToString(CultureInfo.InvariantCulture));
            Check(File.Exists(outcome.OutputPath), "workflow returns only after actual export exists");
        }

        private sealed class CacheObserver : IProgress<WorkProgress>
        {
            private readonly string parent;
            public bool Observed;
            public string DirectoryPath;
            public string Failure;
            public CacheObserver(string path) { parent = path; }
            public void Report(WorkProgress value)
            {
                if (Observed || Failure != null || value == null || value.Stage != "快照") return;
                try
                {
                    string[] children = Directory.GetDirectories(parent, "ExcelWorkbench-simple-*");
                    if (children.Length == 1) { Observed = true; DirectoryPath = children[0]; }
                    else Failure = "snapshot did not use exactly one child under explicit TempDirectory";
                }
                catch (Exception ex) { Failure = ex.ToString(); }
            }
        }

        private static void ExplicitDirectory(string root, string target)
        {
            string parent = Path.Combine(root, "explicit-writable"); Directory.CreateDirectory(parent);
            string marker = Path.Combine(parent, "caller-owned-marker"); File.WriteAllText(marker, "keep parent contents");
            string child = AppTemp.CreateDirectory(parent, "explicit-");
            Check(SamePath(Path.GetDirectoryName(child), parent), "helper does not discard a usable explicit parent");
            Check(Directory.GetFileSystemEntries(child).Length == 0, "explicit helper probe cleaned up"); Directory.Delete(child, true);

            WorkbookIO io = new WorkbookIO();
            WorkbookMetadata preview = io.InspectSimple(target, 1, 20, parent, None);
            EqualValues(preview.Sheets[0].Headers, Headers, "explicit inspection headers");
            Check(preview.Sheets[0].Preview.Count == TargetRows.Length, "explicit inspection succeeds");
            OnlyMarker(parent, marker, "explicit inspection cleans shared-string cache");
            using (IEnumerator<SourceRow> rows = io.ReadSimple(Select(target), parent, 100, None).GetEnumerator())
            {
                Check(rows.MoveNext(), "explicit cached row reader starts");
                string[] caches = Directory.GetDirectories(parent, "io_*");
                Check(caches.Length == 1, "live shared-string cache stays inside explicit parent");
                Check(File.Exists(Path.Combine(caches[0], "strings.bin")) && File.Exists(Path.Combine(caches[0], "offsets.bin")), "real shared-string data and offsets are written there");
                Check(!File.Exists(Path.Combine(caches[0], ".write-check")), "cache creation probe removed before use");
                int count = 0;
                do
                {
                    Check(count < TargetRows.Length, "explicit reader has no extra rows");
                    for (int c = 0; c < Headers.Length; c++) Check(rows.Current.Cells[c].Raw == TargetRows[count][c], "explicit reader resolves shared string");
                    count++;
                } while (rows.MoveNext());
                Check(count == TargetRows.Length, "explicit reader consumes all rows");
            }
            OnlyMarker(parent, marker, "explicit row reader disposes its cache");

            SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append, OutputPath = Path.Combine(root, "explicit-append.xlsx"), TempDirectory = parent };
            request.Sheets.Add(Select(target)); CacheObserver observer = new CacheObserver(parent);
            SimpleOutcome result = new SimpleWorkflow().Run(request, observer, None);
            Check(observer.Failure == null && observer.Observed, "workflow uses explicit parent while snapshot is alive: " + observer.Failure);
            Check(observer.DirectoryPath != null && !Directory.Exists(observer.DirectoryPath), "workflow removes its explicit child before returning");
            Check(result.Rows == TargetRows.Length, "explicit workflow succeeds with blocked TEMP/TMP");
            VerifyExport(request.OutputPath, Headers, TargetRows); OnlyMarker(parent, marker, "explicit workflow cleans work directory and retains caller marker");
        }

        private static void OnlyMarker(string parent, string marker, string reason)
        {
            string[] entries = Directory.GetFileSystemEntries(parent);
            Check(entries.Length == 1 && SamePath(entries[0], marker) && File.ReadAllText(marker) == "keep parent contents", reason);
        }

        private static void ExplicitFailure(string root, string reference, string target, string blocked)
        {
            TemporaryStorageException helper = MustThrow<TemporaryStorageException>(delegate { AppTemp.CreateDirectory(blocked, "explicit-fail-"); }, "explicit parent must fail without default fallback");
            CacheMessage(helper, blocked);
            TemporaryStorageException inspect = MustThrow<TemporaryStorageException>(delegate { new WorkbookIO().InspectSimple(target, 1, 20, blocked, None); }, "inspection must honor unavailable explicit cache parent");
            CacheMessage(inspect, blocked);
            TemporaryStorageException read = MustThrow<TemporaryStorageException>(delegate
            {
                using (IEnumerator<SourceRow> rows = new WorkbookIO().ReadSimple(Select(target), blocked, 100, None).GetEnumerator()) rows.MoveNext();
            }, "row reader must report cache failure rather than source permission");
            CacheMessage(read, blocked);
            string output = Path.Combine(root, "preserve-existing-output.xlsx"); File.Copy(reference, output);
            byte[] before = File.ReadAllBytes(output);
            SimpleRequest[] requests = { Lookup(output, reference, target), Append(output, reference, target) };
            foreach (SimpleRequest request in requests)
            {
                request.TempDirectory = blocked;
                TemporaryStorageException failure = MustThrow<TemporaryStorageException>(delegate { new SimpleWorkflow().Run(request, null, None); }, "workflow unavailable explicit parent");
                CacheMessage(failure, blocked); EqualBytes(File.ReadAllBytes(output), before, "temporary failure preserves existing export");
            }
        }

        private static string Friendly(Exception error)
        {
            MethodInfo method = typeof(SimpleForm).GetMethod("FriendlyError", BindingFlags.NonPublic | BindingFlags.Static);
            Check(method != null, "private FriendlyError entry point exists");
            return (string)method.Invoke(null, new object[] { error });
        }

        private static void CacheMessage(TemporaryStorageException error, string parent)
        {
            Check(error.Message.Contains(parent) && error.Message.Contains("缓存") && error.Message.Contains("不代表"), "temporary error identifies cache path and excludes source-read conclusion");
            Check(Friendly(error) == error.Message, "FriendlyError keeps actionable temporary message");
            Exception wrapped = new AggregateException(new UnauthorizedAccessException("无法读取源文件：this should not replace the cache explanation", error));
            Check(Friendly(wrapped) == error.Message, "temporary cause takes priority over outer source access error and AggregateException");
        }

        private static void SourceAccessMessage(string path)
        {
            string message = "无法读取源文件：" + path + "。Access to the path is denied.";
            string direct = Friendly(new UnauthorizedAccessException(message));
            Check(direct.Contains(path) && direct.Contains("拒绝"), "non-temp UnauthorizedAccessException keeps exact source path");
            string wrapped = Friendly(new IOException(message, new UnauthorizedAccessException("Access is denied.")));
            Check(wrapped.Contains(path) && wrapped.Contains("拒绝"), "wrapped non-temp access error keeps outer source-file context");
        }

        private static void Part(ZipArchive zip, string name, Action<XmlWriter> write)
        {
            using (Stream stream = zip.CreateEntry(name).Open())
            using (XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false }))
            { writer.WriteStartDocument(); write(writer); writer.WriteEndDocument(); }
        }

        private static void Relationship(XmlWriter writer, string id, string type, string target)
        {
            writer.WriteStartElement("Relationship", PackageRelNs); writer.WriteAttributeString("Id", id);
            writer.WriteAttributeString("Type", RelNs + "/" + type); writer.WriteAttributeString("Target", target); writer.WriteEndElement();
        }

        private static void Override(XmlWriter writer, string name, string contentType)
        {
            writer.WriteStartElement("Override", ContentNs); writer.WriteAttributeString("PartName", name);
            writer.WriteAttributeString("ContentType", contentType); writer.WriteEndElement();
        }

        private static void WriteSharedBook(string path, string[][] data)
        {
            List<string[]> rows = new List<string[]>(); rows.Add(Headers); rows.AddRange(data);
            List<string> strings = new List<string>(); Dictionary<string, int> indices = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string[] row in rows) foreach (string value in row) if (!indices.ContainsKey(value)) { indices.Add(value, strings.Count); strings.Add(value); }
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                Part(zip, "[Content_Types].xml", delegate(XmlWriter w)
                {
                    w.WriteStartElement("Types", ContentNs);
                    w.WriteStartElement("Default", ContentNs); w.WriteAttributeString("Extension", "rels"); w.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml"); w.WriteEndElement();
                    w.WriteStartElement("Default", ContentNs); w.WriteAttributeString("Extension", "xml"); w.WriteAttributeString("ContentType", "application/xml"); w.WriteEndElement();
                    Override(w, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
                    Override(w, "/xl/worksheets/sheet1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
                    Override(w, "/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"); w.WriteEndElement();
                });
                Part(zip, "_rels/.rels", delegate(XmlWriter w) { w.WriteStartElement("Relationships", PackageRelNs); Relationship(w, "book", "officeDocument", "xl/workbook.xml"); w.WriteEndElement(); });
                Part(zip, "xl/workbook.xml", delegate(XmlWriter w)
                {
                    w.WriteStartElement("workbook", MainNs); w.WriteAttributeString("xmlns", "r", null, RelNs);
                    w.WriteStartElement("sheets", MainNs); w.WriteStartElement("sheet", MainNs); w.WriteAttributeString("name", SheetName); w.WriteAttributeString("sheetId", "1");
                    w.WriteAttributeString("r", "id", RelNs, "sheet"); w.WriteEndElement(); w.WriteEndElement(); w.WriteEndElement();
                });
                Part(zip, "xl/_rels/workbook.xml.rels", delegate(XmlWriter w)
                {
                    w.WriteStartElement("Relationships", PackageRelNs); Relationship(w, "sheet", "worksheet", "worksheets/sheet1.xml");
                    Relationship(w, "shared", "sharedStrings", "sharedStrings.xml"); w.WriteEndElement();
                });
                Part(zip, "xl/sharedStrings.xml", delegate(XmlWriter w)
                {
                    w.WriteStartElement("sst", MainNs); w.WriteAttributeString("count", (rows.Count * Headers.Length).ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("uniqueCount", strings.Count.ToString(CultureInfo.InvariantCulture));
                    foreach (string text in strings) { w.WriteStartElement("si", MainNs); w.WriteElementString("t", MainNs, text); w.WriteEndElement(); } w.WriteEndElement();
                });
                Part(zip, "xl/worksheets/sheet1.xml", delegate(XmlWriter w)
                {
                    w.WriteStartElement("worksheet", MainNs); w.WriteStartElement("sheetData", MainNs);
                    for (int r = 0; r < rows.Count; r++)
                    {
                        w.WriteStartElement("row", MainNs); w.WriteAttributeString("r", (r + 1).ToString(CultureInfo.InvariantCulture));
                        for (int c = 0; c < Headers.Length; c++)
                        {
                            w.WriteStartElement("c", MainNs); w.WriteAttributeString("r", ((char)('A' + c)).ToString() + (r + 1).ToString(CultureInfo.InvariantCulture));
                            w.WriteAttributeString("t", "s"); w.WriteElementString("v", MainNs, indices[rows[r][c]].ToString(CultureInfo.InvariantCulture)); w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }
                    w.WriteEndElement(); w.WriteEndElement();
                });
            }
        }

        private static XmlDocument LoadPart(ZipArchive zip, string name)
        {
            ZipArchiveEntry entry = zip.GetEntry(name); Check(entry != null, "OOXML part exists: " + name);
            XmlDocument document = new XmlDocument(); document.XmlResolver = null;
            using (Stream stream = entry.Open())
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) document.Load(reader);
            return document;
        }

        private static string TextRuns(XmlNode node)
        {
            StringBuilder text = new StringBuilder();
            foreach (XmlNode part in node.SelectNodes(".//*[local-name()='t']")) text.Append(part.InnerText);
            return text.ToString();
        }

        private static void RequireSharedStrings(string path)
        {
            using (FileStream file = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                Check(LoadPart(zip, "xl/sharedStrings.xml").SelectNodes("/*[local-name()='sst']/*[local-name()='si']").Count > 0, "fixture contains non-empty sharedStrings table");
                XmlNodeList cells = LoadPart(zip, "xl/worksheets/sheet1.xml").SelectNodes("//*[local-name()='c']");
                Check(cells.Count > Headers.Length, "fixture includes header and body cells");
                foreach (XmlElement cell in cells) Check(cell.GetAttribute("t") == "s", "every fixture cell actually references sharedStrings");
            }
        }

        private static void VerifyExport(string path, IList<string> headers, string[][] expected)
        {
            // Independent ZIP/XML reload: do not use outcome.Preview or the application reader as the export oracle.
            Check(File.Exists(path), "actual exported XLSX exists");
            using (FileStream file = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                XmlNodeList sheets = LoadPart(zip, "xl/workbook.xml").SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']");
                Check(sheets.Count == 1, "export has one result sheet");
                string relationshipId = ((XmlElement)sheets[0]).GetAttribute("id", RelNs), target = null;
                foreach (XmlElement relation in LoadPart(zip, "xl/_rels/workbook.xml.rels").SelectNodes("//*[local-name()='Relationship']"))
                    if (relation.GetAttribute("Id") == relationshipId) target = relation.GetAttribute("Target");
                Check(!String.IsNullOrEmpty(target), "result worksheet relationship resolves");
                string part = new Uri(new Uri("http://fixture/xl/workbook.xml"), target).AbsolutePath.TrimStart('/');
                List<string> shared = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null)
                    foreach (XmlNode item in LoadPart(zip, "xl/sharedStrings.xml").SelectNodes("/*[local-name()='sst']/*[local-name()='si']")) shared.Add(TextRuns(item));
                XmlNodeList rows = LoadPart(zip, part).SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']");
                Check(rows.Count == expected.Length + 1, "entire exported header and data row count");
                for (int r = 0; r < rows.Count; r++)
                {
                    XmlElement row = (XmlElement)rows[r]; Check(row.GetAttribute("r") == (r + 1).ToString(CultureInfo.InvariantCulture), "export retains physical row order");
                    XmlNodeList cells = row.SelectNodes("*[local-name()='c']"); Check(cells.Count == headers.Count, "export retains all expected columns");
                    for (int c = 0; c < headers.Count; c++)
                    {
                        XmlElement cell = (XmlElement)cells[c];
                        Check(cell.GetAttribute("r") == ((char)('A' + c)).ToString() + (r + 1).ToString(CultureInfo.InvariantCulture), "export cell coordinate");
                        Check(cell.SelectSingleNode("*[local-name()='f']") == null, "exported strings are not executable formulas");
                        string type = cell.GetAttribute("t"), text;
                        if (type == "inlineStr") text = TextRuns(cell);
                        else
                        {
                            XmlNode value = cell.SelectSingleNode("*[local-name()='v']"); Check(value != null, "exported text has value");
                            if (type == "s")
                            {
                                int index = Int32.Parse(value.InnerText, CultureInfo.InvariantCulture); Check(index >= 0 && index < shared.Count, "export shared index in range"); text = shared[index];
                            }
                            else { Check(type == "str", "exported cell is text"); text = value.InnerText; }
                        }
                        Check(text == (r == 0 ? headers[c] : expected[r - 1][c]), "complete exported value at " + cell.GetAttribute("r"));
                    }
                }
            }
        }
    }
}

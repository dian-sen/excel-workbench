using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.Win32.SafeHandles;

namespace ExcelWorkbench
{
    // Actual Windows filesystem aliases, independent ZIP/XML fixtures and complete result readback.
    // Native setup refusals are reported as SKIP; no shell, elevation, fallback aliases or external paths.
    public static class SimplePathSafetyTests
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static int checks, skips;

        [DllImport("kernel32.dll", EntryPoint = "CreateHardLinkW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CreateHardLink(string name, string existing, IntPtr security);
        [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint sharing, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeviceIoControl(SafeFileHandle handle, uint control, byte[] input, int inputSize, IntPtr output, int outputSize, out int returned, IntPtr overlapped);
        [DllImport("kernel32.dll", EntryPoint = "RemoveDirectoryW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool RemoveDirectory(string path);

        private sealed class InlineProgress : IProgress<WorkProgress>
        {
            private readonly Action<WorkProgress> callback;
            public InlineProgress(Action<WorkProgress> action) { callback = action; }
            public void Report(WorkProgress value) { callback(value); }
        }
        private static void Check(bool condition, string message)
        { checks++; if (!condition) throw new InvalidOperationException("SimplePathSafetyTests: " + message); }
        private static void EqualBytes(byte[] left, byte[] right, string reason)
        {
            Check(left.Length == right.Length, reason + " length");
            for (int i = 0; i < left.Length; i++) if (left[i] != right[i]) throw new InvalidOperationException("SimplePathSafetyTests: " + reason + " byte " + i.ToString(Invariant));
            checks++;
        }
        private static bool SetupRefused(int error, string operation)
        {
            // These are explicit platform/permission limitations, not test passes. Invalid buffers fail.
            if (error != 1 && error != 5 && error != 50 && error != 1314) return false;
            skips++; Console.WriteLine("SimplePathSafetyTests SKIP " + operation + ": Win32 " + error.ToString(Invariant) + " " + new Win32Exception(error).Message);
            return true;
        }
        private static Exception NativeError(string operation, int error)
        { return new IOException(operation + " failed with Win32 " + error.ToString(Invariant), new Win32Exception(error)); }
        private static bool HardLink(string path, string original)
        {
            if (CreateHardLink(path, original, IntPtr.Zero)) return true;
            int error = Marshal.GetLastWin32Error();
            if (SetupRefused(error, "actual hard-link creation")) return false;
            throw NativeError("CreateHardLinkW", error);
        }
        private static bool Junction(string path, string target)
        {
            Directory.CreateDirectory(path);
            bool created = false;
            try
            {
                // REPARSE_DATA_BUFFER for IO_REPARSE_TAG_MOUNT_POINT. Offsets are bytes from PathBuffer.
                byte[] substitute = Encoding.Unicode.GetBytes(@"\??\" + Path.GetFullPath(target));
                byte[] print = Encoding.Unicode.GetBytes(Path.GetFullPath(target));
                byte[] buffer;
                using (MemoryStream memory = new MemoryStream())
                using (BinaryWriter writer = new BinaryWriter(memory, Encoding.Unicode))
                {
                    writer.Write(0xA0000003u); writer.Write((ushort)(8 + substitute.Length + 2 + print.Length + 2)); writer.Write((ushort)0);
                    writer.Write((ushort)0); writer.Write((ushort)substitute.Length); writer.Write((ushort)(substitute.Length + 2)); writer.Write((ushort)print.Length);
                    writer.Write(substitute); writer.Write((ushort)0); writer.Write(print); writer.Write((ushort)0);
                    buffer = memory.ToArray();
                }
                using (SafeFileHandle handle = CreateFile(path, 0x40000000, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero))
                {
                    if (handle.IsInvalid)
                    {
                        int error = Marshal.GetLastWin32Error();
                        if (SetupRefused(error, "junction directory handle")) return false;
                        throw NativeError("CreateFileW junction", error);
                    }
                    int returned;
                    if (!DeviceIoControl(handle, 0x000900A4, buffer, buffer.Length, IntPtr.Zero, 0, out returned, IntPtr.Zero))
                    {
                        int error = Marshal.GetLastWin32Error();
                        if (SetupRefused(error, "actual junction creation")) return false;
                        throw NativeError("FSCTL_SET_REPARSE_POINT", error);
                    }
                }
                created = true;
                Check((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0, "junction setup produced an actual reparse point");
                return true;
            }
            finally { if (!created && Directory.Exists(path)) Directory.Delete(path, false); }
        }
        private static SimpleSheet Select(string path, string sheet)
        { return new SimpleSheet { FilePath = path, SheetName = sheet, HeaderRow = 1, Headers = new List<string>(new[] { "Key", "Payload" }) }; }
        private static SimpleRequest Lookup(string root, string reference, string target, string output)
        {
            return new SimpleRequest { Mode = SimpleMode.Lookup, Reference = Select(reference, "Rows"), Target = Select(target, "Rows"),
                ReferenceColumn = 0, TargetColumn = 0, TempDirectory = root, OutputPath = output };
        }
        private static SimpleRequest Append(string root, string output, params SimpleSheet[] sheets)
        {
            SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append, TempDirectory = root, OutputPath = output };
            request.Sheets.AddRange(sheets); return request;
        }
        private static void CleanWork(string root)
        {
            Check(Directory.GetDirectories(root, "ExcelWorkbench-simple-*").Length == 0, "temporary workflow directories removed");
            foreach (string directory in new[] { root, Path.Combine(root, "real") })
                Check(Directory.GetFiles(directory, ".*.tmp.xlsx").Length == 0, "uncommitted export removed from " + Path.GetFileName(directory));
        }
        private static void Reject(Action action, string[] expectedWords, string reason)
        {
            Exception failure = null;
            try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure != null, reason + " must reject");
            Check(!(failure is OperationCanceledException), reason + " reports validation rather than cancellation");
            bool matched = false; foreach (string word in expectedWords) if (failure.Message.Contains(word)) matched = true;
            Check(matched, reason + " reports the actual path/duplicate reason: " + failure.Message);
        }
        private static void RejectRun(SimpleRequest request, string[] words, string reason)
        { Reject(delegate { new SimpleWorkflow().Run(request, null, CancellationToken.None); }, words, reason); CleanWork(request.TempDirectory); }
        private static void VerifyInputs(string source, byte[] sourceBytes, string other, byte[] otherBytes)
        { EqualBytes(File.ReadAllBytes(source), sourceBytes, "source workbook unchanged"); EqualBytes(File.ReadAllBytes(other), otherBytes, "other workbook unchanged"); }
        private static void AliasCases(string root, string original, string alias, string distinct, string label)
        {
            byte[] originalBytes = File.ReadAllBytes(original), otherBytes = File.ReadAllBytes(distinct);
            Check(SimplePathSafety.SamePath(original, alias) && SimplePathSafety.SamePath(alias, original), label + " symmetric same identity");
            Check(SimplePathSafety.Key(original) == SimplePathSafety.Key(alias), label + " identity key equal");
            foreach (bool aliasIsReference in new[] { false, true })
            {
                SimpleRequest request = aliasIsReference ? Lookup(root, original, distinct, alias) : Lookup(root, distinct, original, alias);
                RejectRun(request, new[] { "覆盖", "源文件" }, label + " lookup output alias of " + (aliasIsReference ? "reference" : "target"));
                EqualBytes(File.ReadAllBytes(alias), originalBytes, label + " alias content unchanged"); VerifyInputs(original, originalBytes, distinct, otherBytes);
            }
            RejectRun(Append(root, alias, Select(original, "Rows"), Select(distinct, "Rows")), new[] { "覆盖", "源文件" }, label + " append output aliases source");
            string duplicateOutput = Path.Combine(root, label + "-duplicate-output.xlsx"); WriteBook(duplicateOutput, "OLD"); byte[] old = File.ReadAllBytes(duplicateOutput);
            RejectRun(Append(root, duplicateOutput, Select(original, "Rows"), Select(alias, "Rows")), new[] { "重复选择", "重复项" }, label + " duplicate sheet through aliases");
            EqualBytes(File.ReadAllBytes(duplicateOutput), old, label + " duplicate rejection preserves previous output");
            string allowed = Path.Combine(root, label + "-different-sheets.xlsx");
            SimpleOutcome outcome = new SimpleWorkflow().Run(Append(root, allowed, Select(original, "Rows"), Select(alias, "Other")), null, CancellationToken.None);
            Check(outcome.Rows == 2, label + " different sheets from same workbook remain allowed");
            VerifyResult(allowed, new[] { "Key", "Payload" }, new[] { new[] { "K", "source" }, new[] { "K2", "source-other" } });
            VerifyInputs(original, originalBytes, distinct, otherBytes); CleanWork(root);
            Console.WriteLine("SimplePathSafetyTests " + label + " identity/output-protection/duplicate/different-sheets PASS");
        }
        private static void CommitAlias(string root, string original, string other)
        {
            string output = Path.Combine(root, "late-output-alias.xlsx"); byte[] before = File.ReadAllBytes(original), beforeOther = File.ReadAllBytes(other);
            bool observed = false, installed = false;
            InlineProgress progress = new InlineProgress(delegate(WorkProgress value)
            {
                if (value.Stage != "核对结果" || observed) return;
                observed = true;
                if (!CreateHardLink(output, original, IntPtr.Zero)) throw NativeError("CreateHardLinkW before commit", Marshal.GetLastWin32Error());
                installed = true;
            });
            Reject(delegate { new SimpleWorkflow().Run(Lookup(root, other, original, output), progress, CancellationToken.None); }, new[] { "覆盖", "源文件" }, "commit rechecks newly installed output alias");
            Check(observed && installed, "late-alias test reached actual post-export pre-commit callback");
            VerifyInputs(original, before, other, beforeOther); EqualBytes(File.ReadAllBytes(output), before, "late alias was not atomically replaced");
            Check(SimplePathSafety.SamePath(output, original), "late alias still names original identity after rejected commit"); CleanWork(root);
            Console.WriteLine("SimplePathSafetyTests late-output-alias-at-commit PASS");
        }
        private static void ExportGuard(string root, string original, string alias)
        {
            string spool = Path.Combine(root, "export-guard.rows");
            using (DiskRows.Writer writer = new DiskRows.Writer(spool)) writer.Add(SimpleData.Encode(new List<CellData> { new CellData { Kind = "Text", Raw = "changed" } }));
            byte[] before = File.ReadAllBytes(original);
            Reject(delegate { new WorkbookIO().ExportSimple(alias, new[] { "Key" }, spool, new[] { original }, null, CancellationToken.None); }, new[] { "覆盖", "源文件" }, "direct exporter rejects existing source alias");
            EqualBytes(File.ReadAllBytes(original), before, "direct exporter source unchanged"); EqualBytes(File.ReadAllBytes(alias), before, "direct exporter alias unchanged"); CleanWork(root);
        }
        public static void Run()
        {
            checks = 0; skips = 0;
            if (Environment.OSVersion.Platform != PlatformID.Win32NT)
            { Console.WriteLine("SimplePathSafetyTests SKIP: actual Windows filesystem identity tests require Windows."); return; }
            string root = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "ExcelWorkbench-PathTests-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(root);
            try
            {
                string real = Path.Combine(root, "real"); Directory.CreateDirectory(real);
                string source = Path.Combine(real, "source.xlsx"), other = Path.Combine(real, "distinct.xlsx");
                WriteBook(source, "source"); File.Copy(source, other); byte[] sourceBytes = File.ReadAllBytes(source), otherBytes = File.ReadAllBytes(other);
                Check(!SimplePathSafety.SamePath(source, other), "byte-identical separate files are distinct");
                Check(SimplePathSafety.Key(source) != SimplePathSafety.Key(other), "distinct files have different native identity keys");
                Check(SimplePathSafety.SamePath(source, Path.Combine(real, ".", "source.xlsx")), "lexical alias resolves to same file");
                string distinctOutput = Path.Combine(root, "distinct-append.xlsx");
                SimpleOutcome result = new SimpleWorkflow().Run(Append(root, distinctOutput, Select(source, "Rows"), Select(other, "Rows")), null, CancellationToken.None);
                Check(result.Rows == 2, "distinct identical-content workbooks may both be appended");
                VerifyResult(distinctOutput, new[] { "Key", "Payload" }, new[] { new[] { "K", "source" }, new[] { "K", "source" } });
                VerifyInputs(source, sourceBytes, other, otherBytes); CleanWork(root);
                Console.WriteLine("SimplePathSafetyTests distinct-identical-content-files PASS");
                string hard = Path.Combine(root, "hard-alias.xlsx");
                if (HardLink(hard, source)) { AliasCases(root, source, hard, other, "hard-link"); ExportGuard(root, source, hard); CommitAlias(root, source, other); }
                string junction = Path.Combine(root, "junction");
                if (Junction(junction, real))
                {
                    string through = Path.Combine(junction, "source.xlsx");
                    AliasCases(root, source, through, other, "junction");
                    Check(SimplePathSafety.SamePath(Path.Combine(real, "new-result.xlsx"), Path.Combine(junction, "new-result.xlsx")), "missing output resolves through junction parent");
                    Check(!SimplePathSafety.SamePath(source, Path.Combine(junction, "new-result.xlsx")), "new sibling output through junction is distinct");
                    string allowed = Path.Combine(junction, "allowed-result.xlsx");
                    SimpleOutcome lookup = new SimpleWorkflow().Run(Lookup(root, other, source, allowed), null, CancellationToken.None);
                    Check(lookup.Rows == 1 && lookup.DuplicateRows == 1, "distinct output via junction parent succeeds");
                    VerifyResult(Path.Combine(real, "allowed-result.xlsx"), new[] { "Key", "Payload", "查重结果" }, new[] { new[] { "K", "source", "重复" } });
                }
                VerifyInputs(source, sourceBytes, other, otherBytes); CleanWork(root);
            }
            finally { DeleteOwnedTree(root, root); }
            Check(!Directory.Exists(root), "unique fixture directory and aliases completely removed");
            Console.WriteLine("SimplePathSafetyTests PASS assertions=" + checks.ToString(Invariant) + " skippedNativeGroups=" + skips.ToString(Invariant));
        }
        private static void DeleteOwnedTree(string root, string path)
        {
            string full = Path.GetFullPath(path);
            if (!String.Equals(full, root, StringComparison.OrdinalIgnoreCase) && !full.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Refusing cleanup outside test-owned GUID directory.");
            if (!Directory.Exists(full)) return;
            FileAttributes attributes = File.GetAttributes(full);
            if ((attributes & FileAttributes.ReparsePoint) != 0)
            {
                // Remove the junction entry itself; never enumerate or recursively delete its destination.
                if (!RemoveDirectory(full)) throw NativeError("RemoveDirectoryW owned junction", Marshal.GetLastWin32Error());
                return;
            }
            // Unlink directory aliases before their real targets, so no dangling junction is skipped.
            foreach (string entry in Directory.GetFileSystemEntries(full))
            {
                FileAttributes child = File.GetAttributes(entry);
                if ((child & (FileAttributes.Directory | FileAttributes.ReparsePoint)) == (FileAttributes.Directory | FileAttributes.ReparsePoint)) DeleteOwnedTree(root, entry);
            }
            foreach (string entry in Directory.GetFileSystemEntries(full))
            {
                FileAttributes child = File.GetAttributes(entry);
                if ((child & FileAttributes.Directory) != 0) DeleteOwnedTree(root, entry);
                else File.Delete(entry); // Removing a hard-link name does not rewrite the underlying file.
            }
            Directory.Delete(full, false);
        }
        private static void Entry(ZipArchive zip, string name, string xml)
        { using (StreamWriter writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false))) writer.Write(xml); }
        private static string Escape(string value)
        { return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;"); }
        private static string Cell(string coordinate, string text)
        { return "<c r=\"" + coordinate + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Escape(text) + "</t></is></c>"; }
        private static void WriteBook(string path, string payload)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                Entry(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
                Entry(zip, "_rels/.rels", "<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"book\" Type=\"" + RelNs + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Entry(zip, "xl/workbook.xml", "<workbook xmlns=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\"><sheets><sheet name=\"Rows\" sheetId=\"1\" r:id=\"s1\"/><sheet name=\"Other\" sheetId=\"2\" r:id=\"s2\"/></sheets></workbook>");
                Entry(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"s1\" Type=\"" + RelNs + "/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"s2\" Type=\"" + RelNs + "/worksheet\" Target=\"worksheets/sheet2.xml\"/></Relationships>");
                for (int i = 1; i <= 2; i++)
                    Entry(zip, "xl/worksheets/sheet" + i.ToString(Invariant) + ".xml", "<worksheet xmlns=\"" + MainNs + "\"><sheetData><row r=\"1\">" + Cell("A1", "Key") + Cell("B1", "Payload") + "</row><row r=\"2\">" + Cell("A2", i == 1 ? "K" : "K2") + Cell("B2", i == 1 ? payload : payload + "-other") + "</row></sheetData></worksheet>");
            }
        }
        private static XmlDocument Part(ZipArchive zip, string path)
        {
            ZipArchiveEntry entry = zip.GetEntry(path); Check(entry != null, "independent result part exists " + path);
            XmlDocument document = new XmlDocument(); document.XmlResolver = null;
            using (Stream stream = entry.Open())
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) document.Load(reader);
            return document;
        }
        private static string Runs(XmlNode node)
        {
            StringBuilder text = new StringBuilder(); foreach (XmlNode item in node.SelectNodes(".//*[local-name()='t']")) text.Append(item.InnerText); return text.ToString();
        }
        private static void VerifyResult(string path, string[] headers, string[][] rows)
        {
            using (FileStream file = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                XmlDocument workbook = Part(zip, "xl/workbook.xml"); XmlNodeList sheets = workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']");
                Check(sheets.Count == 1, "exactly one output worksheet");
                string id = ((XmlElement)sheets[0]).GetAttribute("id", RelNs), target = null;
                foreach (XmlElement relation in Part(zip, "xl/_rels/workbook.xml.rels").SelectNodes("//*[local-name()='Relationship']")) if (relation.GetAttribute("Id") == id) target = relation.GetAttribute("Target");
                Check(target != null, "output sheet relationship exists");
                string sheetPath = new Uri(new Uri("http://fixture/xl/workbook.xml"), target).AbsolutePath.TrimStart('/');
                List<string> shared = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null) foreach (XmlNode item in Part(zip, "xl/sharedStrings.xml").SelectNodes("//*[local-name()='si']")) shared.Add(Runs(item));
                XmlNodeList actualRows = Part(zip, sheetPath).SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']");
                Check(actualRows.Count == rows.Length + 1, "complete result row count");
                for (int r = 0; r < actualRows.Count; r++)
                {
                    XmlElement row = (XmlElement)actualRows[r]; Check(row.GetAttribute("r") == (r + 1).ToString(Invariant), "original result row order");
                    XmlNodeList cells = row.SelectNodes("*[local-name()='c']"); Check(cells.Count == headers.Length, "exact result width");
                    for (int c = 0; c < headers.Length; c++)
                    {
                        XmlElement cell = (XmlElement)cells[c]; Check(cell.GetAttribute("r") == ((char)('A' + c)).ToString() + (r + 1).ToString(Invariant), "exact result cell coordinate");
                        Check(cell.SelectSingleNode("*[local-name()='f']") == null, "result contains values only");
                        string type = cell.GetAttribute("t"), value;
                        if (type == "inlineStr") value = Runs(cell);
                        else if (type == "s") value = shared[Int32.Parse(cell.SelectSingleNode("*[local-name()='v']").InnerText, Invariant)];
                        else { Check(type == "str", "text fixture preserves text type"); value = cell.SelectSingleNode("*[local-name()='v']").InnerText; }
                        Check(value == (r == 0 ? headers[c] : rows[r - 1][c]), "full independent result value matches");
                    }
                }
            }
        }
    }
}

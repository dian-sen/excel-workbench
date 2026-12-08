using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    // Real package/BIFF fixtures; only unique test-created temporary directories are changed.
    public static class SimpleDataEditingTests
    {
        private static int checks;
        private static readonly CancellationToken None = CancellationToken.None;
        private static void Check(bool value, string why) { checks++; if (!value) throw new InvalidDataException("SimpleDataEditingTests: " + why); }
        private static void Case(string name, Action body, List<string> failures)
        { try { body(); Console.WriteLine("SimpleDataEditingTests " + name + " PASS"); } catch (Exception ex) { failures.Add(name + ": " + ex); } }
        public static void Run()
        {
            checks = 0; string root = DataEditFixture.Root("data-edit"); List<string> failures = new List<string>();
            try
            {
                Case("blank-is-not-zero-null-or-joiner", BlankDefinition, failures);
                Case("xlsx-fill-exact-types-display-and-opaque-preservation", delegate { FillXlsx(root); }, failures);
                Case("strict-and-explicit-partial-never-copy-risk-formula-error", delegate { StrictPartial(root); }, failures);
                Case("dates-five-spellings-native1900-and-followup-export", delegate { Dates(root, false); }, failures);
                Case("dates-five-spellings-native1904-and-followup-export", delegate { Dates(root, true); }, failures);
                Case("misstyled-date-code-warns-real2234-and-ambiguity-block", delegate { DateIssues(root); }, failures);
                Case("confirmed-plan-is-private-snapshot-not-display-fields", delegate { PlanMutation(root); }, failures);
                Case("sha-identity-lock-readonly-and-cancellation-fail-safe", delegate { Safety(root); }, failures);
                Case("bounded-preview-physical-maxrows-and-merged-data", delegate { Bounds(root); }, failures);
                Case("biff8-fill-date-strict-partial-and-backups", delegate { Biff(root); }, failures);
                if (failures.Count != 0) throw new InvalidOperationException(String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("SimpleDataEditingTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + "; independent OOXML/NPOI readback, original backups, no shell/Excel automation");
            }
            finally { Directory.Delete(root, true); }
        }
        private static SimpleDataEditRequest Request(string path, SimpleDataEditMode mode)
        { return new SimpleDataEditRequest { Sheet = DataEditFixture.Select(path, "数据", 1), Mode = mode, ColumnA = 0, ColumnB = 1, Dates = new SimpleDateOptions { DefaultYear = 2026, MinimumYear = 1900, MaximumYear = 2031, TwoDigitYearBase = 2000 } }; }
        private static SimpleDataEditPlan Preview(SimpleDataEditRequest request)
        { return new WorkbookIO().PreviewSimpleDataEdit(request, null, None); }
        private static SimpleDataEditOutcome Commit(SimpleDataEditPlan plan)
        { return new WorkbookIO().EditSimpleData(plan, null, None); }
        private static string PathFor(string root, string name, string extension)
        { string dir = System.IO.Path.Combine(root, name); Directory.CreateDirectory(dir); return System.IO.Path.Combine(dir, "source" + extension); }
        private static void ExactBackup(string source, SimpleDataEditOutcome outcome, byte[] original)
        {
            Check(!String.IsNullOrEmpty(outcome.BackupPath) && File.Exists(outcome.BackupPath), "successful edit has backup");
            Check(System.IO.Path.GetDirectoryName(outcome.BackupPath) == System.IO.Path.GetDirectoryName(source) && outcome.BackupPath.Contains(".data-backup-"), "adjacent recognizable data backup");
            Check(original.SequenceEqual(File.ReadAllBytes(outcome.BackupPath)), "backup is the entire original source byte-for-byte");
        }
        private static SimpleDataEditPlan PreviewReadOnly(SimpleDataEditRequest request)
        {
            string hash = DataEditFixture.Hash(request.Sheet.FilePath); DateTime modified = File.GetLastWriteTimeUtc(request.Sheet.FilePath); string[] entries = DataEditFixture.Entries(System.IO.Path.GetDirectoryName(request.Sheet.FilePath));
            SimpleDataEditPlan plan = Preview(request);
            Check(hash == DataEditFixture.Hash(request.Sheet.FilePath) && modified == File.GetLastWriteTimeUtc(request.Sheet.FilePath) && entries.SequenceEqual(DataEditFixture.Entries(System.IO.Path.GetDirectoryName(request.Sheet.FilePath))), "preview does not write or create sidecars");
            Check(String.Equals(plan.SourceSha256, hash, StringComparison.OrdinalIgnoreCase), "preview binds complete source SHA256"); return plan;
        }
        private static Exception FailureStable(string path, Action action, string why)
        {
            string hash = DataEditFixture.Hash(path), dir = System.IO.Path.GetDirectoryName(path); DateTime modified = File.GetLastWriteTimeUtc(path); string[] entries = DataEditFixture.Entries(dir); Exception failure = null;
            try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure != null, why + " must reject");
            Check(!(failure is MissingMethodException) && !(failure is TypeLoadException), why + " is real validation, not missing API");
            Check(hash == DataEditFixture.Hash(path) && modified == File.GetLastWriteTimeUtc(path) && entries.SequenceEqual(DataEditFixture.Entries(dir)), why + " leaves bytes/mtime/directory unchanged"); return failure;
        }
        private static void NoOp(string path, SimpleDataEditRequest request)
        {
            string hash = DataEditFixture.Hash(path); DateTime modified = File.GetLastWriteTimeUtc(path); string[] entries = DataEditFixture.Entries(System.IO.Path.GetDirectoryName(path));
            SimpleDataEditPlan plan = PreviewReadOnly(request); Check(plan.CanApply && plan.ChangedCells == 0, "already-native display is a genuine no-op"); SimpleDataEditOutcome outcome = Commit(plan);
            Check(String.IsNullOrEmpty(outcome.BackupPath) && hash == DataEditFixture.Hash(path) && modified == File.GetLastWriteTimeUtc(path) && entries.SequenceEqual(DataEditFixture.Entries(System.IO.Path.GetDirectoryName(path))), "no-op preserves whole source and creates no backup/staging file");
        }
        private static void BlankDefinition()
        {
            foreach (CellData value in new[] { null, new CellData(), new CellData { Kind = "Text", Raw = null }, new CellData { Kind = "Text", Raw = " \t\r\n\u00A0\u3000\u200B\uFEFF\u2060\u0001\U000E0001" } }) Check(SimpleBlank.IsBlank(value), "wholly whitespace/control/format is blank");
            foreach (CellData value in new[] { new CellData { Kind = "Text", Raw = "NULL" }, new CellData { Kind = "Text", Raw = "0" }, new CellData { Kind = "Number", Raw = "0" }, new CellData { Kind = "Text", Raw = "\u200C" }, new CellData { Kind = "Text", Raw = "\u200D" }, new CellData { Kind = "Empty", Formula = true }, new CellData { Kind = "Error", Raw = "#N/A" } }) Check(!SimpleBlank.IsBlank(value), "literal NULL/zero/joiner/formula/error is not empty");
        }
        private static void FillXlsx(string root)
        {
            string path = PathFor(root, "fill", ".xlsx"); string escaped = "line\r\nvalue\rEND literal_x000D_\u0001";
            DataEditFixture.Sheet sheet = DataEditFixture.S("数据", new[] { "Left", "Right", "Other" },
                DataEditFixture.R(2, DataEditFixture.T("123456789012345678"), null, DataEditFixture.F("1+2", "3")),
                DataEditFixture.R(3, null, DataEditFixture.T("00123"), DataEditFixture.T("untouched")),
                DataEditFixture.R(4, DataEditFixture.T(" \t\r\n\u00A0\u200B\uFEFF\u2060\u0001\U000E0001"), DataEditFixture.T("NULL")),
                DataEditFixture.R(5, DataEditFixture.N("0", "General")),
                DataEditFixture.R(6, DataEditFixture.T("left"), DataEditFixture.T("right")),
                DataEditFixture.R(7, DataEditFixture.T("\u200B"), DataEditFixture.T("\t ")),
                DataEditFixture.R(8, DataEditFixture.N("1.2345E+4", "0.00E+00")),
                DataEditFixture.R(9, DataEditFixture.T("\u200D")),
                DataEditFixture.R(10, DataEditFixture.T(escaped)));
            DataEditFixture.Write(path, false, true, sheet, DataEditFixture.Other()); Dictionary<string, byte[]> before = DataEditFixture.Parts(path); byte[] original = File.ReadAllBytes(path);
            SimpleDataEditRequest request = Request(path, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan plan = PreviewReadOnly(request);
            Check(plan.CanApply && plan.Rows == 9 && plan.FilledCells == 7 && plan.BlankRows == 1 && plan.IssueCells == 0 && plan.ChangedCells >= plan.FilledCells && plan.Preview.Count <= 200, "exact physical rows/fill/blank totals with bounded preview");
            SimpleDataEditOutcome outcome = Commit(plan); ExactBackup(path, outcome, original); DataEditFixture.Table table = DataEditFixture.Read(path, 1);
            AssertText(table, 2, 0, "123456789012345678"); AssertText(table, 2, 1, "123456789012345678"); AssertText(table, 3, 0, "00123"); AssertText(table, 3, 1, "00123"); AssertText(table, 4, 0, "NULL"); AssertText(table, 4, 1, "NULL");
            Check(table.At(5, 0).Kind == "Number" && table.At(5, 1).Kind == "Number" && table.At(5, 0).Raw == "0" && table.At(5, 1).Raw == "0", "zero is copied as numeric nonblank");
            AssertText(table, 6, 0, "left"); AssertText(table, 6, 1, "right");
            Check(table.At(7, 0).Raw == "\u200B" && table.At(7, 1).Raw == "\t ", "both invisible blanks retain original spelling");
            foreach (int c in new[] { 0, 1 }) Check(table.At(8, c).Kind == "Number" && table.At(8, c).Raw == "1.2345E+4" && table.At(8, c).Format == "0.############################", "scientific numeric display fixed without changing raw/type");
            AssertText(table, 9, 1, "\u200D"); AssertText(table, 10, 0, escaped); AssertText(table, 10, 1, escaped);
            Check(DataEditFixture.Signature(table.At(2, 2).Xml) == DataEditFixture.Signature(DataEditFixture.ReadPart(before, 1).At(2, 2).Xml), "unselected formula expression/cache/type/style unchanged");
            PreserveParts(path, before); Check(table.Width(0) >= 20 && table.Width(1) >= 20, "selected display widths bounded and useful"); NoOp(path, Request(path, SimpleDataEditMode.FillBlanks));
            // Native ISO source dates remain native ISO on fill, not a local-time or numeric rewrite.
            string iso = PathFor(root, "fill-iso", ".xlsx"); DataEditFixture.Write(iso, false, false, DataEditFixture.S("数据", new[] { "Left", "Right" }, DataEditFixture.R(2, DataEditFixture.D("2026-01-20T12:00:00.1234567"))));
            SimpleDataEditPlan isoPlan = PreviewReadOnly(Request(iso, SimpleDataEditMode.FillBlanks)); Check(isoPlan.CanApply && isoPlan.FilledCells == 1, "explicit native ISO is safe fill"); Commit(isoPlan); DataEditFixture.Table native = DataEditFixture.Read(iso, 1);
            foreach (int c in new[] { 0, 1 }) Check(native.At(2, c).Kind == "Date" && native.At(2, c).Raw == "2026-01-20T12:00:00.1234567" && native.At(2, c).Format == "yyyy-mm-dd", "fill preserves ISO raw/type/subseconds without timezone conversion");
        }
        private static void AssertText(DataEditFixture.Table table, int row, int column, string expected)
        { DataEditFixture.Value actual = table.At(row, column); Check(actual.Kind == "Text" && actual.Raw == expected && actual.Format == "@" && actual.Formula == null, "exact text plus @ at " + DataEditFixture.Address(column, row)); }
        private static void PreserveParts(string path, Dictionary<string, byte[]> before)
        {
            Dictionary<string, byte[]> after = DataEditFixture.Parts(path); Check(before.Keys.OrderBy(s => s, StringComparer.Ordinal).SequenceEqual(after.Keys.OrderBy(s => s, StringComparer.Ordinal)), "no package part lost or added");
            foreach (string part in before.Keys) if (part != "xl/worksheets/sheet1.xml" && part != "xl/styles.xml") Check(before[part].SequenceEqual(after[part]), "unrelated part exact bytes " + part);
            XmlDocument a = DataEditFixture.Document(before["xl/styles.xml"]), b = DataEditFixture.Document(after["xl/styles.xml"]); XmlNodeList oldXfs = a.SelectNodes("//*[local-name()='cellXfs']/*"), newXfs = b.SelectNodes("//*[local-name()='cellXfs']/*");
            Check(newXfs.Count >= oldXfs.Count, "original style count never shrinks"); for (int i = 0; i < oldXfs.Count; i++) Check(DataEditFixture.Signature(oldXfs[i]) == DataEditFixture.Signature(newXfs[i]), "original style definition immutable");
        }
        private static void StrictPartial(string root)
        {
            string path = PathFor(root, "unsafe-fill", ".xlsx"); DataEditFixture.Sheet sheet = DataEditFixture.S("数据", new[] { "Left", "Right", "Other" },
                DataEditFixture.R(2, DataEditFixture.N("123456789012345678", "yyyy-mm-dd")),
                DataEditFixture.R(3, DataEditFixture.F("1+2", "3")), DataEditFixture.R(4, DataEditFixture.E("#N/A")),
                DataEditFixture.R(5, DataEditFixture.T("safe")), DataEditFixture.R(6, null, DataEditFixture.F("1+3", "4")),
                DataEditFixture.R(7, null, DataEditFixture.E("#VALUE!")), DataEditFixture.R(8, DataEditFixture.N("1e-100", "General")),
                DataEditFixture.R(9, DataEditFixture.N("1e-1000", "General")), DataEditFixture.R(10, DataEditFixture.N("60", "yyyy-mm-dd")),
                DataEditFixture.R(11, DataEditFixture.N("-1", "yyyy-mm-dd")), DataEditFixture.R(12, DataEditFixture.D("2026-01-20T00:00:00Z")),
                DataEditFixture.R(13, DataEditFixture.D("1899-12-31")), DataEditFixture.R(14, DataEditFixture.N("260120", "yyyy-mm-dd")),
                DataEditFixture.R(15, DataEditFixture.D("2234-01-20")));
            DataEditFixture.Write(path, false, true, sheet, DataEditFixture.Other()); byte[] original = File.ReadAllBytes(path); DataEditFixture.Table before = DataEditFixture.Read(path, 1);
            SimpleDataEditRequest request = Request(path, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan strict = PreviewReadOnly(request);
            Check(!strict.CanApply && strict.IssueCells == 13 && strict.FilledCells == 1, "strict rejects every risky numeric/formula/error/calendar/ISO while previewing safe fill");
            FailureStable(path, delegate { Commit(strict); }, "strict commit"); request.AllowPartial = true; SimpleDataEditPlan partial = PreviewReadOnly(request); Check(partial.CanApply && partial.IssueCells == 13 && partial.FilledCells == 1 && partial.Warnings.Count != 0, "partial must be explicit and report unhandled cells");
            SimpleDataEditOutcome outcome = Commit(partial); ExactBackup(path, outcome, original); DataEditFixture.Table after = DataEditFixture.Read(path, 1); AssertText(after, 5, 1, "safe");
            foreach (int row in new[] { 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15 }) foreach (int c in new[] { 0, 1 }) Check(DataEditFixture.Signature(before.At(row, c).Xml) == DataEditFixture.Signature(after.At(row, c).Xml), "unsafe original and empty partner remain untouched row " + row + " col " + c);
            Check(after.At(8, 0).Raw == "1e-100" && after.At(9, 0).Raw == "1e-1000" && after.At(8, 1).Kind == "Empty" && after.At(9, 1).Kind == "Empty", "tiny numeric never underflows into a copied/displayed zero");
            Check(after.At(14, 0).Raw == "260120" && after.At(14, 1).Kind == "Empty", "Fill must not retain misleading native 2612 or reinterpret code as 2026; explicit date tool is required");
        }
        private static void Dates(string root, bool epoch)
        {
            string path = PathFor(root, epoch ? "date1904" : "date1900", ".xlsx"); string serial = epoch ? "44580" : "46042"; List<DataEditFixture.Row> rows = new List<DataEditFixture.Row>(); string[] texts = { "260120", "2026120", "26.1.20", "1.20", "2026-1-20" };
            for (int i = 0; i < texts.Length; i++) rows.Add(DataEditFixture.R(i + 2, DataEditFixture.T(texts[i]), DataEditFixture.T("keep" + i), i == 0 ? DataEditFixture.F("2+3", "5") : null));
            rows.Add(DataEditFixture.R(7, DataEditFixture.N(serial + ".5000", "yyyy-mm-dd hh:mm:ss"), DataEditFixture.T("no rounding")));
            DataEditFixture.Write(path, epoch, true, DataEditFixture.S("数据", new[] { "Date", "Payload", "Other" }, rows.ToArray()), DataEditFixture.Other()); byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> parts = DataEditFixture.Parts(path);
            SimpleDataEditRequest request = Request(path, SimpleDataEditMode.ConvertDates); SimpleDataEditPlan plan = PreviewReadOnly(request); Check(plan.CanApply && plan.IssueCells == 0 && plan.Rows == 6 && plan.FilledCells == 0 && plan.ChangedCells == 6, "all five text dates plus native time date formatted"); SimpleDataEditOutcome outcome = Commit(plan); ExactBackup(path, outcome, original);
            DataEditFixture.Table table = DataEditFixture.Read(path, 1); for (int r = 2; r <= 7; r++) Check(table.At(r, 0).Kind == "Number" && table.At(r, 0).Raw == (r == 7 ? serial + ".5000" : serial) && table.At(r, 0).Format == "yyyy-mm-dd", "native date serial and complete stored fraction, row " + r);
            Check(table.Date1904 == epoch && table.Width(0) >= 16, "epoch unchanged and date visible width"); PreserveParts(path, parts); NoOp(path, Request(path, SimpleDataEditMode.ConvertDates));
            // Native date values survive the next ordinary append AND lookup export (never text masquerading as a date).
            foreach (SimpleMode mode in new[] { SimpleMode.Append, SimpleMode.Lookup })
            {
                string output = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(path), mode + ".xlsx"); SimpleSheet selected = DataEditFixture.Select(path, "数据", 1); SimpleRequest export = new SimpleRequest { Mode = mode, OutputPath = output, TempDirectory = root, Target = selected, Reference = selected, TargetColumn = 0, ReferenceColumn = 0 }; export.Sheets.Add(selected);
                new SimpleWorkflow().Run(export, null, None); DataEditFixture.Table exported = DataEditFixture.Read(output, 1);
                for (int r = 2; r <= 7; r++) Check(exported.At(r, 0).Kind == "Number" && Decimal.Parse(exported.At(r, 0).Raw, CultureInfo.InvariantCulture) == (r == 7 ? 46042.5m : 46042m) && exported.At(r, 0).Format == "yyyy-mm-dd", "followup export native serial/format not display string");
                Check(exported.Width(0) >= 16, "followup export keeps date wide enough");
            }
        }
        private static void DateIssues(string root)
        {
            string path = PathFor(root, "date-issues", ".xlsx"); DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Date", "Payload" },
                DataEditFixture.R(2, DataEditFixture.T("2026112"), DataEditFixture.T("seven digits")), DataEditFixture.R(3, DataEditFixture.N("1.2", "General")),
                DataEditFixture.R(4, DataEditFixture.D("2234-01-20")), DataEditFixture.R(5, DataEditFixture.N("122008", "yyyy-mm-dd")),
                DataEditFixture.R(6, DataEditFixture.N("1234567890123456", "yyyy-mm-dd")), DataEditFixture.R(7, DataEditFixture.N("260120", "yyyy-mm-dd")), DataEditFixture.R(8, DataEditFixture.T("2026-02-29"))));
            SimpleDataEditRequest request = Request(path, SimpleDataEditMode.ConvertDates); SimpleDataEditPlan strict = PreviewReadOnly(request); Check(!strict.CanApply && strict.IssueCells == 6 && strict.Warnings.Any(w => w.Contains("编码")), "ambiguous/date-range/precision issues block; misstyled valid code warning is visible"); FailureStable(path, delegate { Commit(strict); }, "unsafe date strict commit");
            request.AllowPartial = true; SimpleDataEditPlan partial = PreviewReadOnly(request); Check(partial.CanApply && partial.IssueCells == 6 && partial.ChangedCells == 1, "only the warned but determinate code can convert in partial plan"); DataEditFixture.Table before = DataEditFixture.Read(path, 1); Commit(partial); DataEditFixture.Table after = DataEditFixture.Read(path, 1);
            foreach (int row in new[] { 2, 3, 4, 5, 6, 8 }) Check(DataEditFixture.Signature(before.At(row, 0).Xml) == DataEditFixture.Signature(after.At(row, 0).Xml), "bad/ambiguous date unchanged row " + row);
            Check(after.At(7, 0).Kind == "Number" && after.At(7, 0).Raw == "46042" && after.At(7, 0).Format == "yyyy-mm-dd", "numeric 260120 with erroneous date style becomes 2026-01-20, not year 2612/2234");
            string layout = PathFor(root, "date-layout", ".xlsx"); DataEditFixture.Write(layout, false, false, DataEditFixture.S("数据", new[] { "Date", "Payload" }, DataEditFixture.R(2, DataEditFixture.T("2026112")))); SimpleDataEditRequest explicitLayout = Request(layout, SimpleDataEditMode.ConvertDates); explicitLayout.Dates.SevenDigitLayout = SimpleSevenDigitDateLayout.YyyyMMd; SimpleDataEditPlan resolved = PreviewReadOnly(explicitLayout); Check(resolved.CanApply && resolved.IssueCells == 0, "explicit seven-digit layout resolves ambiguity"); Commit(resolved); Check(DataEditFixture.Read(layout, 1).At(2, 0).Raw == "46328", "explicit yyyyMMd is 2026-11-02");
        }
        private static string Small(string root, string name)
        { string path = PathFor(root, name, ".xlsx"); DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Left", "Right", "Decoy" }, DataEditFixture.R(2, DataEditFixture.T("alpha000"), null, DataEditFixture.T("keep0000")))); return path; }
        private static void PlanMutation(string root)
        {
            string path = Small(root, "plan-mutation"), decoy = Small(root, "decoy"); string decoyHash = DataEditFixture.Hash(decoy); SimpleDataEditRequest request = Request(path, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan plan = PreviewReadOnly(request); byte[] original = File.ReadAllBytes(path);
            request.Sheet.FilePath = decoy; request.Sheet.Headers.Clear(); request.ColumnA = 2; request.ColumnB = 0; request.Mode = SimpleDataEditMode.ConvertDates; request.AllowPartial = true; request.Dates.DefaultYear = 2234;
            plan.FilePath = decoy; plan.SheetName = "missing"; plan.Mode = SimpleDataEditMode.ConvertDates; plan.Rows = -1; plan.ChangedCells = 0; plan.FilledCells = 99999; plan.FormattedCells = 0; plan.BlankRows = 999; plan.UnchangedRows = 999; plan.IssueCells = 0; plan.CanApply = false; plan.SourceSha256 = new string('0', 64); plan.Summary = "forged"; plan.Preview.Clear(); plan.Warnings.Clear();
            SimpleDataEditOutcome outcome = Commit(plan); ExactBackup(path, outcome, original); DataEditFixture.Table table = DataEditFixture.Read(path, 1); AssertText(table, 2, 1, "alpha000"); Check(table.At(2, 2).Raw == "keep0000" && DataEditFixture.Hash(decoy) == decoyHash && outcome.FilledCells == 1 && outcome.FilePath == path, "only original private request executed; display/caller mutations cannot redirect or enlarge operation");
            FailureStable(path, delegate { Commit(new SimpleDataEditPlan { FilePath = path, CanApply = true }); }, "manually forged plan");
        }
        private static void Safety(string root)
        {
            string path = Small(root, "sha-change"); SimpleDataEditPlan plan = PreviewReadOnly(Request(path, SimpleDataEditMode.FillBlanks)); long length = new FileInfo(path).Length; DateTime modified = File.GetLastWriteTimeUtc(path); Dictionary<string, byte[]> parts = DataEditFixture.Parts(path); string text = Encoding.UTF8.GetString(parts["xl/worksheets/sheet1.xml"]); Check(text.Contains("alpha000"), "tamper sentinel exists"); parts["xl/worksheets/sheet1.xml"] = Encoding.UTF8.GetBytes(text.Replace("alpha000", "bravo000")); DataEditFixture.WriteParts(path, parts); File.SetLastWriteTimeUtc(path, modified); Check(new FileInfo(path).Length == length && File.GetLastWriteTimeUtc(path) == modified, "same-size/same-mtime tamper precondition"); FailureStable(path, delegate { Commit(plan); }, "SHA stale body with identical headers/length/mtime");
            string identity = Small(root, "identity-change"); SimpleDataEditPlan identityPlan = PreviewReadOnly(Request(identity, SimpleDataEditMode.FillBlanks)); string replacement = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(identity), "replacement.xlsx"); File.WriteAllBytes(replacement, File.ReadAllBytes(identity)); DateTime oldTime = File.GetLastWriteTimeUtc(identity); File.Replace(replacement, identity, null); File.SetLastWriteTimeUtc(identity, oldTime); FailureStable(identity, delegate { Commit(identityPlan); }, "same-bytes different native file identity");
            string cancel = Small(root, "cancel"); SimpleDataEditRequest cancelledRequest = Request(cancel, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan cancelledPlan = PreviewReadOnly(cancelledRequest); using (CancellationTokenSource source = new CancellationTokenSource()) { source.Cancel(); Check(FailureStable(cancel, delegate { new WorkbookIO().PreviewSimpleDataEdit(cancelledRequest, null, source.Token); }, "cancelled preview") is OperationCanceledException, "preview cancellation remains cancellation"); Check(FailureStable(cancel, delegate { new WorkbookIO().EditSimpleData(cancelledPlan, null, source.Token); }, "cancelled commit") is OperationCanceledException, "commit cancellation remains cancellation"); }
            string locked = Small(root, "locked"); SimpleDataEditPlan lockedPlan = PreviewReadOnly(Request(locked, SimpleDataEditMode.FillBlanks)); string hash = DataEditFixture.Hash(locked); string[] entries = DataEditFixture.Entries(System.IO.Path.GetDirectoryName(locked)); Exception lockFailure = null; using (FileStream held = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { try { Commit(lockedPlan); } catch (Exception ex) { lockFailure = ex; } } Check(lockFailure != null && hash == DataEditFixture.Hash(locked) && entries.SequenceEqual(DataEditFixture.Entries(System.IO.Path.GetDirectoryName(locked))), "exclusive lock fails with source/sidecars intact");
            string readOnly = Small(root, "readonly"); SimpleDataEditPlan readOnlyPlan = PreviewReadOnly(Request(readOnly, SimpleDataEditMode.FillBlanks)); FileAttributes attributes = File.GetAttributes(readOnly); try { File.SetAttributes(readOnly, attributes | FileAttributes.ReadOnly); FailureStable(readOnly, delegate { Commit(readOnlyPlan); }, "readonly commit"); } finally { File.SetAttributes(readOnly, attributes); }
        }
        private static void Bounds(string root)
        {
            string path = PathFor(root, "preview-bound", ".xlsx"); List<DataEditFixture.Row> rows = new List<DataEditFixture.Row>(); for (int r = 2; r <= 222; r++) rows.Add(DataEditFixture.R(r, DataEditFixture.T("ID" + r)));
            DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Left", "Right" }, rows.ToArray())); SimpleDataEditRequest request = Request(path, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan plan = PreviewReadOnly(request); Check(plan.Rows == 221 && plan.FilledCells == 221 && plan.Preview.Count == 200 && plan.Preview[0].RowNumber == 2, "full scan with bounded physical-coordinate preview"); request.MaxRows = 100; FailureStable(path, delegate { Preview(request); }, "physical row limit");
            string merged = Small(root, "merged"); Dictionary<string, byte[]> parts = DataEditFixture.Parts(merged); parts["xl/worksheets/sheet1.xml"] = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(parts["xl/worksheets/sheet1.xml"]).Replace("</worksheet>", "<mergeCells count=\"1\"><mergeCell ref=\"A2:B2\"/></mergeCells></worksheet>")); DataEditFixture.WriteParts(merged, parts); FailureStable(merged, delegate { Preview(Request(merged, SimpleDataEditMode.FillBlanks)); }, "selected merged data");
        }
        private static void Biff(string root)
        {
            string path = PathFor(root, "biff-fill", ".xls"); HSSFWorkbook book = new HSSFWorkbook();
            try
            {
                ISheet sheet = book.CreateSheet("数据"); IRow head = sheet.CreateRow(0); foreach (int c in new[] { 0, 1, 2 }) head.CreateCell(c).SetCellValue(new[] { "Left", "Right", "Other" }[c]);
                ICellStyle sci = book.CreateCellStyle(); sci.DataFormat = book.CreateDataFormat().GetFormat("0.00E+00"); sci.FillForegroundColor = 10; sci.FillPattern = FillPattern.SolidForeground;
                sheet.CreateRow(1).CreateCell(0).SetCellValue("123456789012345678"); sheet.GetRow(1).CreateCell(2).SetCellFormula("1+2");
                sheet.CreateRow(2).CreateCell(1).SetCellValue("00123"); sheet.CreateRow(3).CreateCell(0).SetCellValue(0d); sheet.CreateRow(4).CreateCell(0).SetCellValue("\u200B \t"); sheet.GetRow(4).CreateCell(1).SetCellValue("NULL");
                sheet.CreateRow(5).CreateCell(0).SetCellValue(12345d); sheet.GetRow(5).GetCell(0).CellStyle = sci; sheet.GetRow(5).Height = 500; sheet.SetColumnHidden(2, true);
                book.CreateSheet("未选择").CreateRow(0).CreateCell(0).SetCellValue("other exact"); Save(book, path);
            }
            finally { book.Close(); }
            byte[] original = File.ReadAllBytes(path); SimpleDataEditPlan plan = PreviewReadOnly(Request(path, SimpleDataEditMode.FillBlanks)); Check(plan.CanApply && plan.FilledCells == 5 && plan.IssueCells == 0, "real BIFF8 preview"); SimpleDataEditOutcome outcome = Commit(plan); ExactBackup(path, outcome, original);
            book = Open(path); try
            {
                ISheet sheet = book.GetSheet("数据"); Check(sheet.GetRow(1).GetCell(1).CellType == CellType.String && sheet.GetRow(1).GetCell(1).StringCellValue == "123456789012345678" && sheet.GetRow(1).GetCell(1).CellStyle.GetDataFormatString() == "@", "BIFF 18digit text native string and @"); Check(sheet.GetRow(2).GetCell(0).StringCellValue == "00123" && sheet.GetRow(3).GetCell(1).NumericCellValue == 0d && sheet.GetRow(4).GetCell(0).StringCellValue == "NULL", "BIFF leading zero/invisible blank/numeric zero"); Check(sheet.GetRow(5).GetCell(1).NumericCellValue == 12345d && sheet.GetRow(5).GetCell(0).NumericCellValue == 12345d && sheet.GetRow(5).GetCell(0).CellStyle.FillForegroundColor == 10 && sheet.GetRow(5).Height == 500, "BIFF only display changes retain value/fill/row height"); Check(sheet.GetRow(1).GetCell(2).CellType == CellType.Formula && sheet.GetRow(1).GetCell(2).CellFormula == "1+2" && sheet.IsColumnHidden(2) && book.GetSheet("未选择").GetRow(0).GetCell(0).StringCellValue == "other exact", "BIFF unselected formula/sheet/hidden presentation retained");
            }
            finally { book.Close(); } NoOp(path, Request(path, SimpleDataEditMode.FillBlanks));
            string date = PathFor(root, "biff-date", ".xls"); book = new HSSFWorkbook(); try { ISheet sheet = book.CreateSheet("数据"); sheet.CreateRow(0).CreateCell(0).SetCellValue("Date"); sheet.GetRow(0).CreateCell(1).SetCellValue("Payload"); string[] values = { "260120", "2026120", "26.1.20", "1.20", "2026-1-20" }; for (int i = 0; i < values.Length; i++) sheet.CreateRow(i + 1).CreateCell(0).SetCellValue(values[i]); book.CreateSheet("未选择").CreateRow(0).CreateCell(0).SetCellValue("safe"); Save(book, date); } finally { book.Close(); }
            byte[] dateOriginal = File.ReadAllBytes(date); SimpleDataEditPlan datePlan = PreviewReadOnly(Request(date, SimpleDataEditMode.ConvertDates)); Check(datePlan.CanApply && datePlan.ChangedCells == 5, "BIFF five date spellings"); ExactBackup(date, Commit(datePlan), dateOriginal); book = Open(date); try { ISheet sheet = book.GetSheet("数据"); for (int r = 1; r <= 5; r++) Check(sheet.GetRow(r).GetCell(0).CellType == CellType.Numeric && sheet.GetRow(r).GetCell(0).NumericCellValue == 46042d && sheet.GetRow(r).GetCell(0).CellStyle.GetDataFormatString() == "yyyy-mm-dd", "BIFF native date/dateformat"); Check(sheet.GetColumnWidth(0) >= 16 * 256, "BIFF date visible width"); } finally { book.Close(); }
            string unsafePath = PathFor(root, "biff-partial", ".xls"); book = new HSSFWorkbook(); try { ISheet sheet = book.CreateSheet("数据"); sheet.CreateRow(0).CreateCell(0).SetCellValue("Left"); sheet.GetRow(0).CreateCell(1).SetCellValue("Right"); sheet.CreateRow(1).CreateCell(0).SetCellValue(1234567890123456d); sheet.CreateRow(2).CreateCell(0).SetCellFormula("1+2"); sheet.CreateRow(3).CreateCell(0).SetCellErrorValue(7); sheet.CreateRow(4).CreateCell(0).SetCellValue("safe"); Save(book, unsafePath); } finally { book.Close(); }
            SimpleDataEditRequest unsafeRequest = Request(unsafePath, SimpleDataEditMode.FillBlanks); SimpleDataEditPlan strict = PreviewReadOnly(unsafeRequest); Check(!strict.CanApply && strict.IssueCells == 3, "BIFF unsafe strict counts"); FailureStable(unsafePath, delegate { Commit(strict); }, "BIFF strict"); unsafeRequest.AllowPartial = true; Commit(PreviewReadOnly(unsafeRequest)); book = Open(unsafePath); try { ISheet sheet = book.GetSheet("数据"); Check(sheet.GetRow(4).GetCell(1).StringCellValue == "safe" && sheet.GetRow(1).GetCell(0).CellType == CellType.Numeric && sheet.GetRow(1).GetCell(0).NumericCellValue == 1234567890123456d && sheet.GetRow(2).GetCell(0).CellType == CellType.Formula && sheet.GetRow(3).GetCell(0).CellType == CellType.Error && sheet.GetRow(1).GetCell(1) == null, "BIFF explicit partial only safe fill, bad originals retained"); } finally { book.Close(); }
        }
        private static void Save(HSSFWorkbook book, string path) { using (FileStream stream = File.Create(path)) book.Write(stream); }
        private static HSSFWorkbook Open(string path) { using (FileStream stream = File.OpenRead(path)) return new HSSFWorkbook(stream); }
    }

    // Shared only by the two v2.3 regression suites. Independent XML oracle never calls production normalization.
    internal static class DataEditFixture
    {
        internal const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal sealed class Value { internal string Kind = "Empty", Raw = "", Format = "General", Formula; internal XmlElement Xml; }
        internal sealed class Row { internal int Number; internal Value[] Cells; }
        internal sealed class Sheet { internal string Name; internal int HeaderRow = 1; internal string[] Headers; internal List<Row> Rows = new List<Row>(); }
        internal sealed class Table
        {
            internal bool Date1904; internal XmlDocument Document; internal Dictionary<int, Dictionary<int, Value>> Rows = new Dictionary<int, Dictionary<int, Value>>();
            internal Value At(int row, int column) { Dictionary<int, Value> r; Value v; return Rows.TryGetValue(row, out r) && r.TryGetValue(column, out v) ? v : new Value(); }
            internal double Width(int column) { double width = 8.43; foreach (XmlElement col in Document.SelectNodes("//*[local-name()='cols']/*[local-name()='col']")) { int min = Int32.Parse(col.GetAttribute("min"), CultureInfo.InvariantCulture), max = Int32.Parse(col.GetAttribute("max"), CultureInfo.InvariantCulture); if (min <= column + 1 && max >= column + 1) width = Double.Parse(col.GetAttribute("width"), CultureInfo.InvariantCulture); } return width; }
        }
        internal static Value T(string text) { return new Value { Kind = "Text", Raw = text }; }
        internal static Value N(string raw, string format) { return new Value { Kind = "Number", Raw = raw, Format = format }; }
        internal static Value D(string iso) { return new Value { Kind = "Date", Raw = iso, Format = "yyyy-mm-dd" }; }
        internal static Value F(string formula, string cached) { return new Value { Kind = "Number", Raw = cached, Formula = formula }; }
        internal static Value E(string error) { return new Value { Kind = "Error", Raw = error }; }
        internal static Value B(bool value) { return new Value { Kind = "Boolean", Raw = value ? "TRUE" : "FALSE" }; }
        internal static Row R(int physical, params Value[] cells) { return new Row { Number = physical, Cells = cells }; }
        internal static Sheet S(string name, string[] headers, params Row[] rows) { return new Sheet { Name = name, Headers = headers, Rows = new List<Row>(rows) }; }
        internal static Sheet Other() { return S("未选择", new[] { "opaque header", "Other" }, R(2, T("do not modify"), F("1+2", "3"))); }
        internal static string Root(string prefix) { string p = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-" + prefix + "-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(p); return p; }
        internal static string[] Entries(string root) { return Directory.GetFileSystemEntries(root, "*", SearchOption.AllDirectories).OrderBy(s => s, StringComparer.Ordinal).ToArray(); }
        internal static string Hash(string path) { using (SHA256 h = SHA256.Create()) using (Stream f = File.OpenRead(path)) return BitConverter.ToString(h.ComputeHash(f)).Replace("-", ""); }
        internal static SimpleSheet Select(string path, string name, int row) { SheetMetadata m = new WorkbookIO().InspectSimple(path, row, 0, CancellationToken.None).Sheets.First(s => s.Name == name); return new SimpleSheet { FilePath = path, SheetName = name, HeaderRow = row, Headers = new List<string>(m.Headers) }; }
        internal static string Address(int column, int row) { string text = ""; int n = column + 1; while (n > 0) { n--; text = (char)('A' + n % 26) + text; n /= 26; } return text + row.ToString(CultureInfo.InvariantCulture); }
        private static string Xml(string text) { return (text ?? "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;").Replace("\r", "&#13;"); }
        private static string Encode(string text) { text = Regex.Replace(text ?? "", @"_x[0-9A-Fa-f]{4}_", m => "_x005F_" + m.Value.Substring(1)); StringBuilder b = new StringBuilder(); foreach (char c in text) { if ((c < 32 && c != '\t' && c != '\r' && c != '\n') || c == '\uFFFE' || c == '\uFFFF') b.Append("_x" + ((int)c).ToString("X4", CultureInfo.InvariantCulture) + "_"); else b.Append(c); } return b.ToString(); }
        private static string Decode(string text) { return Regex.Replace(text ?? "", @"_x([0-9A-Fa-f]{4})_", m => ((char)Int32.Parse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString()); }
        private static byte[] Bytes(string text) { return new UTF8Encoding(false).GetBytes(text); }
        internal static void Write(string path, bool epoch, bool opaque, params Sheet[] sheets)
        {
            Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal); List<string> formats = new List<string> { "General", "@", "0.00E+00", "yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "0.############################" };
            foreach (Sheet s in sheets) foreach (Row r in s.Rows) foreach (Value v in r.Cells) if (v != null && !formats.Contains(v.Format)) formats.Add(v.Format);
            string types = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"bin\" ContentType=\"application/octet-stream\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>";
            StringBuilder workbook = new StringBuilder("<workbook xmlns=\"" + Ns + "\" xmlns:r=\"" + Rel + "\"><workbookPr date1904=\"" + (epoch ? "1" : "0") + "\"/><sheets>"); StringBuilder relations = new StringBuilder("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"styles\" Type=\"" + Rel + "/styles\" Target=\"styles.xml\"/>");
            for (int i = 0; i < sheets.Length; i++)
            {
                string number = (i + 1).ToString(CultureInfo.InvariantCulture); Sheet s = sheets[i]; workbook.Append("<sheet name=\"" + Xml(s.Name) + "\" sheetId=\"" + number + "\" r:id=\"r" + number + "\"/>"); relations.Append("<Relationship Id=\"r" + number + "\" Type=\"" + Rel + "/worksheet\" Target=\"worksheets/sheet" + number + ".xml\"/>"); types += "<Override PartName=\"/xl/worksheets/sheet" + number + ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
                StringBuilder data = new StringBuilder("<worksheet xmlns=\"" + Ns + "\"><dimension ref=\"A1:" + Address(s.Headers.Length - 1, Math.Max(s.HeaderRow, s.Rows.Count == 0 ? s.HeaderRow : s.Rows.Max(r => r.Number))) + "\"/><cols><col min=\"1\" max=\"" + s.Headers.Length + "\" width=\"10\" customWidth=\"1\"/></cols><sheetData>");
                List<Row> all = new List<Row>(s.Rows); all.Add(R(s.HeaderRow, s.Headers.Select(h => T(h)).ToArray())); foreach (Row r in all.OrderBy(r => r.Number)) { data.Append("<row r=\"" + r.Number + "\" ht=\"21\" customHeight=\"1\">"); for (int c = 0; c < r.Cells.Length; c++) { Value v = r.Cells[c]; if (v == null) continue; string type = v.Kind == "Text" ? (v.Formula == null ? "inlineStr" : "str") : v.Kind == "Date" ? "d" : v.Kind == "Boolean" ? "b" : v.Kind == "Error" ? "e" : "n"; data.Append("<c r=\"" + Address(c, r.Number) + "\" s=\"" + formats.IndexOf(v.Format) + "\" t=\"" + type + "\">"); if (v.Formula != null) data.Append("<f>" + Xml(v.Formula) + "</f>"); if (v.Kind == "Text" && v.Formula == null) data.Append("<is><t xml:space=\"preserve\">" + Xml(Encode(v.Raw)) + "</t></is>"); else if (v.Kind != "Empty") data.Append("<v>" + Xml(v.Kind == "Boolean" ? (v.Raw == "TRUE" ? "1" : "0") : v.Raw) + "</v>"); data.Append("</c>"); } data.Append("</row>"); } data.Append("</sheetData></worksheet>"); parts["xl/worksheets/sheet" + number + ".xml"] = Bytes(data.ToString());
            }
            parts["xl/workbook.xml"] = Bytes(workbook + "</sheets></workbook>"); parts["xl/_rels/workbook.xml.rels"] = Bytes(relations + "</Relationships>"); parts["[Content_Types].xml"] = Bytes(types + "</Types>"); parts["_rels/.rels"] = Bytes("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"book\" Type=\"" + Rel + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            StringBuilder style = new StringBuilder("<styleSheet xmlns=\"" + Ns + "\"><numFmts count=\"" + (formats.Count - 2) + "\">"); for (int i = 2; i < formats.Count; i++) style.Append("<numFmt numFmtId=\"" + (164 + i) + "\" formatCode=\"" + Xml(formats[i]) + "\"/>"); style.Append("</numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"" + formats.Count + "\">"); for (int i = 0; i < formats.Count; i++) style.Append("<xf numFmtId=\"" + (i == 0 ? 0 : i == 1 ? 49 : 164 + i) + "\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"); style.Append("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"); parts["xl/styles.xml"] = Bytes(style.ToString());
            if (opaque) { parts["customXml/opaque.bin"] = new byte[] { 0, 255, 17, 128, 13, 10, 2 }; parts["customXml/item1.xml"] = Bytes("<fixture xmlns=\"urn:data-edit-tests\">opaque unrelated XML\r\n</fixture>"); }
            WriteParts(path, parts);
        }
        internal static void WriteParts(string path, Dictionary<string, byte[]> parts)
        { using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None)) using (ZipArchive zip = new ZipArchive(output, ZipArchiveMode.Create)) foreach (string name in parts.Keys.OrderBy(s => s, StringComparer.Ordinal)) { ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.NoCompression); entry.LastWriteTime = new DateTimeOffset(2020, 1, 2, 3, 4, 6, TimeSpan.Zero); using (Stream stream = entry.Open()) stream.Write(parts[name], 0, parts[name].Length); } }
        internal static Dictionary<string, byte[]> Parts(string path)
        { Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal); using (ZipArchive zip = ZipFile.OpenRead(path)) foreach (ZipArchiveEntry entry in zip.Entries) using (Stream input = entry.Open()) using (MemoryStream copy = new MemoryStream()) { input.CopyTo(copy); parts.Add(entry.FullName, copy.ToArray()); } return parts; }
        internal static XmlDocument Document(byte[] bytes) { XmlDocument doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null }; using (MemoryStream input = new MemoryStream(bytes, false)) using (XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit })) doc.Load(reader); return doc; }
        internal static Table Read(string path, int sheet) { return ReadPart(Parts(path), sheet); }
        internal static Table ReadPart(Dictionary<string, byte[]> parts, int sheet)
        {
            Table result = new Table { Document = Document(parts["xl/worksheets/sheet" + sheet + ".xml"]) }; XmlDocument book = Document(parts["xl/workbook.xml"]); XmlElement pr = book.SelectSingleNode("//*[local-name()='workbookPr']") as XmlElement; result.Date1904 = pr != null && (pr.GetAttribute("date1904") == "1" || pr.GetAttribute("date1904") == "true"); XmlDocument styles = Document(parts["xl/styles.xml"]); XmlNodeList xfs = styles.SelectNodes("//*[local-name()='cellXfs']/*"); Dictionary<string, string> formats = new Dictionary<string, string> { { "0", "General" }, { "49", "@" }, { "14", "mm-dd-yy" } }; foreach (XmlElement f in styles.SelectNodes("//*[local-name()='numFmts']/*")) formats[f.GetAttribute("numFmtId")] = f.GetAttribute("formatCode"); List<string> strings = new List<string>(); if (parts.ContainsKey("xl/sharedStrings.xml")) foreach (XmlElement si in Document(parts["xl/sharedStrings.xml"]).SelectNodes("//*[local-name()='si']")) strings.Add(Decode(String.Concat(si.SelectNodes(".//*[local-name()='t']").Cast<XmlNode>().Select(n => n.InnerText))));
            foreach (XmlElement row in result.Document.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) { int physical = Int32.Parse(row.GetAttribute("r"), CultureInfo.InvariantCulture); Dictionary<int, Value> cells = new Dictionary<int, Value>(); result.Rows.Add(physical, cells); foreach (XmlElement cell in row.SelectNodes("*[local-name()='c']")) { string address = cell.GetAttribute("r"); int c = 0; foreach (char ch in address) { if (ch < 'A' || ch > 'Z') break; c = c * 26 + ch - 'A' + 1; } string type = cell.GetAttribute("t"); XmlNode stored = cell.SelectSingleNode("*[local-name()='v']"), formula = cell.SelectSingleNode("*[local-name()='f']"); string raw = stored == null ? "" : stored.InnerText; string kind = type == "inlineStr" || type == "s" || type == "str" ? "Text" : type == "d" ? "Date" : type == "b" ? "Boolean" : type == "e" ? "Error" : stored == null ? "Empty" : "Number"; if (type == "inlineStr") raw = Decode(String.Concat(cell.SelectNodes("*[local-name()='is']//*[local-name()='t']").Cast<XmlNode>().Select(n => n.InnerText))); else if (type == "s") raw = strings[Int32.Parse(raw, CultureInfo.InvariantCulture)]; else if (type == "str") raw = Decode(raw); else if (type == "b") raw = raw == "1" ? "TRUE" : "FALSE"; int index = cell.HasAttribute("s") ? Int32.Parse(cell.GetAttribute("s"), CultureInfo.InvariantCulture) : 0; string id = ((XmlElement)xfs[index]).GetAttribute("numFmtId"), format; if (!formats.TryGetValue(id, out format)) format = "builtin:" + id; cells.Add(c - 1, new Value { Kind = kind, Raw = raw, Format = format, Formula = formula == null ? null : formula.InnerText, Xml = cell }); } }
            return result;
        }
        internal static string Signature(XmlNode node)
        { if (node == null) return "<absent>"; StringBuilder b = new StringBuilder(); AppendSignature(node, b); return b.ToString(); }
        private static void AppendSignature(XmlNode node, StringBuilder b)
        { if (node.NodeType == XmlNodeType.Element) { b.Append('<').Append(node.NamespaceURI).Append('|').Append(node.LocalName); List<string> attrs = new List<string>(); foreach (XmlAttribute a in node.Attributes) if (a.Prefix != "xmlns" && a.Name != "xmlns") attrs.Add(a.NamespaceURI + "|" + a.LocalName + "=" + a.Value); foreach (string a in attrs.OrderBy(s => s, StringComparer.Ordinal)) b.Append('|').Append(a.Length).Append(':').Append(a); b.Append('>'); foreach (XmlNode child in node.ChildNodes) AppendSignature(child, b); b.Append("</>"); } else if (node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA || node.NodeType == XmlNodeType.SignificantWhitespace) b.Append(node.Value.Length).Append(':').Append(node.Value); }
    }
}

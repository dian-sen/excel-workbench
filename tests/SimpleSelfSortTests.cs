using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    public static class SimpleSelfSortTests
    {
        private static int checks;
        private static readonly CancellationToken None = CancellationToken.None;
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CreateHardLink(string newName, string existingName, IntPtr security);
        private static void Check(bool value, string why) { checks++; if (!value) throw new InvalidDataException("SimpleSelfSortTests: " + why); }
        private static void Case(string name, Action body, List<string> failures) { try { body(); Console.WriteLine("SimpleSelfSortTests " + name + " PASS"); } catch (Exception ex) { failures.Add(name + ": " + ex); } }
        public static void Run()
        {
            checks = 0; string root = DataEditFixture.Root("self-sort"); List<string> failures = new List<string>();
            try
            {
                Case("default-off-and-far-physical-pairs-move-whole-typed-rows", delegate { FarRows(root); }, failures);
                Case("same-column-excludes-self-by-physical-row-not-relative-index", delegate { DifferentHeaderRows(root); }, failures);
                Case("cross-sheet-and-cross-column-status-is-a-membership-not-b-group", delegate { MembershipVsGrouping(root); }, failures);
                Case("cleanup-risk-blank-long-text-and-leading-zero-stability", delegate { CleanupAndRisk(root); }, failures);
                Case("native-hardlink-alias-and-different-file-rejection", delegate { FileIdentity(root); }, failures);
                Case("cancel-preserves-prior-result-and-source", delegate { Cancellation(root); }, failures);
                Case("real-biff8-source-grouping", delegate { Biff(root); }, failures);
                if (failures.Count != 0) throw new InvalidOperationException(String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("SimpleSelfSortTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + "; full independent result reload, physical-row self exclusion, source SHA checks");
            }
            finally { Directory.Delete(root, true); }
        }
        private static string NewPath(string root, string name, string extension) { string dir = Path.Combine(root, name); Directory.CreateDirectory(dir); return Path.Combine(dir, "source" + extension); }
        private static SimpleRequest Request(string root, string path, string name, SimpleSheet a, int ac, SimpleSheet b, int bc, bool sort)
        { return new SimpleRequest { Mode = SimpleMode.Lookup, Reference = a, ReferenceColumn = ac, Target = b, TargetColumn = bc, SortSameFileDuplicates = sort, OutputPath = Path.Combine(Path.GetDirectoryName(path), name + ".xlsx"), TempDirectory = root }; }
        private static Dictionary<int, string> Status(IEnumerable<DataEditFixture.Row> rows, string status) { Dictionary<int, string> r = new Dictionary<int, string>(); foreach (DataEditFixture.Row row in rows) r.Add(row.Number, status); return r; }
        private static SimpleOutcome RunAndVerify(SimpleRequest request, IList<DataEditFixture.Row> expected, IDictionary<int, string> status)
        {
            string ah = DataEditFixture.Hash(request.Reference.FilePath), bh = DataEditFixture.Hash(request.Target.FilePath); DateTime am = File.GetLastWriteTimeUtc(request.Reference.FilePath), bm = File.GetLastWriteTimeUtc(request.Target.FilePath);
            SimpleOutcome result = new SimpleWorkflow().Run(request, null, None);
            Check(DataEditFixture.Hash(request.Reference.FilePath) == ah && DataEditFixture.Hash(request.Target.FilePath) == bh && File.GetLastWriteTimeUtc(request.Reference.FilePath) == am && File.GetLastWriteTimeUtc(request.Target.FilePath) == bm, "ordinary export never writes source bytes or mtime");
            Verify(request, result, expected, status); return result;
        }
        private static void Verify(SimpleRequest request, SimpleOutcome result, IList<DataEditFixture.Row> expected, IDictionary<int, string> statuses)
        {
            int width = request.Target.Headers.Count; DataEditFixture.Table output = DataEditFixture.Read(request.OutputPath, 1);
            Check(result.Rows == expected.Count && output.Rows.Count == expected.Count + 1, "one full output row per B data row, never Cartesian join/drop");
            Check(result.Headers.Count == width + 1 && result.Preview.Count == Math.Min(100, expected.Count), "one appended status and bounded sorted preview");
            for (int c = 0; c < width; c++) Check(output.At(1, c).Raw == request.Target.Headers[c], "all original header positions preserved");
            long duplicate = 0, unique = 0, blank = 0, risk = 0;
            for (int i = 0; i < expected.Count; i++)
            {
                DataEditFixture.Row row = expected[i]; int physical = i + 2; string status = statuses[row.Number];
                Check(output.Rows.ContainsKey(physical) && output.Rows[physical].Count == width + 1, "complete output physical rows/cells");
                for (int c = 0; c < width; c++) VerifyValue(output.At(physical, c), c < row.Cells.Length ? row.Cells[c] : null, "row source=" + row.Number + " output=" + physical + " col=" + c);
                Check(output.At(physical, width).Kind == "Text" && output.At(physical, width).Raw == status, "status follows the original whole row");
                if (i < result.Preview.Count) { Check(result.Preview[i][width] == status, "preview status in sorted order"); for (int c = 0; c < width; c++) { DataEditFixture.Value value = c < row.Cells.Length ? row.Cells[c] : null; Check(result.Preview[i][c] == (value == null ? "" : value.Raw), "preview whole original row in sorted order"); } }
                if (status == "重复") duplicate++; else if (status == "未重复") unique++; else if (status == "空白") blank++; else if (status == "需核对") risk++; else throw new InvalidDataException("unexpected expected status");
            }
            Check(result.DuplicateRows == duplicate && result.UniqueRows == unique && result.EmptyRows == blank && result.ReviewRows == risk, "independent exact status counters");
        }
        private static void VerifyValue(DataEditFixture.Value actual, DataEditFixture.Value expected, string why)
        {
            Check(actual.Formula == null, why + " export is cache/value only, never executable formula");
            if (expected == null || expected.Kind == "Empty") { Check(actual.Kind == "Empty" || (actual.Kind == "Text" && actual.Raw.Length == 0), why + " empty remains empty"); return; }
            Check(actual.Kind == expected.Kind && actual.Raw == expected.Raw, why + " original stored type/raw intact");
            if (expected.Kind == "Number") Check(actual.Format == expected.Format, why + " numeric/date format travels with whole row");
        }
        private static void FarRows(string root)
        {
            Check(!new SimpleRequest().SortSameFileDuplicates, "compatibility default is false"); string path = NewPath(root, "far-pairs", ".xlsx"); List<DataEditFixture.Row> rows = new List<DataEditFixture.Row>();
            for (int r = 2; r <= 4568; r++)
            {
                string key = r == 125 || r == 356 ? "first-group" : r == 555 || r == 4568 ? "second-group" : "U" + r.ToString("D5", CultureInfo.InvariantCulture);
                rows.Add(DataEditFixture.R(r, DataEditFixture.T(key), DataEditFixture.T("ROW" + r.ToString("D5", CultureInfo.InvariantCulture)), DataEditFixture.N(r + ".125", "0.000"), DataEditFixture.N("46042.5", "yyyy-mm-dd"), DataEditFixture.B(r % 2 == 0), DataEditFixture.E("#N/A"), DataEditFixture.F("1+2", "3"), DataEditFixture.T("00123456789012345678")));
            }
            DataEditFixture.Sheet sheet = DataEditFixture.S("数据", new[] { "Key", "RowId", "Amount", "Date", "Boolean", "Error", "CachedFormula", "LeadingLongText" }, rows.ToArray()); DataEditFixture.Write(path, false, false, sheet);
            SimpleSheet selected = DataEditFixture.Select(path, "数据", 1); SimpleRequest normal = Request(root, path, "default-off", selected, 0, selected, 0, false); RunAndVerify(normal, rows, Status(rows, "重复"));
            List<DataEditFixture.Row> expected = new List<DataEditFixture.Row>(); foreach (int r in new[] { 125, 356, 555, 4568 }) expected.Add(rows.Single(row => row.Number == r)); expected.AddRange(rows.Where(row => row.Number != 125 && row.Number != 356 && row.Number != 555 && row.Number != 4568)); Dictionary<int, string> statuses = Status(rows, "未重复"); foreach (int r in new[] { 125, 356, 555, 4568 }) statuses[r] = "重复";
            SimpleOutcome result = RunAndVerify(Request(root, path, "sorted", selected, 0, selected, 0, true), expected, statuses); Check(result.Summary.Contains("B") && result.Summary.Contains("自身") && result.DuplicateRows == 4 && result.UniqueRows == 4563, "summary explicitly separates grouping and self exclusion");
        }
        private static void DifferentHeaderRows(string root)
        {
            string path = NewPath(root, "header-offset", ".xlsx"); DataEditFixture.Row[] rows = { DataEditFixture.R(2, DataEditFixture.T("secondHeader"), DataEditFixture.T("P2")), DataEditFixture.R(3, DataEditFixture.T("unique"), DataEditFixture.T("P3")), DataEditFixture.R(4, DataEditFixture.T("pair"), DataEditFixture.T("P4")), DataEditFixture.R(5, DataEditFixture.T("pair"), DataEditFixture.T("P5")), DataEditFixture.R(6, DataEditFixture.T("last"), DataEditFixture.T("P6")) }; DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Key", "Payload" }, rows));
            SimpleSheet one = DataEditFixture.Select(path, "数据", 1), two = DataEditFixture.Select(path, "数据", 2); List<DataEditFixture.Row> bLater = new List<DataEditFixture.Row> { rows[2], rows[3], rows[1], rows[4] }; Dictionary<int, string> statuses = Status(rows, "未重复"); statuses[4] = statuses[5] = "重复";
            RunAndVerify(Request(root, path, "later-B", one, 0, two, 0, true), bLater, statuses);
            List<DataEditFixture.Row> bEarlier = new List<DataEditFixture.Row> { rows[2], rows[3], rows[0], rows[1], rows[4] }; RunAndVerify(Request(root, path, "earlier-B", two, 0, one, 0, true), bEarlier, statuses);
            // A's only occurrence can be a different physical row even if B's same-valued earlier row is outside A's data range.
            string asym = NewPath(root, "header-asymmetric", ".xlsx"); DataEditFixture.Row[] asymmetric = { DataEditFixture.R(2, DataEditFixture.T("pair"), DataEditFixture.T("secondHeader")), DataEditFixture.R(3, DataEditFixture.T("pair"), DataEditFixture.T("body")), DataEditFixture.R(4, DataEditFixture.T("unique"), DataEditFixture.T("one")) }; DataEditFixture.Write(asym, false, false, DataEditFixture.S("数据", new[] { "Key", "Payload" }, asymmetric));
            Dictionary<int, string> asymmetricStatus = new Dictionary<int, string> { { 2, "重复" }, { 3, "未重复" }, { 4, "未重复" } }; RunAndVerify(Request(root, asym, "asymmetric", DataEditFixture.Select(asym, "数据", 2), 0, DataEditFixture.Select(asym, "数据", 1), 0, true), asymmetric, asymmetricStatus);
        }
        private static void MembershipVsGrouping(string root)
        {
            string path = NewPath(root, "cross-sheet", ".xlsx"); DataEditFixture.Sheet a = DataEditFixture.S("A", new[] { "Key", "Payload" }, DataEditFixture.R(2, DataEditFixture.T("shared"), DataEditFixture.T("A")), DataEditFixture.R(3, DataEditFixture.T("member"), DataEditFixture.T("B")));
            DataEditFixture.Row[] rows = { DataEditFixture.R(2, DataEditFixture.T("solo"), DataEditFixture.T("row2")), DataEditFixture.R(3, DataEditFixture.T("missing"), DataEditFixture.T("row3")), DataEditFixture.R(4, DataEditFixture.T("shared"), DataEditFixture.T("row4")), DataEditFixture.R(5, DataEditFixture.T("missing"), DataEditFixture.T("row5")), DataEditFixture.R(6, DataEditFixture.T("member"), DataEditFixture.T("row6")), DataEditFixture.R(7, DataEditFixture.T("shared"), DataEditFixture.T("row7")) }; DataEditFixture.Write(path, false, false, a, DataEditFixture.S("B", new[] { "Key", "Payload" }, rows));
            Dictionary<int, string> status = Status(rows, "未重复"); status[4] = status[6] = status[7] = "重复"; DataEditFixture.Row[] expected = { rows[1], rows[3], rows[2], rows[5], rows[0], rows[4] };
            SimpleOutcome result = RunAndVerify(Request(root, path, "cross-sheet", DataEditFixture.Select(path, "A", 1), 0, DataEditFixture.Select(path, "B", 1), 0, true), expected, status); Check(result.Summary.Contains("B自身") && result.Summary.Contains("A所选列"), "cross-sheet summary explains status-vs-group distinction");
            string same = NewPath(root, "cross-column", ".xlsx"); DataEditFixture.Row[] both = { DataEditFixture.R(2, DataEditFixture.T("refHit"), DataEditFixture.T("miss"), DataEditFixture.T("row2")), DataEditFixture.R(3, DataEditFixture.T("refOther"), DataEditFixture.T("refHit"), DataEditFixture.T("row3")), DataEditFixture.R(4, DataEditFixture.T("unused"), DataEditFixture.T("miss"), DataEditFixture.T("row4")), DataEditFixture.R(5, DataEditFixture.T("refHit"), DataEditFixture.T("refOther"), DataEditFixture.T("row5")) }; DataEditFixture.Write(same, false, false, DataEditFixture.S("数据", new[] { "AKey", "BKey", "Payload" }, both)); SimpleSheet selected = DataEditFixture.Select(same, "数据", 1); Dictionary<int, string> sameStatus = new Dictionary<int, string> { { 2, "未重复" }, { 3, "重复" }, { 4, "未重复" }, { 5, "重复" } }; RunAndVerify(Request(root, same, "cross-column", selected, 0, selected, 1, true), new[] { both[0], both[2], both[1], both[3] }, sameStatus);
        }
        private static void CleanupAndRisk(string root)
        {
            string path = NewPath(root, "clean-risk", ".xlsx"); DataEditFixture.Value[] keys = { DataEditFixture.T("A B"), DataEditFixture.T("ab"), DataEditFixture.T("a\u200B b"), DataEditFixture.T("AB"), DataEditFixture.T("  \t"), null, DataEditFixture.N("123456789012345678", "General"), DataEditFixture.N("123456789012345678", "General"), DataEditFixture.T("00123"), DataEditFixture.T("123"), DataEditFixture.N("123", "0.00E+00"), DataEditFixture.T("123456789012345678"), DataEditFixture.T("123456789012345678"), DataEditFixture.T("\u200D"), DataEditFixture.T("\u200D") };
            List<DataEditFixture.Row> rows = new List<DataEditFixture.Row>(); for (int i = 0; i < keys.Length; i++) rows.Add(DataEditFixture.R(i + 2, keys[i], DataEditFixture.T("row" + (i + 2)))); DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Key", "Payload" }, rows.ToArray()));
            int[] order = { 2, 3, 4, 5, 11, 12, 13, 14, 15, 16, 6, 7, 8, 9, 10 }; List<DataEditFixture.Row> expected = order.Select(r => rows.Single(row => row.Number == r)).ToList(); Dictionary<int, string> status = Status(rows, "重复"); status[6] = status[7] = "空白"; status[8] = status[9] = status[10] = "需核对"; SimpleSheet selected = DataEditFixture.Select(path, "数据", 1); SimpleRequest request = Request(root, path, "cleaned", selected, 0, selected, 0, true); request.RemoveInvisible = true; request.IgnoreInnerWhitespace = true;
            SimpleOutcome result = RunAndVerify(request, expected, status); Check(result.DuplicateRows == 10 && result.EmptyRows == 2 && result.ReviewRows == 3, "blanks and risky numerics never repeated groups; leading-zero text does not join numeric123");
        }
        private static void FileIdentity(string root)
        {
            string path = NewPath(root, "identity", ".xlsx"); DataEditFixture.Row[] rows = { DataEditFixture.R(2, DataEditFixture.T("K"), DataEditFixture.T("first")), DataEditFixture.R(3, DataEditFixture.T("U"), DataEditFixture.T("unique")), DataEditFixture.R(4, DataEditFixture.T("K"), DataEditFixture.T("last")) }; DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Key", "Payload" }, rows)); string alias = Path.Combine(Path.GetDirectoryName(path), "native-alias.xlsx"); Check(CreateHardLink(alias, path, IntPtr.Zero), "real NTFS hardlink required: " + new Win32Exception(Marshal.GetLastWin32Error()).Message); SimpleSheet a = DataEditFixture.Select(alias, "数据", 1), b = DataEditFixture.Select(path, "数据", 1); Dictionary<int, string> status = new Dictionary<int, string> { { 2, "重复" }, { 3, "未重复" }, { 4, "重复" } }; RunAndVerify(Request(root, path, "alias", a, 0, b, 0, true), new[] { rows[0], rows[2], rows[1] }, status);
            string different = Path.Combine(Path.GetDirectoryName(path), "same-bytes-different-identity.xlsx"); File.Copy(path, different); SimpleRequest bad = Request(root, path, "prior-output", DataEditFixture.Select(different, "数据", 1), 0, b, 0, true); File.Copy(path, bad.OutputPath); byte[] oldOutput = File.ReadAllBytes(bad.OutputPath); string sourceHash = DataEditFixture.Hash(path), differentHash = DataEditFixture.Hash(different); Exception failure = null; try { new SimpleWorkflow().Run(bad, null, None); } catch (Exception ex) { failure = ex; }
            Check(failure is ArgumentException && failure.Message.Contains("同一"), "same bytes at different native files cannot opt into same-file grouping"); Check(oldOutput.SequenceEqual(File.ReadAllBytes(bad.OutputPath)) && sourceHash == DataEditFixture.Hash(path) && differentHash == DataEditFixture.Hash(different), "invalid option preserves prior output and both sources");
            bad.SortSameFileDuplicates = false; RunAndVerify(bad, rows, Status(rows, "重复"));
        }
        private sealed class InlineProgress : IProgress<WorkProgress> { private readonly Action<WorkProgress> action; internal InlineProgress(Action<WorkProgress> body) { action = body; } public void Report(WorkProgress value) { action(value); } }
        private static void Cancellation(string root)
        {
            string path = NewPath(root, "cancel", ".xlsx"); DataEditFixture.Row[] rows = { DataEditFixture.R(2, DataEditFixture.T("K"), DataEditFixture.T("one")), DataEditFixture.R(3, DataEditFixture.T("K"), DataEditFixture.T("two")) }; DataEditFixture.Write(path, false, false, DataEditFixture.S("数据", new[] { "Key", "Payload" }, rows)); SimpleSheet selected = DataEditFixture.Select(path, "数据", 1); SimpleRequest request = Request(root, path, "prior", selected, 0, selected, 0, true); File.Copy(path, request.OutputPath); byte[] prior = File.ReadAllBytes(request.OutputPath); string hash = DataEditFixture.Hash(path); bool sorted = false;
            using (CancellationTokenSource source = new CancellationTokenSource()) { Exception failure = null; try { new SimpleWorkflow().Run(request, new InlineProgress(delegate(WorkProgress value) { if (value.Stage == "重复组排序") { sorted = true; source.Cancel(); } }), source.Token); } catch (Exception ex) { failure = ex; } Check(sorted && failure is OperationCanceledException, "cancellation at actual group stage surfaces cancellation"); }
            Check(hash == DataEditFixture.Hash(path) && prior.SequenceEqual(File.ReadAllBytes(request.OutputPath)), "cancel leaves source and previously exported result exact");
        }
        private static void Biff(string root)
        {
            string path = NewPath(root, "biff", ".xls"); DataEditFixture.Row[] rows = { DataEditFixture.R(2, DataEditFixture.T("X"), DataEditFixture.T("row2"), DataEditFixture.N("12.5", "0.00")), DataEditFixture.R(3, DataEditFixture.T("unique"), DataEditFixture.T("row3"), DataEditFixture.N("1", "0.00")), DataEditFixture.R(4, DataEditFixture.T("Y"), DataEditFixture.T("row4"), DataEditFixture.N("3.5", "0.00")), DataEditFixture.R(5, DataEditFixture.T("X"), DataEditFixture.T("row5"), DataEditFixture.N("4", "0.00")), DataEditFixture.R(6, DataEditFixture.T("Y"), DataEditFixture.T("row6"), DataEditFixture.N("5", "0.00")) }; HSSFWorkbook book = new HSSFWorkbook(); try { ISheet sheet = book.CreateSheet("数据"); IRow header = sheet.CreateRow(0); string[] names = { "Key", "Payload", "Amount" }; for (int c = 0; c < names.Length; c++) header.CreateCell(c).SetCellValue(names[c]); ICellStyle style = book.CreateCellStyle(); style.DataFormat = book.CreateDataFormat().GetFormat("0.00"); foreach (DataEditFixture.Row value in rows) { IRow row = sheet.CreateRow(value.Number - 1); row.CreateCell(0).SetCellValue(value.Cells[0].Raw); row.CreateCell(1).SetCellValue(value.Cells[1].Raw); row.CreateCell(2).SetCellValue(Double.Parse(value.Cells[2].Raw, CultureInfo.InvariantCulture)); row.GetCell(2).CellStyle = style; } using (FileStream f = File.Create(path)) book.Write(f); } finally { book.Close(); }
            SimpleSheet selected = DataEditFixture.Select(path, "数据", 1); Dictionary<int, string> statuses = Status(rows, "重复"); statuses[3] = "未重复"; RunAndVerify(Request(root, path, "sorted", selected, 0, selected, 0, true), new[] { rows[0], rows[3], rows[2], rows[4], rows[1] }, statuses);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    public static class SimpleXlsHeaderTests
    {
        private static int checks;
        private static readonly CancellationToken None = CancellationToken.None;
        public static void Run()
        {
            checks = 0; string directory = AppTemp.CreateDirectory(null, "xls-header-tests-");
            try
            {
                RenameAndPreserve(directory); InsertHeader(directory); DeleteOnlyTrailing(directory);
                LateColumnsAndStrictHeaderIdentity(directory);
                StaleCancellationAndReadOnly(directory); ComplexStructureIsRejected(directory); MergeAfterEdit(directory);
                Console.WriteLine("SimpleXlsHeaderTests PASS: " + checks.ToString(CultureInfo.InvariantCulture) + " assertions (real BIFF8 source writeback, exact backups and XLSX export)");
            }
            finally { Directory.Delete(directory, true); }
        }
        private static void Check(bool value, string message) { checks++; if (!value) throw new Exception("SimpleXlsHeaderTests: " + message); }
        private static void Failure(Action action, string contains)
        {
            try { action(); } catch (Exception ex) { Check(ex.ToString().Contains(contains), "expected error text " + contains + ": " + ex); return; }
            throw new Exception("SimpleXlsHeaderTests: expected failure " + contains);
        }
        private static string Hash(string path) { using (SHA256 sha = SHA256.Create()) using (Stream input = File.OpenRead(path)) return BitConverter.ToString(sha.ComputeHash(input)); }
        private static void Save(HSSFWorkbook book, string path) { using (FileStream output = File.Create(path)) book.Write(output); }
        private static HSSFWorkbook Open(string path) { using (FileStream input = File.OpenRead(path)) return new HSSFWorkbook(input); }
        private static string Fixture(string directory, string name, string[] headers)
        {
            string path = Path.Combine(directory, name + ".xls"); HSSFWorkbook book = new HSSFWorkbook();
            try
            {
                ISheet sheet = book.CreateSheet("数据"); IRow head = sheet.CreateRow(0);
                for (int column = 0; column < headers.Length; column++) head.CreateCell(column, CellType.String).SetCellValue(headers[column]);
                IRow data = sheet.CreateRow(1);
                data.CreateCell(0, CellType.String).SetCellValue("001234567890123456789");
                data.CreateCell(1, CellType.Numeric).SetCellValue(12345d);
                data.CreateCell(2, CellType.Boolean).SetCellValue(true);
                ICellStyle style = book.CreateCellStyle(); style.DataFormat = book.CreateDataFormat().GetFormat("0.00E+00"); data.GetCell(1).CellStyle = style;
                ICellStyle headerStyle = book.CreateCellStyle(); headerStyle.FillForegroundColor = 10; headerStyle.FillPattern = FillPattern.SolidForeground; head.GetCell(0).CellStyle = headerStyle;
                sheet.SetColumnWidth(0, 5000); sheet.SetColumnHidden(2, true); data.Height = 500;
                ISheet other = book.CreateSheet("未选择"); other.CreateRow(0).CreateCell(0).SetCellValue("保留"); other.CreateRow(1).CreateCell(0).SetCellValue(98.125d);
                Save(book, path); return path;
            }
            finally { book.Close(); }
        }
        private static SimpleSheet Selection(string path)
        {
            SheetMetadata sheet = new WorkbookIO().InspectSimple(path, 1, 0, None).Sheets.First(s => s.Name == "数据");
            return new SimpleSheet { FilePath = path, SheetName = "数据", HeaderRow = 1, Headers = new List<string>(sheet.Headers) };
        }
        private static void RenameAndPreserve(string directory)
        {
            string path = Fixture(directory, "rename", new[] { " 原姓名\n", "金额", "状态" }); string before = Hash(path);
            WorkbookIO io = new WorkbookIO(); SimpleSheet selected = Selection(path);
            SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, new[] { "姓\u200B名", "金\r\n额", "状 态" }, false, false, None);
            Check(Hash(path) == before && Directory.GetFiles(directory, "*.bak").Length == 0, "preview is read only");
            SimpleHeaderEditOutcome result = io.EditSimpleHeaders(plan, None);
            Check(File.Exists(result.BackupPath) && Hash(result.BackupPath) == before, "backup exactly matches original bytes");
            Check(result.Headers.SequenceEqual(new[] { "姓\u200B名", "金\r\n额", "状 态" }), "edited header input is preserved exactly");
            HSSFWorkbook book = Open(path);
            try
            {
                ISheet sheet = book.GetSheet("数据"); Check(sheet.GetRow(0).GetCell(0).StringCellValue == "姓\u200B名", "source header changed");
                Check(sheet.GetRow(0).GetCell(0).CellStyle.FillForegroundColor == 10, "header fill retained");
                Check(sheet.GetRow(1).GetCell(0).StringCellValue == "001234567890123456789", "long text and leading zeros retained");
                Check(sheet.GetRow(1).GetCell(1).NumericCellValue == 12345d && sheet.GetRow(1).GetCell(1).CellStyle.GetDataFormatString() == "0.00E+00", "number and number format retained");
                Check(sheet.GetRow(1).GetCell(2).BooleanCellValue && sheet.GetRow(1).Height == 500 && sheet.GetColumnWidth(0) == 5000 && sheet.IsColumnHidden(2), "Boolean row and column presentation retained");
                Check(book.GetSheet("未选择").GetRow(1).GetCell(0).NumericCellValue == 98.125d, "unselected sheet data retained");
            }
            finally { book.Close(); }
            selected = Selection(path); before = Hash(path); DateTime modified = File.GetLastWriteTimeUtc(path);
            string[] entries = Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal).ToArray();
            plan = io.PreviewSimpleHeaderEdit(selected, selected.Headers, false, true, None);
            result = io.EditSimpleHeaders(plan, None);
            Check(String.IsNullOrEmpty(result.BackupPath) && result.DeletedColumns == 0, "unchanged names and zero deletion are a no-op");
            Check(Hash(path) == before && File.GetLastWriteTimeUtc(path) == modified, "no-op preserves source bytes and modification time");
            Check(entries.SequenceEqual(Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal)), "no-op creates no backup or temporary file");
        }
        private static void InsertHeader(string directory)
        {
            string path = Fixture(directory, "insert", new[] { "原第一行", "B", "C" }); string before = Hash(path);
            WorkbookIO io = new WorkbookIO(); SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(Selection(path), new[] { "新列1", "新列2", "新列3" }, true, false, None);
            Check(plan.AffectedRows == 2, "insertion previews shifted physical rows");
            SimpleHeaderEditOutcome result = io.EditSimpleHeaders(plan, None); Check(Hash(result.BackupPath) == before, "insert original backup");
            HSSFWorkbook book = Open(path);
            try
            {
                ISheet sheet = book.GetSheet("数据"); Check(sheet.GetRow(0).GetCell(0).StringCellValue == "新列1", "new source header row");
                Check(sheet.GetRow(1).GetCell(0).StringCellValue == "原第一行", "original first row kept as data");
                Check(sheet.GetRow(2).GetCell(0).StringCellValue == "001234567890123456789", "original data shifted intact");
            }
            finally { book.Close(); }
        }
        private static void DeleteOnlyTrailing(string directory)
        {
            string path = Fixture(directory, "delete", new[] { "姓名", "", "编号", " \t\u200B" });
            HSSFWorkbook add = Open(path); try { add.GetSheet("数据").GetRow(1).CreateCell(4).SetCellValue("要删除的尾列数据"); Save(add, path); } finally { add.Close(); }
            WorkbookIO io = new WorkbookIO(); SimpleSheet selected = Selection(path); string before = Hash(path);
            SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, selected.Headers, false, true, None);
            Check(plan.FirstDeletedColumn == 4 && plan.DeletedColumns == 2 && plan.AffectedRows == 2, "only columns right of last nonempty clean header are proposed");
            Check(plan.Headers.Count == 3 && plan.Headers[1] == "", "internal blank header retained");
            SimpleHeaderEditOutcome result = io.EditSimpleHeaders(plan, None); Check(Hash(result.BackupPath) == before, "deleted data remains in exact backup");
            HSSFWorkbook book = Open(path); try { IRow row = book.GetSheet("数据").GetRow(1); Check(row.GetCell(1).NumericCellValue == 12345d && row.GetCell(2).BooleanCellValue, "internal blank column data untouched"); Check(row.GetCell(4) == null, "trailing data column deleted from source"); } finally { book.Close(); }
        }
        private static string LateColumnFixture(string directory, string name)
        {
            string path = Fixture(directory, name, new[] { " 姓名 ", "金​额", "状态" });
            HSSFWorkbook book = Open(path);
            try
            {
                ISheet sheet = book.GetSheet("数据"); IRow row = sheet.CreateRow(256);
                row.CreateCell(4, CellType.String).SetCellValue("000123456789012345678901234567890");
                ICell numeric = row.CreateCell(7, CellType.Numeric); numeric.SetCellValue(98.125d);
                numeric.CellStyle = sheet.GetRow(1).GetCell(1).CellStyle;
                row.Height = 720; sheet.SetColumnWidth(7, 6200);
                Save(book, path); return path;
            }
            finally { book.Close(); }
        }
        private static void RejectStaleXlsHeader(string path, SimpleSheet selected)
        {
            WorkbookIO io = new WorkbookIO(); string before = Hash(path);
            string directory = Path.GetDirectoryName(path);
            string[] entries = Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal).ToArray();
            Failure(() => io.PreviewSimpleHeaderEdit(selected, new[] { "改名", "金额", "状态" }, false, false, None), "源表头自导入后发生了变化");
            Failure(() => io.EditSimpleHeaders(selected, new[] { "改名", "金额", "状态" }, false, false, None), "源表头自导入后发生了变化");
            Check(Hash(path) == before, "stale header rejection preserves source SHA256");
            Check(entries.SequenceEqual(Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal)), "stale header rejection creates no backup or temporary file");
        }
        private static void LateColumnsAndStrictHeaderIdentity(string directory)
        {
            string path = LateColumnFixture(directory, "late-data"); WorkbookIO io = new WorkbookIO();
            SimpleSheet selected = Selection(path); string before = Hash(path);
            Check(selected.Headers.Count == 8 && selected.Headers.Take(3).SequenceEqual(new[] { " 姓名 ", "金​额", "状态" }), "all-row inspection retains exact real headers through late column width");
            Check(selected.Headers.Skip(3).All(h => h == ""), "late data produces only exact empty header placeholders");

            // Missing raw header cells may match exact empty placeholders, never arbitrary blanks or null.
            foreach (string invalid in new[] { null, " ", "\u200B", "不为空" })
            {
                SimpleSheet invalidSelection = Selection(path); invalidSelection.Headers[7] = invalid;
                RejectStaleXlsHeader(path, invalidSelection);
            }
            SimpleSheet changedLabel = Selection(path); changedLabel.Headers[0] = "姓名";
            RejectStaleXlsHeader(path, changedLabel);
            changedLabel = Selection(path); changedLabel.Headers[1] = "金额";
            RejectStaleXlsHeader(path, changedLabel);

            SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, selected.Headers, false, false, None);
            DateTime modified = File.GetLastWriteTimeUtc(path);
            string[] entries = Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal).ToArray();
            SimpleHeaderEditOutcome result = io.EditSimpleHeaders(plan, None);
            Check(String.IsNullOrEmpty(result.BackupPath) && Hash(path) == before && File.GetLastWriteTimeUtc(path) == modified, "padded-header no-op does not rewrite sparse source or create backup");
            Check(entries.SequenceEqual(Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal)), "padded-header no-op leaves no extra output");

            plan = io.PreviewSimpleHeaderEdit(selected, new[] { "姓名新名", "金额", "状态" }, false, false, None);
            Check(plan.Headers.Count == 8 && plan.DeletedColumns == 0 && plan.SourceSha256 == before.Replace("-", "").ToLowerInvariant(), "preview pads rename through actual late data width with exact source SHA256");
            Check(Hash(path) == before, "late column preview leaves source bytes unchanged");
            result = io.EditSimpleHeaders(plan, None);
            Check(Hash(result.BackupPath) == before && Hash(path) != before, "late column rename has byte-exact backup and changes source");
            HSSFWorkbook book = Open(path);
            try
            {
                ISheet sheet = book.GetSheet("数据"); IRow late = sheet.GetRow(256);
                Check(late.GetCell(4).StringCellValue == "000123456789012345678901234567890", "late long text retains every digit and leading zero");
                Check(late.GetCell(7).NumericCellValue == 98.125d && late.GetCell(7).CellStyle.GetDataFormatString() == "0.00E+00", "last late column retains numeric value and format");
                Check(late.Height == 720 && sheet.GetColumnWidth(7) == 6200 && late.GetCell(3) == null && late.GetCell(6) == null, "late row presentation and internal sparse gaps remain intact");
                Check(sheet.GetRow(0).GetCell(0).StringCellValue == "姓名新名" && sheet.GetRow(0).GetCell(1).StringCellValue == "金额", "real source header positions receive requested text");
                Check(sheet.GetRow(1).GetCell(0).StringCellValue == "001234567890123456789" && sheet.GetRow(1).GetCell(1).NumericCellValue == 12345d && sheet.GetRow(1).GetCell(2).BooleanCellValue, "earlier row data remains intact with late columns");
                Check(book.GetSheet("未选择").GetRow(1).GetCell(0).NumericCellValue == 98.125d, "unselected sheet remains intact with late columns");
            }
            finally { book.Close(); }

            // Verify both fresh preview/direct-write guards and a previously confirmed plan.
            int[] changedColumns = new[] { 1, 7, 8 };
            foreach (int column in changedColumns)
            {
                string stale = LateColumnFixture(directory, "stale-late-" + column.ToString(CultureInfo.InvariantCulture));
                selected = Selection(stale);
                plan = io.PreviewSimpleHeaderEdit(selected, new[] { "改名", "金额", "状态" }, false, false, None);
                book = Open(stale);
                try
                {
                    IRow head = book.GetSheet("数据").GetRow(0);
                    ICell cell = head.GetCell(column) ?? head.CreateCell(column, CellType.String);
                    cell.SetCellValue(column == 1 ? "金额" : "新增尾表头"); Save(book, stale);
                }
                finally { book.Close(); }
                RejectStaleXlsHeader(stale, selected);
                string changed = Hash(stale);
                entries = Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal).ToArray();
                Failure(() => io.EditSimpleHeaders(plan, None), "变化");
                Check(Hash(stale) == changed && entries.SequenceEqual(Directory.GetFileSystemEntries(directory).OrderBy(p => p, StringComparer.Ordinal)), "confirmed plan rejects changed real middle/tail header without extra output");
            }
        }
        private static void StaleCancellationAndReadOnly(string directory)
        {
            string path = Fixture(directory, "guard", new[] { "A", "B", "C" }); WorkbookIO io = new WorkbookIO(); SimpleSheet selected = Selection(path);
            SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, new[] { "改名", "B", "C" }, false, false, None);
            HSSFWorkbook changed = Open(path); try { changed.GetSheet("数据").GetRow(1).GetCell(0).SetCellValue("外部修改"); Save(changed, path); } finally { changed.Close(); }
            string current = Hash(path); Failure(() => io.EditSimpleHeaders(plan, None), "变化"); Check(Hash(path) == current, "source changed after confirmation is preserved");
            CancellationTokenSource cancel = new CancellationTokenSource(); cancel.Cancel();
            Failure(() => io.EditSimpleHeaders(Selection(path), new[] { "改名", "B", "C" }, false, false, cancel.Token), "OperationCanceledException");
            Check(Hash(path) == current, "cancel leaves source intact");
            File.SetAttributes(path, File.GetAttributes(path) | FileAttributes.ReadOnly);
            try { Failure(() => io.EditSimpleHeaders(Selection(path), new[] { "改名", "B", "C" }, false, false, None), "只读"); Check(Hash(path) == current, "readonly source intact"); }
            finally { File.SetAttributes(path, File.GetAttributes(path) & ~FileAttributes.ReadOnly); }
            Failure(() => io.PreviewSimpleHeaderEdit(Selection(path), new[] { "", "", "" }, false, true, None), "所有表头");
            Check(!Directory.GetFiles(directory, ".*.header-*.xls").Any(), "failed operations clean temporary outputs");
        }
        private static void ComplexStructureIsRejected(string directory)
        {
            string path = Fixture(directory, "formula", new[] { "A", "B", "C" }); HSSFWorkbook edit = Open(path);
            try { edit.GetSheet("未选择").GetRow(1).GetCell(0).SetCellFormula("1+1"); Save(edit, path); } finally { edit.Close(); }
            WorkbookIO io = new WorkbookIO(); string before = Hash(path);
            Failure(() => io.PreviewSimpleHeaderEdit(Selection(path), new[] { "A", "B", "C" }, true, false, None), "公式");
            Check(Hash(path) == before, "references in unselected sheet block structural edit without source changes");
            SimpleHeaderEditOutcome result = io.EditSimpleHeaders(Selection(path), new[] { "改名", "B", "C" }, false, false, None);
            HSSFWorkbook verified = Open(path); try { Check(verified.GetSheet("未选择").GetRow(1).GetCell(0).CellFormula == "1+1", "rename retains other sheet formula"); } finally { verified.Close(); }
            Check(Hash(result.BackupPath) == before, "formula rename has exact backup");
        }
        private static void MergeAfterEdit(string directory)
        {
            string left = Fixture(directory, "merge-A", new[] { " 姓\n名", "金额", "状态" });
            string right = Fixture(directory, "merge-B", new[] { "姓名", "金\u200B额", "状 态" });
            WorkbookIO io = new WorkbookIO(); io.EditSimpleHeaders(Selection(left), new[] { "人员", "金额", "状态" }, false, false, None);
            io.EditSimpleHeaders(Selection(right), new[] { "人员", "金额", "状态" }, false, false, None);
            SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append, OutputPath = Path.Combine(directory, "edited-merge.xlsx") };
            request.Sheets.Add(Selection(left)); request.Sheets.Add(Selection(right));
            SimpleOutcome outcome = new SimpleWorkflow().Run(request, null, None);
            Check(outcome.Rows == 2 && outcome.Headers.SequenceEqual(new[] { "人员", "金额", "状态" }), "subsequent merge exports changed source headers");
            SheetMetadata exported = io.InspectSimple(outcome.OutputPath, 1, 5, None).Sheets[0];
            Check(exported.Headers.SequenceEqual(outcome.Headers) && exported.Preview.Count == 2, "XLSX exported result reopens with synchronized headers and all rows");
        }
    }
}

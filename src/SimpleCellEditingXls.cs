using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    public sealed partial class WorkbookIO
    {
        private SimpleDataEditPlan PreviewDataXls(SimpleDataEditRequest request, IProgress<WorkProgress> progress, CancellationToken token)
        {
            using (XlsHeaderSession session = OpenXlsHeaderSession(request.Sheet, token))
            {
                AssertDataXlsSafety(session.Workbook, request);
                SimpleDataEditPlan plan = ScanDataRows(DataXlsRows(session.Workbook.GetSheet(request.Sheet.SheetName), session.Workbook.Workbook.IsUsing1904DateWindowing, token), request, session.Sha256, progress, token);
                plan.ConfirmedIdentity = SimplePathSafety.Key(request.Sheet.FilePath); return plan;
            }
        }
        private SimpleDataEditOutcome EditDataXls(SimpleDataEditRequest request, string sha, string identity, IProgress<WorkProgress> progress, CancellationToken token)
        {
            string temporary = null;
            try
            {
                using (XlsHeaderSession session = OpenXlsHeaderSession(request.Sheet, token))
                {
                    if (!String.Equals(sha, session.Sha256, StringComparison.Ordinal) || !String.Equals(identity, SimplePathSafety.Key(request.Sheet.FilePath), StringComparison.Ordinal)) throw new IOException("源文件在确认后发生变化，请重新预览。");
                    AssertDataXlsSafety(session.Workbook, request); HSSFWorkbook workbook = session.Workbook; ISheet sheet = workbook.GetSheet(request.Sheet.SheetName); bool epoch = workbook.Workbook.IsUsing1904DateWindowing;
                    SimpleDataEditPlan plan = ScanDataRows(DataXlsRows(sheet, epoch, token), request, sha, progress, token);
                    if (!plan.CanApply) throw new InvalidDataException(plan.Summary + " 严格模式不允许写回。");
                    if (plan.ChangedCells == 0) return DataOutcome(plan, String.Empty);
                    string preserved = DataXlsPreservedDigest(workbook, request, true, token);
                    List<string> originalStyles = new List<string>(); for (int i = 0; i < workbook.NumCellStyles; i++) originalStyles.Add(DataXlsStyleSignature(workbook.GetCellStyleAt((short)i), true));
                    Dictionary<string, ICellStyle> styles = new Dictionary<string, ICellStyle>(StringComparer.Ordinal); IDataFormat formats = workbook.CreateDataFormat();
                    long processed = 0;
                    foreach (IRow row in sheet)
                    {
                        token.ThrowIfCancellationRequested(); RawRow raw = DataXlsRow(row, epoch); DataRowChanges changes = GetDataRowChanges(raw, request, null);
                        foreach (KeyValuePair<int, DataCellChange> item in changes.Cells)
                        {
                            ICell cell = row.GetCell(item.Key) ?? row.CreateCell(item.Key); ICellStyle original = cell.CellStyle;
                            string key = original.Index.ToString(CultureInfo.InvariantCulture) + "|" + item.Value.Value.Format; ICellStyle style;
                            if (!styles.TryGetValue(key, out style))
                            {
                                if (workbook.NumCellStyles >= 4000) throw new NotSupportedException("XLS样式数接近4000上限，请先另存为XLSX。");
                                style = workbook.CreateCellStyle(); style.CloneStyleFrom(original); style.DataFormat = formats.GetFormat(item.Value.Value.Format);
                                if (DataXlsStyleSignature(style, false) != DataXlsStyleSignature(original, false)) throw new InvalidDataException("XLS格式克隆改变了字体或其它样式。"); styles.Add(key, style);
                            }
                            if (item.Value.ReplaceValue)
                            {
                                CellData value = item.Value.Value;
                                if (value.Kind == "Text") cell.SetCellValue(value.Raw ?? "");
                                else if (value.Kind == "Boolean") cell.SetCellValue(value.Raw == "TRUE");
                                else if (value.Kind == "Number") { double number; if (!Double.TryParse(value.Raw, NumberStyles.Float, CultureInfo.InvariantCulture, out number) || Double.IsNaN(number) || Double.IsInfinity(number)) throw new InvalidDataException("XLS输出数值无效。"); cell.SetCellValue(number); }
                                else throw new InvalidDataException("XLS输出类型无效。");
                            }
                            cell.CellStyle = style;
                        }
                        if (progress != null && ++processed % 1000 == 0) progress.Report(new WorkProgress { Stage = "整理XLS临时副本", Processed = processed });
                    }
                    DataWidenXls(sheet, request);
                    if (preserved != DataXlsPreservedDigest(workbook, request, false, token)) throw new InvalidDataException("XLS保留区域在整理前后发生变化。");
                    for (int i = 0; i < originalStyles.Count; i++) if (originalStyles[i] != DataXlsStyleSignature(workbook.GetCellStyleAt((short)i), true)) throw new InvalidDataException("XLS原有样式被修改。");
                    string expected = XlsWorkbookDigest(workbook, token); temporary = Path.Combine(Path.GetDirectoryName(request.Sheet.FilePath), "." + Path.GetFileName(request.Sheet.FilePath) + ".data-" + Guid.NewGuid().ToString("N") + ".xls");
                    using (FileStream output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { workbook.Write(output); if (output.CanWrite) output.Flush(true); }
                    using (FileStream verify = new FileStream(temporary, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        HSSFWorkbook actual = new HSSFWorkbook(verify);
                        try
                        {
                            if (actual.Workbook.IsUsing1904DateWindowing != epoch || expected != XlsWorkbookDigest(actual, token) || preserved != DataXlsPreservedDigest(actual, request, false, token)) throw new InvalidDataException("XLS临时文件独立回读数据校验失败。");
                            for (int i = 0; i < originalStyles.Count; i++) if (originalStyles[i] != DataXlsStyleSignature(actual.GetCellStyleAt((short)i), true)) throw new InvalidDataException("XLS回读原样式校验失败。");
                        }
                        finally { actual.Close(); }
                    }
                    // Independently regenerate the expected selected values from the still-locked, unmodified source workbook.
                    using (FileStream originalInput = new FileStream(request.Sheet.FilePath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                    using (FileStream stagedInput = new FileStream(temporary, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        HSSFWorkbook originalBook = new HSSFWorkbook(originalInput), stagedBook = new HSSFWorkbook(stagedInput);
                        try { DataCompareXlsRows(originalBook, stagedBook, request, epoch, token); }
                        finally { try { originalBook.Close(); } finally { stagedBook.Close(); } }
                    }
                    token.ThrowIfCancellationRequested();
                    if (!String.Equals(identity, SimplePathSafety.Key(request.Sheet.FilePath), StringComparison.Ordinal)) throw new IOException("源文件真实位置在处理期间变化。");
                    session.Source.Position = 0; if (!String.Equals(sha, XlsStreamDigest(session.Source, token), StringComparison.Ordinal)) throw new IOException("源文件在处理期间变化。");
                    string backup = request.Sheet.FilePath + ".data-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".bak";
                    File.Replace(temporary, request.Sheet.FilePath, backup, false); temporary = null; return DataOutcome(plan, backup);
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex) { throw new IOException("XLS数据未能写回，源文件保持原样；请关闭占用该文件的Excel窗口。原因：" + ex.Message, ex); }
            finally { if (temporary != null) TryDelete(temporary); }
        }
        private static IEnumerable<RawRow> DataXlsRows(ISheet sheet, bool date1904, CancellationToken token)
        { foreach (IRow row in sheet) { token.ThrowIfCancellationRequested(); yield return DataXlsRow(row, date1904); } }
        private static RawRow DataXlsRow(IRow row, bool date1904)
        {
            RawRow result = new RawRow { Number = row.RowNum + 1 }; foreach (ICell cell in row.Cells) result.Add(cell.ColumnIndex, DataXlsCell(cell, date1904)); return result;
        }
        private static CellData DataXlsCell(ICell cell, bool date1904)
        {
            CellData result = new CellData { Date1904 = date1904, Format = cell.CellStyle.GetDataFormatString() ?? "General", Formula = cell.CellType == CellType.Formula };
            CellType kind = result.Formula ? cell.CachedFormulaResultType : cell.CellType; result.HasCachedValue = result.Formula && kind != CellType.Blank;
            switch (kind)
            {
                case CellType.String: result.Kind = "Text"; result.Raw = cell.StringCellValue ?? ""; break;
                case CellType.Numeric: result.Kind = "Number"; result.Raw = cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture); break;
                case CellType.Boolean: result.Kind = "Boolean"; result.Raw = cell.BooleanCellValue ? "TRUE" : "FALSE"; break;
                case CellType.Error: result.Kind = "Error"; result.Raw = BiffError(cell.ErrorCellValue); break;
            }
            CheckText(result.Raw); return result;
        }
        private static void AssertDataXlsSafety(HSSFWorkbook workbook, SimpleDataEditRequest request)
        {
            ISheet sheet = workbook.GetSheet(request.Sheet.SheetName);
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                var region = sheet.GetMergedRegion(i);
                if (region.LastRow >= request.Sheet.HeaderRow && ((request.ColumnA >= region.FirstColumn && request.ColumnA <= region.LastColumn) || (request.Mode == SimpleDataEditMode.FillBlanks && request.ColumnB >= region.FirstColumn && request.ColumnB <= region.LastColumn)))
                    throw new NotSupportedException("选中XLS数据列包含合并单元格，请先取消相关合并。");
            }
        }
        private static void DataWidenXls(ISheet sheet, SimpleDataEditRequest request)
        {
            List<int> columns = new List<int> { request.ColumnA }; if (request.Mode == SimpleDataEditMode.FillBlanks) columns.Add(request.ColumnB);
            foreach (int column in columns)
            {
                int width = request.Mode == SimpleDataEditMode.ConvertDates ? 16 : 20;
                foreach (IRow row in sheet) if (row.RowNum >= request.Sheet.HeaderRow) { ICell cell = row.GetCell(column); if (cell == null || cell.CellType != CellType.String) continue; width = Math.Max(width, Math.Min(60, (cell.StringCellValue ?? "").Length + 2)); }
                sheet.SetColumnWidth(column, Math.Max(sheet.GetColumnWidth(column), width * 256));
            }
        }
        private static string DataXlsStyleSignature(ICellStyle style, bool format)
        {
            return (format ? style.DataFormat.ToString(CultureInfo.InvariantCulture) + "|" + style.GetDataFormatString() : "") + "|" + style.FontIndex + "|" + style.Alignment + "|" + style.VerticalAlignment + "|" + style.WrapText + "|" + style.IsHidden + "|" + style.IsLocked + "|" + style.Rotation + "|" + style.Indention + "|" + style.BorderBottom + "|" + style.BorderTop + "|" + style.BorderLeft + "|" + style.BorderRight + "|" + style.BottomBorderColor + "|" + style.TopBorderColor + "|" + style.LeftBorderColor + "|" + style.RightBorderColor + "|" + style.FillPattern + "|" + style.FillForegroundColor + "|" + style.FillBackgroundColor;
        }
        private static string DataXlsPreservedDigest(HSSFWorkbook workbook, SimpleDataEditRequest request, bool original, CancellationToken token)
        {
            using (SHA256 hash = SHA256.Create()) using (CryptoStream stream = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write)) using (BinaryWriter writer = new BinaryWriter(stream, Encoding.UTF8, true))
            {
                writer.Write(workbook.NumberOfSheets); writer.Write(workbook.NumberOfNames); writer.Write(workbook.Workbook.IsUsing1904DateWindowing);
                for (int i = 0; i < workbook.NumberOfSheets; i++)
                {
                    ISheet sheet = workbook.GetSheetAt(i); bool target = sheet.SheetName == request.Sheet.SheetName; writer.Write(sheet.SheetName);
                    for (int column = 0; column < 256; column++) { writer.Write(sheet.IsColumnHidden(column)); if (!target || (column != request.ColumnA && (request.Mode != SimpleDataEditMode.FillBlanks || column != request.ColumnB))) writer.Write(sheet.GetColumnWidth(column)); }
                    writer.Write(sheet.NumMergedRegions); for (int m = 0; m < sheet.NumMergedRegions; m++) writer.Write(sheet.GetMergedRegion(m).FormatAsString());
                    foreach (IRow row in sheet)
                    {
                        token.ThrowIfCancellationRequested(); writer.Write(row.RowNum); writer.Write(row.Height); writer.Write(row.ZeroHeight);
                        foreach (ICell cell in row.Cells)
                        {
                            if (target && row.RowNum >= request.Sheet.HeaderRow && (cell.ColumnIndex == request.ColumnA || (request.Mode == SimpleDataEditMode.FillBlanks && cell.ColumnIndex == request.ColumnB))) continue;
                            WriteXlsPreservedCell(writer, cell); writer.Write(DataXlsStyleSignature(cell.CellStyle, true));
                        }
                        writer.Write(-1);
                    }
                    writer.Write(-1);
                }
                writer.Flush(); stream.FlushFinalBlock(); return BitConverter.ToString(hash.Hash).Replace("-", "");
            }
        }
        private static void DataCompareXlsRows(HSSFWorkbook original, HSSFWorkbook staged, SimpleDataEditRequest request, bool epoch, CancellationToken token)
        {
            using (IEnumerator<RawRow> before = DataXlsRows(original.GetSheet(request.Sheet.SheetName), epoch, token).GetEnumerator())
            using (IEnumerator<RawRow> after = DataXlsRows(staged.GetSheet(request.Sheet.SheetName), epoch, token).GetEnumerator())
            {
                while (before.MoveNext())
                {
                    if (!after.MoveNext() || before.Current.Number != after.Current.Number) throw new InvalidDataException("XLS数据行映射变化。");
                    RawRow oldRow = before.Current, newRow = after.Current; DataRowChanges changes = GetDataRowChanges(oldRow, request, null); int count = oldRow.Cells.Count;
                    foreach (KeyValuePair<int, CellData> item in oldRow.Cells)
                    {
                        DataCellChange change; CellData expected = changes.Cells.TryGetValue(item.Key, out change) ? change.Value : item.Value, actual;
                        if (!newRow.Cells.TryGetValue(item.Key, out actual) || !DataSameXlsCell(expected, actual)) throw new InvalidDataException("XLS回读值、格式或公式缓存不符合源数据计划。");
                    }
                    foreach (KeyValuePair<int, DataCellChange> item in changes.Cells) if (!oldRow.Cells.ContainsKey(item.Key))
                    { count++; CellData actual; if (!newRow.Cells.TryGetValue(item.Key, out actual) || !DataSameXlsCell(item.Value.Value, actual)) throw new InvalidDataException("XLS补齐单元格回读不符合计划。"); }
                    if (count != newRow.Cells.Count) throw new InvalidDataException("XLS出现计划之外单元格。");
                }
                if (after.MoveNext()) throw new InvalidDataException("XLS出现额外数据行。");
            }
        }
        private static bool DataSameXlsCell(CellData expected, CellData actual)
        {
            if (expected.Kind != "Number" || actual.Kind != "Number") return HeaderSameCell(expected, actual);
            double a, b; return Double.TryParse(expected.Raw, NumberStyles.Float, CultureInfo.InvariantCulture, out a) && Double.TryParse(actual.Raw, NumberStyles.Float, CultureInfo.InvariantCulture, out b) && BitConverter.DoubleToInt64Bits(a) == BitConverter.DoubleToInt64Bits(b) && expected.Format == actual.Format && expected.Formula == actual.Formula && expected.HasCachedValue == actual.HasCachedValue && expected.Date1904 == actual.Date1904;
        }
    }
}

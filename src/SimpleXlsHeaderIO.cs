using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using NPOI.HSSF.UserModel;
using NPOI.POIFS.FileSystem;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    public sealed partial class WorkbookIO
    {
        private const long XlsHeaderMaximumBytes = 64L * 1024 * 1024;
        private const long XlsHeaderMaximumCells = 2500000;

        private SimpleHeaderEditPlan PreviewSimpleXlsHeaderEdit(SimpleSheet selected, IList<string> headers, bool insertHeader, bool deleteTrailingBlankColumns, CancellationToken token)
        {
            using (XlsHeaderSession session = OpenXlsHeaderSession(selected, token))
                return MakeXlsHeaderPlan(session, selected, headers, insertHeader, deleteTrailingBlankColumns, token);
        }

        private SimpleHeaderEditOutcome EditSimpleXlsHeaders(SimpleSheet selected, IList<string> headers, bool insertHeader, bool deleteTrailingBlankColumns, string expectedSourceSha256, CancellationToken token)
        {
            string temporary = null;
            try
            {
                using (XlsHeaderSession session = OpenXlsHeaderSession(selected, token))
                {
                    SimpleHeaderEditPlan plan = MakeXlsHeaderPlan(session, selected, headers, insertHeader, deleteTrailingBlankColumns, token);
                    if (!String.IsNullOrEmpty(expectedSourceSha256) && !String.Equals(expectedSourceSha256, plan.SourceSha256, StringComparison.Ordinal))
                        throw new IOException("源文件在确认操作后发生了变化，请重新检查表头和删除范围。" + plan.FilePath);
                    string identity = SimplePathSafety.Key(plan.FilePath);
                    bool unchanged = !insertHeader && plan.DeletedColumns == 0 && plan.Headers.Count == selected.Headers.Count;
                    if (unchanged)
                        for (int column = 0; column < plan.Headers.Count; column++)
                            if (!String.Equals(plan.Headers[column] ?? "", selected.Headers[column] ?? "", StringComparison.Ordinal)) { unchanged = false; break; }
                    if (unchanged)
                    {
                        token.ThrowIfCancellationRequested();
                        return new SimpleHeaderEditOutcome { FilePath = plan.FilePath, BackupPath = "", HeaderRow = plan.HeaderRow, Headers = new List<string>(plan.Headers),
                            FirstDeletedColumn = 0, DeletedColumns = 0, AffectedRows = 0, SourceLength = plan.SourceLength,
                            SourceLastWriteTimeUtc = plan.SourceLastWriteTimeUtc, SourceSha256 = plan.SourceSha256 };
                    }
                    ISheet sheet = session.Workbook.GetSheet(selected.SheetName);
                    string preservedData = XlsDataPreservationDigest(session.Workbook, selected, plan, insertHeader, true, token);
                    if (insertHeader && sheet.LastRowNum >= selected.HeaderRow - 1)
                        sheet.ShiftRows(selected.HeaderRow - 1, sheet.LastRowNum, 1, true, false);
                    IRow header = sheet.GetRow(selected.HeaderRow - 1) ?? sheet.CreateRow(selected.HeaderRow - 1);
                    Dictionary<int, ICellStyle> headerStyles = new Dictionary<int, ICellStyle>();
                    foreach (ICell old in new List<ICell>(header.Cells)) { headerStyles[old.ColumnIndex] = old.CellStyle; header.RemoveCell(old); }
                    for (int column = 0; column < plan.Headers.Count; column++)
                    {
                        ICell cell = header.CreateCell(column, CellType.String); ICellStyle style;
                        if (headerStyles.TryGetValue(column, out style)) cell.CellStyle = style;
                        cell.SetCellValue(plan.Headers[column]);
                    }
                    if (plan.FirstDeletedColumn > 0)
                    {
                        foreach (IRow row in sheet)
                        {
                            token.ThrowIfCancellationRequested();
                            foreach (ICell cell in new List<ICell>(row.Cells))
                                if (cell.ColumnIndex >= plan.FirstDeletedColumn - 1) row.RemoveCell(cell);
                        }
                    }
                    token.ThrowIfCancellationRequested();
                    if (!String.Equals(preservedData, XlsDataPreservationDigest(session.Workbook, selected, plan, insertHeader, false, token), StringComparison.Ordinal))
                        throw new InvalidDataException("XLS修改前后保留数据不一致，源文件保持原样。");
                    string expected = XlsWorkbookDigest(session.Workbook, token);
                    temporary = Path.Combine(Path.GetDirectoryName(plan.FilePath), "." + Path.GetFileName(plan.FilePath) + ".header-" + Guid.NewGuid().ToString("N") + ".xls");
                    using (FileStream output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        session.Workbook.Write(output);
                        if (output.CanWrite) output.Flush(true);
                    }
                    using (FileStream verify = new FileStream(temporary, FileMode.Open, FileAccess.Read, FileShare.Read))
                    {
                        HSSFWorkbook actual = new HSSFWorkbook(verify);
                        try
                        {
                            if (!String.Equals(expected, XlsWorkbookDigest(actual, token), StringComparison.Ordinal))
                                throw new InvalidDataException("修改后的XLS回读校验失败，源文件保持原样。");
                        }
                        finally { actual.Close(); }
                    }
                    token.ThrowIfCancellationRequested();
                    if (!String.Equals(identity, SimplePathSafety.Key(plan.FilePath), StringComparison.Ordinal))
                        throw new IOException("源文件的真实位置已发生变化，请重新选择：" + plan.FilePath);
                    session.Source.Position = 0;
                    if (!String.Equals(plan.SourceSha256, XlsStreamDigest(session.Source, token), StringComparison.Ordinal))
                        throw new IOException("源文件在处理期间发生变化，请重新检查：" + plan.FilePath);
                    string backup = plan.FilePath + ".header-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".bak";
                    File.Replace(temporary, plan.FilePath, backup, false);
                    temporary = null;
                    return new SimpleHeaderEditOutcome { FilePath = plan.FilePath, BackupPath = backup, HeaderRow = plan.HeaderRow, Headers = new List<string>(plan.Headers),
                        FirstDeletedColumn = plan.FirstDeletedColumn, DeletedColumns = plan.DeletedColumns, AffectedRows = plan.AffectedRows, SourceLength = plan.SourceLength,
                        SourceLastWriteTimeUtc = plan.SourceLastWriteTimeUtc, SourceSha256 = plan.SourceSha256 };
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                throw new IOException("XLS表头未能写回。请关闭占用源文件的Excel窗口，并检查该文件及所在文件夹的写入权限。源文件：" + (selected == null ? "" : selected.FilePath) + "。原因：" + ex.Message, ex);
            }
            finally
            {
                if (temporary != null) try { File.Delete(temporary); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }

        // NPOI owns the stream it receives; retain the source lock until atomic replacement.
        private sealed class XlsBorrowedStream : Stream
        {
            private readonly Stream inner;
            internal XlsBorrowedStream(Stream source) { inner = source; }
            public override bool CanRead { get { return inner.CanRead; } }
            public override bool CanSeek { get { return inner.CanSeek; } }
            public override bool CanWrite { get { return false; } }
            public override long Length { get { return inner.Length; } }
            public override long Position { get { return inner.Position; } set { inner.Position = value; } }
            public override int Read(byte[] buffer, int offset, int count) { return inner.Read(buffer, offset, count); }
            public override long Seek(long offset, SeekOrigin origin) { return inner.Seek(offset, origin); }
            public override void Flush() { }
            public override void SetLength(long value) { throw new NotSupportedException(); }
            public override void Write(byte[] buffer, int offset, int count) { throw new NotSupportedException(); }
            protected override void Dispose(bool disposing) { base.Dispose(disposing); }
        }

        private sealed class XlsHeaderSession : IDisposable
        {
            public FileStream Source;
            public HSSFWorkbook Workbook;
            public string Sha256;
            public long Length;
            public DateTime Modified;
            public void Dispose()
            {
                try { if (Workbook != null) Workbook.Close(); }
                finally { if (Source != null) Source.Dispose(); }
            }
        }

        private XlsHeaderSession OpenXlsHeaderSession(SimpleSheet selected, CancellationToken token)
        {
            if (selected == null || String.IsNullOrWhiteSpace(selected.FilePath) || String.IsNullOrEmpty(selected.SheetName))
                throw new ArgumentException("请先选择要整理表头的文件和工作表。");
            if (selected.HeaderRow < 1 || selected.HeaderRow > 65536) throw new ArgumentException("XLS表头行必须在1至65536之间。");
            token.ThrowIfCancellationRequested();
            XlsHeaderSession session = new XlsHeaderSession();
            try
            {
                string full = Path.GetFullPath(selected.FilePath);
                session.Source = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                session.Length = session.Source.Length;
                if (session.Length > XlsHeaderMaximumBytes) throw new NotSupportedException("XLS表头写回限64 MiB以内；请先在Excel中另存为XLSX再整理。");
                if ((File.GetAttributes(full) & FileAttributes.ReadOnly) != 0) throw new UnauthorizedAccessException("源文件为只读：" + full);
                session.Modified = File.GetLastWriteTimeUtc(full);
                session.Sha256 = XlsStreamDigest(session.Source, token); session.Source.Position = 0;
                // Reject embedded objects/macros instead of silently losing them in a whole-BIFF rewrite.
                // POIFSFileSystem 2.4.1 is an in-memory container, not IDisposable.
                {
                    POIFSFileSystem container = new POIFSFileSystem(new XlsBorrowedStream(session.Source));
                    foreach (Entry entry in container.Root)
                    {
                        if (!entry.IsDocumentEntry || (entry.Name != "Workbook" && entry.Name != "Book" && entry.Name != "\u0005SummaryInformation" && entry.Name != "\u0005DocumentSummaryInformation"))
                            throw new NotSupportedException("此XLS包含宏、嵌入对象或未知附加流，不能安全写回；请在Excel中整理表头，或另存为普通XLSX。");
                    }
                }
                session.Source.Position = 0;
                try { session.Workbook = new HSSFWorkbook(new XlsBorrowedStream(session.Source)); }
                catch (Exception ex) { throw new NotSupportedException("XLS写回仅支持普通、未加密的Excel97-2003 BIFF8文件；旧BIFF5请先另存为XLSX。", ex); }
                if (session.Workbook.IsWriteProtected) throw new NotSupportedException("XLS工作簿已设置写保护，请先在Excel中取消保护。");
                if (session.Workbook.GetSheet(selected.SheetName) == null) throw new InvalidDataException("所选工作表不存在：" + selected.SheetName);
                if (session.Workbook.NumberOfSheets > 128) throw new NotSupportedException("XLS表头写回一次最多128张工作表。");
                long cells = 0;
                for (int number = 0; number < session.Workbook.NumberOfSheets; number++)
                {
                    ISheet sheet = session.Workbook.GetSheetAt(number);
                    if (sheet.Protect) throw new NotSupportedException("XLS含受保护的工作表，不能安全写回，请先在Excel中取消保护。");
                    foreach (IRow row in sheet)
                    {
                        token.ThrowIfCancellationRequested(); cells += row.Cells.Count;
                        if (cells > XlsHeaderMaximumCells) throw new NotSupportedException("XLS表头写回最多处理250万个已存储单元格；请先拆分或另存为XLSX。");
                    }
                }
                return session;
            }
            catch { session.Dispose(); throw; }
        }

        private SimpleHeaderEditPlan MakeXlsHeaderPlan(XlsHeaderSession session, SimpleSheet selected, IList<string> requested, bool insert, bool delete, CancellationToken token)
        {
            if (requested == null || requested.Count == 0 || requested.Count > 256) throw new ArgumentException("请填写1至256列的表头。");
            ISheet sheet = session.Workbook.GetSheet(selected.SheetName);
            IRow originalHeader = sheet.GetRow(selected.HeaderRow - 1);
            List<string> actual = new List<string>(); int last = -1;
            if (originalHeader != null)
            {
                foreach (ICell cell in originalHeader.Cells)
                    if (XlsHasValue(cell)) last = Math.Max(last, cell.ColumnIndex);
                for (int c = 0; c <= last; c++) actual.Add(XlsCellText(originalHeader.GetCell(c)));
            }
            // Full-sheet inspection pads late data columns with exact empty header placeholders.
            // Both preview and commit re-read the real header and apply this same strict contract.
            if (selected.Headers == null || selected.Headers.Count < actual.Count)
                throw new IOException("源表头自导入后发生了变化，请重新导入文件。");
            for (int c = 0; c < selected.Headers.Count; c++)
            {
                string expected = c < actual.Count ? actual[c] : "";
                if (!String.Equals(selected.Headers[c], expected, StringComparison.Ordinal))
                    throw new IOException("源表头自导入后发生了变化，请重新导入文件。");
            }
            List<string> names = new List<string>();
            foreach (string name in requested)
            {
                string original = name ?? "";
                if (original.Length > 32767) throw new ArgumentException("表头单元格不能超过32767字符。");
                names.Add(original);
            }
            int width = names.Count, maximumRow = -1;
            foreach (IRow row in sheet)
            {
                token.ThrowIfCancellationRequested();
                foreach (ICell cell in row.Cells) if (XlsHasValue(cell)) { width = Math.Max(width, cell.ColumnIndex + 1); maximumRow = Math.Max(maximumRow, row.RowNum); }
            }
            while (names.Count < width) names.Add("");
            int keep = names.Count;
            if (delete) { while (keep > 0 && HeaderNormalizer.Normalize(names[keep - 1]).Length == 0) keep--; if (keep == 0) throw new ArgumentException("所有表头均为空，无法确定保留范围，请先填写需要保留的列名。"); }
            if (insert && sheet.LastRowNum >= 65535) throw new InvalidDataException("XLS最后一行已被占用，插入表头会超过65536行上限。");
            bool structural = insert || keep < width;
            if (structural) AssertSimpleXlsStructure(session.Workbook, token);
            long affected = 0;
            foreach (IRow row in sheet)
            {
                token.ThrowIfCancellationRequested();
                if (insert && row.RowNum >= selected.HeaderRow - 1) { affected++; continue; }
                if (keep < width) foreach (ICell cell in row.Cells) if (cell.ColumnIndex >= keep && XlsHasValue(cell)) { affected++; break; }
            }
            if (keep < names.Count) names.RemoveRange(keep, names.Count - keep);
            return new SimpleHeaderEditPlan { FilePath = Path.GetFullPath(selected.FilePath), HeaderRow = selected.HeaderRow, Headers = names, FirstDeletedColumn = keep < width ? keep + 1 : 0,
                DeletedColumns = width - keep, AffectedRows = affected, SourceLength = session.Length, SourceLastWriteTimeUtc = session.Modified, SourceSha256 = session.Sha256,
                Selection = new SimpleSheet { FilePath = selected.FilePath, SheetName = selected.SheetName, HeaderRow = selected.HeaderRow, Headers = new List<string>(selected.Headers) },
                RequestedHeaders = new List<string>(requested), InsertHeader = insert, DeleteTrailingBlankColumns = delete };
        }

        private static void AssertSimpleXlsStructure(HSSFWorkbook workbook, CancellationToken token)
        {
            if (workbook.NumberOfNames != 0) throw new NotSupportedException("此XLS含定义名称或打印区域，不能安全移动行列，请先在Excel中整理。");
            for (int index = 0; index < workbook.NumberOfSheets; index++)
            {
                ISheet sheet = workbook.GetSheetAt(index);
                if (sheet.NumMergedRegions != 0 || sheet.DrawingPatriarch != null || sheet.SheetConditionalFormatting.NumConditionalFormattings != 0 || sheet.GetDataValidations().Count != 0)
                    throw new NotSupportedException("此XLS含合并单元格、图形、批注、条件格式或数据验证，不能安全移动行列，请先在Excel中整理。");
                foreach (IRow row in sheet) foreach (ICell cell in row.Cells)
                {
                    token.ThrowIfCancellationRequested();
                    if (cell.CellType == CellType.Formula || cell.Hyperlink != null || cell.CellComment != null)
                        throw new NotSupportedException("此XLS含公式、超链接或批注，不能安全移动行列，请先在Excel中整理。");
                }
            }
        }

        private static bool XlsHasValue(ICell cell)
        {
            return cell != null && cell.CellType != CellType.Blank && (cell.CellType != CellType.String || !String.IsNullOrEmpty(cell.StringCellValue));
        }
        private static string XlsCellText(ICell cell)
        {
            if (cell == null || cell.CellType == CellType.Blank) return "";
            switch (cell.CellType)
            {
                case CellType.String: return cell.StringCellValue ?? "";
                case CellType.Numeric: return cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture);
                case CellType.Boolean: return cell.BooleanCellValue ? "TRUE" : "FALSE";
                case CellType.Error: return BiffError(cell.ErrorCellValue);
                default: throw new NotSupportedException("XLS公式表头不能直接改写，请先在Excel中转换为普通文本表头。");
            }
        }

        private static string XlsStreamDigest(Stream stream, CancellationToken token)
        {
            using (SHA256 hash = SHA256.Create())
            {
                byte[] buffer = new byte[65536]; int read;
                while ((read = stream.Read(buffer, 0, buffer.Length)) != 0) { token.ThrowIfCancellationRequested(); hash.TransformBlock(buffer, 0, read, null, 0); }
                hash.TransformFinalBlock(new byte[0], 0, 0); return BitConverter.ToString(hash.Hash).Replace("-", "").ToLowerInvariant();
            }
        }

        // Compare against the unmodified source, not only against the already-modified object.
        private static string XlsDataPreservationDigest(HSSFWorkbook workbook, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, bool original, CancellationToken token)
        {
            using (SHA256 hash = SHA256.Create())
            using (CryptoStream output = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write))
            using (BinaryWriter writer = new BinaryWriter(output, Encoding.UTF8, true))
            {
                writer.Write(workbook.NumberOfSheets);
                for (int s = 0; s < workbook.NumberOfSheets; s++)
                {
                    ISheet sheet = workbook.GetSheetAt(s); writer.Write(sheet.SheetName);
                    bool target = String.Equals(sheet.SheetName, selected.SheetName, StringComparison.Ordinal);
                    for (int column = 0; column < 256; column++) { writer.Write(sheet.GetColumnWidth(column)); writer.Write(sheet.IsColumnHidden(column)); }
                    foreach (IRow row in sheet)
                    {
                        token.ThrowIfCancellationRequested();
                        if (target && row.RowNum == selected.HeaderRow - 1 && (!original || !insert)) continue;
                        int expectedRow = row.RowNum;
                        if (target && original && insert && expectedRow >= selected.HeaderRow - 1) expectedRow++;
                        writer.Write(expectedRow); writer.Write(row.Height); writer.Write(row.ZeroHeight);
                        foreach (ICell cell in row.Cells)
                        {
                            if (target && plan.FirstDeletedColumn > 0 && cell.ColumnIndex >= plan.FirstDeletedColumn - 1) continue;
                            WriteXlsPreservedCell(writer, cell);
                        }
                        writer.Write(-1);
                    }
                    writer.Write(-1);
                }
                writer.Flush(); output.FlushFinalBlock(); return BitConverter.ToString(hash.Hash).Replace("-", "").ToLowerInvariant();
            }
        }
        private static void WriteXlsPreservedCell(BinaryWriter writer, ICell cell)
        {
            writer.Write(cell.ColumnIndex); writer.Write((int)cell.CellType); writer.Write(cell.CellStyle.Index); writer.Write(cell.CellStyle.GetDataFormatString() ?? "");
            CellType kind = cell.CellType;
            if (kind == CellType.Formula) { writer.Write(cell.CellFormula); kind = cell.CachedFormulaResultType; writer.Write((int)kind); }
            switch (kind)
            {
                case CellType.String: writer.Write(cell.StringCellValue ?? ""); break;
                case CellType.Numeric: writer.Write(BitConverter.DoubleToInt64Bits(cell.NumericCellValue)); break;
                case CellType.Boolean: writer.Write(cell.BooleanCellValue); break;
                case CellType.Error: writer.Write(cell.ErrorCellValue); break;
            }
        }

        private static string XlsWorkbookDigest(HSSFWorkbook workbook, CancellationToken token)
        {
            using (SHA256 hash = SHA256.Create())
            using (CryptoStream output = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write))
            using (BinaryWriter writer = new BinaryWriter(output, Encoding.UTF8, true))
            {
                writer.Write(workbook.NumberOfSheets); writer.Write(workbook.NumberOfNames);
                for (int s = 0; s < workbook.NumberOfSheets; s++)
                {
                    ISheet sheet = workbook.GetSheetAt(s); writer.Write(sheet.SheetName);
                    for (int column = 0; column < 256; column++) { writer.Write(sheet.GetColumnWidth(column)); writer.Write(sheet.IsColumnHidden(column)); }
                    writer.Write(sheet.NumMergedRegions);
                    for (int merge = 0; merge < sheet.NumMergedRegions; merge++) writer.Write(sheet.GetMergedRegion(merge).FormatAsString());
                    foreach (IRow row in sheet)
                    {
                        token.ThrowIfCancellationRequested(); writer.Write(row.RowNum); writer.Write(row.Height); writer.Write(row.ZeroHeight);
                        foreach (ICell cell in row.Cells)
                        {
                            writer.Write(cell.ColumnIndex); writer.Write((int)cell.CellType); writer.Write(cell.CellStyle.Index); writer.Write(cell.CellStyle.GetDataFormatString() ?? "");
                            CellType kind = cell.CellType;
                            if (kind == CellType.Formula) { writer.Write(cell.CellFormula); kind = cell.CachedFormulaResultType; writer.Write((int)kind); }
                            switch (kind)
                            {
                                case CellType.String: writer.Write(cell.StringCellValue ?? ""); break;
                                case CellType.Numeric: writer.Write(BitConverter.DoubleToInt64Bits(cell.NumericCellValue)); break;
                                case CellType.Boolean: writer.Write(cell.BooleanCellValue); break;
                                case CellType.Error: writer.Write(cell.ErrorCellValue); break;
                            }
                        }
                        writer.Write(-1);
                    }
                    writer.Write(-1);
                }
                writer.Flush(); output.FlushFinalBlock(); return BitConverter.ToString(hash.Hash).Replace("-", "").ToLowerInvariant();
            }
        }
    }
}

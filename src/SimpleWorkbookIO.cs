using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    public static class SimpleData
    {
        public static string[] Encode(IList<CellData> cells)
        {
            string[] result = new string[cells.Count * 7];
            for (int i = 0; i < cells.Count; i++)
            {
                CellData c = cells[i] ?? new CellData(); int p = i * 7;
                result[p] = c.Kind; result[p + 1] = c.Raw; result[p + 2] = c.Format;
                result[p + 3] = c.Formula ? "1" : "0"; result[p + 4] = c.HasCachedValue ? "1" : "0";
                result[p + 5] = c.Date1904 ? "1" : "0"; result[p + 6] = c.Warning;
            }
            return result;
        }
        public static List<CellData> Decode(string[] record)
        {
            if (record == null || record.Length % 7 != 0 || record.Length > 257 * 7) throw new InvalidDataException("临时单元格记录损坏。");
            List<CellData> result = new List<CellData>(record.Length / 7);
            for (int p = 0; p < record.Length; p += 7)
                result.Add(new CellData { Kind = record[p], Raw = record[p + 1], Format = record[p + 2], Formula = record[p + 3] == "1", HasCachedValue = record[p + 4] == "1", Date1904 = record[p + 5] == "1", Warning = record[p + 6] });
            return result;
        }
        public static string[] Preview(IList<CellData> cells)
        {
            string[] result = new string[cells.Count];
            for (int i = 0; i < cells.Count; i++) result[i] = PreviewText(cells[i] == null ? "" : cells[i].Raw);
            return result;
        }
        public static string PreviewText(string text)
        {
            text = text ?? "";
            if (text.Length <= 512) return text;
            int length = Char.IsHighSurrogate(text[511]) ? 511 : 512;
            return text.Substring(0, length) + "…（仅预览省略）";
        }
    }

    public sealed partial class WorkbookIO
    {
        // Preview is read-only; the confirmed-plan overload binds destructive work to this source snapshot.
        public SimpleHeaderEditPlan PreviewSimpleHeaderEdit(SimpleSheet selected, IList<string> headers, bool insertHeader, bool deleteTrailingBlankColumns, CancellationToken token)
        {
            SimpleSheet copy = CopyHeaderSelection(selected);
            List<string> names = CopyHeaderNames(headers);
            BookKind kind = CheckSource(copy.FilePath, DefaultExpandedBytes, token);
            SimpleHeaderEditPlan plan = kind == BookKind.Biff
                ? PreviewSimpleXlsHeaderEdit(copy, names, insertHeader, deleteTrailingBlankColumns, token)
                : PreviewSimpleOoxmlHeaderEdit(copy, names, insertHeader, deleteTrailingBlankColumns, token);
            plan.Selection = copy; plan.RequestedHeaders = names;
            plan.InsertHeader = insertHeader; plan.DeleteTrailingBlankColumns = deleteTrailingBlankColumns;
            plan.ConfirmedSha256 = plan.SourceSha256;
            if (String.IsNullOrEmpty(plan.ConfirmedIdentity)) plan.ConfirmedIdentity = SimplePathSafety.Key(copy.FilePath);
            return plan;
        }

        public SimpleHeaderEditOutcome EditSimpleHeaders(SimpleSheet selected, IList<string> headers, bool insertHeader, bool deleteTrailingBlankColumns, CancellationToken token)
        {
            return EditSimpleHeaders(PreviewSimpleHeaderEdit(selected, headers, insertHeader, deleteTrailingBlankColumns, token), token);
        }

        public SimpleHeaderEditOutcome EditSimpleHeaders(SimpleHeaderEditPlan confirmedPlan, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (confirmedPlan == null || confirmedPlan.Selection == null || confirmedPlan.RequestedHeaders == null ||
                String.IsNullOrEmpty(confirmedPlan.ConfirmedSha256) || String.IsNullOrEmpty(confirmedPlan.ConfirmedIdentity))
                throw new ArgumentException("请先调用PreviewSimpleHeaderEdit取得确认计划，不能手工创建写回计划。");
            // Public display fields are not executable input: editing them cannot alter a confirmed deletion.
            SimpleSheet selected = CopyHeaderSelection(confirmedPlan.Selection);
            List<string> names = CopyHeaderNames(confirmedPlan.RequestedHeaders);
            if (!String.Equals(confirmedPlan.ConfirmedIdentity, SimplePathSafety.Key(selected.FilePath), StringComparison.Ordinal))
                throw new IOException("源文件在确认操作后被替换或移动，请重新检查表头和删除范围。");
            BookKind kind = CheckSource(selected.FilePath, DefaultExpandedBytes, token);
            return kind == BookKind.Biff
                ? EditSimpleXlsHeaders(selected, names, confirmedPlan.InsertHeader, confirmedPlan.DeleteTrailingBlankColumns, confirmedPlan.ConfirmedSha256, token)
                : EditSimpleOoxmlHeaders(selected, names, confirmedPlan.InsertHeader, confirmedPlan.DeleteTrailingBlankColumns, confirmedPlan.ConfirmedSha256, confirmedPlan.ConfirmedIdentity, token);
        }

        private static SimpleSheet CopyHeaderSelection(SimpleSheet selected)
        {
            if (selected == null || String.IsNullOrWhiteSpace(selected.FilePath) || String.IsNullOrEmpty(selected.SheetName) || selected.Headers == null)
                throw new ArgumentException("请先选择要整理表头的文件和工作表。");
            if (selected.HeaderRow < 1 || selected.HeaderRow > ExcelRows || selected.Headers.Count > 256)
                throw new ArgumentException("表头行号无效或超过简版256列限制。");
            return new SimpleSheet { FilePath = Path.GetFullPath(selected.FilePath), SheetName = selected.SheetName,
                HeaderRow = selected.HeaderRow, Headers = new List<string>(selected.Headers) };
        }

        private static List<string> CopyHeaderNames(IList<string> headers)
        {
            if (headers == null || headers.Count < 1 || headers.Count > 256) throw new ArgumentException("请填写1至256列的表头。");
            List<string> copy = new List<string>(); long characters = 0;
            foreach (string header in headers)
            {
                string value = header ?? ""; CheckText(value); characters += value.Length;
                if (characters > 2097152) throw new InvalidDataException("表头文字超过2097152字符，请减少表头内容。");
                copy.Add(value);
            }
            return copy;
        }

        // Simple mode never fabricates header names or maps/drops physical columns.
        public WorkbookMetadata InspectSimple(string path, int headerRow, int previewRows, CancellationToken token)
        {
            return InspectSimple(path, headerRow, previewRows, null, token);
        }

        internal WorkbookMetadata InspectSimple(string path, int headerRow, int previewRows, string workDirectory, CancellationToken token)
        {
            try
            {
                if (headerRow < 1 || headerRow > ExcelRows) throw new ArgumentException("表头行号无效。");
                int preview = Math.Max(0, Math.Min(20, previewRows));
                BookKind kind = CheckSource(path, DefaultExpandedBytes, token);
                WorkbookMetadata result = new WorkbookMetadata { Path = path };
                long headerCharacters = 0; int previewCharacters = 0;
                result.Warnings.Add("只复制单元格数据及数字/日期格式，不复制颜色、图片、宏、合并区域和原排版；公式转为已有结果，不重新计算。");
                // Scan the whole sheet without retaining its data: one physical row (<=16384 OOXML cells), one header,
                // 256 first-data-row positions and <=20 preview rows per sheet (the UI asks for 5).
                // Existing ZIP/BIFF limits remain 1 GiB expanded, <=128 sheets, 2 MiB header characters
                // and 1 MiB preview characters per workbook. Metadata has no 100000-row execution cap.
                if (kind == BookKind.Ooxml)
                {
                    using (XlsxBook book = new XlsxBook(path, DefaultExpandedBytes, ExcelColumns, workDirectory, token))
                    {
                        if (book.Sheets.Count > 128) throw new InvalidDataException("简版一次最多读取128张工作表，请拆分工作簿后重试。");
                        foreach (SheetPart sheet in book.Sheets)
                        {
                            SheetMetadata meta = new SheetMetadata { Name = sheet.Name };
                            int width = 0, lastValueRow = 0; int[] firstDataRows = new int[256]; RawRow header = null;
                            foreach (RawRow row in book.Rows(sheet, Int32.MaxValue, token))
                            {
                                token.ThrowIfCancellationRequested(); if (row.Number < headerRow) continue;
                                width = Math.Max(width, SimpleInspectionWidth(row, row.Number > headerRow ? firstDataRows : null, meta.Name, token));
                                if (row.HasValue) lastValueRow = row.Number;
                                if (row.Number == headerRow) { header = row; SimpleHeader(meta, row, ref headerCharacters); }
                                else if (row.Number <= headerRow + preview && previewCharacters < 1048576)
                                    AddSimplePreview(meta, row, headerRow, width, ref previewCharacters);
                            }
                            FinishSimpleInspection(result, meta, header, width, firstDataRows, token);
                            meta.RowHint = Math.Max(sheet.RowHint, lastValueRow); result.Sheets.Add(meta);
                        }
                    }
                }
                else
                {
                    if (headerRow > 65536) throw new ArgumentException("XLS的表头行号不能超过65536。");
                    result.Warnings.Add(XlsWarning);
                    using (XlsBook book = new XlsBook(path, DefaultExpandedBytes, 256, workDirectory, token))
                    {
                        do
                        {
                            BiffSheet flags = book.Index.Find(book.Reader.Name); if (flags == null) continue;
                            if (result.Sheets.Count >= 128) throw new InvalidDataException("简版一次最多读取128张工作表。");
                            SheetMetadata meta = new SheetMetadata { Name = book.Reader.Name, RowHint = book.Reader.RowCount };
                            int width = 0; int[] firstDataRows = new int[256]; RawRow header = null;
                            while (book.Reader.Read())
                            {
                                token.ThrowIfCancellationRequested(); int number = book.Reader.Depth + 1;
                                if (number < headerRow) continue;
                                RawRow row = ReadXlsRow(book, flags, number, 256, token);
                                width = Math.Max(width, SimpleInspectionWidth(row, number > headerRow ? firstDataRows : null, meta.Name, token));
                                if (number == headerRow) { header = row; SimpleHeader(meta, row, ref headerCharacters); }
                                else if (number <= headerRow + preview && previewCharacters < 1048576)
                                    AddSimplePreview(meta, row, headerRow, width, ref previewCharacters);
                            }
                            FinishSimpleInspection(result, meta, header, width, firstDataRows, token);
                            result.Sheets.Add(meta);
                        } while (book.Reader.NextResult());
                    }
                }
                if (result.Sheets.Count == 0) throw new InvalidDataException("没有可读取的工作表。");
                return result;
            }
            catch (Exception ex) { throw Explain(ex, path); }
        }
        private static int SimpleInspectionWidth(RawRow row, int[] firstDataRows, string sheetName, CancellationToken token)
        {
            int width = 0;
            foreach (KeyValuePair<int, CellData> entry in row.Cells)
            {
                token.ThrowIfCancellationRequested(); CellData cell = entry.Value;
                if (!SimpleCellHasValue(cell)) continue;
                if (entry.Key < 0 || entry.Key >= 256) throw new InvalidDataException("简版每张表最多256列；工作表「" + sheetName + "」第" + row.Number + "行的" + ColumnName(entry.Key) + "列有数据，请先整理超出的列。");
                width = Math.Max(width, entry.Key + 1);
                if (firstDataRows != null && firstDataRows[entry.Key] == 0) firstDataRows[entry.Key] = row.Number;
            }
            return width;
        }
        private static bool SimpleCellHasValue(CellData cell)
        {
            // Only an exactly empty stored value without a formula/error is a style-only empty cell.
            return cell.Formula || cell.Kind == "Error" || cell.Raw != "";
        }
        private static void SimpleHeader(SheetMetadata meta, RawRow row, ref long characters)
        {
            int width = 0;
            foreach (KeyValuePair<int, CellData> entry in row.Cells)
                if (SimpleCellHasValue(entry.Value)) width = Math.Max(width, entry.Key + 1);
            if (width > 256) throw new InvalidDataException("简版每张表最多256列。");
            meta.HeaderCells = Expand(row, width);
            foreach (CellData cell in meta.HeaderCells)
            {
                characters += (cell.Raw ?? "").Length;
                if (characters > 2097152) throw new InvalidDataException("工作簿表头文字过多，请拆分后重试。");
                meta.Headers.Add(cell.Raw ?? "");
            }
        }
        private static void FinishSimpleInspection(WorkbookMetadata workbook, SheetMetadata meta, RawRow header, int width, int[] firstDataRows, CancellationToken token)
        {
            // Late data columns get empty names, never generated labels; retain every intervening column.
            while (meta.Headers.Count < width) { token.ThrowIfCancellationRequested(); meta.Headers.Add(""); }
            meta.HeaderCells = Expand(header ?? new RawRow(), width);
            foreach (List<CellData> row in meta.Preview)
                while (row.Count < width) { token.ThrowIfCancellationRequested(); row.Add(new CellData()); }
            List<string> missing = new List<string>();
            for (int column = 0; column < width; column++)
            {
                token.ThrowIfCancellationRequested();
                if (firstDataRows[column] > 0 && meta.Headers[column].Length == 0)
                    missing.Add(ColumnName(column) + "列（首见第" + firstDataRows[column].ToString(CultureInfo.InvariantCulture) + "行）");
            }
            if (missing.Count > 0)
                workbook.Warnings.Add("文件「" + Path.GetFileName(workbook.Path) + "」/工作表「" + meta.Name + "」：" + String.Join("、", missing.ToArray()) +
                    "有数据但表头为空。已按原位置保留全部" + width.ToString(CultureInfo.InvariantCulture) + "列，未自动命名；可在整理表头中补齐名称，或确认后删除尾部空表头列。");
        }
        private static void AddSimplePreview(SheetMetadata meta, RawRow row, int headerRow, int width, ref int characters)
        {
            // Called only for requested physical preview rows, never for later rows of the full scan.
            while (meta.Preview.Count < row.Number - headerRow - 1)
            {
                List<CellData> blank = new List<CellData>();
                for (int column = 0; column < width; column++) blank.Add(new CellData());
                meta.Preview.Add(blank);
            }
            List<CellData> cells = new List<CellData>(); int rowCharacters = 0;
            for (int i = 0; i < width; i++)
            {
                CellData original; row.Cells.TryGetValue(i, out original); original = original ?? new CellData();
                string text = SimpleData.PreviewText(original.Raw); rowCharacters += text.Length;
                if (characters + rowCharacters > 1048576) { characters = 1048576; return; }
                cells.Add(new CellData { Kind = original.Kind, Raw = text, Format = original.Format, Formula = original.Formula, HasCachedValue = original.HasCachedValue, Date1904 = original.Date1904, Warning = original.Warning });
            }
            characters += rowCharacters; meta.Preview.Add(cells);
        }
        public IEnumerable<SourceRow> ReadSimple(SimpleSheet selected, string workDirectory, int maxRows, CancellationToken token)
        {
            IEnumerator<SourceRow> rows = SimpleRows(selected, workDirectory, maxRows, token).GetEnumerator();
            try
            {
                while (true)
                {
                    bool next; SourceRow current;
                    try { token.ThrowIfCancellationRequested(); next = rows.MoveNext(); current = next ? rows.Current : null; }
                    catch (Exception ex) { throw Explain(ex, selected.FilePath); }
                    if (!next) yield break; yield return current;
                }
            }
            finally { rows.Dispose(); }
        }
        private IEnumerable<SourceRow> SimpleRows(SimpleSheet selected, string directory, int maxRows, CancellationToken token)
        {
            if (selected == null || selected.Headers == null || selected.Headers.Count < 1 || selected.Headers.Count > 256) throw new ArgumentException("请先选择含有表头的工作表，最多256列。");
            if (maxRows < 1 || maxRows > 100000) throw new ArgumentException("数据行上限为100000。");
            BookKind kind = CheckSource(selected.FilePath, DefaultExpandedBytes, token);
            if (kind == BookKind.Ooxml)
            {
                using (XlsxBook book = new XlsxBook(selected.FilePath, DefaultExpandedBytes, ExcelColumns, directory, token))
                {
                    SheetPart part = book.Find(selected.SheetName); if (part == null) throw new InvalidDataException("找不到工作表：" + selected.SheetName);
                    foreach (RawRow row in book.Rows(part, Int32.MaxValue, token))
                    {
                        if (row.Number <= selected.HeaderRow || !row.HasValue) continue;
                        yield return SimpleRow(selected, row, maxRows);
                    }
                }
            }
            else
            {
                using (XlsBook book = new XlsBook(selected.FilePath, DefaultExpandedBytes, 256, directory, token))
                {
                    do
                    {
                        if (!String.Equals(book.Reader.Name, selected.SheetName, StringComparison.Ordinal)) continue;
                        BiffSheet flags = book.Index.Find(selected.SheetName); if (flags == null) break;
                        while (book.Reader.Read())
                        {
                            token.ThrowIfCancellationRequested(); int number = book.Reader.Depth + 1;
                            if (number <= selected.HeaderRow) continue;
                            RawRow row = ReadXlsRow(book, flags, number, 256, token); if (!row.HasValue) continue;
                            yield return SimpleRow(selected, row, maxRows);
                        }
                        yield break;
                    } while (book.Reader.NextResult());
                    throw new InvalidDataException("找不到工作表：" + selected.SheetName);
                }
            }
        }
        private static SourceRow SimpleRow(SimpleSheet selected, RawRow row, int maxRows)
        {
            if ((long)row.Number - selected.HeaderRow > maxRows) throw new InvalidDataException("数据区域超过" + maxRows.ToString(CultureInfo.InvariantCulture) + "行（包括表内空白行）。");
            foreach (KeyValuePair<int, CellData> cell in row.Cells)
                if (cell.Key >= selected.Headers.Count && SimpleCellHasValue(cell.Value))
                    throw new InvalidDataException("工作表「" + selected.SheetName + "」第" + row.Number + "行的" + ColumnName(cell.Key) + "列有数据，但超出表头范围。请补齐该列表头后重试，程序不会丢弃这一列。");
            return new SourceRow { File = selected.FilePath, Sheet = selected.SheetName, RowNumber = row.Number, Cells = Expand(row, selected.Headers.Count) };
        }

        // Direct XmlWriter/ZIP avoids per-cell SDK objects and account IsolatedStorage. All values are re-read before commit.
        public void ExportSimple(string outputPath, IList<string> headers, string rowsPath, IList<string> inputPaths, IProgress<WorkProgress> progress, CancellationToken token)
        {
            string temporary = null;
            try
            {
                string destination = Path.GetFullPath(outputPath);
                if (!String.Equals(Path.GetExtension(destination), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("结果文件必须为.xlsx。");
                if (!Directory.Exists(Path.GetDirectoryName(destination))) throw new DirectoryNotFoundException("结果文件夹不存在。");
                if (headers == null || headers.Count == 0 || headers.Count > 257) throw new InvalidDataException("导出表头列数无效。");
                foreach (string source in inputPaths) if (SimplePathSafety.SamePath(source, destination)) throw new IOException("结果文件不能覆盖源文件。");
                if (SimplePathSafety.SamePath(rowsPath, destination)) throw new IOException("结果文件不能覆盖中间文件。");
                foreach (string header in headers) CheckText(header ?? "");
                temporary = Path.Combine(Path.GetDirectoryName(destination), "." + Path.GetFileName(destination) + "." + Guid.NewGuid().ToString("N") + ".tmp.xlsx");
                SimpleStyles styles = new SimpleStyles(); int count = 0;
                using (FileStream file = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 65536))
                using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Create, false))
                {
                    using (XmlWriter writer = SimpleXml(archive, "xl/worksheets/sheet1.xml"))
                    {
                        writer.WriteStartElement("worksheet", MainNs);
                        writer.WriteStartElement("sheetViews", MainNs); writer.WriteStartElement("sheetView", MainNs); writer.WriteAttributeString("workbookViewId", "0");
                        writer.WriteStartElement("pane", MainNs); writer.WriteAttributeString("ySplit", "1"); writer.WriteAttributeString("topLeftCell", "A2"); writer.WriteAttributeString("activePane", "bottomLeft"); writer.WriteAttributeString("state", "frozen"); writer.WriteEndElement(); writer.WriteEndElement(); writer.WriteEndElement();
                        // New result workbooks need a usable width for yyyy-mm-dd dates and 18-digit text identifiers.
                        writer.WriteStartElement("cols", MainNs); writer.WriteStartElement("col", MainNs);
                        writer.WriteAttributeString("min", "1"); writer.WriteAttributeString("max", headers.Count.ToString(CultureInfo.InvariantCulture));
                        writer.WriteAttributeString("width", "24"); writer.WriteAttributeString("customWidth", "1"); writer.WriteEndElement(); writer.WriteEndElement();
                        writer.WriteStartElement("sheetData", MainNs);
                        List<CellData> headerCells = new List<CellData>(); foreach (string h in headers) headerCells.Add(new CellData { Kind = "Text", Raw = h ?? "" });
                        SimpleWriteRow(writer, headerCells, 1, styles, token);
                        foreach (string[] record in DiskRows.Read(rowsPath))
                        {
                            token.ThrowIfCancellationRequested(); List<CellData> cells = SimpleData.Decode(record);
                            if (cells.Count != headers.Count || ++count > 100000) throw new InvalidDataException("结果行列数无效，已停止导出。");
                            SimpleWriteRow(writer, cells, count + 1, styles, token);
                            if (count % 1000 == 0) Report(progress, "保存结果", count, "正在写入Excel结果文件", token);
                        }
                        writer.WriteEndElement();
                        writer.WriteStartElement("autoFilter", MainNs); writer.WriteAttributeString("ref", "A1:" + ColumnName(headers.Count - 1) + (count + 1).ToString(CultureInfo.InvariantCulture)); writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                    SimpleMetadata(archive, styles, token);
                }
                Report(progress, "核对结果", count, "正在重新打开并逐格核对结果", token);
                ValidateSimpleExport(temporary, headers, rowsPath, count, token);
                token.ThrowIfCancellationRequested();
                foreach (string source in inputPaths) if (SimplePathSafety.SamePath(source, destination)) throw new IOException("结果文件不能覆盖源文件（包含路径别名）。");
                if (File.Exists(destination)) File.Replace(temporary, destination, null, true); else File.Move(temporary, destination);
                temporary = null;
                Report(progress, "已完成", count, "结果已保存，源文件未改动", CancellationToken.None);
            }
            catch (Exception ex) { throw Explain(ex, outputPath, true); }
            finally { if (temporary != null) TryDelete(temporary); }
        }
        private static XmlWriter SimpleXml(ZipArchive archive, string name)
        {
            return XmlWriter.Create(archive.CreateEntry(name, CompressionLevel.Fastest).Open(), new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true, CheckCharacters = true, NewLineHandling = NewLineHandling.None });
        }
        private sealed class SimpleStyles
        {
            public readonly List<string> Formats = new List<string> { "General", "@" };
            private readonly Dictionary<string, int> indexes = new Dictionary<string, int>(StringComparer.Ordinal);
            public SimpleStyles() { indexes.Add("General", 0); indexes.Add("@", 1); }
            public int Index(string format)
            {
                format = String.IsNullOrEmpty(format) ? "General" : format;
                if (format.StartsWith("builtin:", StringComparison.Ordinal))
                {
                    int id; if (!Int32.TryParse(format.Substring(8), out id) || id < 0 || id >= 164) throw new InvalidDataException("不能保留未知数字格式：" + format);
                }
                int index; if (indexes.TryGetValue(format, out index)) return index;
                if (Formats.Count >= 4096) throw new InvalidDataException("不同数字格式超过4096种，请清理表格格式后重试。");
                CheckText(format); index = Formats.Count; Formats.Add(format); indexes.Add(format, index); return index;
            }
        }
        private static CellData OutputCell(CellData cell)
        {
            if (cell == null) cell = new CellData();
            if (cell.Formula && !cell.HasCachedValue) throw new InvalidDataException("含有无缓存的公式，请先在Excel中重新计算并保存文件。");
            CellData output = new CellData { Kind = cell.Kind, Raw = cell.Raw ?? "", Format = cell.Format ?? "" };
            CheckText(output.Raw);
            if (output.Kind == "Date")
            {
                DateTime value;
                string[] plainFormats = { "yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF" };
                if (!DateTime.TryParseExact(output.Raw, plainFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out value))
                    throw new InvalidDataException("日期单元格必须为不带时区的ISO日期；带Z或时区偏移的值请先在源文件明确转换为本地日期或文本。");
                if (value < new DateTime(1900, 1, 1)) throw new InvalidDataException("1900年以前的日期无法按目标Excel日期系统可靠显示，请先在源文件改为文本。");
                decimal days = (value.Ticks - new DateTime(1899, 12, 31).Ticks) / (decimal)TimeSpan.TicksPerDay;
                if (value >= new DateTime(1900, 3, 1)) days += 1;
                output.Kind = "Number"; output.Raw = days.ToString("G29", CultureInfo.InvariantCulture);
                if (String.IsNullOrEmpty(output.Format) || output.Format == "General") output.Format = "yyyy-mm-dd hh:mm:ss";
            }
            else if (output.Kind == "Number" && cell.Date1904 && DateFormatHasCalendar(output.Format))
            {
                string number, error, adjusted;
                if (!Normalizer.TryCanonicalNumber(output.Raw, out number, out error)) throw new InvalidDataException("无法转换1904日期系统：" + error);
                if (number.StartsWith("-", StringComparison.Ordinal)) throw new InvalidDataException("不支持负数1904日期序号，请先在源文件改为明确日期文本。");
                if (!Normalizer.TryAddNumbers(number, "1462", out adjusted, out error)) throw new InvalidDataException("无法转换1904日期系统：" + error);
                output.Raw = adjusted;
            }
            if (output.Kind == "Number")
            {
                string canonical, error;
                if (!Normalizer.TryCanonicalNumber(output.Raw, out canonical, out error)) throw new InvalidDataException("无法保存数值：" + error);
            }
            return output;
        }
        internal static bool DateFormatHasCalendar(string format)
        {
            // Classify numeric format sections independently: shifting the epoch must never change a plain number.
            List<string> sections = new List<string>(); StringBuilder section = new StringBuilder();
            bool quoted = false, escaped = false, condition = false;
            string source = format ?? "";
            for (int i = 0; i < source.Length; i++)
            {
                char c = Char.ToLowerInvariant(source[i]);
                if (escaped) { escaped = false; section.Append(' '); continue; }
                if (c == (char)92 || c == '_' || c == '*') { escaped = true; section.Append(' '); continue; }
                if (c == '"') { quoted = !quoted; section.Append(' '); continue; }
                if (quoted) { section.Append(' '); continue; }
                if (c == '[')
                {
                    int end = source.IndexOf(']', i + 1);
                    if (end < 0) throw new InvalidDataException("数字格式的方括号不完整，请先在源文件使用明确的日期或数字格式。");
                    string bracket = source.Substring(i + 1, end - i - 1).ToLowerInvariant();
                    if (bracket.IndexOf('<') >= 0 || bracket.IndexOf('>') >= 0 || bracket.IndexOf('=') >= 0) condition = true;
                    bool elapsed = bracket.Length > 0;
                    foreach (char part in bracket) if (part != 'h' && part != 'm' && part != 's') elapsed = false;
                    // Uppercase tokens retain elapsed-time identity: [m] is minutes, never calendar months.
                    if (elapsed) section.Append(Char.ToUpperInvariant(bracket[0])); else section.Append(' ');
                    i = end; continue;
                }
                if (c == ';') { sections.Add(section.ToString()); section.Length = 0; }
                else section.Append(c);
            }
            if (quoted || escaped) throw new InvalidDataException("数字格式的引号或转义不完整，请先修改源文件。");
            sections.Add(section.ToString());
            bool calendar = false, other = false;
            for (int i = 0; i < Math.Min(3, sections.Count); i++)
            {
                if (CalendarSection(sections[i])) calendar = true; else other = true;
            }
            if (calendar && (other || condition)) throw new InvalidDataException("同一数字格式包含日期与非日期区段或条件，无法安全转换日期系统，请先在源文件使用单一明确格式。");
            return calendar;
        }
        private static bool CalendarSection(string section)
        {
            string source = section.Replace("am/pm", "").Replace("a/p", "");
            List<char> tokens = new List<char>(); List<int> lengths = new List<int>();
            for (int i = 0; i < source.Length; i++)
            {
                char c = source[i]; if (c != 'y' && c != 'd' && c != 'm' && c != 'h' && c != 's' && c != 'H' && c != 'M' && c != 'S') continue;
                int end = i + 1; while (end < source.Length && source[end] == c) end++;
                tokens.Add(c); lengths.Add(end - i); i = end - 1;
            }
            bool calendar = false, elapsed = false;
            for (int i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] == 'H' || tokens[i] == 'M' || tokens[i] == 'S') elapsed = true;
                if (tokens[i] == 'y' || tokens[i] == 'd') calendar = true;
                if (tokens[i] == 'm' && (lengths[i] >= 3 || !((i > 0 && (tokens[i - 1] == 'h' || tokens[i - 1] == 'H')) || (i + 1 < tokens.Count && (tokens[i + 1] == 's' || tokens[i + 1] == 'S'))))) calendar = true;
            }
            if (calendar && elapsed) throw new InvalidDataException("同一数字格式同时包含日历日期和累计时间，无法安全转换日期系统，请先在源文件使用单一明确格式。");
            return calendar;
        }
        private static void SimpleWriteRow(XmlWriter writer, IList<CellData> source, int row, SimpleStyles styles, CancellationToken token)
        {
            writer.WriteStartElement("row", MainNs); string rowText = row.ToString(CultureInfo.InvariantCulture); writer.WriteAttributeString("r", rowText);
            for (int i = 0; i < source.Count; i++)
            {
                if ((i & 31) == 0) token.ThrowIfCancellationRequested(); CellData cell = OutputCell(source[i]);
                writer.WriteStartElement("c", MainNs); writer.WriteAttributeString("r", ColumnName(i) + rowText);
                writer.WriteAttributeString("s", styles.Index(cell.Kind == "Text" ? "@" : cell.Format).ToString(CultureInfo.InvariantCulture));
                if (cell.Kind == "Text")
                {
                    writer.WriteAttributeString("t", "inlineStr"); writer.WriteStartElement("is", MainNs); writer.WriteStartElement("t", MainNs); writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"); writer.WriteString(EncodeExcelText(cell.Raw)); writer.WriteEndElement(); writer.WriteEndElement();
                }
                else if (cell.Kind == "Number" || cell.Kind == "Boolean" || cell.Kind == "Error")
                {
                    writer.WriteAttributeString("t", cell.Kind == "Number" ? "n" : cell.Kind == "Boolean" ? "b" : "e");
                    writer.WriteElementString("v", MainNs, cell.Kind == "Boolean" ? (cell.Raw == "TRUE" || cell.Raw == "1" ? "1" : "0") : cell.Raw);
                }
                else if (cell.Kind != "Empty") throw new InvalidDataException("不支持导出此单元格类型：" + cell.Kind);
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }
        private static void SimpleMetadata(ZipArchive archive, SimpleStyles styles, CancellationToken token)
        {
            using (XmlWriter w = SimpleXml(archive, "xl/styles.xml"))
            {
                w.WriteStartElement("styleSheet", MainNs);
                int customCount = 0; for (int j = 2; j < styles.Formats.Count; j++) if (!styles.Formats[j].StartsWith("builtin:", StringComparison.Ordinal)) customCount++;
                w.WriteStartElement("numFmts", MainNs); w.WriteAttributeString("count", customCount.ToString(CultureInfo.InvariantCulture));
                for (int i = 2; i < styles.Formats.Count; i++)
                {
                    if (styles.Formats[i].StartsWith("builtin:", StringComparison.Ordinal)) continue;
                    w.WriteStartElement("numFmt", MainNs); w.WriteAttributeString("numFmtId", (164 + i).ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("formatCode", styles.Formats[i]); w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteStartElement("fonts", MainNs); w.WriteAttributeString("count", "1"); w.WriteStartElement("font", MainNs); w.WriteStartElement("sz", MainNs); w.WriteAttributeString("val", "11"); w.WriteEndElement(); w.WriteStartElement("name", MainNs); w.WriteAttributeString("val", "Calibri"); w.WriteEndElement(); w.WriteEndElement(); w.WriteEndElement();
                w.WriteStartElement("fills", MainNs); w.WriteAttributeString("count", "2"); foreach (string pattern in new[] { "none", "gray125" }) { w.WriteStartElement("fill", MainNs); w.WriteStartElement("patternFill", MainNs); w.WriteAttributeString("patternType", pattern); w.WriteEndElement(); w.WriteEndElement(); } w.WriteEndElement();
                w.WriteStartElement("borders", MainNs); w.WriteAttributeString("count", "1"); w.WriteStartElement("border", MainNs); w.WriteEndElement(); w.WriteEndElement();
                w.WriteStartElement("cellStyleXfs", MainNs); w.WriteAttributeString("count", "1"); w.WriteStartElement("xf", MainNs); w.WriteAttributeString("numFmtId", "0"); w.WriteAttributeString("fontId", "0"); w.WriteAttributeString("fillId", "0"); w.WriteAttributeString("borderId", "0"); w.WriteEndElement(); w.WriteEndElement();
                w.WriteStartElement("cellXfs", MainNs); w.WriteAttributeString("count", styles.Formats.Count.ToString(CultureInfo.InvariantCulture));
                for (int i = 0; i < styles.Formats.Count; i++)
                {
                    int id = i == 0 ? 0 : i == 1 ? 49 : styles.Formats[i].StartsWith("builtin:", StringComparison.Ordinal) ? Int32.Parse(styles.Formats[i].Substring(8), CultureInfo.InvariantCulture) : 164 + i;
                    w.WriteStartElement("xf", MainNs); w.WriteAttributeString("numFmtId", id.ToString(CultureInfo.InvariantCulture)); w.WriteAttributeString("fontId", "0"); w.WriteAttributeString("fillId", "0"); w.WriteAttributeString("borderId", "0"); w.WriteAttributeString("xfId", "0"); w.WriteAttributeString("applyNumberFormat", "1"); w.WriteEndElement();
                }
                w.WriteEndElement(); w.WriteStartElement("cellStyles", MainNs); w.WriteAttributeString("count", "1"); w.WriteStartElement("cellStyle", MainNs); w.WriteAttributeString("name", "Normal"); w.WriteAttributeString("xfId", "0"); w.WriteAttributeString("builtinId", "0"); w.WriteEndElement(); w.WriteEndElement(); w.WriteEndElement();
            }
            using (XmlWriter w = SimpleXml(archive, "xl/workbook.xml"))
            {
                w.WriteStartElement("workbook", MainNs); w.WriteStartElement("workbookPr", MainNs); w.WriteAttributeString("date1904", "0"); w.WriteEndElement(); w.WriteStartElement("sheets", MainNs); w.WriteStartElement("sheet", MainNs); w.WriteAttributeString("name", "结果"); w.WriteAttributeString("sheetId", "1"); w.WriteAttributeString("r", "id", RelNs, "rId1"); w.WriteEndElement(); w.WriteEndElement(); w.WriteEndElement();
            }
            using (XmlWriter w = SimpleXml(archive, "[Content_Types].xml"))
            {
                const string ns = "http://schemas.openxmlformats.org/package/2006/content-types";
                w.WriteStartElement("Types", ns); w.WriteStartElement("Default", ns); w.WriteAttributeString("Extension", "rels"); w.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml"); w.WriteEndElement(); w.WriteStartElement("Default", ns); w.WriteAttributeString("Extension", "xml"); w.WriteAttributeString("ContentType", "application/xml"); w.WriteEndElement();
                ContentType(w, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"); ContentType(w, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"); ContentType(w, "/xl/worksheets/sheet1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"); w.WriteEndElement();
            }
            using (XmlWriter w = SimpleXml(archive, "_rels/.rels")) { w.WriteStartElement("Relationships", "http://schemas.openxmlformats.org/package/2006/relationships"); PackageRelationship(w, "rId1", "officeDocument", "xl/workbook.xml"); w.WriteEndElement(); }
            using (XmlWriter w = SimpleXml(archive, "xl/_rels/workbook.xml.rels")) { w.WriteStartElement("Relationships", "http://schemas.openxmlformats.org/package/2006/relationships"); PackageRelationship(w, "rId1", "worksheet", "worksheets/sheet1.xml"); PackageRelationship(w, "rId2", "styles", "styles.xml"); w.WriteEndElement(); }
            token.ThrowIfCancellationRequested();
        }
        private static void ValidateSimpleExport(string path, IList<string> headers, string rowsPath, int count, CancellationToken token)
        {
            using (XlsxBook book = new XlsxBook(path, Int64.MaxValue, 257, null, token))
            using (IEnumerator<string[]> expected = DiskRows.Read(rowsPath).GetEnumerator())
            {
                if (book.Sheets.Count != 1) throw new InvalidDataException("结果校验失败：必须只有一张表。");
                int read = 0;
                foreach (RawRow row in book.Rows(book.Sheets[0], Int32.MaxValue, token))
                {
                    token.ThrowIfCancellationRequested(); read++;
                    if (row.Number != read || row.Width != headers.Count || row.Cells.Count != headers.Count) throw new InvalidDataException("结果行列校验失败。");
                    List<CellData> values;
                    if (read == 1) { values = new List<CellData>(); foreach (string h in headers) values.Add(new CellData { Kind = "Text", Raw = h ?? "" }); }
                    else { if (!expected.MoveNext()) throw new InvalidDataException("结果多出数据行。"); values = SimpleData.Decode(expected.Current); }
                    for (int i = 0; i < headers.Count; i++)
                    {
                        CellData wanted = OutputCell(values[i]), actual = row.Cells[i];
                        bool same = wanted.Kind == actual.Kind && wanted.Raw == actual.Raw;
                        if (!same && wanted.Kind == "Number" && actual.Kind == "Number") { string a, b, error; same = Normalizer.TryCanonicalNumber(wanted.Raw, out a, out error) && Normalizer.TryCanonicalNumber(actual.Raw, out b, out error) && a == b; }
                        if (!same || actual.Formula) throw new InvalidDataException("结果值校验失败：第" + read + "行" + ColumnName(i) + "列。");
                        if (wanted.Kind == "Number" && !String.Equals(String.IsNullOrEmpty(wanted.Format) ? "General" : wanted.Format, actual.Format, StringComparison.Ordinal)) throw new InvalidDataException("结果数字格式校验失败。");
                    }
                }
                if (read != count + 1 || expected.MoveNext()) throw new InvalidDataException("结果总行数校验失败。");
            }
        }
    }
}

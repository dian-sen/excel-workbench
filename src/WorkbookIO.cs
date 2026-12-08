using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using ExcelDataReader;

namespace ExcelWorkbench
{
    /// <summary>Bounded, forward-only workbook I/O. No Excel/COM automation or macro execution.</summary>
    public sealed partial class WorkbookIO : IWorkbookIO
    {
        private const int ExcelColumns = 16384;
        private const int ExcelRows = 1048576;
        private const int CellCharacters = 32767;
        private const long DefaultExpandedBytes = 1073741824L;
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string StrictNs = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string XlsWarning = "XLS只读取存储值，不计算公式；公式身份由标准BIFF5/8 FORMULA记录辅助识别，非标准扩展不保证识别。";
        private const string MergeWarning = "合并单元格只读取实际存储的单元格（通常为左上角）；不会向其他位置填充。";

        public WorkbookMetadata Inspect(string path, int headerRow, int previewRows, CancellationToken token)
        {
            try
            {
                if (headerRow < 1 || headerRow > ExcelRows) throw new ArgumentException("表头行号必须在1至1048576之间。");
                int preview = Math.Max(0, Math.Min(199, previewRows));
                BookKind kind = CheckSource(path, DefaultExpandedBytes, token);
                WorkbookMetadata result = new WorkbookMetadata { Path = path };
                result.Warnings.Add(MergeWarning);
                result.Warnings.Add("预览每张表最多保留表头及199条后续物理行；行数提示来自文件元数据，正式读取时重新校验。");
                if (kind == BookKind.Ooxml)
                {
                    using (XlsxBook book = new XlsxBook(path, DefaultExpandedBytes, ExcelColumns, null, token))
                    {
                        if (book.HasMacros) result.Warnings.Add("文件包含宏或宏相关部件；程序不会执行宏，导出为不含宏的XLSX。");
                        foreach (SheetPart sheet in book.Sheets)
                        {
                            token.ThrowIfCancellationRequested();
                            SheetMetadata meta = new SheetMetadata { Name = sheet.Name };
                            int width = 0;
                            List<CellData> header = null;
                            foreach (RawRow row in book.Rows(sheet, headerRow + preview, token))
                            {
                                if (row.Number < headerRow) continue;
                                width = Math.Max(width, row.Width);
                                if (row.Number == headerRow) header = Expand(row, row.Width);
                                else if (row.Number <= headerRow + preview) meta.Preview.Add(Expand(row, row.Width));
                            }
                            meta.RowHint = sheet.RowHint;
                            FinishPreview(meta, header, width);
                            result.Sheets.Add(meta);
                        }
                    }
                }
                else
                {
                    result.Warnings.Add(XlsWarning);
                    using (XlsBook book = new XlsBook(path, DefaultExpandedBytes, ExcelColumns, null, token))
                    {
                        do
                        {
                            token.ThrowIfCancellationRequested();
                            string name = book.Reader.Name;
                            BiffSheet flags = book.Index.Find(name);
                            if (flags == null) continue;
                            SheetMetadata meta = new SheetMetadata { Name = name, RowHint = book.Reader.RowCount };
                            List<CellData> header = null;
                            int width = 0;
                            while (book.Reader.Read())
                            {
                                token.ThrowIfCancellationRequested();
                                int number = book.Reader.Depth + 1;
                                if (number > headerRow + preview) break;
                                if (number < headerRow) continue;
                                RawRow row = ReadXlsRow(book, flags, number, ExcelColumns, token);
                                width = Math.Max(width, row.Width);
                                if (number == headerRow) header = Expand(row, row.Width);
                                else meta.Preview.Add(Expand(row, row.Width));
                            }
                            FinishPreview(meta, header, width);
                            result.Sheets.Add(meta);
                        } while (book.Reader.NextResult());
                    }
                }
                if (result.Sheets.Count == 0) throw new InvalidDataException("工作簿没有可读取的数据工作表。");
                return result;
            }
            catch (Exception ex) { throw Explain(ex, path); }
        }

        public IEnumerable<SourceRow> Read(InputSource input, JobConfig config, string workDirectory, CancellationToken token)
        {
            if (input == null || config == null) throw new ArgumentNullException(input == null ? "input" : "config");
            return GuardRows(input, config, workDirectory, token);
        }

        private IEnumerable<SourceRow> GuardRows(InputSource input, JobConfig config, string workDirectory, CancellationToken token)
        {
            IEnumerator<SourceRow> rows = null;
            try
            {
                ValidateConfig(config);
                rows = ReadCore(input, config, workDirectory, token).GetEnumerator();
                while (true)
                {
                    SourceRow current = null;
                    bool more;
                    try { token.ThrowIfCancellationRequested(); more = rows.MoveNext(); if (more) current = rows.Current; }
                    catch (Exception ex) { throw Explain(ex, input.Path); }
                    if (!more) break;
                    yield return current;
                }
            }
            finally { if (rows != null) rows.Dispose(); }
        }

        private IEnumerable<SourceRow> ReadCore(InputSource input, JobConfig config, string workDirectory, CancellationToken token)
        {
            BookKind kind = CheckSource(input.Path, config.MaxExpandedBytes, token);
            if (input.Sheets == null || input.Sheets.Count == 0) throw new ArgumentException("请至少选择一张工作表。");
            Dictionary<string, SheetInput> requested = new Dictionary<string, SheetInput>(StringComparer.Ordinal);
            foreach (SheetInput selection in input.Sheets)
            {
                if (selection == null || String.IsNullOrEmpty(selection.Name)) throw new ArgumentException("工作表配置缺少名称。");
                if (selection.HeaderRow < 1 || selection.HeaderRow > (kind == BookKind.Biff ? 65536 : ExcelRows)) throw new ArgumentException("工作表表头行号超出格式允许范围。");
                if (requested.ContainsKey(selection.Name)) throw new ArgumentException("重复选择了工作表：" + selection.Name);
                requested.Add(selection.Name, selection);
                foreach (ColumnSpec column in config.Columns)
                {
                    int index;
                    if (selection.Columns.TryGetValue(column.Name, out index) && (index < 0 || index >= config.MaxColumns)) throw new ArgumentException("列映射超出允许范围：" + column.Name);
                }
            }
            long count = 0;
            if (kind == BookKind.Ooxml)
            {
                using (XlsxBook book = new XlsxBook(input.Path, config.MaxExpandedBytes, config.MaxColumns, workDirectory, token))
                {
                    foreach (string name in requested.Keys) if (book.Find(name) == null) throw new InvalidDataException("找不到所选工作表：" + name);
                    foreach (SheetInput selected in input.Sheets)
                    {
                        SheetPart sheet = book.Find(selected.Name);
                        foreach (RawRow row in book.Rows(sheet, Int32.MaxValue, token))
                        {
                            token.ThrowIfCancellationRequested();
                            if (row.Number <= selected.HeaderRow || !row.HasValue) continue;
                            if (++count > config.MaxRowsPerRole) throw new InvalidDataException("此输入文件的数据行数超过MaxRowsPerRole限制。");
                            yield return MapRow(input.Path, selected, config, row);
                        }
                    }
                }
            }
            else
            {
                using (XlsBook book = new XlsBook(input.Path, config.MaxExpandedBytes, config.MaxColumns, workDirectory, token))
                {
                    foreach (string name in requested.Keys) if (book.Index.Find(name) == null) throw new InvalidDataException("找不到所选的BIFF数据工作表：" + name);
                    HashSet<string> found = new HashSet<string>(StringComparer.Ordinal);
                    do
                    {
                        token.ThrowIfCancellationRequested();
                        SheetInput selected;
                        if (!requested.TryGetValue(book.Reader.Name, out selected)) continue;
                        found.Add(selected.Name);
                        BiffSheet flags = book.Index.Find(selected.Name);
                        while (book.Reader.Read())
                        {
                            token.ThrowIfCancellationRequested();
                            int number = book.Reader.Depth + 1;
                            RawRow row = ReadXlsRow(book, flags, number, config.MaxColumns, token);
                            if (number <= selected.HeaderRow || !row.HasValue) continue;
                            if (++count > config.MaxRowsPerRole) throw new InvalidDataException("此输入文件的数据行数超过MaxRowsPerRole限制。");
                            yield return MapRow(input.Path, selected, config, row);
                        }
                    } while (book.Reader.NextResult());
                    if (found.Count != requested.Count) throw new InvalidDataException("部分所选XLS工作表未被读取器返回，已终止此文件。");
                }
            }
        }

        private static SourceRow MapRow(string path, SheetInput sheet, JobConfig config, RawRow raw)
        {
            SourceRow result = new SourceRow { File = path, Sheet = sheet.Name, RowNumber = raw.Number };
            foreach (ColumnSpec column in config.Columns)
            {
                int sourceColumn;
                CellData cell;
                if (sheet.Columns.TryGetValue(column.Name, out sourceColumn) && raw.Cells.TryGetValue(sourceColumn, out cell)) result.Cells.Add(cell);
                else result.Cells.Add(new CellData());
            }
            return result;
        }

        public void Export(string outputPath, IList<ExportTable> tables, JobConfig config, IProgress<WorkProgress> progress, CancellationToken token)
        {
            string temporary = null;
            try
            {
                if (config == null) throw new ArgumentNullException("config");
                ValidateConfig(config);
                token.ThrowIfCancellationRequested();
                if (!String.Equals(Path.GetExtension(outputPath), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("导出文件扩展名必须为.xlsx。");
                string destination = Path.GetFullPath(outputPath);
                string directory = Path.GetDirectoryName(destination);
                if (!Directory.Exists(directory)) throw new DirectoryNotFoundException("输出目录不存在：" + directory);
                foreach (InputSource source in config.Inputs) if (SamePath(source.Path, destination)) throw new IOException("输出路径不能覆盖输入源文件。");
                if (tables == null || tables.Count == 0) throw new ArgumentException("没有可导出的结果表。");
                foreach (ExportTable table in tables)
                {
                    if (table == null || table.Headers == null || table.Headers.Count == 0) throw new ArgumentException("每张导出表至少需要一列表头。");
                    if (table.Headers.Count > ExcelColumns) throw new InvalidDataException("导出表列数超过Excel格式上限16384。");
                    if (SamePath(table.RowsPath, destination)) throw new IOException("输出路径不能覆盖中间行文件。");
                    if (!File.Exists(table.RowsPath)) throw new FileNotFoundException("找不到导出用的磁盘行文件。", table.RowsPath);
                    foreach (string header in table.Headers) CheckText(header ?? "");
                }
                temporary = Path.Combine(directory, "." + Path.GetFileName(destination) + "." + Guid.NewGuid().ToString("N") + ".tmp.xlsx");
                List<WrittenSheet> expected = new List<WrittenSheet>();
                HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                long total = 0;
                using (FileStream file = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                {
                    // System.IO.Packaging spills large parts into account-scoped IsolatedStorage.
                    // Direct ZIP entries keep worksheet bytes streaming to this destination file.
                    ZipArchive archive = null;
                    try
                    {
                        archive = new ZipArchive(file, ZipArchiveMode.Create, true);
                        foreach (ExportTable table in tables)
                        {
                            int segment = 1;
                            SheetSink sink = null;
                            try
                            {
                                sink = OpenSheet(archive, table, segment, expected, usedNames, token);
                                foreach (string[] values in DiskRows.Read(table.RowsPath))
                                {
                                    token.ThrowIfCancellationRequested();
                                    if (values == null) throw new InvalidDataException("磁盘行文件包含空记录。");
                                    if (values.Length > table.Headers.Count) throw new InvalidDataException("磁盘行记录的列数多于表头，已停止导出以免丢失数据。");
                                    if (sink.Record.Rows == ExcelRows)
                                    {
                                        sink.Dispose(); sink = null;
                                        sink = OpenSheet(archive, table, ++segment, expected, usedNames, token);
                                    }
                                    WriteStringRow(sink.Writer, values, table.Headers.Count, ++sink.Record.Rows, token);
                                    total++;
                                    if (total % 1000 == 0) Report(progress, "导出", total, "正在写入字符串单元格", token);
                                }
                            }
                            catch { if (sink != null) { sink.Abort(); sink = null; } throw; }
                            finally { if (sink != null) sink.Dispose(); }
                        }
                        WritePackageMetadata(archive, expected, token);
                    }
                    catch { DisposeAfterFailure(archive); archive = null; throw; }
                    finally { if (archive != null) archive.Dispose(); }
                }
                Report(progress, "导出校验", total, "正在重新打开并核对工作表名称、行列数及文本类型", token);
                // The output is generated here, and can be larger than an individual input budget.
                ValidateExport(temporary, expected, Int64.MaxValue, token);
                token.ThrowIfCancellationRequested();
                if (File.Exists(destination)) File.Replace(temporary, destination, null, true);
                else File.Move(temporary, destination);
                temporary = null;
                Report(progress, "导出完成", total, "已原子提交XLSX文件", CancellationToken.None);
            }
            catch (Exception ex) { throw Explain(ex, outputPath, true); }
            finally { if (temporary != null) TryDelete(temporary); }
        }

        private static void WritePackageMetadata(ZipArchive archive, List<WrittenSheet> sheets, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            using (Stream stream = archive.CreateEntry("xl/styles.xml", CompressionLevel.Optimal).Open())
            using (OpenXmlWriter writer = OpenXmlWriter.Create(stream)) writer.WriteElement(TextStyles());
            using (Stream stream = archive.CreateEntry("xl/workbook.xml", CompressionLevel.Optimal).Open())
            using (OpenXmlWriter writer = OpenXmlWriter.Create(stream))
            {
                writer.WriteStartElement(new Workbook());
                writer.WriteStartElement(new Sheets());
                for (int i = 0; i < sheets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    writer.WriteElement(new Sheet { Id = "rId" + (i + 1).ToString(CultureInfo.InvariantCulture), SheetId = (uint)(i + 1), Name = sheets[i].Name });
                }
                writer.WriteEndElement(); writer.WriteEndElement();
            }
            const string contentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
            using (XmlWriter writer = PackageXml(archive, "[Content_Types].xml"))
            {
                writer.WriteStartElement("Types", contentTypes);
                writer.WriteStartElement("Default", contentTypes); writer.WriteAttributeString("Extension", "rels");
                writer.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml"); writer.WriteEndElement();
                writer.WriteStartElement("Default", contentTypes); writer.WriteAttributeString("Extension", "xml");
                writer.WriteAttributeString("ContentType", "application/xml"); writer.WriteEndElement();
                ContentType(writer, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
                ContentType(writer, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
                for (int i = 0; i < sheets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    ContentType(writer, "/xl/worksheets/sheet" + (i + 1).ToString(CultureInfo.InvariantCulture) + ".xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
                }
                writer.WriteEndElement();
            }
            const string packageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";
            using (XmlWriter writer = PackageXml(archive, "_rels/.rels"))
            {
                writer.WriteStartElement("Relationships", packageRelations);
                PackageRelationship(writer, "rId1", "officeDocument", "xl/workbook.xml"); writer.WriteEndElement();
            }
            using (XmlWriter writer = PackageXml(archive, "xl/_rels/workbook.xml.rels"))
            {
                writer.WriteStartElement("Relationships", packageRelations);
                PackageRelationship(writer, "rIdStyles", "styles", "styles.xml");
                for (int i = 0; i < sheets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    string id = (i + 1).ToString(CultureInfo.InvariantCulture);
                    PackageRelationship(writer, "rId" + id, "worksheet", "worksheets/sheet" + id + ".xml");
                }
                writer.WriteEndElement();
            }
        }

        private static XmlWriter PackageXml(ZipArchive archive, string path)
        {
            Stream stream = archive.CreateEntry(path, CompressionLevel.Optimal).Open();
            try { return XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = true }); }
            catch { DisposeAfterFailure(stream); throw; }
        }

        private static void ContentType(XmlWriter writer, string path, string type)
        {
            writer.WriteStartElement("Override", "http://schemas.openxmlformats.org/package/2006/content-types");
            writer.WriteAttributeString("PartName", path); writer.WriteAttributeString("ContentType", type); writer.WriteEndElement();
        }

        private static void PackageRelationship(XmlWriter writer, string id, string type, string target)
        {
            writer.WriteStartElement("Relationship", "http://schemas.openxmlformats.org/package/2006/relationships");
            writer.WriteAttributeString("Id", id); writer.WriteAttributeString("Type", RelNs + "/" + type);
            writer.WriteAttributeString("Target", target); writer.WriteEndElement();
        }

        private static Stylesheet TextStyles()
        {
            return new Stylesheet(
                new Fonts(new Font()) { Count = 1U },
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
                new Borders(new Border()) { Count = 1U },
                new CellStyleFormats(new CellFormat()) { Count = 1U },
                new CellFormats(new CellFormat { NumberFormatId = 49U, ApplyNumberFormat = true }) { Count = 1U },
                new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U }) { Count = 1U });
        }

        private static SheetSink OpenSheet(ZipArchive archive, ExportTable table, int segment, List<WrittenSheet> expected, HashSet<string> usedNames, CancellationToken token)
        {
            if (expected.Count >= 65535) throw new InvalidDataException("导出工作表数量超过安全上限65535。");
            token.ThrowIfCancellationRequested();
            string baseName = String.IsNullOrWhiteSpace(table.Name) ? "结果" : table.Name;
            if (segment > 1) baseName += "_" + segment.ToString(CultureInfo.InvariantCulture);
            string name = SheetName(baseName, usedNames);
            WrittenSheet record = new WrittenSheet { Name = name, Rows = 1, Columns = table.Headers.Count };
            Stream stream = archive.CreateEntry("xl/worksheets/sheet" + (expected.Count + 1).ToString(CultureInfo.InvariantCulture) + ".xml", CompressionLevel.Optimal).Open();
            OpenXmlWriter writer = null;
            try
            {
                writer = OpenXmlWriter.Create(stream);
                writer.WriteStartElement(new Worksheet());
                writer.WriteStartElement(new SheetData());
                WriteStringRow(writer, table.Headers.ToArray(), table.Headers.Count, 1, token);
                expected.Add(record);
                return new SheetSink { Writer = writer, Stream = stream, Record = record };
            }
            catch { DisposeAfterFailure(writer); DisposeAfterFailure(stream); throw; }
        }

        private static void WriteStringRow(OpenXmlWriter writer, string[] values, int columns, int number, CancellationToken token)
        {
            writer.WriteStartElement(new Row { RowIndex = (uint)number });
            for (int i = 0; i < columns; i++)
            {
                if ((i & 31) == 0) token.ThrowIfCancellationRequested();
                string text = i < values.Length ? values[i] ?? "" : "";
                CheckText(text);
                writer.WriteStartElement(new Cell { CellReference = ColumnName(i) + number.ToString(CultureInfo.InvariantCulture), DataType = CellValues.InlineString, StyleIndex = 0U });
                writer.WriteElement(new InlineString(new Text(EncodeExcelText(text)) { Space = SpaceProcessingModeValues.Preserve }));
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
        }

        private static void ValidateExport(string path, List<WrittenSheet> expected, long maxBytes, CancellationToken token)
        {
            using (XlsxBook book = new XlsxBook(path, maxBytes, ExcelColumns, null, token))
            {
                if (book.Sheets.Count != expected.Count) throw new InvalidDataException("导出校验失败：工作表数量不一致。");
                for (int i = 0; i < expected.Count; i++)
                {
                    WrittenSheet written = expected[i];
                    if (!String.Equals(book.Sheets[i].Name, written.Name, StringComparison.Ordinal)) throw new InvalidDataException("导出校验失败：工作表名称不一致。");
                    int rows = 0;
                    foreach (RawRow row in book.Rows(book.Sheets[i], Int32.MaxValue, token))
                    {
                        token.ThrowIfCancellationRequested();
                        rows++;
                        if (row.Number != rows || row.Width != written.Columns || row.Cells.Count != written.Columns) throw new InvalidDataException("导出校验失败：单元格坐标或列数不一致。");
                        foreach (CellData cell in row.Cells.Values) if (cell.Kind != "Text" || cell.Formula) throw new InvalidDataException("导出校验失败：发现非文本单元格。");
                    }
                    if (rows != written.Rows) throw new InvalidDataException("导出校验失败：数据行数不一致。");
                }
            }
        }

        private sealed class WrittenSheet { public string Name; public int Rows; public int Columns; }
        private sealed class SheetSink : IDisposable
        {
            public OpenXmlWriter Writer;
            public Stream Stream;
            public WrittenSheet Record;
            public void Abort()
            {
                OpenXmlWriter writer = Writer; Stream stream = Stream; Writer = null; Stream = null;
                DisposeAfterFailure(writer); DisposeAfterFailure(stream);
            }
            public void Dispose()
            {
                OpenXmlWriter writer = Writer; Stream stream = Stream; Writer = null; Stream = null;
                try
                {
                    if (writer != null) { writer.WriteEndElement(); writer.WriteEndElement(); writer.Dispose(); }
                    if (stream != null) stream.Dispose();
                }
                catch { DisposeAfterFailure(writer); DisposeAfterFailure(stream); throw; }
            }
        }

        private sealed class RawRow
        {
            public int Number;
            public int Width;
            public bool HasValue;
            public readonly Dictionary<int, CellData> Cells = new Dictionary<int, CellData>();
            public void Add(int column, CellData cell)
            {
                if (Cells.ContainsKey(column)) throw new InvalidDataException("同一行包含重复单元格坐标。");
                Cells.Add(column, cell);
                Width = Math.Max(Width, column + 1);
                if (cell.Formula || cell.Kind == "Error" || !String.IsNullOrEmpty(cell.Raw)) HasValue = true;
            }
        }
        private sealed class SheetPart { public string Name; public string Path; public int RowHint; }
        private sealed class Relationship { public string Target; public string Type; public bool External; }

        private sealed class XlsxBook : IDisposable
        {
            private FileStream source;
            private ZipArchive archive;
            private Dictionary<string, ZipArchiveEntry> entries;
            private SharedStrings strings;
            private readonly List<string> styles = new List<string>();
            private readonly long maxBytes;
            private readonly int maxColumns;
            private readonly CancellationToken token;
            public readonly List<SheetPart> Sheets = new List<SheetPart>();
            public bool Date1904;
            public bool HasMacros;

            public XlsxBook(string path, long limit, int columns, string workDirectory, CancellationToken cancellation)
            {
                maxBytes = limit; maxColumns = columns; token = cancellation;
                try
                {
                    source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                    archive = new ZipArchive(source, ZipArchiveMode.Read, false);
                    entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.Ordinal);
                    long expanded = 0;
                    if (archive.Entries.Count > 100000) throw new InvalidDataException("ZIP部件数超过安全上限。");
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        token.ThrowIfCancellationRequested();
                        string name = SafePartName(entry.FullName);
                        if (entries.ContainsKey(name)) throw new InvalidDataException("ZIP包含重复部件名称。");
                        if (entry.Length < 0 || expanded > maxBytes - entry.Length) throw new InvalidDataException("工作簿展开大小超过MaxExpandedBytes限制。");
                        expanded += entry.Length;
                        entries.Add(name, entry);
                        if (name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)) HasMacros = true;
                    }
                    Dictionary<string, Relationship> root = Relationships("_rels/.rels", "");
                    string workbookPath = null;
                    foreach (Relationship relation in root.Values)
                    {
                        if (relation.Type.EndsWith("/officeDocument", StringComparison.Ordinal))
                        {
                            if (relation.External || workbookPath != null) throw new InvalidDataException("工作簿主部件关系无效。");
                            workbookPath = relation.Target;
                        }
                    }
                    if (workbookPath == null) throw new InvalidDataException("ZIP不是有效的Excel OOXML工作簿。");
                    string relPath = PartRelationships(workbookPath);
                    Dictionary<string, Relationship> relations = Relationships(relPath, workbookPath);
                    using (XmlReader reader = Reader(workbookPath))
                    {
                        while (reader.Read())
                        {
                            token.ThrowIfCancellationRequested();
                            if (reader.NodeType != XmlNodeType.Element || !SpreadsheetNamespace(reader.NamespaceURI)) continue;
                            if (reader.LocalName == "workbookPr") Date1904 = XmlBool(reader.GetAttribute("date1904"));
                            if (reader.LocalName != "sheet") continue;
                            string name = reader.GetAttribute("name");
                            if (String.IsNullOrEmpty(name) || name.Length > 31 || Find(name) != null) throw new InvalidDataException("工作簿包含无效或重复工作表名称。");
                            string id = reader.GetAttribute("id", RelNs) ?? reader.GetAttribute("id", "http://purl.oclc.org/ooxml/officeDocument/relationships");
                            Relationship relation;
                            if (id == null || !relations.TryGetValue(id, out relation) || relation.External) throw new InvalidDataException("工作表关系缺失或指向外部文件。");
                            if (relation.Type.EndsWith("/worksheet", StringComparison.Ordinal)) Sheets.Add(new SheetPart { Name = name, Path = relation.Target });
                        }
                    }
                    foreach (Relationship relation in relations.Values)
                    {
                        if (relation.External) continue;
                        if (relation.Type.EndsWith("/styles", StringComparison.Ordinal)) ReadStyles(relation.Target);
                        if (relation.Type.EndsWith("/sharedStrings", StringComparison.Ordinal))
                        {
                            if (strings != null) throw new InvalidDataException("工作簿包含多个共享字符串部件。");
                            strings = new SharedStrings(workDirectory, maxBytes);
                            using (XmlReader reader = Reader(relation.Target))
                            {
                                while (reader.Read())
                                {
                                    token.ThrowIfCancellationRequested();
                                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si" && SpreadsheetNamespace(reader.NamespaceURI)) strings.Append(RichText(reader, token));
                                }
                            }
                            strings.Finish();
                        }
                    }
                    if (styles.Count == 0) styles.Add("General");
                }
                catch { DisposeAfterFailure(this); throw; }
            }

            public SheetPart Find(string name) { foreach (SheetPart sheet in Sheets) if (String.Equals(sheet.Name, name, StringComparison.Ordinal)) return sheet; return null; }

            private Dictionary<string, Relationship> Relationships(string path, string owner)
            {
                Dictionary<string, Relationship> result = new Dictionary<string, Relationship>(StringComparer.Ordinal);
                using (XmlReader reader = Reader(path))
                {
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") continue;
                        string id = reader.GetAttribute("Id");
                        string target = reader.GetAttribute("Target");
                        string type = reader.GetAttribute("Type");
                        bool external = String.Equals(reader.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                        if (String.IsNullOrEmpty(id) || String.IsNullOrEmpty(target) || String.IsNullOrEmpty(type) || result.ContainsKey(id)) throw new InvalidDataException("OOXML关系内容无效。");
                        result.Add(id, new Relationship { Target = external ? target : ResolvePart(owner, target), Type = type, External = external });
                    }
                }
                return result;
            }

            private void ReadStyles(string path)
            {
                Dictionary<int, string> custom = new Dictionary<int, string>();
                using (XmlReader reader = Reader(path))
                {
                    int cellFormatsDepth = -1;
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested();
                        if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "cellXfs") cellFormatsDepth = -1;
                        if (reader.NodeType != XmlNodeType.Element || !SpreadsheetNamespace(reader.NamespaceURI)) continue;
                        if (reader.LocalName == "numFmt")
                        {
                            int id = ParseInt(reader.GetAttribute("numFmtId"), 0, Int32.MaxValue, "数字格式编号");
                            string code = reader.GetAttribute("formatCode") ?? "";
                            if (code.Length > CellCharacters || custom.Count >= 65536) throw new InvalidDataException("数字格式表超出安全限制。");
                            if (custom.ContainsKey(id)) throw new InvalidDataException("数字格式编号重复。");
                            custom.Add(id, code);
                        }
                        else if (reader.LocalName == "cellXfs") cellFormatsDepth = reader.Depth;
                        else if (reader.LocalName == "xf" && cellFormatsDepth >= 0 && reader.Depth == cellFormatsDepth + 1)
                        {
                            if (styles.Count >= 65536) throw new InvalidDataException("单元格样式数超过安全上限65536。");
                            int id = ParseInt(reader.GetAttribute("numFmtId") ?? "0", 0, Int32.MaxValue, "数字格式编号");
                            string code;
                            styles.Add(custom.TryGetValue(id, out code) ? code : BuiltInFormat(id));
                        }
                    }
                }
            }

            private XmlReader Reader(string path)
            {
                ZipArchiveEntry entry;
                if (!entries.TryGetValue(path, out entry)) throw new InvalidDataException("OOXML部件不存在：" + path);
                Stream stream = new CheckedStream(entry.Open(), Math.Min(entry.Length, maxBytes), token);
                try { return XmlReader.Create(stream, XmlSettings(maxBytes)); }
                catch { stream.Dispose(); throw; }
            }

            public IEnumerable<RawRow> Rows(SheetPart sheet, int stopAfter, CancellationToken cancellation)
            {
                using (XmlReader reader = Reader(sheet.Path))
                {
                    int previousRow = 0;
                    while (reader.Read())
                    {
                        cancellation.ThrowIfCancellationRequested();
                        if (reader.NodeType != XmlNodeType.Element || !SpreadsheetNamespace(reader.NamespaceURI)) continue;
                        if (reader.LocalName == "dimension")
                        {
                            string dimension = reader.GetAttribute("ref");
                            if (!String.IsNullOrEmpty(dimension)) sheet.RowHint = DimensionLastRow(dimension);
                        }
                        if (reader.LocalName != "row") continue;
                        int number = reader.GetAttribute("r") == null ? previousRow + 1 : ParseInt(reader.GetAttribute("r"), 1, ExcelRows, "行坐标");
                        if (number <= previousRow) throw new InvalidDataException("工作表行坐标重复或未按升序排列。");
                        previousRow = number;
                        if (number > stopAfter) yield break;
                        RawRow row = new RawRow { Number = number };
                        using (XmlReader cells = reader.ReadSubtree())
                        {
                            int nextColumn = 0;
                            while (cells.Read())
                            {
                                cancellation.ThrowIfCancellationRequested();
                                if (cells.NodeType != XmlNodeType.Element || cells.LocalName != "c" || !SpreadsheetNamespace(cells.NamespaceURI)) continue;
                                string reference = cells.GetAttribute("r");
                                int column = nextColumn;
                                if (reference != null)
                                {
                                    int cellRow;
                                    ParseReference(reference, out column, out cellRow);
                                    if (cellRow != number) throw new InvalidDataException("单元格坐标与所在行不一致。");
                                }
                                if (column < nextColumn) throw new InvalidDataException("单元格坐标重复或未按升序排列。");
                                if (column >= maxColumns || column >= ExcelColumns) throw new InvalidDataException("工作表实际单元格列号超过MaxColumns限制。");
                                nextColumn = column + 1;
                                row.Add(column, Cell(cells, cancellation));
                            }
                        }
                        yield return row;
                    }
                }
            }

            private CellData Cell(XmlReader parent, CancellationToken cancellation)
            {
                string type = parent.GetAttribute("t") ?? "n";
                int style = ParseInt(parent.GetAttribute("s") ?? "0", 0, 65535, "样式索引");
                if (style >= styles.Count) throw new InvalidDataException("单元格样式索引不存在。");
                CellData result = new CellData { Date1904 = Date1904, Format = styles[style] };
                string value = "";
                string inline = null;
                bool hasValue = false;
                using (XmlReader reader = parent.ReadSubtree())
                {
                    while (reader.Read())
                    {
                        cancellation.ThrowIfCancellationRequested();
                        if (reader.NodeType != XmlNodeType.Element || !SpreadsheetNamespace(reader.NamespaceURI)) continue;
                        if (reader.LocalName == "f") { result.Formula = true; LimitedText(reader, cancellation); }
                        else if (reader.LocalName == "v")
                        {
                            if (hasValue) throw new InvalidDataException("单元格包含多个缓存值。");
                            value = LimitedText(reader, cancellation); hasValue = true;
                        }
                        else if (reader.LocalName == "is") inline = RichText(reader, cancellation);
                    }
                }
                result.HasCachedValue = result.Formula && hasValue && (value.Length > 0 || type == "str");
                if (result.Formula && !result.HasCachedValue) result.Warning = "公式没有可用缓存值；程序不会计算公式。";
                if (type == "inlineStr") { result.Kind = "Text"; result.Raw = inline ?? ""; }
                else if (type == "s")
                {
                    if (!hasValue || strings == null) throw new InvalidDataException("共享字符串索引没有对应的字符串表。");
                    result.Kind = "Text";
                    result.Raw = strings.Get(ParseInt(value, 0, Int32.MaxValue, "共享字符串索引"));
                }
                else if (type == "str") { result.Kind = "Text"; result.Raw = DecodeExcelText(value); }
                else if (type == "e") { result.Kind = "Error"; result.Raw = value.Length == 0 ? "#ERROR!" : value; }
                else if (type == "b")
                {
                    if (!hasValue || value.Length == 0) return result;
                    if (value != "0" && value != "1") throw new InvalidDataException("布尔单元格只能包含0或1。");
                    result.Kind = "Boolean"; result.Raw = value == "1" ? "TRUE" : "FALSE";
                }
                else if (type == "d")
                {
                    if (!hasValue || value.Length == 0) return result;
                    DateTime date;
                    if (!System.DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out date)) throw new InvalidDataException("ISO日期单元格内容无效。");
                    result.Kind = "Date"; result.Raw = value;
                }
                else if (type == "n")
                {
                    if (!hasValue || value.Length == 0) return result;
                    double number;
                    if (!Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number) || Double.IsInfinity(number) || Double.IsNaN(number)) throw new InvalidDataException("数字单元格的XML字面值无效。");
                    result.Kind = "Number"; result.Raw = value;
                }
                else throw new NotSupportedException("不支持的OOXML单元格类型：" + type);
                CheckText(result.Raw);
                return result;
            }

            public void Dispose()
            {
                if (strings != null) { strings.Dispose(); strings = null; }
                if (archive != null) { archive.Dispose(); archive = null; source = null; }
                if (source != null) { source.Dispose(); source = null; }
            }
        }

        private sealed class SharedStrings : IDisposable
        {
            private readonly TempFiles temporary;
            private FileStream data;
            private FileStream offsets;
            private BinaryWriter dataWriter;
            private BinaryWriter offsetWriter;
            private BinaryReader dataReader;
            private BinaryReader offsetReader;
            private readonly long maxBytes;
            private int count;
            private readonly Dictionary<int, string> cache = new Dictionary<int, string>();
            private readonly Queue<int> cacheOrder = new Queue<int>();
            private int cacheCharacters;
            public SharedStrings(string directory, long limit)
            {
                maxBytes = limit;
                temporary = new TempFiles(directory);
                try
                {
                    data = new FileStream(temporary.NewPath("strings.bin"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                    offsets = new FileStream(temporary.NewPath("offsets.bin"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                    dataWriter = new BinaryWriter(data, Encoding.UTF8, true);
                    offsetWriter = new BinaryWriter(offsets, Encoding.UTF8, true);
                }
                catch (Exception ex) { DisposeAfterFailure(this); throw AppTemp.ExplainWriteFailure(ex, temporary.DirectoryPath); }
            }
            public void Append(string value)
            {
                if (count == Int32.MaxValue) throw new InvalidDataException("共享字符串数量超过安全限制。");
                byte[] bytes = Encoding.UTF8.GetBytes(value);
                long dataPosition, offsetPosition;
                try { dataPosition = data.Position; offsetPosition = offsets.Position; }
                catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, temporary.DirectoryPath); }
                if (dataPosition + offsetPosition + bytes.Length + 12 > maxBytes) throw new InvalidDataException("共享字符串磁盘索引超过MaxExpandedBytes限制。");
                try
                {
                    offsetWriter.Write(dataPosition);
                    dataWriter.Write(bytes.Length); dataWriter.Write(bytes);
                }
                catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, temporary.DirectoryPath); }
                count++;
            }
            public void Finish()
            {
                try { dataWriter.Flush(); offsetWriter.Flush(); }
                catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, temporary.DirectoryPath); }
                dataReader = new BinaryReader(data, Encoding.UTF8, true);
                offsetReader = new BinaryReader(offsets, Encoding.UTF8, true);
            }
            public string Get(int index)
            {
                if (index < 0 || index >= count) throw new InvalidDataException("共享字符串索引越界。");
                string value;
                if (cache.TryGetValue(index, out value)) return value;
                try
                {
                    offsets.Position = (long)index * 8;
                    data.Position = offsetReader.ReadInt64();
                    int size = dataReader.ReadInt32();
                    if (size < 0 || size > CellCharacters * 3) throw new InvalidDataException("共享字符串磁盘记录损坏。");
                    byte[] bytes = dataReader.ReadBytes(size);
                    if (bytes.Length != size) throw new EndOfStreamException("共享字符串磁盘记录不完整。");
                    value = new UTF8Encoding(false, true).GetString(bytes);
                }
                catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, temporary.DirectoryPath); }
                while (cacheOrder.Count > 0 && (cache.Count >= 64 || cacheCharacters + value.Length > 262144))
                {
                    int old = cacheOrder.Dequeue(); cacheCharacters -= cache[old].Length; cache.Remove(old);
                }
                cache.Add(index, value); cacheOrder.Enqueue(index); cacheCharacters += value.Length;
                return value;
            }
            public void Dispose()
            {
                // Writers were explicitly flushed in Finish. Cleanup must not replace a source,
                // cancellation or earlier cache exception with a second disposal failure.
                DisposeAfterFailure(dataWriter); dataWriter = null;
                DisposeAfterFailure(offsetWriter); offsetWriter = null;
                DisposeAfterFailure(dataReader); dataReader = null;
                DisposeAfterFailure(offsetReader); offsetReader = null;
                DisposeAfterFailure(data); data = null;
                DisposeAfterFailure(offsets); offsets = null;
                DisposeAfterFailure(temporary);
            }
        }

        private enum BookKind { Ooxml, Biff }
        private static BookKind CheckSource(string path, long limit, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (String.IsNullOrWhiteSpace(path)) throw new ArgumentException("输入文件路径为空。");
            string extension = Path.GetExtension(path);
            bool xml = String.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase) || String.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
            bool xls = String.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase);
            if (!xml && !xls) throw new NotSupportedException("仅支持.xlsx、.xlsm和.xls文件，暂不支持CSV、XLSB或其他格式。");
            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (stream.Length > limit) throw new InvalidDataException("输入文件大小超过MaxExpandedBytes限制。");
                byte[] signature = new byte[8];
                int length = stream.Read(signature, 0, signature.Length);
                bool ole = length == 8 && signature[0] == 0xd0 && signature[1] == 0xcf && signature[2] == 0x11 && signature[3] == 0xe0 && signature[4] == 0xa1 && signature[5] == 0xb1 && signature[6] == 0x1a && signature[7] == 0xe1;
                bool zip = length >= 4 && signature[0] == 0x50 && signature[1] == 0x4b && signature[2] == 3 && signature[3] == 4;
                if (xml && ole) throw new NotSupportedException("扩展名为OOXML但文件是OLE容器：可能已加密或扩展名与格式不符；请在Excel中另存为未加密工作簿。");
                if (xml && !zip || xls && !ole) throw new InvalidDataException("文件签名与扩展名不符，或文件已损坏；禁止仅修改扩展名后导入。");
                return xml ? BookKind.Ooxml : BookKind.Biff;
            }
        }

        private static void ValidateConfig(JobConfig config)
        {
            if (config.MaxExpandedBytes < 1 || config.MaxRowsPerRole < 1 || config.MaxColumns < 1 || config.MaxColumns > ExcelColumns) throw new ArgumentException("读取限制无效：MaxExpandedBytes、MaxRowsPerRole必须为正数，MaxColumns必须在1至16384之间。");
            if (config.Columns == null || config.Columns.Count > config.MaxColumns) throw new ArgumentException("目标列数超出MaxColumns限制。");
            HashSet<string> names = new HashSet<string>(StringComparer.Ordinal);
            foreach (ColumnSpec column in config.Columns) if (column == null || String.IsNullOrEmpty(column.Name) || !names.Add(column.Name)) throw new ArgumentException("目标列名为空或重复。");
        }
        private static bool SpreadsheetNamespace(string value) { return value == MainNs || value == StrictNs; }
        private static bool XmlBool(string value) { return value == "1" || String.Equals(value, "true", StringComparison.OrdinalIgnoreCase); }
        private static XmlReaderSettings XmlSettings(long limit)
        {
            return new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true, CloseInput = true, MaxCharactersInDocument = limit, MaxCharactersFromEntities = 0 };
        }
        private static int ParseInt(string text, int min, int max, string description)
        {
            int value;
            if (!Int32.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out value) || value < min || value > max) throw new InvalidDataException(description + "无效或超出允许范围。");
            return value;
        }
        private static void ParseReference(string reference, out int column, out int row)
        {
            int i = 0; column = 0;
            while (i < reference.Length && reference[i] >= 'A' && reference[i] <= 'Z')
            {
                column = checked(column * 26 + reference[i] - 'A' + 1); i++;
                if (column > ExcelColumns) throw new InvalidDataException("单元格列坐标超过Excel上限。");
            }
            if (i == 0 || i == reference.Length) throw new InvalidDataException("单元格坐标无效。");
            row = ParseInt(reference.Substring(i), 1, ExcelRows, "单元格行坐标"); column--;
        }
        private static int DimensionLastRow(string dimension)
        {
            string last = dimension.Substring(dimension.LastIndexOf(':') + 1);
            int column, row; ParseReference(last, out column, out row); return row;
        }
        private static string ColumnName(int index)
        {
            string result = ""; int value = index + 1;
            while (value > 0) { value--; result = (char)('A' + value % 26) + result; value /= 26; }
            return result;
        }
        private static string SafePartName(string name)
        {
            if (String.IsNullOrEmpty(name) || name[0] == '/' || name.IndexOf('\\') >= 0 || name.IndexOf(':') >= 0 || name.IndexOf('\0') >= 0) throw new InvalidDataException("ZIP包含非法部件路径。");
            string[] pieces = name.Split('/');
            foreach (string piece in pieces) if (piece == ".." || piece == ".") throw new InvalidDataException("ZIP包含目录穿越路径。");
            return name;
        }
        private static string ResolvePart(string owner, string target)
        {
            if (target.IndexOf('\\') >= 0 || target.IndexOf('?') >= 0 || target.IndexOf('#') >= 0 || target.IndexOf(':') >= 0) throw new InvalidDataException("OOXML内部关系路径无效。");
            string combined = target.StartsWith("/", StringComparison.Ordinal) ? target.Substring(1) : (owner.LastIndexOf('/') >= 0 ? owner.Substring(0, owner.LastIndexOf('/') + 1) : "") + target;
            List<string> pieces = new List<string>();
            foreach (string encoded in combined.Split('/'))
            {
                string piece = Uri.UnescapeDataString(encoded);
                if (piece == "" || piece == ".") continue;
                if (piece == "..") { if (pieces.Count == 0) throw new InvalidDataException("OOXML关系超出包根目录。"); pieces.RemoveAt(pieces.Count - 1); }
                else { if (piece.IndexOf('/') >= 0 || piece.IndexOf('\\') >= 0 || piece.IndexOf(':') >= 0) throw new InvalidDataException("OOXML关系包含非法编码路径。"); pieces.Add(piece); }
            }
            return SafePartName(String.Join("/", pieces.ToArray()));
        }
        private static string PartRelationships(string owner)
        {
            int slash = owner.LastIndexOf('/');
            return (slash < 0 ? "" : owner.Substring(0, slash + 1)) + "_rels/" + owner.Substring(slash + 1) + ".rels";
        }
        private static string LimitedText(XmlReader parent, CancellationToken token)
        {
            StringBuilder result = new StringBuilder();
            using (XmlReader reader = parent.ReadSubtree())
            {
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.CDATA || reader.NodeType == XmlNodeType.SignificantWhitespace || reader.NodeType == XmlNodeType.Whitespace)
                    {
                        // OOXML escape sequences can occupy seven XML characters for one stored character.
                        if (result.Length + reader.Value.Length > CellCharacters * 7) throw new InvalidDataException("单元格XML编码长度超过安全上限；禁止静默截断。");
                        result.Append(reader.Value);
                    }
                }
            }
            return result.ToString();
        }
        private static string RichText(XmlReader parent, CancellationToken token)
        {
            StringBuilder result = new StringBuilder();
            using (XmlReader reader = parent.ReadSubtree())
            {
                int phonetic = -1;
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "rPh") phonetic = -1;
                    if (reader.NodeType != XmlNodeType.Element || !SpreadsheetNamespace(reader.NamespaceURI)) continue;
                    if (reader.LocalName == "rPh" && !reader.IsEmptyElement) phonetic = reader.Depth;
                    if (reader.LocalName != "t" || phonetic >= 0) continue;
                    string piece = DecodeExcelText(LimitedText(reader, token));
                    if (result.Length + piece.Length > CellCharacters) throw new InvalidDataException("富文本单元格超过32767字符；禁止静默截断。");
                    result.Append(piece);
                }
            }
            return result.ToString();
        }
        private static string DecodeExcelText(string text)
        {
            StringBuilder result = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                if (IsExcelEscape(text, i)) { result.Append((char)Int32.Parse(text.Substring(i + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture)); i += 6; }
                else result.Append(text[i]);
            }
            return result.ToString();
        }
        private static bool IsExcelEscape(string text, int index)
        {
            if (index + 6 >= text.Length || text[index] != '_' || text[index + 1] != 'x' || text[index + 6] != '_') return false;
            for (int j = index + 2; j < index + 6; j++) if (!Uri.IsHexDigit(text[j])) return false;
            return true;
        }
        private static string EncodeExcelText(string text)
        {
            StringBuilder result = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (IsExcelEscape(text, i)) { result.Append("_x005F_"); continue; }
                if (Char.IsHighSurrogate(c)) { result.Append(c); result.Append(text[++i]); }
                // XML normalizes literal CR and CRLF; Excel's escape retains the original code units.
                else if (c == '\r' || !XmlConvert.IsXmlChar(c)) result.Append("_x" + ((int)c).ToString("X4", CultureInfo.InvariantCulture) + "_");
                else result.Append(c);
            }
            return result.ToString();
        }
        private static void CheckText(string text)
        {
            if (text.Length > CellCharacters) throw new InvalidDataException("单元格超过32767字符；请拆分至明细行后重试，程序不会截断内容。");
            for (int i = 0; i < text.Length; i++)
            {
                if (Char.IsHighSurrogate(text[i])) { if (i + 1 >= text.Length || !Char.IsLowSurrogate(text[i + 1])) throw new InvalidDataException("单元格包含不完整的Unicode代理对。"); i++; }
                else if (Char.IsLowSurrogate(text[i])) throw new InvalidDataException("单元格包含不完整的Unicode代理对。");
            }
        }
        private static List<CellData> Expand(RawRow row, int width)
        {
            List<CellData> result = new List<CellData>(width);
            for (int i = 0; i < width; i++) { CellData cell; result.Add(row.Cells.TryGetValue(i, out cell) ? cell : new CellData()); }
            return result;
        }
        private static void FinishPreview(SheetMetadata meta, List<CellData> header, int width)
        {
            if (header != null) width = Math.Max(width, header.Count);
            for (int i = 0; i < width; i++) meta.HeaderCells.Add(header != null && i < header.Count ? header[i] : new CellData());
            for (int i = 0; i < width; i++) meta.Headers.Add(header != null && i < header.Count && !String.IsNullOrEmpty(header[i].Raw) ? header[i].Raw : "列" + ColumnName(i));
            foreach (List<CellData> preview in meta.Preview) while (preview.Count < width) preview.Add(new CellData());
        }
        private static string SheetName(string proposed, HashSet<string> used)
        {
            StringBuilder clean = new StringBuilder();
            foreach (char c in proposed) if (c >= ' ' && "[]:*?/\\".IndexOf(c) < 0) clean.Append(c);
            string stem = clean.ToString().Trim().Trim('\'');
            if (stem.Length == 0) stem = "结果";
            for (int i = 1; ; i++)
            {
                string suffix = i == 1 ? "" : "_" + i.ToString(CultureInfo.InvariantCulture);
                int length = Math.Min(stem.Length, 31 - suffix.Length);
                if (length > 0 && Char.IsHighSurrogate(stem[length - 1])) length--;
                string name = stem.Substring(0, length) + suffix;
                if (used.Add(name)) return name;
            }
        }
        private static bool SamePath(string first, string second) { return !String.IsNullOrWhiteSpace(first) && String.Equals(Path.GetFullPath(first), Path.GetFullPath(second), StringComparison.OrdinalIgnoreCase); }
        private static void Report(IProgress<WorkProgress> progress, string stage, long count, string message, CancellationToken token) { token.ThrowIfCancellationRequested(); if (progress != null) progress.Report(new WorkProgress { Stage = stage, Processed = count, Message = message }); }
        private static void TryDelete(string path) { try { if (File.Exists(path)) File.Delete(path); } catch (IOException) { } catch (UnauthorizedAccessException) { } }
        // Only call while another exception is already pending; cleanup must not hide its cause.
        private static void DisposeAfterFailure(IDisposable value) { if (value != null) { try { value.Dispose(); } catch { } } }
        private static Exception Explain(Exception ex, string path, bool writing = false)
        {
            if (ex is TemporaryStorageException || ex is OperationCanceledException || ex is ArgumentException || ex is NotSupportedException) return ex;
            string message = "工作簿I/O失败（" + (String.IsNullOrEmpty(path) ? "未指定文件" : Path.GetFileName(path)) + "）：" + ex.Message;
            if (ex is UnauthorizedAccessException) return new UnauthorizedAccessException((writing ? "无法写入结果文件：" : "无法读取源文件：") + path + "。请检查此路径的访问权限。原因：" + ex.Message, ex);
            if (ex is InvalidDataException || ex is XmlException || ex is OpenXmlPackageException || ex is EndOfStreamException || ex is OverflowException) return new InvalidDataException(message, ex);
            if (ex.GetType().Name.IndexOf("Password", StringComparison.OrdinalIgnoreCase) >= 0) return new NotSupportedException("不支持加密工作簿，请先另存为未加密文件。", ex);
            if (ex.GetType().Namespace != null && ex.GetType().Namespace.StartsWith("ExcelDataReader", StringComparison.Ordinal)) return new InvalidDataException("XLS读取失败，格式损坏、加密或不受支持。" + message, ex);
            if (ex is IOException) return new IOException(message, ex);
            return new InvalidDataException(message, ex);
        }
        private static string BuiltInFormat(int id)
        {
            switch (id)
            {
                case 0: return "General"; case 1: return "0"; case 2: return "0.00"; case 3: return "#,##0"; case 4: return "#,##0.00";
                case 9: return "0%"; case 10: return "0.00%"; case 11: return "0.00E+00"; case 12: return "# ?/?"; case 13: return "# ??/??";
                case 14: return "mm-dd-yy"; case 15: return "d-mmm-yy"; case 16: return "d-mmm"; case 17: return "mmm-yy";
                case 18: return "h:mm AM/PM"; case 19: return "h:mm:ss AM/PM"; case 20: return "h:mm"; case 21: return "h:mm:ss"; case 22: return "m/d/yy h:mm";
                case 27: case 28: case 29: case 30: case 31: case 36: case 50: case 51: case 52: case 53: case 54: case 57: case 58: return "yyyy-mm-dd";
                case 32: case 33: case 34: case 35: case 55: case 56: return "h:mm:ss";
                case 37: return "#,##0 ;(#,##0)"; case 38: return "#,##0 ;[Red](#,##0)"; case 39: return "#,##0.00;(#,##0.00)"; case 40: return "#,##0.00;[Red](#,##0.00)";
                case 45: return "mm:ss"; case 46: return "[h]:mm:ss"; case 47: return "mmss.0"; case 48: return "##0.0E+0"; case 49: return "@";
                default: return "builtin:" + id.ToString(CultureInfo.InvariantCulture);
            }
        }
        private sealed class CheckedStream : Stream
        {
            private readonly Stream inner; private readonly long limit; private readonly CancellationToken token; private long count;
            public CheckedStream(Stream stream, long bytes, CancellationToken cancellation) { inner = stream; limit = bytes; token = cancellation; }
            public override int Read(byte[] buffer, int offset, int length)
            {
                token.ThrowIfCancellationRequested(); int read = inner.Read(buffer, offset, length);
                count += read; if (count > limit) throw new InvalidDataException("部件实际展开长度超过声明大小或MaxExpandedBytes限制。"); return read;
            }
            public override bool CanRead { get { return true; } } public override bool CanSeek { get { return false; } } public override bool CanWrite { get { return false; } }
            public override long Length { get { return limit; } } public override long Position { get { return count; } set { throw new NotSupportedException(); } }
            public override void Flush() { } public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); } public override void SetLength(long value) { throw new NotSupportedException(); } public override void Write(byte[] buffer, int offset, int length) { throw new NotSupportedException(); }
            protected override void Dispose(bool disposing) { if (disposing) inner.Dispose(); base.Dispose(disposing); }
        }
        private sealed class TempFiles : IDisposable
        {
            private readonly string directory;
            public TempFiles(string parent)
            {
                directory = AppTemp.CreateDirectory(parent, "io_");
            }
            public string DirectoryPath { get { return directory; } }
            public string NewPath(string name) { return Path.Combine(directory, name); }
            public void Dispose() { try { if (Directory.Exists(directory)) Directory.Delete(directory, true); } catch (IOException) { } catch (UnauthorizedAccessException) { } }
        }

        private sealed class XlsBook : IDisposable
        {
            private FileStream source;
            public IExcelDataReader Reader;
            public BiffIndex Index;
            public XlsBook(string path, long limit, int maxColumns, string directory, CancellationToken token)
            {
                try
                {
                    Index = new BiffIndex(path, limit, maxColumns, directory, token);
                    source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                    Reader = ExcelReaderFactory.CreateBinaryReader(source, new ExcelReaderConfiguration { LeaveOpen = true, FallbackEncoding = Encoding.GetEncoding(1252) });
                }
                catch { Dispose(); throw; }
            }
            public void Dispose()
            {
                if (Reader != null) { Reader.Dispose(); Reader = null; }
                if (source != null) { source.Dispose(); source = null; }
                if (Index != null) { Index.Dispose(); Index = null; }
            }
        }
        private static RawRow ReadXlsRow(XlsBook book, BiffSheet flags, int number, int maxColumns, CancellationToken token)
        {
            if (number < 1 || number > 65536) throw new InvalidDataException("XLS行坐标超过65536上限。");
            IExcelDataReader reader = book.Reader;
            if (reader.FieldCount > maxColumns || reader.FieldCount > 256) throw new InvalidDataException("XLS实际列数超过MaxColumns或BIFF格式上限。");
            Dictionary<int, BiffFlag> rowFlags = flags.Row(number - 1);
            RawRow row = new RawRow { Number = number };
            int width = reader.FieldCount;
            foreach (int column in rowFlags.Keys) width = Math.Max(width, column + 1);
            if (width > maxColumns) throw new InvalidDataException("XLS公式或错误单元格超过MaxColumns限制。");
            for (int i = 0; i < width; i++)
            {
                token.ThrowIfCancellationRequested();
                object value = i < reader.FieldCount ? reader.GetValue(i) : null;
                BiffFlag flag;
                rowFlags.TryGetValue(i, out flag);
                CellData cell = new CellData { Warning = XlsWarning, Date1904 = book.Index.Date1904, Format = i < reader.FieldCount ? reader.GetNumberFormatString(i) ?? "General" : "General" };
                if (flag != null) { cell.Formula = flag.Formula; cell.HasCachedValue = flag.Formula && (value != null && value != DBNull.Value || flag.Error || flag.EmptyCached); }
                if (flag != null && flag.Error) { cell.Kind = "Error"; cell.Raw = BiffError(flag.Code); }
                else if (value == null || value == DBNull.Value) { cell.Kind = flag != null && flag.EmptyCached ? "Text" : "Empty"; }
                else if (value is string) { cell.Kind = "Text"; cell.Raw = (string)value; }
                else if (value is bool) { cell.Kind = "Boolean"; cell.Raw = (bool)value ? "TRUE" : "FALSE"; }
                else if (value is DateTime) { cell.Kind = "Date"; cell.Raw = ((DateTime)value).ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff", CultureInfo.InvariantCulture); }
                else if (value is TimeSpan) { cell.Kind = "Number"; cell.Raw = ((TimeSpan)value).TotalDays.ToString("R", CultureInfo.InvariantCulture); }
                else if (value is double || value is float)
                {
                    double numeric = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    if (Double.IsNaN(numeric) || Double.IsInfinity(numeric)) throw new InvalidDataException("XLS包含非有限数值。");
                    cell.Kind = "Number"; cell.Raw = numeric.ToString("R", CultureInfo.InvariantCulture);
                }
                else if (value is int || value is long || value is short || value is decimal) { cell.Kind = "Number"; cell.Raw = Convert.ToString(value, CultureInfo.InvariantCulture); }
                else throw new NotSupportedException("XLS包含无法安全识别的单元格类型：" + value.GetType().FullName);
                CheckText(cell.Raw);
                row.Add(i, cell);
            }
            return row;
        }
        private static string BiffError(byte code)
        {
            switch (code) { case 0: return "#NULL!"; case 7: return "#DIV/0!"; case 15: return "#VALUE!"; case 23: return "#REF!"; case 29: return "#NAME?"; case 36: return "#NUM!"; case 42: return "#N/A"; case 43: return "#GETTING_DATA"; default: return "#BIFF_ERROR_" + code.ToString(CultureInfo.InvariantCulture); }
        }
        private sealed class BiffFlag { public bool Formula; public bool Error; public bool EmptyCached; public byte Code; }
        private sealed class BiffSheet : IDisposable
        {
            public string Name;
            public uint Offset;
            public byte Type;
            private readonly FileStream heads;
            private readonly FileStream data;
            private readonly BinaryReader headsReader;
            private readonly BinaryWriter headsWriter;
            private readonly BinaryReader dataReader;
            private readonly BinaryWriter dataWriter;
            public long Bytes { get { return heads.Length + data.Length; } }
            public BiffSheet(string name, uint offset, byte type, TempFiles temporary, int index)
            {
                Name = name; Offset = offset; Type = type;
                heads = new FileStream(temporary.NewPath("biff-" + index + ".heads"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                try
                {
                    data = new FileStream(temporary.NewPath("biff-" + index + ".flags"), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
                    headsReader = new BinaryReader(heads, Encoding.UTF8, true); headsWriter = new BinaryWriter(heads, Encoding.UTF8, true);
                    dataReader = new BinaryReader(data, Encoding.UTF8, true); dataWriter = new BinaryWriter(data, Encoding.UTF8, true);
                }
                catch { heads.Dispose(); if (data != null) data.Dispose(); throw; }
            }
            public void Add(int row, int column, bool formula, bool error, byte code, bool emptyCached = false)
            {
                long headOffset = (long)row * 8;
                long previous = 0;
                if (heads.Length >= headOffset + 8) { heads.Position = headOffset; previous = headsReader.ReadInt64(); }
                data.Position = data.Length;
                long current = data.Position + 1;
                dataWriter.Write(previous); dataWriter.Write((ushort)column); dataWriter.Write((byte)((formula ? 1 : 0) | (error ? 2 : 0) | (emptyCached ? 4 : 0))); dataWriter.Write(code); dataWriter.Flush();
                heads.Position = headOffset; headsWriter.Write(current); headsWriter.Flush();
            }
            public Dictionary<int, BiffFlag> Row(int row)
            {
                Dictionary<int, BiffFlag> result = new Dictionary<int, BiffFlag>();
                if (heads.Length < (long)(row + 1) * 8) return result;
                heads.Position = (long)row * 8;
                long next = headsReader.ReadInt64();
                while (next != 0)
                {
                    if (next < 1 || next - 1 > data.Length - 12 || result.Count >= 256) throw new InvalidDataException("BIFF标记索引损坏。");
                    data.Position = next - 1; next = dataReader.ReadInt64();
                    int column = dataReader.ReadUInt16(); byte flags = dataReader.ReadByte(); byte code = dataReader.ReadByte();
                    if (result.ContainsKey(column)) throw new InvalidDataException("XLS包含重复公式或错误单元格坐标。");
                    result.Add(column, new BiffFlag { Formula = (flags & 1) != 0, Error = (flags & 2) != 0, EmptyCached = (flags & 4) != 0, Code = code });
                }
                return result;
            }
            public void Dispose() { headsReader.Dispose(); headsWriter.Dispose(); dataReader.Dispose(); dataWriter.Dispose(); heads.Dispose(); data.Dispose(); }
        }
        private sealed class BiffIndex : IDisposable
        {
            private readonly TempFiles temporary;
            private readonly List<BiffSheet> sheets = new List<BiffSheet>();
            public bool Date1904;
            public BiffIndex(string path, long maxBytes, int maxColumns, string directory, CancellationToken token)
            {
                temporary = new TempFiles(directory);
                try
                {
                    string workbook = temporary.NewPath("workbook.biff");
                    CompoundWorkbook.Extract(path, workbook, maxBytes, token);
                    using (FileStream stream = new FileStream(workbook, FileMode.Open, FileAccess.Read, FileShare.Read))
                    using (BinaryReader reader = new BinaryReader(stream))
                    {
                        int version = 0, codePage = 1252;
                        bool ended = false;
                        HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        while (stream.Position < stream.Length)
                        {
                            token.ThrowIfCancellationRequested();
                            ushort id; byte[] record = Record(reader, out id);
                            if (id == 0x002f) throw new NotSupportedException("不支持密码加密的XLS（FILEPASS），请先另存为未加密文件。");
                            if (id == 0x0809 && version == 0)
                            {
                                if (record.Length < 4 || U16(record, 2) != 0x0005) throw new InvalidDataException("XLS缺少BIFF工作簿全局头。");
                                version = U16(record, 0);
                                if (version != 0x0500 && version != 0x0600) throw new NotSupportedException("仅支持OLE容器中的BIFF5/8 XLS；旧格式请先另存为.xlsx。");
                            }
                            else if (id == 0x0042 && record.Length >= 2) codePage = U16(record, 0);
                            else if (id == 0x0022 && record.Length >= 2) Date1904 = U16(record, 0) != 0;
                            else if (id == 0x0085)
                            {
                                if (version == 0 || record.Length < 8) throw new InvalidDataException("XLS工作表目录记录无效。");
                                int characters = record[6];
                                string name;
                                if (version == 0x0600)
                                {
                                    bool unicode = (record[7] & 1) != 0;
                                    int bytes = characters * (unicode ? 2 : 1);
                                    if (record.Length < 8 + bytes) throw new InvalidDataException("XLS工作表名称记录不完整。");
                                    name = unicode ? Encoding.Unicode.GetString(record, 8, bytes) : Encoding.GetEncoding(28591).GetString(record, 8, bytes);
                                }
                                else
                                {
                                    if (record.Length < 7 + characters) throw new InvalidDataException("XLS工作表名称记录不完整。");
                                    name = Encoding.GetEncoding(codePage == 1200 ? 1252 : codePage).GetString(record, 7, characters);
                                }
                                if (String.IsNullOrEmpty(name) || name.Length > 31 || !names.Add(name) || sheets.Count >= 65535) throw new InvalidDataException("XLS工作表名称或数量无效。");
                                sheets.Add(new BiffSheet(name, U32(record, 0), record[5], temporary, sheets.Count));
                            }
                            else if (id == 0x000a) { ended = true; break; }
                        }
                        if (!ended || version == 0 || sheets.Count == 0) throw new InvalidDataException("XLS工作簿目录缺失或不完整。");
                        long previousBytes = 0;
                        foreach (BiffSheet sheet in sheets)
                        {
                            token.ThrowIfCancellationRequested();
                            if (sheet.Type != 0) continue;
                            if (sheet.Offset > stream.Length - 4) throw new InvalidDataException("XLS工作表偏移越界。");
                            stream.Position = sheet.Offset;
                            bool first = true; ended = false;
                            while (stream.Position < stream.Length)
                            {
                                token.ThrowIfCancellationRequested();
                                ushort id; byte[] record = Record(reader, out id);
                                if (first)
                                {
                                    if (id != 0x0809 || record.Length < 4 || U16(record, 2) != 0x0010) throw new InvalidDataException("XLS工作表目录并未指向数据工作表。");
                                    first = false;
                                }
                                if (id == 0x002f) throw new NotSupportedException("不支持加密XLS文件。");
                                if (id == 0x000a) { ended = true; break; }
                                if (id == 0x0006)
                                {
                                    if (record.Length < 20) throw new InvalidDataException("XLS公式记录不完整。");
                                    int column = U16(record, 2);
                                    if (column >= maxColumns || column >= 256) throw new InvalidDataException("XLS公式单元格列号超过限制。");
                                    bool special = record[12] == 0xff && record[13] == 0xff;
                                    bool error = special && record[6] == 2;
                                    sheet.Add(U16(record, 0), column, true, error, record[8], special && record[6] == 3);
                                }
                                else if (id == 0x0205)
                                {
                                    if (record.Length < 8) throw new InvalidDataException("XLS布尔/错误记录不完整。");
                                    int column = U16(record, 2);
                                    if (column >= maxColumns || column >= 256) throw new InvalidDataException("XLS错误单元格列号超过限制。");
                                    if (record[7] != 0) sheet.Add(U16(record, 0), column, false, true, record[6]);
                                }
                                if (previousBytes + sheet.Bytes > maxBytes) throw new InvalidDataException("BIFF公式/错误索引超过MaxExpandedBytes限制。");
                            }
                            if (!ended) throw new InvalidDataException("XLS数据工作表缺少结束记录。");
                            previousBytes += sheet.Bytes;
                        }
                    }
                }
                catch { Dispose(); throw; }
            }
            public BiffSheet Find(string name) { foreach (BiffSheet sheet in sheets) if (sheet.Type == 0 && String.Equals(sheet.Name, name, StringComparison.Ordinal)) return sheet; return null; }
            private static byte[] Record(BinaryReader reader, out ushort id)
            {
                if (reader.BaseStream.Length - reader.BaseStream.Position < 4) throw new InvalidDataException("BIFF记录头不完整。");
                id = reader.ReadUInt16(); int length = reader.ReadUInt16();
                if (length > 8224 || length > reader.BaseStream.Length - reader.BaseStream.Position) throw new InvalidDataException("BIFF记录长度无效。");
                byte[] bytes = reader.ReadBytes(length);
                if (bytes.Length != length) throw new EndOfStreamException("BIFF记录不完整。");
                return bytes;
            }
            public void Dispose() { foreach (BiffSheet sheet in sheets) sheet.Dispose(); sheets.Clear(); temporary.Dispose(); }
        }
        private static ushort U16(byte[] data, int offset) { return (ushort)(data[offset] | data[offset + 1] << 8); }
        private static uint U32(byte[] data, int offset) { return (uint)(data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24); }
        private static ulong U64(byte[] data, int offset) { return U32(data, offset) | (ulong)U32(data, offset + 4) << 32; }
        /// <summary>Extract only Workbook/Book from CFB; bounded FATs, no COM and no recursive storage traversal.</summary>
        private sealed class CompoundWorkbook : IDisposable
        {
            private const uint End = 0xfffffffe;
            private const uint Free = 0xffffffff;
            private readonly FileStream file;
            private readonly CancellationToken token;
            private readonly long maxBytes;
            private int sectorSize;
            private int sectorCount;
            private uint[] fat;
            private uint[] miniFat;
            private byte[] header;
            private sealed class Entry { public uint Start; public long Size; }
            private CompoundWorkbook(string path, long limit, CancellationToken cancellation)
            {
                token = cancellation; maxBytes = limit;
                file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            }
            public static void Extract(string path, string output, long limit, CancellationToken token)
            {
                using (CompoundWorkbook compound = new CompoundWorkbook(path, limit, token)) compound.ExtractTo(output);
            }
            private void ExtractTo(string output)
            {
                header = BytesAt(0, 512);
                int major = U16(header, 26), shift = U16(header, 30);
                if (U16(header, 28) != 0xfffe || U16(header, 32) != 6 || (major != 3 && major != 4) || shift != (major == 3 ? 9 : 12)) throw new InvalidDataException("OLE容器版本或扇区格式无效。");
                sectorSize = 1 << shift;
                if (file.Length < sectorSize || file.Length % sectorSize != 0 || file.Length > maxBytes) throw new InvalidDataException("OLE容器长度无效或超出限制。");
                sectorCount = checked((int)(file.Length / sectorSize - 1));
                uint fatCount = U32(header, 44);
                if (fatCount == 0 || fatCount > sectorCount) throw new InvalidDataException("OLE FAT数量无效。");
                List<uint> fatSectors = new List<uint>();
                for (int i = 0; i < 109; i++) { uint sector = U32(header, 76 + i * 4); if (sector != Free) fatSectors.Add(sector); }
                uint difat = U32(header, 68), difatCount = U32(header, 72);
                if (difatCount > sectorCount) throw new InvalidDataException("OLE DIFAT数量无效。");
                System.Collections.BitArray seenDifat = new System.Collections.BitArray(sectorCount);
                for (uint n = 0; n < difatCount; n++)
                {
                    CheckSector(difat); if (seenDifat[(int)difat]) throw new InvalidDataException("OLE DIFAT存在循环。"); seenDifat[(int)difat] = true;
                    byte[] block = Sector(difat);
                    for (int i = 0; i < sectorSize / 4 - 1; i++) { uint sector = U32(block, i * 4); if (sector != Free) fatSectors.Add(sector); }
                    difat = U32(block, sectorSize - 4);
                }
                if (fatSectors.Count != fatCount || (difatCount > 0 && difat != End)) throw new InvalidDataException("OLE FAT目录数量不一致。");
                fat = new uint[sectorCount];
                for (int i = 0; i < fat.Length; i++) fat[i] = Free;
                System.Collections.BitArray seenFat = new System.Collections.BitArray(sectorCount);
                int written = 0;
                foreach (uint sector in fatSectors)
                {
                    CheckSector(sector); if (seenFat[(int)sector]) throw new InvalidDataException("OLE FAT扇区重复。"); seenFat[(int)sector] = true;
                    byte[] block = Sector(sector);
                    for (int i = 0; i < sectorSize / 4 && written < fat.Length; i++) fat[written++] = U32(block, i * 4);
                }
                if (written < sectorCount) throw new InvalidDataException("OLE FAT不足以索引文件扇区。");
                Entry root = null, workbook = null;
                int entries = 0;
                foreach (uint sector in Chain(U32(header, 48), fat))
                {
                    byte[] block = Sector(sector);
                    for (int offset = 0; offset < block.Length; offset += 128)
                    {
                        if (++entries > 100000) throw new InvalidDataException("OLE目录项目数超过安全限制。");
                        byte type = block[offset + 66];
                        if (type == 0) continue;
                        int nameBytes = U16(block, offset + 64);
                        if (nameBytes < 2 || nameBytes > 64 || nameBytes % 2 != 0) throw new InvalidDataException("OLE目录名称无效。");
                        string name = Encoding.Unicode.GetString(block, offset, nameBytes - 2);
                        ulong rawSize = U64(block, offset + 120);
                        long size = checked((long)(major == 3 ? rawSize & 0xffffffffUL : rawSize));
                        if (size > maxBytes) throw new InvalidDataException("OLE流大小超过MaxExpandedBytes限制。");
                        Entry entry = new Entry { Start = U32(block, offset + 116), Size = size };
                        if (type == 5) { if (root != null) throw new InvalidDataException("OLE包含多个根目录。"); root = entry; }
                        if (name == "EncryptedPackage" || name == "EncryptionInfo") throw new NotSupportedException("不支持加密工作簿，请先另存为未加密文件。");
                        if (type == 2 && (String.Equals(name, "Workbook", StringComparison.OrdinalIgnoreCase) || String.Equals(name, "Book", StringComparison.OrdinalIgnoreCase)))
                        {
                            if (workbook != null) throw new InvalidDataException("OLE包含多个工作簿数据流，无法安全选择。"); workbook = entry;
                        }
                    }
                }
                if (root == null || workbook == null || workbook.Size < 8) throw new InvalidDataException("OLE文件不包含有效的XLS工作簿数据流。");
                if (U32(header, 56) != 4096) throw new InvalidDataException("OLE短流阈值无效。");
                using (FileStream destination = new FileStream(output, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    if (workbook.Size >= 4096) CopyChain(workbook.Start, workbook.Size, destination);
                    else
                    {
                        int miniCount = checked((int)U32(header, 64));
                        if (miniCount < 0 || miniCount > sectorCount) throw new InvalidDataException("OLE MiniFAT数量无效。");
                        List<uint> minis = new List<uint>(); int actual = 0;
                        foreach (uint sector in Chain(U32(header, 60), fat))
                        {
                            if (++actual > miniCount) throw new InvalidDataException("OLE MiniFAT链长度错误。");
                            byte[] block = Sector(sector);
                            for (int i = 0; i < sectorSize; i += 4) minis.Add(U32(block, i));
                        }
                        if (actual != miniCount) throw new InvalidDataException("OLE MiniFAT链不完整。");
                        miniFat = minis.ToArray();
                        List<uint> rootSectors = new List<uint>(Chain(root.Start, fat));
                        long remaining = workbook.Size;
                        foreach (uint mini in Chain(workbook.Start, miniFat))
                        {
                            if (remaining <= 0) throw new InvalidDataException("OLE短流链长于声明长度。");
                            long miniPosition = (long)mini * 64;
                            if (miniPosition + 64 > root.Size) throw new InvalidDataException("OLE短流索引越界。");
                            int rootIndex = checked((int)(miniPosition / sectorSize));
                            if (rootIndex >= rootSectors.Count) throw new InvalidDataException("OLE根短流不完整。");
                            byte[] block = BytesAt(((long)rootSectors[rootIndex] + 1) * sectorSize + miniPosition % sectorSize, 64);
                            int count = (int)Math.Min(64, remaining); destination.Write(block, 0, count); remaining -= count;
                        }
                        if (remaining != 0) throw new InvalidDataException("OLE短流链短于声明长度。");
                    }
                }
            }
            private void CopyChain(uint start, long size, Stream destination)
            {
                long remaining = size;
                foreach (uint sector in Chain(start, fat))
                {
                    if (remaining <= 0) throw new InvalidDataException("OLE流链长于声明长度。");
                    byte[] block = Sector(sector); int count = (int)Math.Min(sectorSize, remaining); destination.Write(block, 0, count); remaining -= count;
                }
                if (remaining != 0) throw new InvalidDataException("OLE流链短于声明长度。");
            }
            private IEnumerable<uint> Chain(uint start, uint[] table)
            {
                System.Collections.BitArray visited = new System.Collections.BitArray(table.Length);
                uint current = start;
                while (current != End)
                {
                    token.ThrowIfCancellationRequested();
                    if (current >= table.Length || visited[(int)current]) throw new InvalidDataException("OLE扇区链越界或循环。");
                    visited[(int)current] = true;
                    yield return current; current = table[current];
                }
            }
            private void CheckSector(uint sector) { if (sector >= sectorCount) throw new InvalidDataException("OLE扇区号越界。"); }
            private byte[] Sector(uint sector) { CheckSector(sector); return BytesAt(((long)sector + 1) * sectorSize, sectorSize); }
            private byte[] BytesAt(long offset, int count)
            {
                token.ThrowIfCancellationRequested();
                if (offset < 0 || offset > file.Length - count) throw new InvalidDataException("OLE读取位置越界。");
                byte[] buffer = new byte[count]; file.Position = offset; int read = 0;
                while (read < count) { int n = file.Read(buffer, read, count - read); if (n == 0) throw new EndOfStreamException("OLE数据不完整。"); read += n; }
                return buffer;
            }
            public void Dispose() { file.Dispose(); }
        }
    }
}

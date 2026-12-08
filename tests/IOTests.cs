using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace ExcelWorkbench
{
    /// <summary>Real ZIP/OOXML and controlled OLE/BIFF fixtures; no Excel installation or network required.</summary>
    public static class IOTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly CancellationToken None = CancellationToken.None;
        private static int checks;
        public static void Run()
        {
            checks = 0;
            string directory = Path.Combine(Path.GetTempPath(), "io-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try
            {
                OoxmlValues(directory);
                RejectionsAndBounds(directory);
                ExportValues(directory);
                XlsValues(directory);
                Console.WriteLine("IOTests PASS: " + checks.ToString(CultureInfo.InvariantCulture) + " assertions (real OOXML/OLE/BIFF files)");
            }
            finally { Directory.Delete(directory, true); }
        }
        private static void Check(bool condition, string description)
        {
            checks++;
            if (!condition) throw new Exception("IOTests: " + description);
        }
        private static void Throws<T>(Action action, string description) where T : Exception
        {
            try { action(); } catch (T) { checks++; return; }
            throw new Exception("IOTests: expected " + typeof(T).Name + ": " + description);
        }
        private static JobConfig Config(int width)
        {
            JobConfig config = new JobConfig { MaxRowsPerRole = 1000, MaxColumns = Math.Max(width, 1) };
            for (int i = 0; i < width; i++) config.Columns.Add(new ColumnSpec { Name = "C" + i });
            return config;
        }
        private static InputSource Input(string path, string sheet, int width)
        {
            InputSource input = new InputSource { Path = path };
            SheetInput selection = new SheetInput { Name = sheet, HeaderRow = 1 };
            for (int i = 0; i < width; i++) selection.Columns.Add("C" + i, i);
            input.Sheets.Add(selection);
            return input;
        }
        private static List<SourceRow> Rows(WorkbookIO io, string path, string sheet, int width, string directory)
        {
            return io.Read(Input(path, sheet, width), Config(width), directory, None).ToList();
        }
        private static string Xml(string text)
        {
            return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }
        private static string Inline(string reference, string text)
        {
            return "<c r=\"" + reference + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Xml(text) + "</t></is></c>";
        }
        private static string Worksheet(string data)
        {
            return "<worksheet xmlns=\"" + Ns + "\"><sheetData>" + data + "</sheetData></worksheet>";
        }
        private static void ZipText(ZipArchive archive, string name, string content)
        {
            using (Stream stream = archive.CreateEntry(name).Open())
            using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(content);
        }
        private static void Xlsx(string path, string sheetData, string sharedStrings, bool date1904)
        {
            using (FileStream file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Create))
            {
                ZipText(archive, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/><Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/></Types>");
                ZipText(archive, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                ZipText(archive, "xl/workbook.xml", "<workbook xmlns=\"" + Ns + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><workbookPr date1904=\"" + (date1904 ? "1" : "0") + "\"/><sheets><sheet name=\"数据\" sheetId=\"1\" r:id=\"s1\"/><sheet name=\"第二表\" sheetId=\"2\" r:id=\"s2\"/></sheets></workbook>");
                ZipText(archive, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"s1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"s2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/><Relationship Id=\"style\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" + (sharedStrings == null ? "" : "<Relationship Id=\"strings\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>") + "</Relationships>");
                ZipText(archive, "xl/styles.xml", "<styleSheet xmlns=\"" + Ns + "\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/></numFmts><cellXfs count=\"3\"><xf numFmtId=\"0\"/><xf numFmtId=\"164\"/><xf numFmtId=\"14\"/></cellXfs></styleSheet>");
                ZipText(archive, "xl/worksheets/sheet1.xml", sheetData);
                ZipText(archive, "xl/worksheets/sheet2.xml", Worksheet("<row r=\"1\">" + Inline("A1", "另一表头") + "</row><row r=\"2\">" + Inline("A2", "另一表值") + "</row>"));
                if (sharedStrings != null) ZipText(archive, "xl/sharedStrings.xml", sharedStrings);
            }
        }
        private static void OoxmlValues(string directory)
        {
            WorkbookIO io = new WorkbookIO();
            string path = Path.Combine(directory, "values.xlsx");
            string shared = "<sst xmlns=\"" + Ns + "\"><si><t>身份证</t></si><si><r><t>00</t></r><r><t>42</t></r><rPh sb=\"0\" eb=\"2\"><t>忽略拼音</t></rPh></si><si><t>_x005F_x000A_</t></si></sst>";
            string header = "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c>" + Inline("B1", "文本") + Inline("C1", "数值") + "</row>";
            string body = "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c><c r=\"B2\" t=\"inlineStr\"><is><r><t xml:space=\"preserve\">  汉</t></r><r><t>字&amp;&lt;</t></r></is></c><c r=\"C2\"><v>1.23E+2</v></c><c r=\"D2\" s=\"1\"><v>60</v></c><c r=\"E2\"><f>1+1</f><v>2</v></c><c r=\"F2\"><f>1+2</f></c><c r=\"G2\" t=\"e\"><v>#DIV/0!</v></c><c r=\"H2\" t=\"b\"><v>1</v></c><c r=\"I2\" t=\"d\"><v>2020-02-29T12:30:00</v></c><c r=\"J2\" t=\"s\"><v>2</v></c></row>";
            Xlsx(path, Worksheet(header + body + "<row r=\"3\"><c r=\"A3\"/></row><row r=\"5\">" + Inline("J5", "稀疏末列") + "</row>"), shared, false);
            WorkbookMetadata preview = io.Inspect(path, 1, 2000, None);
            Check(preview.Sheets.Count == 2 && preview.Sheets[1].Name == "第二表", "inspect must include all selectable sheets");
            Check(preview.Sheets[0].Headers[0] == "身份证", "shared header text");
            Check(preview.Warnings.Any(w => w.Contains("不会")), "merged/no-fill warning present");
            List<SourceRow> rows = Rows(io, path, "数据", 10, directory);
            Check(rows.Count == 2 && rows[0].RowNumber == 2 && rows[1].RowNumber == 5, "skip truly empty rows and preserve sparse row coordinates");
            List<CellData> cells = rows[0].Cells;
            Check(cells[0].Raw == "0042" && cells[1].Raw == "  汉字&<", "shared/inline rich runs preserve values and ignore phonetics");
            Check(cells[2].Kind == "Number" && cells[2].Raw == "1.23E+2", "numeric XML literal remains exact");
            Check(cells[3].Kind == "Number" && cells[3].Raw == "60" && cells[3].Format == "yyyy-mm-dd" && !cells[3].Date1904, "1900 numeric date carries style unchanged");
            Check(cells[4].Formula && cells[4].HasCachedValue && cells[4].Raw == "2", "cached formula flags");
            Check(cells[5].Formula && !cells[5].HasCachedValue && cells[5].Warning.Length > 0, "uncached formula warning");
            Check(cells[6].Kind == "Error" && cells[6].Raw == "#DIV/0!" && cells[7].Raw == "TRUE", "error and boolean types");
            Check(cells[8].Kind == "Date" && cells[8].Raw == "2020-02-29T12:30:00", "ISO date literal");
            Check(cells[9].Raw == "_x000A_", "encoded literal escape is not decoded twice");
            Check(rows[1].Cells[0].Kind == "Empty" && rows[1].Cells[9].Raw == "稀疏末列", "sparse cell mapping");
            JobConfig config = Config(2); InputSource input = Input(path, "数据", 2); config.MaxColumns = 10;
            input.Sheets[0].Columns["C0"] = 2; input.Sheets[0].Columns["C1"] = 0;
            SourceRow mapped = io.Read(input, config, directory, None).First();
            Check(mapped.Cells[0].Raw == "1.23E+2" && mapped.Cells[1].Raw == "0042", "config.Columns order and zero-based SheetInput mapping");
            string path1904 = Path.Combine(directory, "1904.xlsx");
            Xlsx(path1904, Worksheet(header + body), shared, true);
            Check(Rows(io, path1904, "数据", 10, directory)[0].Cells[3].Date1904, "1904 flag preserved");
            using (IEnumerator<SourceRow> iterator = io.Read(Input(path, "数据", 10), Config(10), directory, None).GetEnumerator()) Check(iterator.MoveNext(), "early stop reader");
            Check(Directory.GetDirectories(directory, "io_*").Length == 0, "shared-string temporary files cleaned after early disposal");
        }
        private static void ReplacePart(string path, string part, string text)
        {
            using (FileStream file = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Update))
            {
                ZipArchiveEntry entry = archive.GetEntry(part);
                if (entry != null) entry.Delete();
                if (text != null) ZipText(archive, part, text);
            }
        }
        private static void RejectionsAndBounds(string directory)
        {
            WorkbookIO io = new WorkbookIO();
            string invalid = Path.Combine(directory, "bad.xlsx");
            File.WriteAllText(invalid, "not a zip");
            Throws<InvalidDataException>(() => io.Inspect(invalid, 1, 2, None), "signature rejected");
            string missing = Path.Combine(directory, "missing.xlsx");
            Xlsx(missing, Worksheet(""), null, false); ReplacePart(missing, "xl/worksheets/sheet1.xml", null);
            Throws<InvalidDataException>(() => io.Inspect(missing, 1, 2, None), "missing sheet part rejected");
            string previewOnly = Path.Combine(directory, "preview.xlsx");
            StringBuilder data = new StringBuilder();
            for (int i = 1; i <= 200; i++) data.Append("<row r=\"").Append(i).Append("\">").Append(Inline("A" + i, i.ToString(CultureInfo.InvariantCulture))).Append("</row>");
            data.Append("<row r=\"201\"><c r=\"A201\"><v>BAD NUMBER</v></c></row>");
            Xlsx(previewOnly, Worksheet(data.ToString()), null, false);
            WorkbookMetadata preview = io.Inspect(previewOnly, 1, 9999, None);
            Check(preview.Sheets[0].Preview.Count == 199, "inspect retains <=200 rows including header and does not scan later worksheet data");
            Throws<InvalidDataException>(() => Rows(io, previewOnly, "数据", 1, directory), "full read validates later data");
            JobConfig limit = Config(1); limit.MaxExpandedBytes = 50;
            Throws<InvalidDataException>(() => io.Read(Input(previewOnly, "数据", 1), limit, directory, None).ToList(), "input expanded-byte limit");
            limit = Config(1); limit.MaxRowsPerRole = 1;
            Throws<InvalidDataException>(() => io.Read(Input(previewOnly, "数据", 1), limit, directory, None).ToList(), "input data-row limit");
            Throws<InvalidDataException>(() => Rows(io, previewOnly, "不存在", 1, directory), "missing selected sheet");
            string wide = Path.Combine(directory, "wide.xlsx");
            Xlsx(wide, Worksheet("<row r=\"1\">" + Inline("A1", "H") + "</row><row r=\"2\">" + Inline("B2", "extra") + "</row>"), null, false);
            Throws<InvalidDataException>(() => Rows(io, wide, "数据", 1, directory), "actual source column bound");
            string longCell = Path.Combine(directory, "long.xlsx");
            Xlsx(longCell, Worksheet("<row r=\"1\">" + Inline("A1", "H") + "</row><row r=\"2\">" + Inline("A2", new string('x', 32768)) + "</row>"), null, false);
            Throws<InvalidDataException>(() => Rows(io, longCell, "数据", 1, directory), "input text limit does not truncate");
            string mismatch = Path.Combine(directory, "mismatch.xls"); File.Copy(previewOnly, mismatch);
            Throws<InvalidDataException>(() => io.Inspect(mismatch, 1, 2, None), "ZIP with XLS suffix rejected");
            string encrypted = Path.Combine(directory, "encrypted.xlsx"); File.WriteAllBytes(encrypted, new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 });
            Throws<NotSupportedException>(() => io.Inspect(encrypted, 1, 2, None), "encrypted OOXML OLE signature refused");
            string dtd = Path.Combine(directory, "dtd.xlsx");
            Xlsx(dtd, "<!DOCTYPE worksheet [<!ENTITY x 'bad'>]>" + Worksheet("<row r=\"1\">" + Inline("A1", "H") + "</row>"), null, false);
            Throws<InvalidDataException>(() => io.Inspect(dtd, 1, 2, None), "DTD rejected");
            using (CancellationTokenSource cancel = new CancellationTokenSource())
            {
                cancel.Cancel();
                Throws<OperationCanceledException>(() => io.Inspect(previewOnly, 1, 2, cancel.Token), "inspect cancellation");
                Throws<OperationCanceledException>(() => io.Read(Input(previewOnly, "数据", 1), Config(1), directory, cancel.Token).ToList(), "read cancellation");
            }
        }
        private sealed class CancelProgress : IProgress<WorkProgress>
        {
            private readonly CancellationTokenSource source;
            public CancelProgress(CancellationTokenSource cancel) { source = cancel; }
            public void Report(WorkProgress progress) { source.Cancel(); }
        }
        private static void ExportValues(string directory)
        {
            WorkbookIO io = new WorkbookIO();
            string rowsPath = Path.Combine(directory, "output.rows");
            string[] values = { "001234567890123456789", "=HYPERLINK(\"https://invalid\")", "+SUM(A1)", "@SUM(A1)", "-1+2", "_x000A_", "CR\rLF\nCRLF\r\nTAB\t", "CTRL\u0001\u0000END", "  spaced  ", new string('z', 32767), "汉字😀", "" };
            using (DiskRows.Writer writer = new DiskRows.Writer(rowsPath)) writer.Add(values);
            ExportTable table = new ExportTable { Name = "'[]:*?/\\超长名称" + new string('名', 40), RowsPath = rowsPath };
            for (int i = 0; i < values.Length; i++) table.Headers.Add("H" + i);
            string output = Path.Combine(directory, "output.xlsx");
            JobConfig config = Config(1); config.MaxExpandedBytes = 50; // input budgets do not constrain generated columns or output ZIP.
            io.Export(output, new List<ExportTable> { table, table }, config, null, None);
            using (SpreadsheetDocument document = SpreadsheetDocument.Open(output, false))
            {
                List<Sheet> sheets = document.WorkbookPart.Workbook.Sheets.Elements<Sheet>().ToList();
                Check(sheets.Count == 2 && sheets[0].Name.Value.Length <= 31 && sheets[0].Name != sheets[1].Name, "sanitized, unique <=31-character sheet names");
                List<ValidationErrorInfo> errors = new OpenXmlValidator().Validate(document).Take(3).ToList();
                Check(errors.Count == 0, "SDK schema validation for exported XLSX: " + String.Join("; ", errors.Select(e => e.Description)));
                WorksheetPart worksheet = (WorksheetPart)document.WorkbookPart.GetPartById(sheets[0].Id.Value);
                List<Row> rows = worksheet.Worksheet.GetFirstChild<SheetData>().Elements<Row>().ToList();
                Check(rows.Count == 2 && rows[0].Elements<Cell>().Count() == values.Length, "header is included with expanded result width");
                Check(rows.SelectMany(r => r.Elements<Cell>()).All(c => c.DataType.Value == DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString && c.CellFormula == null), "every output is true string, formula-injection safe");
                Check(document.WorkbookPart.WorkbookStylesPart.Stylesheet.CellFormats.Count == 1U, "one text cell style only");
            }
            WorkbookMetadata metadata = io.Inspect(output, 1, 2, None);
            List<SourceRow> reopened = Rows(io, output, metadata.Sheets[0].Name, values.Length, directory);
            for (int i = 0; i < values.Length; i++) Check(reopened[0].Cells[i].Raw == values[i], "roundtrip exact exported text column " + i);
            byte[] before = File.ReadAllBytes(output);
            using (CancellationTokenSource cancel = new CancellationTokenSource())
            {
                cancel.Cancel();
                Throws<OperationCanceledException>(() => io.Export(output, new List<ExportTable> { table }, config, null, cancel.Token), "pre-canceled export");
            }
            using (CancellationTokenSource cancel = new CancellationTokenSource())
                Throws<OperationCanceledException>(() => io.Export(output, new List<ExportTable> { table }, config, new CancelProgress(cancel), cancel.Token), "cancel after output writing, before commit");
            Check(before.SequenceEqual(File.ReadAllBytes(output)), "cancellation never overwrites existing output");
            Check(Directory.GetFiles(directory, ".*.tmp.xlsx").Length == 0, "canceled export cleans same-directory temporary files");
            using (DiskRows.Writer writer = new DiskRows.Writer(rowsPath)) writer.Add(new string('x', 32768));
            Throws<InvalidDataException>(() => io.Export(output, new List<ExportTable> { table }, config, null, None), "output length >32767 rejects, never truncates");
            Check(before.SequenceEqual(File.ReadAllBytes(output)), "length failure preserves destination");
            using (DiskRows.Writer writer = new DiskRows.Writer(rowsPath)) writer.Add(new string('\u0001', 32767));
            io.Export(output, new List<ExportTable> { table }, config, null, None);
            metadata = io.Inspect(output, 1, 2, None);
            Check(Rows(io, output, metadata.Sheets[0].Name, values.Length, directory)[0].Cells[0].Raw == new string('\u0001', 32767), "maximum-length escaped control value is supported");
            config.Inputs.Add(new InputSource { Path = output });
            Throws<IOException>(() => io.Export(output, new List<ExportTable> { table }, config, null, None), "input source cannot be overwritten");
        }
        private static void Record(BinaryWriter writer, ushort id, Action<BinaryWriter> body)
        {
            using (MemoryStream data = new MemoryStream())
            using (BinaryWriter value = new BinaryWriter(data))
            {
                body(value); value.Flush(); writer.Write(id); writer.Write((ushort)data.Length); writer.Write(data.ToArray());
            }
        }
        private static void Bof(BinaryWriter writer, ushort type)
        {
            Record(writer, 0x0809, w => { w.Write((ushort)0x0600); w.Write(type); w.Write((ushort)0x0dbb); w.Write((ushort)1997); w.Write(0x00000041); w.Write(0x00000006); });
        }
        private static void Xls(string path, bool encrypted, bool miniStream)
        {
            byte[] workbook;
            using (MemoryStream data = new MemoryStream())
            using (BinaryWriter writer = new BinaryWriter(data))
            {
                Bof(writer, 0x0005);
                if (encrypted) Record(writer, 0x002f, w => { w.Write((ushort)0); w.Write((ushort)1); w.Write((ushort)2); });
                Record(writer, 0x0042, w => w.Write((ushort)1252));
                Record(writer, 0x0022, w => w.Write((ushort)1));
                Record(writer, 0x00e0, w => w.Write(new byte[20]));
                Record(writer, 0x00e0, w => { w.Write((ushort)0); w.Write((ushort)14); w.Write(new byte[16]); });
                Record(writer, 0x00fc, w =>
                {
                    string[] strings = { "ID", "Number", "Formula", "Error", "Date", "Bool", "FormulaError", "00123" };
                    w.Write(strings.Length); w.Write(strings.Length);
                    foreach (string text in strings) { w.Write((ushort)text.Length); w.Write((byte)0); w.Write(Encoding.ASCII.GetBytes(text)); }
                });
                long boundPosition = data.Position + 4;
                Record(writer, 0x0085, w => { w.Write(0); w.Write((byte)0); w.Write((byte)0); w.Write((byte)2); w.Write((byte)1); w.Write(Encoding.Unicode.GetBytes("数据")); });
                Record(writer, 0x000a, w => { });
                uint sheetOffset = (uint)data.Position;
                Bof(writer, 0x0010);
                Record(writer, 0x0200, w => { w.Write(0); w.Write(2); w.Write((ushort)0); w.Write((ushort)7); w.Write((ushort)0); });
                Record(writer, 0x0208, w => { w.Write((ushort)0); w.Write((ushort)0); w.Write((ushort)7); w.Write((ushort)255); w.Write(new byte[8]); });
                for (ushort column = 0; column < 7; column++)
                {
                    ushort current = column;
                    Record(writer, 0x00fd, w => { w.Write((ushort)0); w.Write(current); w.Write((ushort)0); w.Write((uint)current); });
                }
                Record(writer, 0x0208, w => { w.Write((ushort)1); w.Write((ushort)0); w.Write((ushort)7); w.Write((ushort)255); w.Write(new byte[8]); });
                Record(writer, 0x00fd, w => { w.Write((ushort)1); w.Write((ushort)0); w.Write((ushort)0); w.Write((uint)7); });
                Record(writer, 0x0203, w => { w.Write((ushort)1); w.Write((ushort)1); w.Write((ushort)0); w.Write(0.1d); });
                Record(writer, 0x0006, w => { w.Write((ushort)1); w.Write((ushort)2); w.Write((ushort)0); w.Write(42d); w.Write((ushort)0); w.Write(0); w.Write((ushort)3); w.Write((byte)0x1e); w.Write((ushort)42); });
                Record(writer, 0x0205, w => { w.Write((ushort)1); w.Write((ushort)3); w.Write((ushort)0); w.Write((byte)7); w.Write((byte)1); });
                Record(writer, 0x0203, w => { w.Write((ushort)1); w.Write((ushort)4); w.Write((ushort)1); w.Write(1d); });
                Record(writer, 0x0205, w => { w.Write((ushort)1); w.Write((ushort)5); w.Write((ushort)0); w.Write((byte)1); w.Write((byte)0); });
                Record(writer, 0x0006, w => { w.Write((ushort)1); w.Write((ushort)6); w.Write((ushort)0); w.Write(new byte[] { 2, 0, 29, 0, 0, 0, 255, 255 }); w.Write((ushort)0); w.Write(0); w.Write((ushort)2); w.Write((byte)0x1c); w.Write((byte)29); });
                Record(writer, 0x000a, w => { });
                long length = data.Position;
                data.Position = boundPosition; writer.Write(sheetOffset); data.Position = length;
                if (!miniStream) writer.Write(new byte[4096 - data.Length]);
                writer.Flush(); workbook = data.ToArray();
            }
            int miniSectors = (workbook.Length + 63) / 64;
            int dataSectors = miniStream ? (miniSectors * 64 + 511) / 512 : 8;
            uint firstData = miniStream ? 3U : 2U;
            using (FileStream file = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (BinaryWriter writer = new BinaryWriter(file))
            {
                byte[] header = new byte[512];
                Array.Copy(new byte[] { 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1 }, header, 8);
                Put16(header, 24, 0x003e); Put16(header, 26, 3); Put16(header, 28, 0xfffe); Put16(header, 30, 9); Put16(header, 32, 6);
                Put32(header, 44, 1); Put32(header, 48, 1); Put32(header, 56, 4096); Put32(header, 60, miniStream ? 2U : 0xfffffffeU); Put32(header, 64, miniStream ? 1U : 0U); Put32(header, 68, 0xfffffffeU);
                for (int i = 0; i < 109; i++) Put32(header, 76 + i * 4, i == 0 ? 0U : 0xffffffffU);
                writer.Write(header);
                for (int i = 0; i < 128; i++)
                {
                    uint value = 0xffffffffU;
                    if (i == 0) value = 0xfffffffdU;
                    else if (i == 1 || miniStream && i == 2) value = 0xfffffffeU;
                    else if (i >= firstData && i < firstData + dataSectors) value = i == firstData + dataSectors - 1 ? 0xfffffffeU : (uint)i + 1;
                    writer.Write(value);
                }
                byte[] entries = new byte[512];
                DirectoryEntry(entries, 0, "Root Entry", 5, miniStream ? firstData : 0xfffffffeU, miniStream ? miniSectors * 64 : 0, 1);
                DirectoryEntry(entries, 128, "Workbook", 2, miniStream ? 0U : firstData, workbook.Length, 0xffffffffU);
                writer.Write(entries);
                if (miniStream) for (int i = 0; i < 128; i++) writer.Write(i < miniSectors ? (i == miniSectors - 1 ? 0xfffffffeU : (uint)i + 1) : 0xffffffffU);
                writer.Write(workbook); writer.Write(new byte[dataSectors * 512 - workbook.Length]);
            }
        }
        private static void Put16(byte[] buffer, int offset, ushort value) { Array.Copy(BitConverter.GetBytes(value), 0, buffer, offset, 2); }
        private static void Put32(byte[] buffer, int offset, uint value) { Array.Copy(BitConverter.GetBytes(value), 0, buffer, offset, 4); }
        private static void DirectoryEntry(byte[] bytes, int offset, string name, byte type, uint start, int size, uint child)
        {
            byte[] text = Encoding.Unicode.GetBytes(name + "\0"); Array.Copy(text, 0, bytes, offset, text.Length);
            Put16(bytes, offset + 64, (ushort)text.Length); bytes[offset + 66] = type; bytes[offset + 67] = 1;
            Put32(bytes, offset + 68, 0xffffffffU); Put32(bytes, offset + 72, 0xffffffffU); Put32(bytes, offset + 76, child);
            Put32(bytes, offset + 116, start); Put32(bytes, offset + 120, (uint)size);
        }
        private static void XlsValues(string directory)
        {
            WorkbookIO io = new WorkbookIO();
            foreach (bool mini in new bool[] { false, true })
            {
                string path = Path.Combine(directory, mini ? "mini.xls" : "regular.xls"); Xls(path, false, mini);
                WorkbookMetadata metadata = io.Inspect(path, 1, 199, None);
                Check(metadata.Sheets.Count == 1 && metadata.Sheets[0].Name == "数据", "OLE " + (mini ? "mini" : "normal") + " chain read");
                Check(metadata.Warnings.Any(w => w.Contains("非标准")), "XLS formula identity limitation explicitly disclosed");
                List<SourceRow> rows = Rows(io, path, "数据", 7, directory);
                Check(rows.Count == 1 && rows[0].RowNumber == 2, "BIFF original row coordinates");
                List<CellData> cells = rows[0].Cells;
                Check(cells[0].Raw == "00123" && cells[0].Kind == "Text", "XLS text leading zeros");
                Check(cells[1].Kind == "Number" && cells[1].Raw == 0.1d.ToString("R", CultureInfo.InvariantCulture), "BIFF double uses roundtrip invariant representation");
                Check(cells[2].Formula && cells[2].HasCachedValue && cells[2].Raw == "42", "standard BIFF FORMULA cached number detected");
                Check(cells[3].Kind == "Error" && cells[3].Raw == "#DIV/0!", "BIFF BOOLERR is not silently empty");
                Check(cells[4].Kind == "Date" && cells[4].Raw.StartsWith("1904-01-02", StringComparison.Ordinal) && cells[4].Date1904 && cells[4].Format.Length > 0, "BIFF 1904 typed date and format");
                Check(cells[5].Kind == "Boolean" && cells[5].Raw == "TRUE", "BIFF boolean");
                Check(cells[6].Formula && cells[6].Kind == "Error" && cells[6].Raw == "#NAME?", "BIFF formula cached error");
            }
            string encrypted = Path.Combine(directory, "encrypted.xls"); Xls(encrypted, true, false);
            Throws<NotSupportedException>(() => io.Inspect(encrypted, 1, 2, None), "BIFF FILEPASS encryption is refused before ExcelDataReader");
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace ExcelWorkbench
{
    // Synthetic ZIP/OOXML and BIFF fixtures; no source workbook or Excel installation is required.
    public static class LateColumnInspectionTests
    {
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string OfficeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly CancellationToken None = CancellationToken.None;
        private static int checks;
        public static void Run()
        {
            checks = 0;
            string directory = Path.Combine(Path.GetTempPath(), "late-column-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try
            {
                LateOoxmlAndExport(directory);
                BlankStyleAndColumnBounds(directory);
                HeaderRowAndPreviewBounds(directory);
                BeyondExecutionRowsAndStaleSelection(directory);
                LateXls(directory);
                Console.WriteLine("LateColumnInspectionTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + "; late P9742, exact blank/duplicate headers, full typed lookup export, style-only bounds, 256/257, >100k metadata, stale guard, XLS, cancellation; synthetic fixtures only");
            }
            finally { Directory.Delete(directory, true); }
        }
        private static void Check(bool condition, string message)
        { checks++; if (!condition) throw new Exception("LateColumnInspectionTests: " + message); }
        private static void Failure<T>(Action action, string text) where T : Exception
        {
            try { action(); }
            catch (T ex) { Check(ex.ToString().Contains(text), "expected " + typeof(T).Name + " containing " + text + ": " + ex.Message); return; }
            throw new Exception("LateColumnInspectionTests: expected " + typeof(T).Name + " containing " + text);
        }
        private static string Hash(string path)
        { using (SHA256 hash = SHA256.Create()) using (Stream input = File.OpenRead(path)) return BitConverter.ToString(hash.ComputeHash(input)); }
        private static string Escape(string text)
        { return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;"); }
        private static string Text(string address, string value)
        { return "<c r=\"" + address + "\" t=\"inlineStr\"><is><t xml:space=\"preserve\">" + Escape(value) + "</t></is></c>"; }
        private static string Row(int number, string cells)
        { return "<row r=\"" + number.ToString(CultureInfo.InvariantCulture) + "\">" + cells + "</row>"; }
        private static void Part(ZipArchive zip, string name, string content)
        { using (Stream stream = zip.CreateEntry(name).Open()) using (StreamWriter writer = new StreamWriter(stream, new UTF8Encoding(false))) writer.Write(content); }
        private static void Xlsx(string path, string rows)
        {
            using (FileStream file = File.Create(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                Part(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>");
                Part(zip, "_rels/.rels", "<Relationships xmlns=\"" + Rel + "\"><Relationship Id=\"book\" Type=\"" + OfficeRel + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Part(zip, "xl/workbook.xml", "<workbook xmlns=\"" + Ns + "\" xmlns:r=\"" + OfficeRel + "\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"sheet\"/></sheets></workbook>");
                Part(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"" + Rel + "\"><Relationship Id=\"sheet\" Type=\"" + OfficeRel + "/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"styles\" Type=\"" + OfficeRel + "/styles\" Target=\"styles.xml\"/></Relationships>");
                Part(zip, "xl/styles.xml", "<styleSheet xmlns=\"" + Ns + "\"><numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"0.000\"/><numFmt numFmtId=\"165\" formatCode=\"yyyy-mm-dd\"/></numFmts><cellXfs count=\"3\"><xf numFmtId=\"0\"/><xf numFmtId=\"164\"/><xf numFmtId=\"165\"/></cellXfs></styleSheet>");
                Part(zip, "xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + Ns + "\"><sheetData>" + rows + "</sheetData></worksheet>");
            }
        }
        private static SimpleSheet Selection(string path, SheetMetadata meta, int headerRow)
        { return new SimpleSheet { FilePath = path, SheetName = meta.Name, HeaderRow = headerRow, Headers = new List<string>(meta.Headers) }; }
        private static SimpleRequest Lookup(string directory, string output, SimpleSheet target, SimpleSheet reference)
        { return new SimpleRequest { Mode = SimpleMode.Lookup, Target = target, Reference = reference, TargetColumn = 0, ReferenceColumn = 0, OutputPath = Path.Combine(directory, output), TempDirectory = directory }; }
        private static XmlDocument Load(ZipArchive zip, string name)
        {
            XmlDocument result = new XmlDocument(); result.XmlResolver = null;
            using (Stream stream = zip.GetEntry(name).Open()) using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) result.Load(reader);
            return result;
        }
        private static XmlElement Cell(XmlDocument sheet, string address)
        { return sheet.SelectSingleNode("//*[local-name()='c' and @r='" + address + "']") as XmlElement; }
        private static string Value(XmlElement cell, IList<string> shared)
        {
            if (cell == null) return "";
            string type = cell.GetAttribute("t"); XmlNode value = cell.SelectSingleNode("*[local-name()='v']");
            if (type == "s") return shared[Int32.Parse(value.InnerText, CultureInfo.InvariantCulture)];
            if (type == "inlineStr") return String.Concat(cell.SelectNodes(".//*[local-name()='t']").Cast<XmlNode>().Select(n => n.InnerText));
            return value == null ? "" : value.InnerText;
        }
        private static void LateOoxmlAndExport(string directory)
        {
            WorkbookIO io = new WorkbookIO(); string path = Path.Combine(directory, "late-P9742.xlsx");
            string headers = Row(1, Text("A1", " Key ") + Text("C1", "原列") + Text("D1", "原列"));
            string early = Row(2, Text("A2", "K1") + "<c r=\"B2\" s=\"1\"><v>12.375</v></c><c r=\"C2\" t=\"b\"><v>1</v></c><c r=\"H2\" s=\"2\"><v>43890</v></c><c r=\"O2\"><f>1+1</f><v>2</v></c>");
            Xlsx(path, headers + early + Row(6, "<c r=\"IV6\" s=\"1\"/>") + Row(9742, Text("A9742", "MISSING") + Text("P9742", "001234567890123456")));
            string hash = Hash(path); WorkbookMetadata book = io.InspectSimple(path, 1, 5, None); SheetMetadata meta = book.Sheets[0];
            Check(meta.Headers.Count == 16 && meta.HeaderCells.Count == 16, "late P fixes physical width to 16");
            Check(meta.Headers[0] == " Key " && meta.Headers[1] == "" && meta.Headers[2] == "原列" && meta.Headers[3] == "原列", "exact whitespace/internal blank/duplicate original headers retained");
            Check(meta.Headers.Skip(4).All(h => h == ""), "tail placeholders stay empty, no fabricated names");
            Check(meta.Preview.Count == 5 && meta.Preview.All(r => r.Count == 16), "only first five physical data rows, padded to final width");
            Check(meta.Preview[0][1].Raw == "12.375" && meta.Preview[4].All(c => c.Raw == ""), "preview original value and internal physical blanks retained");
            Check(book.Warnings.Any(w => w.Contains("late-P9742.xlsx") && w.Contains("Sheet1") && w.Contains("P列（首见第9742行）") && w.Contains("未自动命名")), "specific late-column warning has file, sheet, P and first physical row");
            Check(!book.Warnings.Any(w => w.Contains("IV列")), "styled empty IV does not expand data width or warning");
            Check(meta.RowHint >= 9742, "scan records late physical last-value row without dimension");
            SimpleSheet selected = Selection(path, meta, 1); List<SourceRow> raw = io.ReadSimple(selected, directory, 100000, None).ToList();
            Check(raw.Count == 2 && raw[0].RowNumber == 2 && raw[1].RowNumber == 9742 && raw.All(r => r.Cells.Count == 16), "ReadSimple includes late data with original physical coordinates");
            Check(raw[1].Cells[15].Raw == "001234567890123456", "late long text unchanged");
            string reference = Path.Combine(directory, "reference.xlsx"); Xlsx(reference, Row(1, Text("A1", "key")) + Row(2, Text("A2", "K1")));
            SimpleRequest request = Lookup(directory, "late-result.xlsx", selected, Selection(reference, io.InspectSimple(reference, 1, 5, None).Sheets[0], 1));
            SimpleOutcome outcome = new SimpleWorkflow().Run(request, null, None);
            Check(outcome.Rows == 9741 && outcome.Headers.Count == 17 && outcome.DuplicateRows == 1 && outcome.UniqueRows == 1 && outcome.EmptyRows == 9739, "lookup fills internal rows and marks every original row once");
            Check(Hash(path) == hash, "inspection, read and export never change source bytes");
            using (FileStream file = File.OpenRead(request.OutputPath)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                XmlDocument output = Load(zip, "xl/worksheets/sheet1.xml"); List<string> shared = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null)
                    foreach (XmlNode item in Load(zip, "xl/sharedStrings.xml").SelectNodes("//*[local-name()='si']")) shared.Add(String.Concat(item.SelectNodes(".//*[local-name()='t']").Cast<XmlNode>().Select(n => n.InnerText)));
                Check(Load(zip, "xl/workbook.xml").SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']").Count == 1, "one result worksheet only");
                Check(output.SelectNodes("//*[local-name()='row']").Count == 9742, "independent XML complete output row count");
                Check(Value(Cell(output, "A1"), shared) == " Key " && Value(Cell(output, "B1"), shared) == "" && Value(Cell(output, "P1"), shared) == "", "independent exact header blanks retained");
                Check(Value(Cell(output, "P9742"), shared) == "001234567890123456" && Cell(output, "P9742").GetAttribute("t") == "inlineStr", "late text value/type retained in exported P");
                Check(Value(Cell(output, "Q2"), shared) == "重复" && Value(Cell(output, "Q3"), shared) == "空白" && Value(Cell(output, "Q9742"), shared) == "未重复", "independent status and physical order verification");
                Check(Value(Cell(output, "B2"), shared) == "12.375" && Cell(output, "B2").GetAttribute("t") != "inlineStr", "non-key numeric value remains typed");
                Check(Value(Cell(output, "H2"), shared) == "43890" && Cell(output, "H2").HasAttribute("s"), "date serial and format style remain present");
                Check(Cell(output, "C2").GetAttribute("t") == "b" && Value(Cell(output, "C2"), shared) == "1", "non-key boolean preserved");
                Check(Value(Cell(output, "O2"), shared) == "2" && Cell(output, "O2").SelectSingleNode("*[local-name()='f']") == null, "cached formula exports value, no executable formula");
                string styles = Load(zip, "xl/styles.xml").OuterXml; Check(styles.Contains("0.000") && styles.Contains("yyyy-mm-dd"), "numeric/date custom formats retained");
            }
            Check(outcome.Warnings.Any(w => w.Contains("公式")), "cached formula user warning retained");
        }
        private static void BlankStyleAndColumnBounds(string directory)
        {
            WorkbookIO io = new WorkbookIO(); string path = Path.Combine(directory, "style-only.xlsx");
            Xlsx(path, Row(1, Text("A1", "H") + "<c r=\"XFD1\" s=\"1\"/>") + Row(2, Text("A2", "V") + "<c r=\"XFD2\" s=\"1\"/>") + Row(9742, "<c r=\"IV9742\" s=\"2\"/>") + Row(100002, "<c r=\"XFD100002\" s=\"2\"/>"));
            WorkbookMetadata book = io.InspectSimple(path, 1, 5, None); Check(book.Sheets[0].Headers.Count == 1, "style-only XFD header/data cells do not widen");
            Check(!book.Warnings.Any(w => w.Contains("表头为空") || w.Contains("XFD列")), "no empty-header warning for style-only XFD cells");
            SimpleSheet styleSelection = Selection(path, book.Sheets[0], 1);
            List<SourceRow> styleRows = io.ReadSimple(styleSelection, directory, 100000, None).ToList();
            Check(styleRows.Count == 1 && styleRows[0].RowNumber == 2 && styleRows[0].Cells.Count == 1, "execution ignores only empty XFD, including styled trailing area beyond 100k");
            SimpleOutcome styled = new SimpleWorkflow().Run(Lookup(directory, "style-result.xlsx", styleSelection, styleSelection), null, None);
            Check(styled.Rows == 1 && styled.Headers.Count == 2 && styled.DuplicateRows == 1, "complete lookup executes and exports with styled empty XFD");
            string max = Path.Combine(directory, "max-IV.xlsx"); Xlsx(max, Row(1, Text("A1", "H")) + Row(9742, Text("IV9742", "last")));
            WorkbookMetadata widest = io.InspectSimple(max, 1, 0, None); Check(widest.Sheets[0].Headers.Count == 256 && widest.Sheets[0].Preview.Count == 0, "256 physical columns accepted with zero preview");
            Check(widest.Warnings.Any(w => w.Contains("IV列（首见第9742行）")), "256th data column explicitly identified");
            string over = Path.Combine(directory, "over-IW.xlsx"); Xlsx(over, Row(1, Text("A1", "H")) + Row(9742, Text("IW9742", "too wide")));
            Failure<InvalidDataException>(delegate { io.InspectSimple(over, 1, 5, None); }, "第9742行的IW列");
            Failure<InvalidDataException>(delegate { io.ReadSimple(new SimpleSheet { FilePath = over, SheetName = "Sheet1", Headers = new List<string> { "H" } }, directory, 100000, None).ToList(); }, "第9742行的IW列");
            string[] nonempty = { Text("IW9742", " "), Text("IW9742", "--"), "<c r=\"IW9742\" t=\"str\"><f>IF(1=1,\"\",\"x\")</f><v></v></c>", "<c r=\"IW9742\" t=\"e\"/>" };
            foreach (string cell in nonempty)
            {
                Xlsx(over, Row(1, Text("A1", "H")) + Row(9742, cell));
                Failure<InvalidDataException>(delegate { io.InspectSimple(over, 1, 0, None); }, "第9742行的IW列");
                Failure<InvalidDataException>(delegate { io.ReadSimple(new SimpleSheet { FilePath = over, SheetName = "Sheet1", Headers = new List<string> { "H" } }, directory, 100000, None).ToList(); }, "第9742行的IW列");
            }
            string formula = Path.Combine(directory, "empty-formula.xlsx"); Xlsx(formula, Row(1, Text("A1", "H")) + Row(9742, "<c r=\"P9742\" t=\"str\"><f>IF(1=1,\"\",\"x\")</f><v></v></c>"));
            Check(io.InspectSimple(formula, 1, 0, None).Sheets[0].Headers.Count == 16, "empty cached formula is real data and widens");
        }
        private static void HeaderRowAndPreviewBounds(string directory)
        {
            WorkbookIO io = new WorkbookIO(); string path = Path.Combine(directory, "header-offset.xlsx");
            Xlsx(path, Row(1, Text("P1", "title outside selected table")) + Row(3, Text("A3", "H") + Text("C3", "C")) + Row(5, Text("A5", "V")) + Row(9000, Text("D9000", "late")));
            SheetMetadata meta = io.InspectSimple(path, 3, 5, None).Sheets[0];
            Check(meta.Headers.Count == 4 && meta.Headers[1] == "" && meta.Headers[3] == "", "non-default header offset retains internal/tail blanks and ignores earlier title width");
            Check(meta.Preview.Count == 2 && meta.Preview[0].All(c => c.Raw == "") && meta.Preview[1][0].Raw == "V", "sparse early preview uses physical positions and excludes later rows");
            string many = Path.Combine(directory, "preview-cap.xlsx"); StringBuilder rows = new StringBuilder(Row(1, Text("A1", "H")));
            for (int i = 2; i <= 30; i++) rows.Append(Row(i, Text("A" + i.ToString(CultureInfo.InvariantCulture), "R" + i.ToString(CultureInfo.InvariantCulture))));
            rows.Append(Row(1000, Text("P1000", "late"))); Xlsx(many, rows.ToString());
            SheetMetadata cap = io.InspectSimple(many, 1, 999, None).Sheets[0]; Check(cap.Preview.Count == 20 && cap.Preview.All(r => r.Count == 16), "preview hard cap of 20 independent of full width scan");
            using (CancellationTokenSource cancelled = new CancellationTokenSource())
            { cancelled.Cancel(); Failure<OperationCanceledException>(delegate { io.InspectSimple(path, 3, 5, cancelled.Token); }, ""); }
        }
        private static void BeyondExecutionRowsAndStaleSelection(string directory)
        {
            WorkbookIO io = new WorkbookIO(); string path = Path.Combine(directory, "over-100k.xlsx");
            Xlsx(path, Row(1, Text("A1", "H")) + Row(2, Text("A2", "K")) + Row(100002, Text("P100002", "late")));
            WorkbookMetadata book = io.InspectSimple(path, 1, 5, None); Check(book.Sheets[0].Headers.Count == 16 && book.Sheets[0].RowHint >= 100002, ">100k physical rows accepted for metadata/header editing");
            SimpleSheet selected = Selection(path, book.Sheets[0], 1);
            Failure<InvalidDataException>(delegate { io.ReadSimple(selected, directory, 100000, None).ToList(); }, "100000");
            string reference = Path.Combine(directory, "limit-reference.xlsx"); Xlsx(reference, Row(1, Text("A1", "H")) + Row(2, Text("A2", "K")));
            SimpleRequest request = Lookup(directory, "old-result.xlsx", selected, Selection(reference, io.InspectSimple(reference, 1, 0, None).Sheets[0], 1));
            File.WriteAllText(request.OutputPath, "existing result must survive"); string old = Hash(request.OutputPath);
            Failure<InvalidDataException>(delegate { new SimpleWorkflow().Run(request, null, None); }, "100000");
            Check(Hash(request.OutputPath) == old, "execution-row failure preserves existing output");
            Check(Directory.GetDirectories(directory).Length == 0, "workflow private snapshot/spool cleaned on failure");
            string stale = Path.Combine(directory, "stale.xlsx"); Xlsx(stale, Row(1, Text("A1", "H")) + Row(2, Text("A2", "K")));
            SimpleSheet before = Selection(stale, io.InspectSimple(stale, 1, 5, None).Sheets[0], 1);
            Xlsx(stale, Row(1, Text("A1", "H")) + Row(2, Text("A2", "K")) + Row(9742, Text("P9742", "new data")));
            Failure<InvalidDataException>(delegate { io.ReadSimple(before, directory, 100000, None).ToList(); }, "P列");
            using (CancellationTokenSource cancelled = new CancellationTokenSource())
            { cancelled.Cancel(); Failure<OperationCanceledException>(delegate { new SimpleWorkflow().Run(request, null, cancelled.Token); }, ""); }
            Check(Hash(request.OutputPath) == old, "cancel before export preserves old output");
        }
        private static void LateXls(string directory)
        {
            WorkbookIO io = new WorkbookIO(); string path = Path.Combine(directory, "late-P9742.xls"); HSSFWorkbook book = new HSSFWorkbook();
            try
            {
                ISheet sheet = book.CreateSheet("Sheet1"); sheet.CreateRow(0).CreateCell(0).SetCellValue(" Key ");
                sheet.CreateRow(1).CreateCell(0).SetCellValue("K"); sheet.CreateRow(9741).CreateCell(15).SetCellValue("001234567890123456");
                ICell blank = sheet.CreateRow(10000).CreateCell(255, CellType.Blank); ICellStyle style = book.CreateCellStyle(); style.DataFormat = book.CreateDataFormat().GetFormat("0.000"); blank.CellStyle = style;
                using (FileStream output = File.Create(path)) book.Write(output);
            }
            finally { book.Close(); }
            string hash = Hash(path); WorkbookMetadata meta = io.InspectSimple(path, 1, 5, None);
            Check(meta.Sheets[0].Headers.Count == 16 && meta.Sheets[0].Headers[0] == " Key ", "XLS full scan finds P and ignores styled empty IV");
            Check(meta.Warnings.Any(w => w.Contains("P列（首见第9742行）") && w.Contains("late-P9742.xls")), "XLS exact late location warning");
            Check(meta.Sheets[0].Preview.Count <= 5 && meta.Sheets[0].Preview.All(r => r.Count == 16), "XLS preview stays bounded and has common physical width");
            List<SourceRow> rows = io.ReadSimple(Selection(path, meta.Sheets[0], 1), directory, 100000, None).ToList();
            Check(rows.Count == 2 && rows[1].RowNumber == 9742 && rows[1].Cells[15].Raw == "001234567890123456", "XLS late whole-row data preserved");
            Check(Hash(path) == hash, "XLS source bytes unchanged");
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using V = ExcelWorkbench.FillFixture.Value;
using S = ExcelWorkbench.FillFixture.Sheet;

namespace ExcelWorkbench
{
    // Synthetic packages only. This oracle never calls production normalization, readers or exporters.
    internal static class FillFixture
    {
        internal const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        internal const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        internal static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        internal static readonly string[] Formats = { "", "0.00E+00", "yyyy-mm-dd", "0.000000000000000", "#,##0.00", "000000", "yyyy-mm-dd hh:mm:ss", "hh:mm:ss", "[h]:mm:ss", "0.00;yyyy-mm-dd", "MMM h:mm", "mm", "[m]", "[mm]", "[s]", "mm:[ss]", "yyyy-mm-dd [h]", "yyyy-mm-dd [m]" };
        internal static long Assertions;

        internal sealed class Value
        {
            public string Kind = "Text", Raw = "", Formula;
            public int Style;
            public bool Cache = true, Date1904;
        }
        internal sealed class Sheet
        {
            public string Name;
            public string[] Headers;
            public int HeaderRow = 1, RowCount, BodyColumns, TrailingBlankRow, StyledHeaderColumn;
            public Func<int, int, Value> Get;
        }
        internal static Value T(string raw) { return new Value { Raw = raw ?? "" }; }
        internal static Value N(string raw, int style) { return new Value { Kind = "Number", Raw = raw, Style = style }; }
        internal static Value D(string raw) { return new Value { Kind = "Date", Raw = raw }; }
        internal static Value B(bool value) { return new Value { Kind = "Boolean", Raw = value ? "TRUE" : "FALSE" }; }
        internal static Value E(string raw) { return new Value { Kind = "Error", Raw = raw }; }
        internal static Value F(string kind, string cache, string formula, bool hasCache)
        { return new Value { Kind = kind, Raw = cache ?? "", Formula = formula, Cache = hasCache }; }
        internal static Value[] Texts(params string[] values)
        { Value[] row = new Value[values.Length]; for (int i = 0; i < row.Length; i++) row[i] = T(values[i]); return row; }
        internal static Sheet Matrix(string name, string[] headers, params Value[][] rows)
        {
            return new Sheet { Name = name, Headers = headers, RowCount = rows.Length, BodyColumns = headers.Length,
                Get = delegate(int row, int column) { return rows[row] == null || column >= rows[row].Length ? null : rows[row][column]; } };
        }
        internal static void WriteEntry(ZipArchive archive, string path, Action<XmlWriter> body)
        {
            using (Stream stream = archive.CreateEntry(path, CompressionLevel.Fastest).Open())
            using (XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, NewLineHandling = NewLineHandling.Entitize }))
            { writer.WriteStartDocument(); body(writer); writer.WriteEndDocument(); }
        }
        internal static void Relationship(XmlWriter x, string id, string type, string target)
        { x.WriteStartElement("Relationship", PackageRelNs); x.WriteAttributeString("Id", id); x.WriteAttributeString("Type", RelNs + "/" + type); x.WriteAttributeString("Target", target); x.WriteEndElement(); }
        internal static string Address(int column, int row)
        {
            string letters = ""; int c = column + 1;
            while (c > 0) { c--; letters = ((char)('A' + c % 26)).ToString() + letters; c /= 26; }
            return letters + row.ToString(Invariant);
        }
        internal static string EncodeText(string text)
        { return Regex.Replace(text, @"_x[0-9A-Fa-f]{4}_", delegate(Match match) { return "_x005F_" + match.Value.Substring(1); }); }
        internal static string DecodeText(string text)
        { return Regex.Replace(text, @"_x([0-9A-Fa-f]{4})_", delegate(Match match) { return ((char)Int32.Parse(match.Groups[1].Value, NumberStyles.HexNumber, Invariant)).ToString(); }); }
        internal static void WriteCell(XmlWriter x, int column, int row, Value value)
        {
            if (value == null) return;
            x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", Address(column, row));
            if (value.Style > 0) x.WriteAttributeString("s", value.Style.ToString(Invariant));
            if (value.Kind == "Text") x.WriteAttributeString("t", value.Formula == null ? "inlineStr" : "str");
            else if (value.Kind == "Date") x.WriteAttributeString("t", "d");
            else if (value.Kind == "Boolean") x.WriteAttributeString("t", "b");
            else if (value.Kind == "Error") x.WriteAttributeString("t", "e");
            if (value.Formula != null) x.WriteElementString("f", MainNs, value.Formula);
            if (value.Cache)
            {
                if (value.Kind == "Text" && value.Formula == null)
                { x.WriteStartElement("is", MainNs); x.WriteStartElement("t", MainNs); x.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"); x.WriteString(EncodeText(value.Raw)); x.WriteEndElement(); x.WriteEndElement(); }
                else x.WriteElementString("v", MainNs, value.Kind == "Boolean" ? (value.Raw == "TRUE" ? "1" : "0") : value.Kind == "Text" ? EncodeText(value.Raw) : value.Raw);
            }
            x.WriteEndElement();
        }
        internal static void WriteBook(string path, bool date1904, params Sheet[] sheets)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create, false))
            {
                WriteEntry(zip, "[Content_Types].xml", delegate(XmlWriter x)
                {
                    const string ns = "http://schemas.openxmlformats.org/package/2006/content-types";
                    x.WriteStartElement("Types", ns);
                    x.WriteStartElement("Default", ns); x.WriteAttributeString("Extension", "rels"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml"); x.WriteEndElement();
                    x.WriteStartElement("Default", ns); x.WriteAttributeString("Extension", "xml"); x.WriteAttributeString("ContentType", "application/xml"); x.WriteEndElement();
                    foreach (string part in new[] { "workbook", "styles" })
                    { x.WriteStartElement("Override", ns); x.WriteAttributeString("PartName", "/xl/" + part + ".xml"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml." + (part == "workbook" ? "sheet.main" : "styles") + "+xml"); x.WriteEndElement(); }
                    for (int i = 0; i < sheets.Length; i++)
                    { x.WriteStartElement("Override", ns); x.WriteAttributeString("PartName", "/xl/worksheets/sheet" + (i + 1).ToString(Invariant) + ".xml"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"); x.WriteEndElement(); }
                    x.WriteEndElement();
                });
                WriteEntry(zip, "_rels/.rels", delegate(XmlWriter x) { x.WriteStartElement("Relationships", PackageRelNs); Relationship(x, "book", "officeDocument", "xl/workbook.xml"); x.WriteEndElement(); });
                WriteEntry(zip, "xl/workbook.xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("workbook", MainNs); x.WriteAttributeString("xmlns", "r", null, RelNs);
                    x.WriteStartElement("workbookPr", MainNs); x.WriteAttributeString("date1904", date1904 ? "1" : "0"); x.WriteEndElement();
                    x.WriteStartElement("sheets", MainNs);
                    for (int i = 0; i < sheets.Length; i++)
                    { x.WriteStartElement("sheet", MainNs); x.WriteAttributeString("name", sheets[i].Name); x.WriteAttributeString("sheetId", (i + 1).ToString(Invariant)); x.WriteAttributeString("r", "id", RelNs, "sheet" + (i + 1).ToString(Invariant)); x.WriteEndElement(); }
                    x.WriteEndElement(); x.WriteEndElement();
                });
                WriteEntry(zip, "xl/_rels/workbook.xml.rels", delegate(XmlWriter x)
                {
                    x.WriteStartElement("Relationships", PackageRelNs);
                    for (int i = 0; i < sheets.Length; i++) Relationship(x, "sheet" + (i + 1).ToString(Invariant), "worksheet", "worksheets/sheet" + (i + 1).ToString(Invariant) + ".xml");
                    Relationship(x, "styles", "styles", "styles.xml"); x.WriteEndElement();
                });
                WriteEntry(zip, "xl/styles.xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("styleSheet", MainNs); x.WriteStartElement("numFmts", MainNs); x.WriteAttributeString("count", (Formats.Length - 1).ToString(Invariant));
                    for (int i = 1; i < Formats.Length; i++)
                    { x.WriteStartElement("numFmt", MainNs); x.WriteAttributeString("numFmtId", (163 + i).ToString(Invariant)); x.WriteAttributeString("formatCode", Formats[i]); x.WriteEndElement(); }
                    x.WriteEndElement();
                    x.WriteStartElement("fonts", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("font", MainNs); x.WriteStartElement("sz", MainNs); x.WriteAttributeString("val", "11"); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("fills", MainNs); x.WriteAttributeString("count", "2");
                    foreach (string pattern in new[] { "none", "gray125" }) { x.WriteStartElement("fill", MainNs); x.WriteStartElement("patternFill", MainNs); x.WriteAttributeString("patternType", pattern); x.WriteEndElement(); x.WriteEndElement(); }
                    x.WriteEndElement(); x.WriteStartElement("borders", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("border", MainNs); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("cellStyleXfs", MainNs); x.WriteAttributeString("count", "1"); WriteXf(x, 0); x.WriteEndElement();
                    x.WriteStartElement("cellXfs", MainNs); x.WriteAttributeString("count", Formats.Length.ToString(Invariant));
                    for (int i = 0; i < Formats.Length; i++) WriteXf(x, i == 0 ? 0 : 163 + i);
                    x.WriteEndElement(); x.WriteStartElement("cellStyles", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("cellStyle", MainNs); x.WriteAttributeString("name", "Normal"); x.WriteAttributeString("xfId", "0"); x.WriteAttributeString("builtinId", "0"); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
                });
                for (int i = 0; i < sheets.Length; i++)
                {
                    Sheet sheet = sheets[i];
                    WriteEntry(zip, "xl/worksheets/sheet" + (i + 1).ToString(Invariant) + ".xml", delegate(XmlWriter x)
                    {
                        x.WriteStartElement("worksheet", MainNs); x.WriteStartElement("sheetData", MainNs);
                        if (sheet.HeaderRow > 1) { x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", "1"); WriteCell(x, 0, 1, T("Preamble, not a header or data row")); x.WriteEndElement(); }
                        x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", sheet.HeaderRow.ToString(Invariant));
                        for (int c = 0; c < sheet.Headers.Length; c++) WriteCell(x, c, sheet.HeaderRow, T(sheet.Headers[c]));
                        if (sheet.StyledHeaderColumn > sheet.Headers.Length)
                        { x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", Address(sheet.StyledHeaderColumn - 1, sheet.HeaderRow)); x.WriteAttributeString("s", "2"); x.WriteEndElement(); }
                        x.WriteEndElement();
                        for (int r = 0; r < sheet.RowCount; r++)
                        {
                            // Omit fully empty rows so the application must reconstruct gaps from physical row numbers.
                            Value[] values = new Value[sheet.BodyColumns]; bool nonempty = false;
                            for (int c = 0; c < values.Length; c++) { values[c] = sheet.Get(r, c); if (values[c] != null) nonempty = true; }
                            if (!nonempty) continue;
                            int physical = sheet.HeaderRow + r + 1; x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", physical.ToString(Invariant));
                            for (int c = 0; c < values.Length; c++) WriteCell(x, c, physical, values[c]); x.WriteEndElement();
                        }
                        if (sheet.TrailingBlankRow > sheet.HeaderRow + sheet.RowCount)
                        { x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", sheet.TrailingBlankRow.ToString(Invariant)); x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", Address(0, sheet.TrailingBlankRow)); x.WriteAttributeString("s", "2"); x.WriteEndElement(); x.WriteEndElement(); }
                        x.WriteEndElement(); x.WriteEndElement();
                    });
                }
            }
        }
        internal static void WriteXf(XmlWriter x, int numFmt)
        {
            x.WriteStartElement("xf", MainNs); x.WriteAttributeString("numFmtId", numFmt.ToString(Invariant)); x.WriteAttributeString("fontId", "0"); x.WriteAttributeString("fillId", "0"); x.WriteAttributeString("borderId", "0");
            if (numFmt != 0) x.WriteAttributeString("applyNumberFormat", "1"); x.WriteEndElement();
        }
        internal sealed class ReadCell
        {
            public string Kind = "Empty", Raw = "", Format = "";
            public bool Formula;
        }
        internal static XmlReaderSettings ReaderSettings()
        { return new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }; }
        internal static XmlDocument LoadPart(ZipArchive zip, string part)
        {
            ZipArchiveEntry entry = zip.GetEntry(part); Check(entry != null, "XLSX part exists: " + part);
            XmlDocument result = new XmlDocument(); result.XmlResolver = null;
            using (Stream stream = entry.Open()) using (XmlReader reader = XmlReader.Create(stream, ReaderSettings())) result.Load(reader);
            return result;
        }
        internal static string TextRuns(XmlNode node)
        {
            StringBuilder text = new StringBuilder();
            foreach (XmlNode run in node.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")) text.Append(run.InnerText);
            return DecodeText(text.ToString());
        }
        internal static List<string> ReadStyles(ZipArchive zip)
        {
            List<string> result = new List<string>(); if (zip.GetEntry("xl/styles.xml") == null) { result.Add(""); return result; }
            XmlDocument styles = LoadPart(zip, "xl/styles.xml"); Dictionary<int, string> formats = new Dictionary<int, string>();
            formats[0] = ""; formats[1] = "0"; formats[2] = "0.00"; formats[3] = "#,##0"; formats[4] = "#,##0.00"; formats[11] = "0.00E+00"; formats[14] = "mm-dd-yy"; formats[22] = "m/d/yy h:mm"; formats[49] = "@";
            foreach (XmlElement format in styles.SelectNodes("//*[local-name()='numFmt']")) formats[Int32.Parse(format.GetAttribute("numFmtId"), Invariant)] = format.GetAttribute("formatCode");
            foreach (XmlElement xf in styles.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']"))
            { string value; int id = Int32.Parse(xf.GetAttribute("numFmtId"), Invariant); result.Add(formats.TryGetValue(id, out value) ? value : "builtin:" + id.ToString(Invariant)); }
            return result;
        }
        internal static int ColumnIndex(string reference)
        {
            int result = 0, letters = 0;
            foreach (char character in reference) { if (character < 'A' || character > 'Z') break; result = checked(result * 26 + character - 'A' + 1); letters++; }
            Check(letters > 0, "cell has coordinate: " + reference); return result - 1;
        }
        internal static ReadCell ReadValue(XmlElement element, IList<string> styles, IList<string> shared)
        {
            ReadCell result = new ReadCell(); result.Formula = element.SelectSingleNode("*[local-name()='f']") != null;
            string style = element.GetAttribute("s"); int styleIndex = style.Length == 0 ? 0 : Int32.Parse(style, Invariant);
            Check(styleIndex >= 0 && styleIndex < styles.Count, "valid output style index"); result.Format = styles[styleIndex];
            string type = element.GetAttribute("t"); XmlNode value = element.SelectSingleNode("*[local-name()='v']");
            if (type == "inlineStr") { result.Kind = "Text"; result.Raw = TextRuns(element); }
            else if (type == "s") { Check(value != null, "shared string has index"); int index = Int32.Parse(value.InnerText, Invariant); Check(index >= 0 && index < shared.Count, "shared string index in range"); result.Kind = "Text"; result.Raw = shared[index]; }
            else if (value != null)
            {
                result.Raw = value.InnerText;
                if (type == "str") { result.Kind = "Text"; result.Raw = DecodeText(result.Raw); }
                else if (type == "b") { result.Kind = "Boolean"; result.Raw = result.Raw == "1" || result.Raw == "true" ? "TRUE" : "FALSE"; }
                else if (type == "e") result.Kind = "Error";
                else if (type == "d") result.Kind = "Date";
                else result.Kind = "Number";
            }
            return result;
        }
        internal static void Verify(string path, IList<string> headers, int rowCount, Func<int, int, Value> expected)
        {
            using (FileStream file = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                XmlDocument book = LoadPart(zip, "xl/workbook.xml"); XmlNodeList sheets = book.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']");
                Check(sheets.Count == 1, "output has exactly ONE worksheet; no audit/raw/canonical detail sheets");
                Check(((XmlElement)sheets[0]).GetAttribute("name") == "结果", "output sheet name");
                XmlElement property = book.SelectSingleNode("//*[local-name()='workbookPr']") as XmlElement;
                bool date1904 = property != null && (property.GetAttribute("date1904") == "1" || property.GetAttribute("date1904") == "true");
                string relation = ((XmlElement)sheets[0]).GetAttribute("id", RelNs), target = null;
                XmlDocument relationships = LoadPart(zip, "xl/_rels/workbook.xml.rels");
                foreach (XmlElement rel in relationships.SelectNodes("//*[local-name()='Relationship']")) if (rel.GetAttribute("Id") == relation) target = rel.GetAttribute("Target");
                Check(target != null, "worksheet relation resolves");
                string sheetPart = new Uri(new Uri("http://fixture/xl/workbook.xml"), target).AbsolutePath.TrimStart('/');
                List<string> shared = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null)
                    foreach (XmlNode item in LoadPart(zip, "xl/sharedStrings.xml").SelectNodes("//*[local-name()='sst']/*[local-name()='si']")) shared.Add(TextRuns(item));
                List<string> styles = ReadStyles(zip); ZipArchiveEntry entry = zip.GetEntry(sheetPart); Check(entry != null, "output worksheet part exists");
                int previous = 0;
                using (Stream stream = entry.Open()) using (XmlReader reader = XmlReader.Create(stream, ReaderSettings()))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row") continue;
                        int physical = Int32.Parse(reader.GetAttribute("r"), Invariant);
                        Check(physical > previous && physical <= rowCount + 1, "strict output physical row order/count");
                        while (previous + 1 < physical)
                        { previous++; Check(previous > 1, "header row must exist at physical row 1"); VerifyRow(new ReadCell[headers.Count], previous, headers, expected, date1904); }
                        XmlDocument row = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
                        using (XmlReader subtree = reader.ReadSubtree()) row.Load(subtree);
                        ReadCell[] cells = new ReadCell[headers.Count];
                        foreach (XmlElement cell in row.SelectNodes("/*[local-name()='row']/*[local-name()='c']"))
                        {
                            string reference = cell.GetAttribute("r"); int column = ColumnIndex(reference);
                            Check(column < headers.Count && reference == Address(column, physical), "exact physical cell coordinate: " + reference);
                            Check(cells[column] == null, "no duplicate output cell coordinate");
                            cells[column] = ReadValue(cell, styles, shared);
                        }
                        VerifyRow(cells, physical, headers, expected, date1904); previous = physical;
                    }
                }
                Check(previous == rowCount + 1, "complete output reload row count including internal blanks");
            }
        }
        internal static void VerifyRow(ReadCell[] cells, int physical, IList<string> headers, Func<int, int, Value> expected, bool date1904)
        {
            for (int c = 0; c < headers.Count; c++) VerifyCell(cells[c], physical == 1 ? T(headers[c]) : expected(physical - 2, c), date1904, Address(c, physical));
        }
        internal static decimal Numeric(string raw) { return Decimal.Parse(raw, NumberStyles.Float, Invariant); }
        internal static void VerifyCell(ReadCell actual, Value expected, bool date1904, string at)
        {
            actual = actual ?? new ReadCell(); Check(!actual.Formula, at + " output must contain cached values, never executable formulas");
            if (expected == null || (expected.Kind == "Text" && expected.Raw.Length == 0))
            { Check(actual.Kind == "Empty" || (actual.Kind == "Text" && actual.Raw.Length == 0), at + " blank value retained"); return; }
            if (expected.Kind == "Date")
            {
                Check(actual.Kind == "Number", at + " ISO source date exports as Excel 2007 compatible numeric date");
                Check(actual.Format.IndexOf('y') >= 0 && actual.Format.IndexOf('d') >= 0, at + " date number format retained");
                DateTime date = DateTime.Parse(expected.Raw, Invariant, DateTimeStyles.RoundtripKind);
                decimal serial = (date.Ticks - new DateTime(1899, 12, 31).Ticks) / (decimal)TimeSpan.TicksPerDay;
                if (date >= new DateTime(1900, 3, 1)) serial += 1m;
                Check(Math.Abs(Numeric(actual.Raw) + (date1904 ? 1462m : 0m) - serial) < 0.00000001m, at + " exact date/time value retained"); return;
            }
            Check(actual.Kind == expected.Kind, at + " stored cell type expected " + expected.Kind + " got " + actual.Kind);
            if (expected.Kind == "Number")
            {
                decimal value = Numeric(expected.Raw), stored = Numeric(actual.Raw);
                bool date = expected.Style == 2 || expected.Style == 6 || expected.Style == 10 || expected.Style == 11; // Explicit independent fixture oracle: MMM h:mm and standalone mm are calendar formats.
                if (date) { if (expected.Date1904) value += 1462m; if (date1904) stored += 1462m; }
                Check(stored == value, at + " exact stored numeric precision/date-system conversion; expected " + value.ToString(Invariant) + " got " + stored.ToString(Invariant));
                if (expected.Style > 0) Check(actual.Format == Formats[expected.Style], at + " original numeric/date number format retained");
            }
            else Check(actual.Raw == expected.Raw, at + " exact original text/boolean/error value retained");
        }
        internal static void Check(bool value, string reason)
        { Assertions++; if (!value) throw new InvalidOperationException("Fill independent oracle: " + reason); }
        internal static string Hash(string path)
        { using (SHA256 h = SHA256.Create()) using (Stream s = File.OpenRead(path)) return BitConverter.ToString(h.ComputeHash(s)); }
        internal sealed class Stamp
        {
            private readonly string path, hash;
            private readonly DateTime time;
            internal Stamp(string file) { path = file; hash = Hash(file); time = File.GetLastWriteTimeUtc(file); }
            internal void AssertSame() { Check(Hash(path) == hash, "SHA256 unchanged: " + Path.GetFileName(path)); Check(File.GetLastWriteTimeUtc(path) == time, "mtime unchanged: " + Path.GetFileName(path)); }
        }
        internal static SimpleSheet Select(string path, S sheet)
        { return new SimpleSheet { FilePath = path, SheetName = sheet.Name, HeaderRow = sheet.HeaderRow, Headers = new List<string>(sheet.Headers) }; }
        internal static SimpleFillSource Source(string path, S sheet, int key, int value)
        { return new SimpleFillSource { Sheet = Select(path, sheet), KeyColumn = key, ValueColumn = value }; }
        internal static string Root(string suffix)
        { string p = Path.Combine(Path.GetTempPath(), "EWFill-" + suffix + "-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(p); return p; }
        internal static void EmptyCache(string path)
        { Check(!Directory.Exists(path) || Directory.GetFileSystemEntries(path).Length == 0, "all session cache removed"); }
        internal sealed class InlineProgress : IProgress<WorkProgress>
        {
            private readonly Action<WorkProgress> action;
            internal InlineProgress(Action<WorkProgress> value) { action = value; }
            public void Report(WorkProgress p) { action(p); }
        }
    }

    public static class SimpleFillWorkflowTests
    {
        // Labels confirmed with the lead; all value expectations are independent of Preview.
        internal const string Filled = "已回填", Kept = "保留原值", Missing = "未找到", Empty = "空键", Conflict = "冲突", Review = "需核对";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static void Check(bool value, string reason) { FillFixture.Check(value, reason); }
        private static V T(string text) { return FillFixture.T(text); }
        private static V N(string text, int style) { return FillFixture.N(text, style); }
        private static V[] R(params string[] text) { return FillFixture.Texts(text); }
        private static S Matrix(string name, string[] headers, params V[][] rows) { return FillFixture.Matrix(name, headers, rows); }
        private static string Book(string root, string name, bool epoch, params S[] sheets)
        { string path = Path.Combine(root, name + ".xlsx"); FillFixture.WriteBook(path, epoch, sheets); return path; }
        private static SimpleFillRequest Request(string root, string target, S sheet, int key, int output, params SimpleFillSource[] sources)
        {
            string cache = Path.Combine(root, "cache"); Directory.CreateDirectory(cache);
            return new SimpleFillRequest { Target = FillFixture.Select(target, sheet), TargetKeyColumn = key, OutputColumn = output, TempDirectory = cache, Sources = new List<SimpleFillSource>(sources) };
        }
        private static void Case(string root, string name, Action<string> action, List<string> failures)
        {
            string folder = Path.Combine(root, name); Directory.CreateDirectory(folder);
            try { action(folder); Console.WriteLine("SimpleFillWorkflowTests " + name + " PASS"); }
            catch (Exception ex) { failures.Add(name + ": " + ex); Console.WriteLine("SimpleFillWorkflowTests " + name + " FAIL: " + ex.Message); }
        }
        public static void Run()
        {
            FillFixture.Assertions = 0; string root = FillFixture.Root("small"); List<string> failures = new List<string>();
            try
            {
                Case(root, "multi-source-order", MultiSource, failures);
                Case(root, "blank-write-policy", Blanks, failures);
                Case(root, "exact-key-precision", PreciseKeys, failures);
                Case(root, "raw-candidate-types", CandidateTypes, failures);
                Case(root, "comparison-cleaning", Cleaning, failures);
                Case(root, "filter-semantics", Filters, failures);
                Case(root, "candidate-risk-dominates", RiskCandidates, failures);
                Case(root, "filter-risk-propagation", RiskFilters, failures);
                Case(root, "unknown-risk-keys", UnknownRiskKeys, failures);
                Case(root, "target-risk-protection", TargetRisk, failures);
                Case(root, "date-epoch-alignment", Dates, failures);
                Case(root, "physical-columns-and-headers", NewColumns, failures);
                Case(root, "frozen-request-and-display-plan", FrozenPlan, failures);
                Case(root, "stale-source-sha", StaleSource, failures);
                Case(root, "missing-formula-cache", NoCache, failures);
                Case(root, "cancellation-atomic-output", Cancellation, failures);
                Case(root, "path-alias-io-atomicity", PathAndIoSafety, failures);
                Case(root, "physical-bounds-and-validation", BoundsAndValidation, failures);
                Case(root, "bounded-index-and-cache-failure", BudgetAndCache, failures);
                if (failures.Count != 0) throw new InvalidOperationException(String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("SimpleFillWorkflowTests PASS assertions=" + FillFixture.Assertions.ToString(Inv) + "; synthetic ZIP/XML fixtures; independent complete output readback");
            }
            finally { Directory.Delete(root, true); }
        }
        private static string[] Headers(S target, SimpleFillRequest request)
        {
            int width = Math.Max(target.Headers.Length, request.OutputColumn + 1);
            List<string> headers = new List<string>(target.Headers); while (headers.Count < width) headers.Add("");
            if (request.OutputColumn >= target.Headers.Length) headers[request.OutputColumn] = request.OutputHeader;
            string status = "回填状态"; int suffix = 2; while (headers.Contains(status)) status = "回填状态(" + (suffix++).ToString(Inv) + ")";
            headers.Add(status); return headers.ToArray();
        }
        private static int Count(string[] values, string wanted) { int n = 0; foreach (string s in values) if (s == wanted) n++; return n; }
        private static List<FillFixture.Stamp> Stamps(SimpleFillRequest request)
        {
            HashSet<string> paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase); paths.Add(Path.GetFullPath(request.Target.FilePath));
            foreach (SimpleFillSource source in request.Sources) paths.Add(Path.GetFullPath(source.Sheet.FilePath));
            List<FillFixture.Stamp> result = new List<FillFixture.Stamp>(); foreach (string p in paths) result.Add(new FillFixture.Stamp(p)); return result;
        }
        private static void Same(List<FillFixture.Stamp> stamps) { foreach (FillFixture.Stamp s in stamps) s.AssertSame(); }
        private static void Counts(SimpleFillPlan plan, string[] statuses)
        {
            Check(plan.Rows == statuses.Length, "one output per target physical row");
            Check(plan.FilledRows == Count(statuses, Filled), "filled count"); Check(plan.KeptRows == Count(statuses, Kept), "kept count");
            Check(plan.NotFoundRows == Count(statuses, Missing), "definite missing count"); Check(plan.EmptyKeyRows == Count(statuses, Empty), "empty-key count");
            Check(plan.ReviewRows == Count(statuses, Review), "review count"); Check(plan.ConflictRows == Count(statuses, Conflict), "conflict count");
            Check(plan.Preview.Count == Math.Min(200, statuses.Length), "preview bounded to first 200");
            for (int r = 0; r < plan.Preview.Count; r++) Check(plan.Preview[r].Status == statuses[r], "preview status in target order " + r);
        }
        private static void Execute(string root, string name, SimpleFillRequest request, S target, V[] output, string[] statuses, Action<SimpleFillPlan> extra)
        {
            string path = Path.Combine(root, name + ".xlsx"); string[] headers = Headers(target, request); List<FillFixture.Stamp> stamps = Stamps(request);
            SimpleFillWorkflow engine = new SimpleFillWorkflow();
            using (SimpleFillPlan plan = engine.Preview(request, null, CancellationToken.None))
            {
                Counts(plan, statuses); Same(stamps); Check(!File.Exists(path), "Preview never exports");
                for (int r = 0; r < plan.Preview.Count; r++) Check(plan.Preview[r].RowNumber == target.HeaderRow + r + 1, "original physical row number including gaps");
                if (extra != null) extra(plan);
                SimpleFillOutcome outcome = engine.Export(plan, path, null, CancellationToken.None);
                Check(outcome.OutputPath == Path.GetFullPath(path) && outcome.Rows == statuses.Length, "export outcome identity and rows");
                Check(outcome.FilledRows == Count(statuses, Filled) && outcome.ReviewRows == Count(statuses, Review), "export frozen counts");
                Check(!String.IsNullOrWhiteSpace(outcome.Summary) && outcome.ElapsedSeconds >= 0, "export summary and elapsed time");
                FillFixture.Verify(path, headers, statuses.Length, delegate(int r, int c)
                { return c == headers.Length - 1 ? T(statuses[r]) : c == request.OutputColumn ? output[r] : c < target.Headers.Length ? target.Get(r, c) : null; });
                Same(stamps);
            }
            FillFixture.EmptyCache(request.TempDirectory); Check(Directory.GetFiles(root, ".*.tmp.xlsx").Length == 0, "no leftover export temporary");
        }
        private static void MultiSource(string root)
        {
            S target = Matrix("Target", new[] { " Marker ", "", "Key", "Existing", "dup" },
                R("r0", "left0", "B", "", "right0"), R("r1", "left1", "A", "", "right1"), R("r2", "left2", "absent", "", "right2"),
                null, R("r4", "left4", "C", "", "right4"), R("r5", "left5", "A", "", "right5")); target.HeaderRow = 3;
            S first = Matrix("First", new[] { "Value", "Unselected", "Key" }, R("B-first", "noise", "B"), R("Alpha", "noise", "A"));
            S second = Matrix("Second", new[] { "Key", "Value" }, R("B", "B-last"), R("A", "Alpha"));
            S third = Matrix("Third", new[] { "Unused", "Value", "Key" }, R("noise", "  raw\u200B =payload  ", "C"));
            string one = Book(root, "one", false, target, first, second), two = Book(root, "two", false, third);
            SimpleFillRequest q = Request(root, one, target, 2, 3, FillFixture.Source(one, first, 2, 0), FillFixture.Source(one, second, 0, 1), FillFixture.Source(two, third, 2, 1));
            V[] values = { null, T("Alpha"), null, null, T("  raw\u200B =payload  "), T("Alpha") };
            string[] status = { Conflict, Filled, Missing, Empty, Filled, Filled };
            Execute(root, "same-default", q, target, values, status, delegate(SimpleFillPlan p) { Check(p.SourceRows == 5, "all selected sheets, physical rows"); });
            q.Conflict = SimpleFillConflict.First; values[0] = T("B-first"); status[0] = Filled; Execute(root, "first", q, target, values, status, null);
            q.Conflict = SimpleFillConflict.Last; values[0] = T("B-last"); Execute(root, "last", q, target, values, status, null);
            q.Conflict = SimpleFillConflict.First; q.Sources.Reverse(); Execute(root, "reordered-first", q, target, values, status, null);
        }
        private static void Blanks(string root)
        {
            V[] original = { null, T(" \t\r\n\u00A0\u3000"), N("0", 0), T("NULL"), T("\u200D"), T("\u200C"), T("\u200B\uFEFF"), T("old") };
            V[][] targets = new V[original.Length][], sources = new V[original.Length][];
            for (int r = 0; r < original.Length; r++) { targets[r] = new[] { T("K" + r), original[r], T("row" + r) }; sources[r] = R("K" + r, "new" + r); }
            S t = Matrix("Target", new[] { "Key", "Output", "Payload" }, targets), s = Matrix("Source", new[] { "Key", "Value" }, sources);
            string tp = Book(root, "target", false, t), sp = Book(root, "source", false, s); SimpleFillRequest q = Request(root, tp, t, 0, 1, FillFixture.Source(sp, s, 0, 1));
            V[] expected = (V[])original.Clone(); expected[0] = T("new0"); expected[1] = T("new1"); string[] status = { Filled, Filled, Kept, Kept, Kept, Kept, Kept, Kept };
            Execute(root, "default-empty", q, t, expected, status, null);
            q.RemoveInvisible = true; expected[6] = T("new6"); status[6] = Filled; Execute(root, "invisible-empty", q, t, expected, status, null);
            q.TrimEdges = false; expected[1] = original[1]; status[1] = Kept; Execute(root, "untrimmed", q, t, expected, status, null);
            q.Write = SimpleFillWrite.Overwrite; for (int r = 0; r < expected.Length; r++) { expected[r] = T("new" + r); status[r] = Filled; }
            Execute(root, "overwrite", q, t, expected, status, null);
        }
        private static void PreciseKeys(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" }, R("123456789012345678", "long-text"), R("00123", "leading-zero"), R("123", "canonical"),
                R("1.23E+02", "literal-scientific"), R("1.5", "decimal"), R("123456789012345", "safe-fifteen"));
            V[] keys = { T("123456789012345678"), T("123456789012345679"), T("00123"), N("1.23E2", 1), N("123.0", 0), T("1.23E+02"),
                N("123456789012345680", 0), N("123456789012345", 1), N("15E-1", 0), T("1.50"), N("1.234567890123456", 3) };
            V[][] rows = new V[keys.Length][]; for (int r = 0; r < rows.Length; r++) rows[r] = new[] { keys[r], T(""), T("marker" + r) };
            S target = Matrix("Target", new[] { "Key", "Output", "Marker" }, rows);
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target);
            Execute(root, "precise-keys", Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1)), target,
                new[] { T("long-text"), null, T("leading-zero"), T("canonical"), T("canonical"), T("literal-scientific"), null, T("safe-fifteen"), T("decimal"), null, null },
                new[] { Filled, Missing, Filled, Filled, Filled, Filled, Review, Filled, Filled, Missing, Review }, null);
        }
        private static void CandidateTypes(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" },
                R("text18", "123456789012345678"), R("zeroes", "00123"), R("literal", "=SUM(A1:A9)"), new[] { T("precision"), N("0.123456789012345", 3) },
                new[] { T("same"), N("1.50", 0) }, new[] { T("same"), N("15E-1", 4) }, new[] { T("typed"), N("123", 0) }, R("typed", "123"),
                R("raw", " Value "), R("raw", "value"), R("empty", ""), R("empty", " \u00A0"), new[] { T("zero"), N("0", 0) }, R("null", "NULL"), R("joiner", "\u200D"),
                new[] { T("risky"), N("123456789012345680", 0) }, R("", "ignored-empty-key"));
            string[] keys = { "text18", "zeroes", "literal", "precision", "same", "typed", "raw", "empty", "zero", "null", "joiner", "risky" };
            V[][] rows = new V[keys.Length][]; for (int r = 0; r < keys.Length; r++) rows[r] = R(keys[r], "");
            S target = Matrix("Target", new[] { "Key", "Output" }, rows); string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target);
            Execute(root, "candidate-values", Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1)), target,
                new[] { T("123456789012345678"), T("00123"), T("=SUM(A1:A9)"), N("0.123456789012345", 3), N("1.50", 0), null, null, null, N("0", 0), T("NULL"), T("\u200D"), null },
                new[] { Filled, Filled, Filled, Filled, Filled, Conflict, Conflict, Missing, Filled, Filled, Filled, Review },
                delegate(SimpleFillPlan p) { Check(p.SourceEmptyValueRows == 2 && p.SourceEmptyKeyRows == 1 && p.SourceRiskRows == 1, "source empty values/keys/risk separately counted"); });
        }
        private static void Cleaning(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" }, R("AB", " AB raw "), R("A B", "spaced"), R("Case", "case-value"));
            S target = Matrix("Target", new[] { "Key", "Output" }, R(" AB ", ""), R("A  B", ""), R("\u200BAB", ""), R("\uFEFFAB", ""), R("case", ""), R("AB\u200D", ""), R("AB\u200C", ""), R("\u00A0AB\u3000", ""));
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target); SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1));
            V[] expected = { T(" AB raw "), null, null, null, T("case-value"), null, null, T(" AB raw ") }; string[] states = { Filled, Missing, Missing, Missing, Filled, Missing, Missing, Filled };
            Execute(root, "default", q, target, expected, states, null);
            q.RemoveInvisible = true; expected[2] = expected[3] = T(" AB raw "); states[2] = states[3] = Filled; Execute(root, "invisible", q, target, expected, states, null);
            q.RemoveInvisible = false; q.IgnoreInnerWhitespace = true;
            // AB and A B now share a key but retain different raw candidate values: conflict, not silent cleanup.
            expected = new V[8]; expected[4] = T("case-value"); states = new[] { Conflict, Conflict, Missing, Missing, Filled, Missing, Missing, Conflict };
            Execute(root, "inner-clean-collision", q, target, expected, states, null);
            q.TrimEdges = false;
            states[0] = states[7] = Missing;
            Execute(root, "inner-only-preserves-edge-whitespace", q, target, expected, states, null);
            q.IgnoreInnerWhitespace = false; q.IgnoreCase = false;
            Execute(root, "strict", q, target, new V[8], new[] { Missing, Missing, Missing, Missing, Missing, Missing, Missing, Missing }, null);
        }
        private static void FilterCase(string root, string name, FilterOperator op, string a, string b, V[] cells, int[] passing, bool invisible, bool inner)
        {
            HashSet<int> accepted = new HashSet<int>(passing); V[][] targets = new V[cells.Length][], sources = new V[cells.Length][]; V[] expected = new V[cells.Length]; string[] states = new string[cells.Length];
            for (int r = 0; r < cells.Length; r++)
            {
                targets[r] = R("K" + r, ""); sources[r] = new[] { T("K" + r), T("value" + r), cells[r] };
                states[r] = accepted.Contains(r) ? Filled : Missing; expected[r] = accepted.Contains(r) ? T("value" + r) : null;
            }
            S t = Matrix("Target", new[] { "Key", "Output" }, targets), s = Matrix("Source", new[] { "Key", "Value", "Filter" }, sources);
            string tp = Book(root, name + "-target", false, t), sp = Book(root, name + "-source", false, s); SimpleFillSource selected = FillFixture.Source(sp, s, 0, 1);
            selected.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = op, Value = a, Value2 = b };
            SimpleFillRequest q = Request(root, tp, t, 0, 1, selected); q.RemoveInvisible = invisible; q.IgnoreInnerWhitespace = inner;
            Execute(root, name + "-out", q, t, expected, states, delegate(SimpleFillPlan p) { Check(p.SourceRows == cells.Length && p.FilteredRows == cells.Length - passing.Length && p.SourceRiskRows == 0, "physical filter counts " + name); });
        }
        private static void Filters(string root)
        {
            V[] text = { null, T(" \t\u00A0\u3000"), T("Alpha"), T("alphabet"), T("BETA"), T("0"), N("0", 0), T("NULL"), T("\u200D"), T("\u200C") };
            FilterCase(root, "empty", FilterOperator.IsEmpty, "", "", text, new[] { 0, 1 }, false, false);
            FilterCase(root, "not-empty", FilterOperator.IsNotEmpty, "", "", text, new[] { 2, 3, 4, 5, 6, 7, 8, 9 }, false, false);
            FilterCase(root, "equal-clean-operand", FilterOperator.Equal, " \u00A0aLpHa\t", "", text, new[] { 2 }, false, false);
            // Like the existing filter contract, blank cells do not satisfy a non-emptiness predicate.
            FilterCase(root, "not-equal", FilterOperator.NotEqual, "Alpha", "", text, new[] { 3, 4, 5, 6, 7, 8, 9 }, false, false);
            FilterCase(root, "contains", FilterOperator.Contains, " PH ", "", text, new[] { 2, 3 }, false, false);
            FilterCase(root, "starts", FilterOperator.StartsWith, " AL ", "", text, new[] { 2, 3 }, false, false);
            FilterCase(root, "ends", FilterOperator.EndsWith, "TA", "", text, new[] { 4 }, false, false);
            FilterCase(root, "list", FilterOperator.InList, " Alpha ;\r\n beta \nnot,split", "", text, new[] { 2, 4 }, false, false);
            FilterCase(root, "clean-both", FilterOperator.Equal, " \uFEFF A\t B\u200B ", "", new[] { T("A B"), T("A\u200BB"), T("AB\u200D"), T("AB\u200C") }, new[] { 0, 1 }, true, true);
            V[] exact = { T("9007199254740992"), T("9007199254740993"), T("9007199254740994"), T("-9007199254740993") };
            FilterCase(root, "greater-exact", FilterOperator.Greater, " 9007199254740992 ", "", exact, new[] { 1, 2 }, false, false);
            FilterCase(root, "range-exact", FilterOperator.Between, "9007199254740993", "9007199254740993", exact, new[] { 1 }, false, false);
            FilterCase(root, "greater-equal", FilterOperator.GreaterOrEqual, "9007199254740993", "", exact, new[] { 1, 2 }, false, false);
            FilterCase(root, "less", FilterOperator.Less, "9007199254740993", "", exact, new[] { 0, 3 }, false, false);
            FilterCase(root, "less-equal", FilterOperator.LessOrEqual, "9007199254740993", "", exact, new[] { 0, 1, 3 }, false, false);
            FilterCase(root, "numeric-scientific", FilterOperator.Between, " 1.2E2 ", "123", new[] { T("1.23E2"), N("1.23E2", 1), N("119.999999999", 0), T("00123"), T("124") }, new[] { 0, 1, 3 }, false, false);
            FilterCase(root, "text-scientific", FilterOperator.Equal, "1.23E2", "", new[] { T("1.23E2"), N("123", 1), T("123"), T("00123") }, new[] { 0 }, false, false);
        }
        private static void RiskCandidates(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" }, R("formula", "safe-first"), new[] { T("formula"), FillFixture.F("Text", "cached", "\"different\"", true) }, R("formula", "safe-last"),
                R("error", "safe-first"), new[] { T("error"), FillFixture.E("#N/A") }, R("error", "safe-last"),
                R("number", "safe-first"), new[] { T("number"), N("123456789012345680", 0) }, R("number", "safe-last"));
            S target = Matrix("Target", new[] { "Key", "Output" }, R("formula", ""), R("error", ""), R("number", ""), R("absent", ""));
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target); SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1));
            foreach (SimpleFillConflict policy in new[] { SimpleFillConflict.RequireSameValue, SimpleFillConflict.First, SimpleFillConflict.Last })
            { q.Conflict = policy; Execute(root, "risky-" + policy, q, target, new V[4], new[] { Review, Review, Review, Missing }, delegate(SimpleFillPlan p) { Check(p.SourceRiskRows == 3, "risk counted before first/last"); }); }
        }
        private static void RiskFilters(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value", "Filter" },
                new[] { T("error"), T("must-not-fill"), FillFixture.E("#VALUE!") },
                new[] { T("formula"), T("must-not-fill"), FillFixture.F("Text", "", "\"\"", true) },
                new[] { T("long"), T("must-not-fill"), N("123456789012345680", 0) }, R("safe", "good", "pass"));
            S target = Matrix("Target", new[] { "Key", "Output" }, R("error", ""), R("formula", ""), R("long", ""), R("safe", ""), R("absent", ""));
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target);
            foreach (FilterOperator op in new[] { FilterOperator.NotEqual, FilterOperator.IsEmpty, FilterOperator.IsNotEmpty })
            {
                SimpleFillSource selected = FillFixture.Source(sp, source, 0, 1); selected.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = op, Value = "reject" };
                bool safePasses = op != FilterOperator.IsEmpty;
                Execute(root, "risk-filter-" + op, Request(root, tp, target, 0, 1, selected), target,
                    new[] { (V)null, null, null, safePasses ? T("good") : null, null }, new[] { Review, Review, Review, safePasses ? Filled : Missing, Missing },
                    delegate(SimpleFillPlan p) { Check(p.SourceRiskRows == 3, "unknown filter not accepted by negative/empty checks"); });
            }
            // A reliably false filter must exclude even a bad key or bad candidate before it taints an unrelated key.
            S excluded = Matrix("Excluded", source.Headers, R("safe", "good", "yes"), new[] { N("123456789012345680", 0), T("bad"), T("no") },
                new[] { T("safe"), FillFixture.E("#N/A"), T("no") });
            string ep = Book(root, "excluded", false, excluded); SimpleFillSource chosen = FillFixture.Source(ep, excluded, 0, 1);
            chosen.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = FilterOperator.Equal, Value = "yes" };
            Execute(root, "known-false-risk", Request(root, tp, target, 0, 1, chosen), target, new[] { (V)null, null, null, T("good"), null },
                new[] { Missing, Missing, Missing, Filled, Missing }, delegate(SimpleFillPlan p) { Check(p.FilteredRows == 2, "filter before risk poisoning"); });
            S numeric = Matrix("Numeric", source.Headers, R("error", "bad", "not-a-number"), R("safe", "good", "9007199254740993"));
            string np = Book(root, "nonnumeric", false, numeric); chosen = FillFixture.Source(np, numeric, 0, 1);
            chosen.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = FilterOperator.Greater, Value = "9007199254740992" };
            Execute(root, "unknown-numeric-filter", Request(root, tp, target, 0, 1, chosen), target, new[] { (V)null, null, null, T("good"), null },
                new[] { Review, Missing, Missing, Filled, Missing }, delegate(SimpleFillPlan p) { Check(p.SourceRiskRows == 1, "unparseable numeric filter poisons only reliable key"); });
        }
        private static void UnknownRiskKeys(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" }, R("known", "good"), new[] { N("123456789012345680", 0), T("uncertain") });
            S target = Matrix("Target", new[] { "Key", "Output" }, R("known", ""), R("absent", ""), R("known", "keep-existing"));
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target); SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1));
            foreach (SimpleFillConflict policy in new[] { SimpleFillConflict.RequireSameValue, SimpleFillConflict.First, SimpleFillConflict.Last })
            {
                q.Conflict = policy;
                Execute(root, "unknown-" + policy, q, target, new[] { (V)null, null, T("keep-existing") }, new[] { Review, Review, Kept }, null);
            }
            q.Write = SimpleFillWrite.Overwrite;
            Execute(root, "unknown-overwrite", q, target, new[] { (V)null, null, T("keep-existing") }, new[] { Review, Review, Review }, null);
        }
        private static void TargetRisk(string root)
        {
            V[] values = { FillFixture.F("Number", "2", "1000+1", true), FillFixture.F("Text", "", "\"\"", true), FillFixture.E("#N/A"), N("123456789012345680", 0), T("old") };
            V[][] tr = new V[values.Length][], sr = new V[values.Length][];
            for (int r = 0; r < values.Length; r++) { tr[r] = new[] { T("K" + r), values[r] }; sr[r] = R("K" + r, "new"); }
            S target = Matrix("Target", new[] { "Key", "Output" }, tr), source = Matrix("Source", new[] { "Key", "Value" }, sr);
            string sp = Book(root, "source", false, source), tp = Book(root, "target", false, target); SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1));
            Execute(root, "only-empty", q, target, values, new[] { Review, Review, Review, Review, Kept }, null);
            q.Write = SimpleFillWrite.Overwrite; V[] expected = (V[])values.Clone(); expected[4] = T("new");
            Execute(root, "overwrite-protected", q, target, expected, new[] { Review, Review, Review, Review, Filled }, null);
        }
        private static void Dates(string root)
        {
            V macKey = N("1.5", 6), macValue = N("2.25", 6); macKey.Date1904 = macValue.Date1904 = true;
            S mac = Matrix("Mac", new[] { "Key", "Value" }, new[] { macKey, macValue });
            S iso = Matrix("ISO", new[] { "Key", "Value" }, new[] { FillFixture.D("1904-01-02T12:00:00"), FillFixture.D("1904-01-03T06:00:00") });
            S target = Matrix("Target", new[] { "Key", "Output" }, new[] { N("1463.5", 6), T("") }, new[] { FillFixture.D("1904-01-02T12:00:00"), T("") },
                new[] { N("60", 2), T("") }, new[] { N("1463.5", 0), T("") });
            string mp = Book(root, "mac", true, mac), ip = Book(root, "iso", false, iso), tp = Book(root, "target", false, target);
            SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(mp, mac, 0, 1), FillFixture.Source(ip, iso, 0, 1));
            Execute(root, "epoch-first", q, target, new[] { macValue, macValue, null, null }, new[] { Filled, Filled, Review, Missing }, null);
            q.Sources.Reverse(); Execute(root, "epoch-iso-first", q, target, new[] { FillFixture.D("1904-01-03T06:00:00"), FillFixture.D("1904-01-03T06:00:00"), null, null }, new[] { Filled, Filled, Review, Missing }, null);
        }
        private static void NewColumns(string root)
        {
            S target = Matrix("Target", new[] { "Key", "", "dup", "dup", "回填状态", "回填状态(2)" }, R("A", "blank-header-payload", "left", "right", "old-status", "old-status2"));
            S source = Matrix("Source", new[] { "Key", "Value" }, R("A", "001234567890123456")); string tp = Book(root, "target", false, target), sp = Book(root, "source", false, source);
            SimpleFillRequest q = Request(root, tp, target, 0, 16, FillFixture.Source(sp, source, 0, 1));
            Check(new SimpleFillRequest().OutputColumn == 16, "Q default is physical index16"); q.OutputHeader = "Mapped";
            Execute(root, "Q-holes", q, target, new[] { T("001234567890123456") }, new[] { Filled }, null);
            q.OutputColumn = 255; Execute(root, "column256", q, target, new[] { T("001234567890123456") }, new[] { Filled }, null);
            q.OutputColumn = 2; q.OutputHeader = "must-not-rename-existing"; q.Write = SimpleFillWrite.Overwrite;
            Execute(root, "existing-header", q, target, new[] { T("001234567890123456") }, new[] { Filled }, null);
        }
        private static Exception Reject(Action action, string reason)
        {
            Exception failure = null; try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure != null, reason + " must reject"); Check(!(failure is OperationCanceledException), reason + " is validation, not cancellation");
            Check(!(failure is NullReferenceException) && !(failure is IndexOutOfRangeException), reason + " is an actionable failure");
            Check(!String.IsNullOrWhiteSpace(failure.Message), reason + " has an explanation"); return failure;
        }
        private static void Cancelled(Action action, string reason)
        {
            Exception failure = null; try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure is OperationCanceledException, reason + " reports cancellation; got " + (failure == null ? "success" : failure.GetType().Name));
        }
        private static string OldOutput(string root, string name)
        { return Book(root, name, false, Matrix("Previous", new[] { "Old" }, R("DO NOT REPLACE ON FAILURE"))); }
        private static void PreviewRejected(SimpleFillRequest q, string reason)
        {
            List<FillFixture.Stamp> stamps = Stamps(q);
            Reject(delegate { using (SimpleFillPlan unexpected = new SimpleFillWorkflow().Preview(q, null, CancellationToken.None)) { } }, reason);
            Same(stamps); FillFixture.EmptyCache(q.TempDirectory);
        }
        private static void FrozenPlan(string root)
        {
            S t = Matrix("Target", new[] { "Key", "Output", "Payload" }, R("A", "", "immutable-row"));
            S s = Matrix("Source", new[] { "Key", "Value", "Filter" }, R("A", "001234567890123456", "yes"));
            string tp = Book(root, "target", false, t), sp = Book(root, "source", false, s); SimpleFillSource selected = FillFixture.Source(sp, s, 0, 1);
            selected.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = FilterOperator.Equal, Value = "yes" };
            SimpleFillRequest q = Request(root, tp, t, 0, 1, selected); string cache = q.TempDirectory; List<FillFixture.Stamp> stamps = Stamps(q); bool mutated = false;
            SimpleFillWorkflow engine = new SimpleFillWorkflow();
            using (SimpleFillPlan plan = engine.Preview(q, new FillFixture.InlineProgress(delegate(WorkProgress p)
            {
                if (mutated) return; mutated = true;
                // The callback fires only after Preview has synchronously copied the complete request graph.
                q.Target.FilePath = Path.Combine(root, "not-an-input.xlsx"); q.Target.SheetName = "wrong"; q.Target.Headers.Clear(); q.Target.HeaderRow = 99;
                q.OutputColumn = 255; q.OutputHeader = "tampered"; q.TargetKeyColumn = 2; q.Write = SimpleFillWrite.Overwrite;
                selected.Sheet.FilePath = "missing.xlsx"; selected.Sheet.Headers.Clear(); selected.KeyColumn = 2; selected.ValueColumn = 0;
                selected.Filter.Value = "no"; selected.Filter.Enabled = false; q.Sources.Clear(); q.TrimEdges = false; q.IgnoreCase = false;
            }), CancellationToken.None))
            {
                Check(mutated, "progress callback exercised synchronous snapshot boundary"); Counts(plan, new[] { Filled });
                plan.Rows = -999; plan.SourceRows = -999; plan.FilledRows = 0; plan.ReviewRows = 999; plan.ConflictRows = 999;
                plan.Summary = "DO NOT EXPORT"; plan.Warnings.Clear(); plan.Warnings.Add("display-only");
                if (plan.Preview.Count > 0) { plan.Preview[0].Proposed = "injected"; plan.Preview[0].Status = "injected"; plan.Preview[0].RowNumber = 999; }
                plan.Preview.Clear(); plan.Preview.Add(new SimpleFillPreviewRow { Proposed = "injected", Status = "injected" });
                string path = Path.Combine(root, "frozen.xlsx"); SimpleFillOutcome result = engine.Export(plan, path, null, CancellationToken.None);
                Check(result.Rows == 1 && result.FilledRows == 1 && result.ReviewRows == 0, "outcome ignores display-counter tampering");
                FillFixture.Verify(path, new[] { "Key", "Output", "Payload", "回填状态" }, 1,
                    delegate(int r, int c) { return c == 0 ? T("A") : c == 1 ? T("001234567890123456") : c == 2 ? T("immutable-row") : T(Filled); });
                Same(stamps);
                plan.Dispose(); plan.Dispose(); FillFixture.EmptyCache(cache); FillFixture.Stamp output = new FillFixture.Stamp(path);
                Reject(delegate { engine.Export(plan, path, null, CancellationToken.None); }, "disposed plan cannot export"); output.AssertSame();
            }
            FillFixture.EmptyCache(cache);
        }
        private static void StaleSource(string root)
        {
            S t = Matrix("Target", new[] { "Key", "Output" }, R("A", "")); S s = Matrix("Source", new[] { "Key", "Value" }, R("A", "first"));
            string tp = Book(root, "target", false, t), sp = Book(root, "source", false, s); string path = OldOutput(root, "previous"); FillFixture.Stamp old = new FillFixture.Stamp(path), target = new FillFixture.Stamp(tp);
            SimpleFillRequest q = Request(root, tp, t, 0, 1, FillFixture.Source(sp, s, 0, 1)); SimpleFillWorkflow engine = new SimpleFillWorkflow();
            using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
            {
                DateTime before = File.GetLastWriteTimeUtc(sp); string hash = FillFixture.Hash(sp);
                // Rewrite the existing file in place (same file identity), then restore mtime.
                string replacement = Book(root, "changed-synthetic-copy", false, Matrix("Source", s.Headers, R("A", "other")));
                using (FileStream changed = File.OpenRead(replacement))
                using (FileStream original = new FileStream(sp, FileMode.Truncate, FileAccess.Write, FileShare.None)) changed.CopyTo(original);
                File.SetLastWriteTimeUtc(sp, before);
                Check(FillFixture.Hash(sp) != hash && File.GetLastWriteTimeUtc(sp) == before, "stale fixture changed bytes without mtime evidence");
                Reject(delegate { engine.Export(plan, path, null, CancellationToken.None); }, "source changed after preview");
                old.AssertSame(); target.AssertSame(); FillFixture.EmptyCache(q.TempDirectory);
            }
        }
        private static void NoCache(string root)
        {
            S good = Matrix("Good", new[] { "Key", "Value", "Unused" }, R("A", "okay", "x"));
            S bad = Matrix("Bad", good.Headers, new[] { T("A"), T("okay"), FillFixture.F("Number", "", "1+1", false) });
            string gp = Book(root, "good", false, good), bp = Book(root, "bad", false, bad), output = OldOutput(root, "previous"); FillFixture.Stamp old = new FillFixture.Stamp(output);
            SimpleFillRequest q = Request(root, gp, good, 0, 1, FillFixture.Source(bp, bad, 0, 1));
            PreviewRejected(q, "missing source formula cache, even in unused column");
            q = Request(root, bp, bad, 0, 1, FillFixture.Source(gp, good, 0, 1)); PreviewRejected(q, "missing target formula cache"); old.AssertSame();
        }
        private static void Cancellation(string root)
        {
            S t = new S { Name = "Target", Headers = new[] { "Key", "Output", "Payload" }, RowCount = 1201, BodyColumns = 3,
                Get = delegate(int r, int c) { return c == 0 ? T("A") : c == 1 ? null : T("row" + r); } };
            S s = Matrix("Source", new[] { "Key", "Value" }, R("A", "new")); string tp = Book(root, "target", false, t), sp = Book(root, "source", false, s);
            SimpleFillRequest q = Request(root, tp, t, 0, 1, FillFixture.Source(sp, s, 0, 1)); List<FillFixture.Stamp> inputs = Stamps(q);
            string output = OldOutput(root, "previous"); FillFixture.Stamp old = new FillFixture.Stamp(output); SimpleFillWorkflow engine = new SimpleFillWorkflow();
            using (CancellationTokenSource cts = new CancellationTokenSource())
            { cts.Cancel(); Cancelled(delegate { using (SimpleFillPlan unexpected = engine.Preview(q, null, cts.Token)) { } }, "pre-cancel Preview"); }
            FillFixture.EmptyCache(q.TempDirectory); old.AssertSame();
            bool reached = false;
            using (CancellationTokenSource cts = new CancellationTokenSource())
            {
                Cancelled(delegate { using (SimpleFillPlan unexpected = engine.Preview(q, new FillFixture.InlineProgress(delegate(WorkProgress p) { reached = true; cts.Cancel(); }), cts.Token)) { } }, "mid-preview cancellation");
            }
            Check(reached, "preview cancellation callback reached"); FillFixture.EmptyCache(q.TempDirectory); old.AssertSame();
            foreach (string stage in new[] { "before", "保存结果", "核对结果" })
            {
                reached = false;
                using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
                using (CancellationTokenSource cts = new CancellationTokenSource())
                {
                    if (stage == "before") cts.Cancel();
                    Cancelled(delegate { engine.Export(plan, output, new FillFixture.InlineProgress(delegate(WorkProgress p)
                    { if (p.Stage == stage) { reached = true; cts.Cancel(); } }), cts.Token); }, "export cancel at " + stage);
                    Check(stage == "before" || reached, "export cancellation stage reached " + stage); old.AssertSame(); FillFixture.EmptyCache(q.TempDirectory);
                }
            }
            using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
            using (CancellationTokenSource cts = new CancellationTokenSource())
            {
                reached = false;
                SimpleFillOutcome result = engine.Export(plan, output, new FillFixture.InlineProgress(delegate(WorkProgress p)
                { if (p.Stage == "已完成") { reached = true; cts.Cancel(); } }), cts.Token);
                Check(reached && result.Rows == 1201, "no false cancellation after successful commit");
                FillFixture.Verify(output, new[] { "Key", "Output", "Payload", "回填状态" }, 1201,
                    delegate(int r, int c) { return c == 0 ? T("A") : c == 1 ? T("new") : c == 2 ? T("row" + r) : T(Filled); });
            }
            Same(inputs); FillFixture.EmptyCache(q.TempDirectory);
        }
        [DllImport("kernel32.dll", EntryPoint = "CreateHardLinkW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CreateHardLink(string path, string existing, IntPtr security);
        private static bool Link(string path, string source)
        {
            if (CreateHardLink(path, source, IntPtr.Zero)) return true; int error = Marshal.GetLastWin32Error();
            if (error == 1 || error == 5 || error == 50 || error == 1314)
            { Console.WriteLine("SimpleFillWorkflowTests SKIP actual hardlink setup Win32=" + error.ToString(Inv)); return false; }
            throw new IOException("Fixture CreateHardLinkW failed Win32=" + error.ToString(Inv));
        }
        private static void ExportRejected(SimpleFillRequest q, string output, string reason)
        {
            SimpleFillWorkflow engine = new SimpleFillWorkflow(); List<FillFixture.Stamp> stamps = Stamps(q); FillFixture.Stamp old = File.Exists(output) ? new FillFixture.Stamp(output) : null;
            using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
            {
                Reject(delegate { engine.Export(plan, output, null, CancellationToken.None); }, reason);
                Same(stamps); if (old != null) old.AssertSame(); else Check(!File.Exists(output), "failure created no destination"); FillFixture.EmptyCache(q.TempDirectory);
            }
        }
        private static void PathAndIoSafety(string root)
        {
            S t = Matrix("Target", new[] { "Key", "Output" }, R("A", "")), s = Matrix("Source", new[] { "Key", "Value" }, R("A", "new"));
            string tp = Book(root, "target", false, t), sp = Book(root, "source", false, s); SimpleFillRequest q = Request(root, tp, t, 0, 1, FillFixture.Source(sp, s, 0, 1));
            ExportRejected(q, tp, "same output/target"); ExportRejected(q, sp, "same output/source");
            ExportRejected(q, Path.Combine(root, ".", "target.xlsx"), "lexical alias");
            string alias = Path.Combine(root, "source-alias.xlsx"); if (Link(alias, sp)) { try { ExportRejected(q, alias, "hardlink source alias"); } finally { File.Delete(alias); } }
            alias = Path.Combine(root, "target-alias.xlsx"); if (Link(alias, tp)) { try { ExportRejected(q, alias, "hardlink target alias"); } finally { File.Delete(alias); } }
            ExportRejected(q, Path.Combine(root, "absent-directory", "result.xlsx"), "missing result directory");
            ExportRejected(q, Path.Combine(root, "result.csv"), "unsupported result extension");
            string oldPath = OldOutput(root, "locked-old"); FillFixture.Stamp old = new FillFixture.Stamp(oldPath); SimpleFillWorkflow engine = new SimpleFillWorkflow();
            using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
            {
                using (FileStream locked = new FileStream(oldPath, FileMode.Open, FileAccess.Read, FileShare.None))
                    Reject(delegate { engine.Export(plan, oldPath, null, CancellationToken.None); }, "destination locked before commit");
                old.AssertSame(); FillFixture.EmptyCache(q.TempDirectory);
            }
            using (SimpleFillPlan plan = engine.Preview(q, null, CancellationToken.None))
            {
                string[] directories = Directory.GetDirectories(q.TempDirectory); Check(directories.Length == 1, "one plan cache session");
                string inside = Path.Combine(directories[0], "cannot-export-here.xlsx");
                Reject(delegate { engine.Export(plan, inside, null, CancellationToken.None); }, "output inside plan cache"); FillFixture.EmptyCache(q.TempDirectory);
            }
            Check(Directory.GetFiles(root, ".*.tmp.xlsx").Length == 0, "IO failures remove uncommitted temporary outputs");
        }
        private static void BoundsAndValidation(string root)
        {
            S source = Matrix("Source", new[] { "Key", "Value" }, R("A", "new")); string sp = Book(root, "source", false, source);
            S target = new S { Name = "Target", Headers = new[] { "Key", "Output" }, RowCount = 4, BodyColumns = 2,
                Get = delegate(int r, int c) { return r == 0 || r == 3 ? (c == 0 ? T("A") : null) : null; } };
            string tp = Book(root, "target", false, target); SimpleFillRequest q = Request(root, tp, target, 0, 1, FillFixture.Source(sp, source, 0, 1)); q.MaxRows = 4;
            Execute(root, "gap-within-limit", q, target, new[] { T("new"), null, null, T("new") }, new[] { Filled, Empty, Empty, Filled }, null);
            q.MaxRows = 3; PreviewRejected(q, "physical gap counts toward target row limit");
            S hugeGap = new S { Name = "Gap", Headers = target.Headers, RowCount = 100001, BodyColumns = 2,
                Get = delegate(int r, int c) { return (r == 0 || r == 100000) && c == 0 ? T("A") : null; } };
            string hp = Book(root, "gap100k", false, hugeGap);
            q = Request(root, hp, hugeGap, 0, 1, FillFixture.Source(sp, source, 0, 1)); PreviewRejected(q, "target row100001 sparse gap cannot evade cap");
            q = Request(root, sp, source, 0, 1, FillFixture.Source(hp, hugeGap, 0, 1)); PreviewRejected(q, "source row100001 sparse gap cannot evade cap");
            S a = Matrix("A", new[] { "Key", "Value", "Filter" }, R("A", "value", "no"), null, R("B", "value", "no"));
            S b = Matrix("B", a.Headers, R("C", "value", "no"), R("D", "value", "no")); string cumulative = Book(root, "cumulative", false, a, b);
            SimpleFillSource ca = FillFixture.Source(cumulative, a, 0, 1), cb = FillFixture.Source(cumulative, b, 0, 1);
            ca.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = FilterOperator.Equal, Value = "yes" };
            cb.Filter = new SimpleFillFilter { Enabled = true, Column = 2, Operator = FilterOperator.Equal, Value = "yes" };
            q = Request(root, sp, source, 0, 1, ca, cb); q.MaxRows = 4; PreviewRejected(q, "sources cumulative physical rows before filtering include gap");
            string[] wide = new string[256]; for (int c = 0; c < wide.Length; c++) wide[c] = "C" + c.ToString(Inv);
            S wideSheet = new S { Name = "Wide", Headers = wide, RowCount = 1, BodyColumns = 256, Get = delegate(int r, int c) { return c == 0 ? T("A") : T("v" + c); } };
            string wp = Book(root, "wide256", false, wideSheet); q = Request(root, wp, wideSheet, 0, 255, FillFixture.Source(wp, wideSheet, 0, 255));
            q.Write = SimpleFillWrite.Overwrite; Execute(root, "256-input-columns", q, wideSheet, new[] { T("v255") }, new[] { Filled }, null);
            string[] tooWide = new string[257]; for (int c = 0; c < tooWide.Length; c++) tooWide[c] = "C" + c.ToString(Inv);
            S rejectedWide = new S { Name = "TooWide", Headers = tooWide, RowCount = 1, BodyColumns = 257, Get = delegate(int r, int c) { return T(c == 0 ? "A" : "x"); } };
            string rp = Book(root, "wide257", false, rejectedWide); q = Request(root, rp, rejectedWide, 0, 1, FillFixture.Source(sp, source, 0, 1)); PreviewRejected(q, "257 input columns rejected");
            // Each mutation is isolated so a different invalid field cannot mask the intended validation.
            Action<SimpleFillRequest>[] invalid = {
                delegate(SimpleFillRequest r) { r.OutputColumn = -1; }, delegate(SimpleFillRequest r) { r.OutputColumn = 256; },
                delegate(SimpleFillRequest r) { r.TargetKeyColumn = -1; }, delegate(SimpleFillRequest r) { r.TargetKeyColumn = 2; },
                delegate(SimpleFillRequest r) { r.Sources[0].KeyColumn = 2; }, delegate(SimpleFillRequest r) { r.Sources[0].ValueColumn = -1; },
                delegate(SimpleFillRequest r) { r.Sources[0].Filter = new SimpleFillFilter { Enabled = true, Column = 2 }; },
                delegate(SimpleFillRequest r) { r.Sources.Clear(); }, delegate(SimpleFillRequest r) { r.MaxRows = 0; }, delegate(SimpleFillRequest r) { r.MaxRows = 100001; },
                delegate(SimpleFillRequest r) { r.MaximumIndexBytes = 0; }, delegate(SimpleFillRequest r) { r.MaximumIndexBytes = -1; },
                delegate(SimpleFillRequest r) { r.MaximumIndexBytes = 64L * 1024L * 1024L + 1; },
                delegate(SimpleFillRequest r) { r.Conflict = (SimpleFillConflict)987; }, delegate(SimpleFillRequest r) { r.Write = (SimpleFillWrite)987; },
                delegate(SimpleFillRequest r) { r.Sources[0].Filter = new SimpleFillFilter { Enabled = true, Column = 0, Operator = (FilterOperator)987 }; },
                delegate(SimpleFillRequest r) { r.Sources[0].Filter = new SimpleFillFilter { Enabled = true, Column = 0, Operator = FilterOperator.Greater, Value = "invalid" }; },
                delegate(SimpleFillRequest r) { r.Sources[0].Filter = new SimpleFillFilter { Enabled = true, Column = 0, Operator = FilterOperator.Between, Value = "2", Value2 = "1" }; },
                delegate(SimpleFillRequest r) { r.Sources[0].Filter = new SimpleFillFilter { Enabled = true, Column = 0, Operator = FilterOperator.InList, Value = " ;\r\n \t" }; }
            };
            for (int n = 0; n < invalid.Length; n++) { q = Request(root, sp, source, 0, 1, FillFixture.Source(sp, source, 0, 1)); invalid[n](q); PreviewRejected(q, "invalid request " + n); }
            q = Request(root, sp, source, 0, 1, FillFixture.Source(sp, source, 0, 1)); for (int n = 1; n < 129; n++) q.Sources.Add(FillFixture.Source(sp, source, 0, 1));
            PreviewRejected(q, "129 source selections");
            string unsupported = Path.Combine(root, "input.csv"); File.WriteAllText(unsupported, "Key,Value\nA,new", new UTF8Encoding(false));
            q = Request(root, sp, source, 0, 1, FillFixture.Source(unsupported, source, 0, 1)); PreviewRejected(q, "unsupported CSV source");
            string corrupt = Path.Combine(root, "corrupt.xlsx"); File.WriteAllText(corrupt, "not a zip", new UTF8Encoding(false));
            q = Request(root, sp, source, 0, 1, FillFixture.Source(corrupt, source, 0, 1)); PreviewRejected(q, "malformed XLSX");
        }
        private static void BudgetAndCache(string root)
        {
            Check(new SimpleFillRequest().MaximumIndexBytes == 64L * 1024L * 1024L, "default index budget64MiB");
            string payload = new string('X', 16384);
            S s = new S { Name = "Source", Headers = new[] { "Key", "Value" }, RowCount = 128, BodyColumns = 2,
                Get = delegate(int r, int c) { return c == 0 ? T("K" + r.ToString(Inv)) : T(payload + r.ToString(Inv)); } };
            S t = Matrix("Target", new[] { "Key", "Output" }, R("K0", "")); string sp = Book(root, "source", false, s), tp = Book(root, "target", false, t);
            SimpleFillRequest q = Request(root, tp, t, 0, 1, FillFixture.Source(sp, s, 0, 1)); q.MaximumIndexBytes = 1024;
            PreviewRejected(q, "forced bounded index budget"); q.MaximumIndexBytes = 2L * 1024L * 1024L;
            PreviewRejected(q, "budget includes candidate payload, not just short keys");
            q.MaximumIndexBytes = 64L * 1024L * 1024L;
            Execute(root, "normal-budget", q, t, new[] { T(payload + "0") }, new[] { Filled }, delegate(SimpleFillPlan p) { Check(p.SourceRows == 128, "no silent truncation on budget paths"); });
            string file = Path.Combine(root, "cache-is-a-file"); File.WriteAllText(file, "keep", new UTF8Encoding(false)); FillFixture.Stamp stamp = new FillFixture.Stamp(file); q.TempDirectory = file;
            Reject(delegate { using (SimpleFillPlan unexpected = new SimpleFillWorkflow().Preview(q, null, CancellationToken.None)) { } }, "cache creation failure"); stamp.AssertSame();
        }
    }
}

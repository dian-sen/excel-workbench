using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    // Opt-in deterministic end-to-end workload, never a target-system certification.
    public static class SimpleDataScaleTests
    {
        private const int Rows = 100000, Columns = 20;
        private const string Ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static long checks;
        public static void Run()
        {
            checks = 0;
            string root = AppTemp.CreateDirectory(null, "data-scale-");
            try
            {
                Console.WriteLine("DATA SCALE workload=100000x20; bidirectional fill, five date spellings, self duplicate grouping 80000/20000; OS cache not flushed");
                string source = Path.Combine(root, "source.xlsx"); Stopwatch generation = Stopwatch.StartNew(); Generate(source);
                Console.WriteLine("DATA SCALE generationSeconds=" + generation.Elapsed.TotalSeconds.ToString("F3", Inv));
                using (ZipArchive zip = ZipFile.OpenRead(source)) Check(zip.GetEntry("xl/worksheets/sheet1.xml").Length > 64L * 1024 * 1024, "worksheet >64 MiB");
                WorkbookIO io = new WorkbookIO(); string original = Hash(source); SimpleDataEditOutcome fill = null;
                Measure("fill-two-columns", delegate
                {
                    SimpleDataEditPlan plan = io.PreviewSimpleDataEdit(new SimpleDataEditRequest { Sheet = Select(source), Mode = SimpleDataEditMode.FillBlanks, ColumnA = 0, ColumnB = 1 }, null, CancellationToken.None);
                    Check(plan.CanApply && plan.FilledCells == Rows && plan.IssueCells == 0, "100k fill preview");
                    Check(Hash(source) == original, "fill preview is read-only"); fill = io.EditSimpleData(plan, null, CancellationToken.None);
                });
                Check(!String.IsNullOrEmpty(fill.BackupPath) && Hash(fill.BackupPath) == original, "fill exact original backup");
                Verify(source, false, false); string afterFill = Hash(source); SimpleDataEditOutcome dated = null;
                Measure("convert-date-column", delegate
                {
                    SimpleDataEditPlan plan = io.PreviewSimpleDataEdit(new SimpleDataEditRequest { Sheet = Select(source), Mode = SimpleDataEditMode.ConvertDates, ColumnA = 2,
                        Dates = new SimpleDateOptions { DefaultYear = 2026, MinimumYear = 1900, MaximumYear = 2031, TwoDigitYearBase = 2000 } }, null, CancellationToken.None);
                    Check(plan.CanApply && plan.IssueCells == 0 && plan.ChangedCells >= Rows, "100k five-spelling date preview");
                    Check(Hash(source) == afterFill, "date preview is read-only"); dated = io.EditSimpleData(plan, null, CancellationToken.None);
                });
                Check(!String.IsNullOrEmpty(dated.BackupPath) && Hash(dated.BackupPath) == afterFill, "date exact previous-source backup");
                Verify(source, true, false); string beforeSort = Hash(source), sorted = Path.Combine(root, "sorted.xlsx"); SimpleOutcome result = null;
                Measure("self-duplicate-whole-row-sort", delegate
                {
                    result = new SimpleWorkflow().Run(new SimpleRequest { Mode = SimpleMode.Lookup, Target = Select(source), Reference = Select(source), TargetColumn = 3, ReferenceColumn = 3,
                        SortSameFileDuplicates = true, OutputPath = sorted, TempDirectory = root }, null, CancellationToken.None);
                });
                Check(result.Rows == Rows && result.DuplicateRows == 80000 && result.UniqueRows == 20000 && result.ReviewRows == 0 && result.EmptyRows == 0, "exclude self, exact duplicate/unique totals");
                Check(Hash(source) == beforeSort, "sorting never writes source"); Verify(sorted, true, true);
                Console.WriteLine("SimpleDataScaleTests PASS assertions=" + checks.ToString(Inv) + "; three complete independent readbacks, native numeric dates, exact backup hashes and whole-row order; not Server 2008 certification");
            }
            finally { Directory.Delete(root, true); }
        }
        private static void Check(bool value, string why) { checks++; if (!value) throw new InvalidDataException("SimpleDataScaleTests: " + why); }
        private static List<string> Headers() { List<string> r = new List<string>(); for (int c = 0; c < Columns; c++) r.Add("列" + c.ToString("D2", Inv)); return r; }
        private static SimpleSheet Select(string path)
        {
            SheetMetadata m = new WorkbookIO().InspectSimple(path, 1, 0, CancellationToken.None).Sheets[0];
            return new SimpleSheet { FilePath = path, SheetName = m.Name, HeaderRow = 1, Headers = new List<string>(m.Headers) };
        }
        private static string Hash(string path) { using (SHA256 h = SHA256.Create()) using (Stream f = File.OpenRead(path)) return BitConverter.ToString(h.ComputeHash(f)); }
        private static string Address(int col, int row) { string a = ""; int n = col + 1; while (n > 0) { n--; a = (char)('A' + n % 26) + a; n /= 26; } return a + row.ToString(Inv); }
        private static string Id(int row) { return "00" + (1234567890000000L + row).ToString("D16", Inv); }
        private static string Original(int row, int col)
        {
            if (col == 0) return row % 2 == 0 ? Id(row) : "\u00A0 \t\r\n\u200B\uFEFF\u2060";
            if (col == 1) return row % 2 == 0 ? " \t\n\u3000\u200B" : Id(row);
            if (col == 2) return new[] { "260120", "2026120", "26.1.20", "1.20", "2026-1-20" }[row % 5];
            if (col == 3) return row < 80000 ? "D" + (row % 40000).ToString("D6", Inv) : "U" + row.ToString("D6", Inv);
            if (col == 4) return (100000 + row).ToString(Inv);
            if (col == 5) return "123456789012345678";
            if (col == 6) return "line\r\nvalue-" + row.ToString(Inv) + "-literal_x000D_";
            if (col == 7) return "=literal-not-formula-" + row.ToString(Inv);
            return ("R" + row.ToString("D10", Inv) + "C" + col.ToString("D2", Inv)).PadRight(32, 'X');
        }
        private static void Entry(ZipArchive z, string name, string text)
        { using (Stream s = z.CreateEntry(name, CompressionLevel.Fastest).Open()) { byte[] b = Encoding.UTF8.GetBytes(text); s.Write(b, 0, b.Length); } }
        private static void Generate(string path)
        {
            using (FileStream f = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive z = new ZipArchive(f, ZipArchiveMode.Create))
            {
                Entry(z, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
                Entry(z, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"book\" Type=\"" + Rel + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Entry(z, "xl/workbook.xml", "<workbook xmlns=\"" + Ns + "\" xmlns:r=\"" + Rel + "\"><sheets><sheet name=\"数据\" sheetId=\"1\" r:id=\"sheet\"/></sheets></workbook>");
                Entry(z, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"sheet\" Type=\"" + Rel + "/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"styles\" Type=\"" + Rel + "/styles\" Target=\"styles.xml\"/></Relationships>");
                Entry(z, "xl/styles.xml", "<styleSheet xmlns=\"" + Ns + "\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs></styleSheet>");
                XmlWriterSettings settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize };
                using (Stream s = z.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Fastest).Open())
                using (XmlWriter w = XmlWriter.Create(s, settings))
                {
                    w.WriteStartDocument(); w.WriteStartElement("worksheet", Ns); w.WriteStartElement("dimension", Ns); w.WriteAttributeString("ref", "A1:T100001"); w.WriteEndElement();
                    w.WriteStartElement("cols", Ns); w.WriteStartElement("col", Ns); w.WriteAttributeString("min", "1"); w.WriteAttributeString("max", "20"); w.WriteAttributeString("width", "12"); w.WriteAttributeString("customWidth", "1"); w.WriteEndElement(); w.WriteEndElement();
                    w.WriteStartElement("sheetData", Ns); List<string> names = Headers();
                    for (int r = -1; r < Rows; r++)
                    {
                        int physical = r + 2; w.WriteStartElement("row", Ns); w.WriteAttributeString("r", physical.ToString(Inv));
                        for (int c = 0; c < Columns; c++)
                        {
                            string text = r < 0 ? names[c] : Original(r, c); bool number = r >= 0 && c == 4;
                            w.WriteStartElement("c", Ns); w.WriteAttributeString("r", Address(c, physical)); w.WriteAttributeString("s", number ? "0" : "1");
                            if (number) { w.WriteElementString("v", Ns, text); }
                            else { w.WriteAttributeString("t", "inlineStr"); w.WriteStartElement("is", Ns); w.WriteStartElement("t", Ns); w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"); w.WriteString(Encode(text)); w.WriteEndElement(); w.WriteEndElement(); }
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }
                    w.WriteEndElement(); w.WriteEndElement(); w.WriteEndDocument();
                }
            }
        }
        private static string Encode(string value)
        {
            StringBuilder b = new StringBuilder();
            for (int i = 0; i < value.Length; i++)
            {
                if (i + 6 < value.Length && value[i] == '_' && value[i + 1] == 'x' && value[i + 6] == '_') b.Append("_x005F_");
                else b.Append(value[i]);
            }
            return b.ToString();
        }
        private static string Decode(string value)
        {
            StringBuilder b = new StringBuilder();
            for (int i = 0; i < value.Length; i++)
            {
                int n;
                if (i + 6 < value.Length && value[i] == '_' && value[i + 1] == 'x' && value[i + 6] == '_' && Int32.TryParse(value.Substring(i + 2, 4), NumberStyles.HexNumber, Inv, out n)) { b.Append((char)n); i += 6; }
                else b.Append(value[i]);
            }
            return b.ToString();
        }
        private static string Format(XmlDocument styles, int index)
        {
            XmlNamespaceManager n = new XmlNamespaceManager(styles.NameTable); n.AddNamespace("x", Ns);
            XmlNodeList xfs = styles.SelectNodes("/x:styleSheet/x:cellXfs/x:xf", n); Check(index >= 0 && index < xfs.Count, "valid style index");
            string id = ((XmlElement)xfs[index]).GetAttribute("numFmtId"); if (id == "49") return "@"; if (id == "0") return "General";
            foreach (XmlElement f in styles.SelectNodes("/x:styleSheet/x:numFmts/x:numFmt", n)) if (f.GetAttribute("numFmtId") == id) return f.GetAttribute("formatCode"); return "builtin:" + id;
        }
        private static void Verify(string path, bool dates, bool sorted)
        {
            Stopwatch sw = Stopwatch.StartNew(); int rows = 0; long cells = 0; List<string> names = Headers(); if (sorted) names.Add("查重结果");
            string serial = (new DateTime(2026, 1, 20) - new DateTime(1899, 12, 30)).Days.ToString(Inv);
            using (ZipArchive z = ZipFile.OpenRead(path))
            {
                XmlDocument styles = new XmlDocument { XmlResolver = null }; using (Stream s = z.GetEntry("xl/styles.xml").Open()) styles.Load(s);
                Dictionary<int, string> formats = new Dictionary<int, string>(); bool wideDate = !dates;
                using (Stream stream = z.GetEntry("xl/worksheets/sheet1.xml").Open())
                using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element) continue;
                        if (reader.LocalName == "col" && dates) { int min = Int32.Parse(reader.GetAttribute("min"), Inv), max = Int32.Parse(reader.GetAttribute("max"), Inv); decimal width; if (min <= 3 && max >= 3 && Decimal.TryParse(reader.GetAttribute("width"), NumberStyles.Number, Inv, out width) && width >= 16) wideDate = true; }
                        if (reader.LocalName != "row") continue;
                        int physical = Int32.Parse(reader.GetAttribute("r"), Inv); Check(physical == rows + 1, "physical row order " + physical); int output = rows - 1;
                        int original = sorted && output >= 0 && output < 80000 ? (output % 2 == 0 ? output / 2 : output / 2 + 40000) : output;
                        int count = 0;
                        using (XmlReader rr = reader.ReadSubtree())
                        {
                            XmlDocument row = new XmlDocument { PreserveWhitespace = true, XmlResolver = null }; row.Load(rr); XmlNamespaceManager n = new XmlNamespaceManager(row.NameTable); n.AddNamespace("x", Ns);
                            foreach (XmlElement c in row.SelectNodes("/x:row/x:c", n))
                            {
                                Check(count < names.Count && c.GetAttribute("r") == Address(count, physical), "all cell coordinates");
                                string t = c.GetAttribute("t"), value; XmlNode formula = c.SelectSingleNode("x:f", n); Check(formula == null, "literal data never formula");
                                if (t == "inlineStr") { StringBuilder b = new StringBuilder(); foreach (XmlNode text in c.SelectNodes("x:is//x:t", n)) b.Append(text.InnerText); value = Decode(b.ToString()); }
                                else { XmlNode v = c.SelectSingleNode("x:v", n); value = v == null ? "" : v.InnerText; }
                                string expected = rows == 0 ? names[count] : count == Columns ? (output < 80000 ? "重复" : "未重复") : count < 2 ? Id(original) : count == 2 && dates ? serial : Original(original, count);
                                Check(value == expected, "exact value row=" + physical + " col=" + count);
                                bool numeric = rows > 0 && (count == 4 || (count == 2 && dates)); Check(numeric ? t == "" || t == "n" : t == "inlineStr", "native numeric or exact text type");
                                int style = String.IsNullOrEmpty(c.GetAttribute("s")) ? 0 : Int32.Parse(c.GetAttribute("s"), Inv); string format; if (!formats.TryGetValue(style, out format)) { format = Format(styles, style); formats[style] = format; }
                                if (rows > 0 && count < 2) Check(format == "@", "long IDs are text-format values");
                                if (rows > 0 && count == 2 && dates) Check(format == "yyyy-mm-dd", "actual date display format");
                                count++; cells++;
                            }
                        }
                        Check(count == names.Count, "complete row width"); rows++;
                    }
                }
                Check(wideDate, "date column widened to at least 16");
            }
            Check(rows == Rows + 1 && cells == (long)(Rows + 1) * names.Count, "complete row and cell totals");
            Console.WriteLine("DATA SCALE READBACK PASS seconds=" + sw.Elapsed.TotalSeconds.ToString("F3", Inv) + " rows=" + rows.ToString(Inv) + " cells=" + cells.ToString(Inv));
        }
        private static void Measure(string stage, Action action)
        {
            long privatePeak = 0, workingPeak = 0; object gate = new object(); Process process = Process.GetCurrentProcess();
            Action sample = delegate { lock (gate) { process.Refresh(); privatePeak = Math.Max(privatePeak, process.PrivateMemorySize64); workingPeak = Math.Max(workingPeak, process.WorkingSet64); } };
            Stopwatch sw = Stopwatch.StartNew(); sample();
            using (System.Threading.Timer timer = new System.Threading.Timer(delegate { sample(); }, null, 0, 100))
            {
                try { action(); }
                finally { sw.Stop(); sample(); lock (gate) Console.WriteLine("DATA SCALE stage=" + stage + " seconds=" + sw.Elapsed.TotalSeconds.ToString("F3", Inv) + " sampledPrivateMiB=" + (privatePeak / 1048576.0).ToString("F1", Inv) + " sampledWorkingMiB=" + (workingPeak / 1048576.0).ToString("F1", Inv) + " sampleMs=100 (generation/independent readback excluded)"); }
            }
            process.Dispose();
        }
    }
}

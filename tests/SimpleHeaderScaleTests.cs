using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    // Opt-in real workbook benchmark. No user files, Office installation or system changes.
    public static class SimpleHeaderScaleTests
    {
        private const int Rows = 100000;
        private const int Columns = 20;
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static long checks;
        public static void Run()
        {
            checks = 0;
            string root = AppTemp.CreateDirectory(null, "header-scale-");
            try
            {
                Console.WriteLine("HEADER SCALE workload=100000x20+1tail; insert=99999x20; fixed-seed lexical values; OS cache not flushed");
                string source = Path.Combine(root, "wide-source.xlsx");
                List<string> names = Names("旧"); List<string> edited = Names("新 ");
                Stopwatch generation = Stopwatch.StartNew(); Generate(source, Rows, names, true);
                Console.WriteLine("HEADER SCALE generationSeconds=" + generation.Elapsed.TotalSeconds.ToString("F3", Inv));
                using (ZipArchive zip = ZipFile.OpenRead(source))
                    Check(zip.GetEntry("xl/worksheets/sheet1.xml").Length > 64L * 1024 * 1024, "worksheet exceeds the old whole-DOM boundary");
                string originalHash = Hash(source); WorkbookIO io = new WorkbookIO();
                SimpleSheet selected = Select(source);
                SimpleHeaderEditOutcome modified = null;
                Measure("rename-and-delete", delegate
                {
                    SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, edited, false, true, CancellationToken.None);
                    Check(plan.FirstDeletedColumn == 21 && plan.DeletedColumns == 1 && plan.AffectedRows == Rows, "100k trailing-column preview");
                    modified = io.EditSimpleHeaders(plan, CancellationToken.None);
                });
                Check(Hash(modified.BackupPath) == originalHash, "exact original backup on wide file");
                Verify(source, edited, Rows, false, false, names);
                string merged = Path.Combine(root, "merged.xlsx");
                SimpleOutcome exported = null;
                Measure("append-after-edit", delegate
                {
                    exported = new SimpleWorkflow().Run(new SimpleRequest { Mode = SimpleMode.Append, OutputPath = merged,
                        Sheets = new List<SimpleSheet> { Select(source) }, TempDirectory = root }, null, CancellationToken.None);
                });
                Check(exported.Rows == Rows, "subsequent export contains all 100k rows");
                List<string> cleaned = edited.Select(HeaderNormalizer.Normalize).ToList();
                Verify(merged, cleaned, Rows, false, false, names);
                string insertSource = Path.Combine(root, "insert-source.xlsx");
                Generate(insertSource, Rows - 1, names, false); string insertHash = Hash(insertSource);
                SimpleHeaderEditOutcome inserted = null;
                Measure("insert-header", delegate
                {
                    SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(Select(insertSource), edited, true, false, CancellationToken.None);
                    Check(plan.AffectedRows == Rows, "insert preview includes original header and 99999 stored data rows");
                    inserted = io.EditSimpleHeaders(plan, CancellationToken.None);
                });
                Check(Hash(inserted.BackupPath) == insertHash, "insert backup contains exact original file");
                Verify(insertSource, edited, Rows, true, false, names);
                Console.WriteLine("SimpleHeaderScaleTests PASS assertions=" + checks.ToString(Inv) + "; all rows/cells checked; actual source writes and independent ZIP/XML readback; not Server 2008 certification");
            }
            finally { Directory.Delete(root, true); }
        }
        private static void Check(bool value, string reason) { checks++; if (!value) throw new InvalidDataException("SimpleHeaderScaleTests: " + reason); }
        private static List<string> Names(string prefix)
        { List<string> result = new List<string>(); for (int c = 0; c < Columns; c++) result.Add(prefix + "列" + c.ToString("D2", Inv)); return result; }
        private static SimpleSheet Select(string path)
        {
            SheetMetadata sheet = new WorkbookIO().InspectSimple(path, 1, 0, CancellationToken.None).Sheets[0];
            return new SimpleSheet { FilePath = path, SheetName = sheet.Name, HeaderRow = 1, Headers = new List<string>(sheet.Headers) };
        }
        private static string Hash(string path) { using (SHA256 hash = SHA256.Create()) using (Stream file = File.OpenRead(path)) return BitConverter.ToString(hash.ComputeHash(file)); }
        private static string Address(int column, int row)
        { string value = ""; int n = column + 1; while (n > 0) { n--; value = (char)('A' + n % 26) + value; n /= 26; } return value + row.ToString(Inv); }
        private static string Payload(int row, int col)
        {
            if (col == 0) return "00" + row.ToString("D10", Inv);
            if (col == 1) return "123456789012345678";
            if (col == 2) return (row % 1000).ToString(Inv) + ".125";
            if (col == 3) return "=literal-" + row.ToString(Inv);
            return ("R" + row.ToString("D10", Inv) + "C" + col.ToString("D2", Inv)).PadRight(32, 'X');
        }
        private static void Entry(ZipArchive zip, string name, string text)
        { using (Stream stream = zip.CreateEntry(name, CompressionLevel.Fastest).Open()) { byte[] data = Encoding.UTF8.GetBytes(text); stream.Write(data, 0, data.Length); } }
        private static void Generate(string path, int rows, IList<string> headers, bool tail)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create))
            {
                Entry(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
                Entry(zip, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"book\" Type=\"" + RelNs + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Entry(zip, "xl/workbook.xml", "<workbook xmlns=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\"><sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"sheet1\"/></sheets></workbook>");
                Entry(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"sheet1\" Type=\"" + RelNs + "/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
                using (Stream stream = zip.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Fastest).Open())
                using (XmlWriter x = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize }))
                {
                    x.WriteStartDocument(); x.WriteStartElement("worksheet", MainNs); x.WriteStartElement("dimension", MainNs);
                    x.WriteAttributeString("ref", "A1:" + Address(Columns + (tail ? 0 : -1), rows + 1)); x.WriteEndElement();
                    x.WriteStartElement("sheetData", MainNs);
                    for (int r = 1; r <= rows + 1; r++)
                    {
                        x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", r.ToString(Inv));
                        for (int c = 0; c < Columns + (tail ? 1 : 0); c++)
                        {
                            bool numeric = r > 1 && c == 2; string text = r == 1 ? (c < Columns ? headers[c] : "") : c == Columns ? "DELETE_" + (r - 2).ToString(Inv) : Payload(r - 2, c);
                            x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", Address(c, r));
                            if (numeric) x.WriteElementString("v", MainNs, text);
                            else { x.WriteAttributeString("t", "inlineStr"); x.WriteStartElement("is", MainNs); x.WriteStartElement("t", MainNs); x.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"); x.WriteString(text); x.WriteEndElement(); x.WriteEndElement(); }
                            x.WriteEndElement();
                        }
                        x.WriteEndElement();
                    }
                    x.WriteEndElement(); x.WriteEndElement(); x.WriteEndDocument();
                }
            }
        }
        private static void Verify(string path, IList<string> headers, int dataRows, bool inserted, bool tail, IList<string> originalHeaders)
        {
            Stopwatch clock = Stopwatch.StartNew(); int lastRow = 0; long cellsChecked = 0;
            using (ZipArchive zip = ZipFile.OpenRead(path))
            {
                ZipArchiveEntry part = zip.GetEntry("xl/worksheets/sheet1.xml");
                if (part == null)
                {
                    // Simple export writes its single worksheet under a different relationship id.
                    part = zip.Entries.First(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal));
                }
                using (Stream input = part.Open())
                using (XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                {
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row") continue;
                        int number = Int32.Parse(reader.GetAttribute("r"), Inv); Check(number == ++lastRow, "strict contiguous row order");
                        XmlDocument row = new XmlDocument(); row.XmlResolver = null; using (XmlReader sub = reader.ReadSubtree()) row.Load(sub);
                        XmlNodeList values = row.SelectNodes("/*[local-name()='row']/*[local-name()='c']");
                        Check(values.Count == Columns + (tail ? 1 : 0), "no added/lost cell columns");
                        for (int c = 0; c < values.Count; c++)
                        {
                            XmlElement cell = (XmlElement)values[c]; Check(cell.GetAttribute("r") == Address(c, number), "cell coordinate");
                            string raw; string type = cell.GetAttribute("t");
                            if (type == "inlineStr") { StringBuilder text = new StringBuilder(); foreach (XmlNode node in cell.SelectNodes(".//*[local-name()='t']")) text.Append(node.InnerText); raw = text.ToString(); }
                            else { XmlNode value = cell.SelectSingleNode("*[local-name()='v']"); raw = value == null ? "" : value.InnerText; }
                            string expected = number == 1 ? headers[c] : inserted && number == 2 ? originalHeaders[c] : Payload(number - (inserted ? 3 : 2), c);
                            Check(raw == expected, "exact value at " + Address(c, number));
                            bool numeric = number > (inserted ? 2 : 1) && c == 2;
                            Check(numeric ? type == "" || type == "n" : type == "inlineStr", "preserved lexical type at " + Address(c, number)); cellsChecked++;
                        }
                    }
                }
            }
            Check(lastRow == dataRows + 1, "complete physical row count");
            Console.WriteLine("HEADER SCALE READBACK PASS seconds=" + clock.Elapsed.TotalSeconds.ToString("F3", Inv) + " rows=" + lastRow.ToString(Inv) + " cells=" + cellsChecked.ToString(Inv));
        }
        private static void Measure(string stage, Action operation)
        {
            long peakPrivate = 0, peakWorking = 0; object gate = new object();
            Action sample = delegate { using (Process process = Process.GetCurrentProcess()) { process.Refresh(); lock (gate) { peakPrivate = Math.Max(peakPrivate, process.PrivateMemorySize64); peakWorking = Math.Max(peakWorking, process.WorkingSet64); } } };
            Stopwatch clock = Stopwatch.StartNew(); sample();
            using (Timer timer = new Timer(delegate(object state) { sample(); }, null, 0, 100))
            {
                try { operation(); }
                finally { clock.Stop(); sample(); lock (gate) Console.WriteLine("HEADER SCALE stage=" + stage + " seconds=" + clock.Elapsed.TotalSeconds.ToString("F3", Inv) + " sampledPrivateMiB=" + (peakPrivate / 1048576.0).ToString("F1", Inv) + " sampledWorkingMiB=" + (peakWorking / 1048576.0).ToString("F1", Inv) + " sampleMs=100 (generation/independent verification excluded)"); }
            }
        }
    }
}

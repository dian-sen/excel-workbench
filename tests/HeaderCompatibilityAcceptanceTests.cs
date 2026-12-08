using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Independent OOXML compatibility acceptance: only disposable fixtures, no Excel or shell.</summary>
    public static class HeaderCompatibilityAcceptanceTests
    {
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string X14ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
        private const string Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private const string Target = "xl/worksheets/sheet1.xml";
        private const string Other = "xl/worksheets/sheet2.xml";
        private const string RawId = "00001234567890123456789";
        private const string RawNote = "原文\r\nCR\rLF\n_literal_x000D_\u0001\u200B";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static readonly CancellationToken None = CancellationToken.None;
        private static int assertions;

        public static void Run()
        {
            assertions = 0; string root = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "HC-" + Guid.NewGuid().ToString("N")));
            Directory.CreateDirectory(root); List<string> failures = new List<string>();
            try
            {
                Case("frozen-insertion-counts-before-at-after-boundary", delegate { FrozenInsertion(root); }, failures);
                Case("frozen-tail-deletion-distinguishes-pane-from-selection", delegate { FrozenDeletion(root); }, failures);
                Case("split-pane-twips-do-not-become-row-or-column-counts", delegate { SplitPanes(root); }, failures);
                Case("zero-frozen-pane-removed-with-valid-selection", delegate { ZeroPanes(root); }, failures);
                Case("known-metadata-attributes-survive-all-write-paths", delegate { Metadata(root); }, failures);
                Case("unselected-sheet-extension-is-opaque-and-byte-preserved", delegate { OtherSheetMetadata(root); }, failures);
                Case("extension-coordinate-attributes-and-unknown-uri-fail-closed", delegate { UnsafeMetadata(root); }, failures);
                Case("formula-ranges-and-complex-relations-still-fail-closed", delegate { UnsupportedFeatures(root); }, failures);
                Case("invalid-pane-boundaries-reject-without-writing", delegate { InvalidPanes(root); }, failures);
                if (failures.Count != 0) throw new InvalidOperationException("HeaderCompatibilityAcceptanceTests failures (" + failures.Count.ToString(Inv) + "):\n" + String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("HeaderCompatibilityAcceptanceTests PASS assertions=" + assertions.ToString(Inv) + " (independent OOXML, native pane units, exact backup SHA and untouched parts)");
            }
            finally { if (Directory.Exists(root)) Directory.Delete(root, true); }
        }
        private static void Case(string name, Action action, List<string> failures)
        { try { action(); Console.WriteLine("HeaderCompatibilityAcceptanceTests " + name + " PASS"); } catch (Exception ex) { failures.Add(name + ": " + ex); Console.WriteLine("HeaderCompatibilityAcceptanceTests " + name + " FAIL: " + ex.Message); } }
        private static void Check(bool value, string why)
        { assertions++; if (!value) throw new InvalidOperationException("HeaderCompatibilityAcceptanceTests: " + why); }
        private static string PathFor(string root, string name)
        { string dir = Path.Combine(root, name); Directory.CreateDirectory(dir); return Path.Combine(dir, "source.xlsx"); }

        private static void FrozenInsertion(string root)
        {
            foreach (string state in new[] { "frozen", "frozenSplit" })
            foreach (int y in new[] { 4, 2, 0 })
            {
                string path = PathFor(root, "insert-" + state + "-" + y.ToString(Inv));
                Write(path, Fixture(Sheet(View(state, "3", y.ToString(Inv), "E6", "E3", "A1:B2 C3:E5 E8"), false, "")));
                Applied result = Apply(path, "insert"); string expectedY = y == 4 ? "5" : y.ToString(Inv);
                CheckViews(result.Before, result.After, "E7", "E7", "E4", "A1:B2 C4:E6 E9", "3", expectedY, false);
                CheckBody(result, "insert"); Check(Pane(result.After).GetAttribute("ySplit") == expectedY, "row three increments only a nonzero frozen boundary at or after row three");
            }
        }
        private static void FrozenDeletion(string root)
        {
            foreach (string state in new[] { "frozen", "frozenSplit" })
            foreach (int x in new[] { 5, 2, 0 })
            {
                string path = PathFor(root, "delete-" + state + "-" + x.ToString(Inv));
                Write(path, Fixture(Sheet(View(state, x.ToString(Inv), "2", "F5", "E4", "A1:E5 D2:E5 E8"), false, "")));
                Applied result = Apply(path, "delete"); string expectedX = x == 5 ? "3" : x.ToString(Inv); string paneTop = x == 5 ? "D5" : "C5";
                CheckViews(result.Before, result.After, "C5", paneTop, "C4", "A1:C5 C2:C5 C8", expectedX, "2", false);
                CheckBody(result, "delete"); XmlElement pane = Pane(result.After); int paneColumn = Column(pane.GetAttribute("topLeftCell"));
                Check(paneColumn >= Int32.Parse(expectedX, Inv) + 1, "pane remains in the scrollable region, unlike selection endpoint clipping");
            }
        }
        private static void SplitPanes(string root)
        {
            foreach (string operation in new[] { "insert", "delete" })
            {
                string path = PathFor(root, "split-" + operation); Write(path, Fixture(Sheet(View("split", "2400.5", "900.25", "E6", "E3", "A1:B2 C3:E5 E8"), false, "")));
                Applied result = Apply(path, operation);
                if (operation == "insert") CheckViews(result.Before, result.After, "E7", "E7", "E4", "A1:B2 C4:E6 E9", "2400.5", "900.25", false);
                else CheckViews(result.Before, result.After, "C6", "C6", "C3", "A1:B2 C3:C5 C8", "2400.5", "900.25", false);
                CheckBody(result, operation); Check(Pane(result.After).GetAttribute("xSplit") == "2400.5" && Pane(result.After).GetAttribute("ySplit") == "900.25", "split twips retain their original values and spelling");
            }
        }
        private static void ZeroPanes(string root)
        {
            foreach (string state in new[] { "frozen", "frozenSplit" })
            foreach (string operation in new[] { "insert", "delete" })
            {
                string path = PathFor(root, "zero-" + state + "-" + operation); Write(path, Fixture(Sheet(View(state, "0", "0", "E6", "E3", "A1:B2 C3:E5 E8"), false, "")));
                Applied result = Apply(path, operation);
                if (operation == "insert") CheckViews(result.Before, result.After, "E7", null, "E4", "A1:B2 C4:E6 E9", null, null, true);
                else CheckViews(result.Before, result.After, "C6", null, "C3", "A1:B2 C3:C5 C8", null, null, true);
                Check(Pane(result.After) == null, "zero frozen axes are not turned into a phantom frozen first row"); CheckBody(result, operation);
            }
        }
        private static void Metadata(string root)
        {
            foreach (string operation in new[] { "insert", "delete", "rename" })
            {
                string path = PathFor(root, "metadata-" + operation); Write(path, Fixture(Sheet(NoPaneView(), true, "<extLst/>")));
                Applied result = Apply(path, operation); CheckBody(result, operation);
                XmlElement beforeFormat = Node(result.Before, "sheetFormatPr"), afterFormat = Node(result.After, "sheetFormatPr");
                Check(Signature(beforeFormat) == Signature(afterFormat), "x14ac:dyDescent and ordinary default sizing remain unchanged");
                Check(result.After.DocumentElement.GetAttribute("uid", Revision) == "{11111111-2222-3333-4444-555555555555}", "worksheet xr:uid survives the rewrite");
                Check(result.After.DocumentElement.GetAttribute("Ignorable", Mc) == "x14ac xr", "known markup-compatibility declaration survives the rewrite");
                Check(Signature(Node(result.Before, "extLst")) == Signature(Node(result.After, "extLst")), "empty extension list is retained without inventing an unsupported extension");
                int row = operation == "insert" ? 5 : 4; Check(Row(result.After, row).GetAttribute("dyDescent", X14ac) == "0.25", "row metadata stays with its physical row");
                if (operation == "rename") Check(Signature(Node(result.Before, "sheetViews")) == Signature(Node(result.After, "sheetViews")), "rename does not rewrite view metadata");
            }
        }
        private static void OtherSheetMetadata(string root)
        {
            foreach (string operation in new[] { "insert", "delete" })
            {
                string path = PathFor(root, "other-extension-" + operation); Dictionary<string, byte[]> parts = Fixture(Sheet(NoPaneView(), true, ""));
                string other = Encoding.UTF8.GetString(parts[Other]); parts[Other] = Bytes(other.Replace("</worksheet>", "<extLst><ext uri=\"urn:other-sheet-private\"><opaque xmlns=\"urn:other-sheet-private\" value=\"unselected metadata\"/></ext></extLst></worksheet>"));
                Write(path, parts); Applied result = Apply(path, operation); CheckBody(result, operation); EqualBytes(result.AfterParts[Other], parts[Other], "unselected extension XML is not interpreted, dropped or rewritten");
            }
        }
        private static void UnsafeMetadata(string root)
        {
            foreach (string attribute in new[] { "ref", "sqref", "topLeftCell", "activeCell", "xSplit", "ySplit", "min", "max", "colId", "formula" })
            {
                string path = PathFor(root, "unsafe-attribute-" + attribute); string sheet = Sheet(NoPaneView(), true, "").Replace("<row r=\"4\"", "<row x14ac:" + attribute + "=\"A4:E8\" r=\"4\"");
                Write(path, Fixture(sheet)); RejectBoth(path, "extension coordinate attribute " + attribute);
            }
            string unknown = PathFor(root, "unsafe-ext-uri"); Write(unknown, Fixture(Sheet(NoPaneView(), true, "<extLst><ext uri=\"urn:not-whitelisted\"><x14ac:dyDescent val=\"0.25\"/></ext></extLst>"))); RejectBoth(unknown, "unknown extension URI is not excused by a known child namespace", "节点「ext」", "urn:not-whitelisted");
            string foreign = PathFor(root, "unsafe-ext-namespace"); Write(foreign, Fixture(Sheet(NoPaneView(), true, "<extLst><ext uri=\"urn:not-whitelisted\"><foreign xmlns=\"urn:coordinate-extension\" ref=\"A4:E8\"/></ext></extLst>"))); RejectBoth(foreign, "foreign extension with a range", "节点「ext」", "urn:not-whitelisted");
            foreach (string uri in new[] { X14ac, Revision })
            {
                string path = PathFor(root, uri == X14ac ? "unsafe-namespace-as-uri-ac" : "unsafe-namespace-as-uri-xr");
                Write(path, Fixture(Sheet(NoPaneView(), true, "<extLst><ext uri=\"" + uri + "\"><x14ac:metadata value=\"no-range-is-still-unknown\"/></ext></extLst>"))); RejectBoth(path, "known namespace is not an extension URI whitelist", "节点「ext」", uri);
            }
            foreach (string fragment in new[] { "<x14ac:unknownMetadata value=\"opaque\"/>", "<xr:unknownMetadata value=\"opaque\"/>", "<x14ac:formula>A4+1</x14ac:formula>" })
            {
                string path = PathFor(root, "unsafe-direct-extension-" + Guid.NewGuid().ToString("N")); Write(path, Fixture(Sheet(NoPaneView(), true, fragment))); RejectBoth(path, "unknown extension element is not silently allowed outside extLst");
            }
            string wrongAc = PathFor(root, "unsafe-dyDescent-context"); Write(wrongAc, Fixture(Sheet(NoPaneView(), true, "").Replace("<worksheet ", "<worksheet x14ac:dyDescent=\"0.25\" "))); RejectBoth(wrongAc, "dyDescent is allowed only on row and sheetFormatPr");
            string wrongRevision = PathFor(root, "unsafe-uid-context"); Write(wrongRevision, Fixture(Sheet(NoPaneView(), true, "").Replace("<row r=\"4\"", "<row xr:uid=\"{11111111-2222-3333-4444-555555555555}\" r=\"4\""))); RejectBoth(wrongRevision, "revision uid is allowed only on worksheet");
        }
        private static void UnsupportedFeatures(string root)
        {
            foreach (string feature in new[] { "conditional", "validation", "unknown-range", "target-formula", "other-formula", "other-formula-with-extension", "other-range-extension", "defined-name", "drawing", "unknown-relation", "spoofed-safe-relation", "external-relation", "opaque-binary" })
            {
                string path = PathFor(root, "unsupported-" + feature); string after = "";
                if (feature == "conditional") after = "<conditionalFormatting sqref=\"A4:E8\"><cfRule type=\"expression\" priority=\"1\"><formula>A4&gt;0</formula></cfRule></conditionalFormatting>";
                if (feature == "validation") after = "<dataValidations count=\"1\"><dataValidation type=\"whole\" sqref=\"A4:A8\"><formula1>0</formula1><formula2>100</formula2></dataValidation></dataValidations>";
                if (feature == "unknown-range") after = "<unknownRange ref=\"A4:E8\"/>";
                if (feature == "drawing") after = "<drawing r:id=\"rDrawing\"/>";
                Dictionary<string, byte[]> parts = Fixture(Sheet(NoPaneView(), true, after));
                if (feature == "target-formula") parts[Target] = Bytes(Encoding.UTF8.GetString(parts[Target]).Replace(TextCell("D4", "tail D", 0), "<c r=\"D4\"><f>A4</f><v>1</v></c>"));
                if (feature == "other-formula" || feature == "other-formula-with-extension") parts[Other] = Bytes(Encoding.UTF8.GetString(parts[Other]).Replace(TextCell("A2", "其他原文\r\n保持", 1), "<c r=\"A2\"><f>'数据'!A4</f><v>1</v></c>"));
                if (feature == "other-formula-with-extension" || feature == "other-range-extension")
                {
                    string extra = feature == "other-range-extension" ? " ref=\"A4:E8\"" : " value=\"opaque\"";
                    parts[Other] = Bytes(Encoding.UTF8.GetString(parts[Other]).Replace("</worksheet>", "<extLst><ext uri=\"urn:other-sheet-private\"><opaque xmlns=\"urn:other-sheet-private\"" + extra + "/></ext></extLst></worksheet>"));
                }
                if (feature == "defined-name") parts["xl/workbook.xml"] = Bytes(Encoding.UTF8.GetString(parts["xl/workbook.xml"]).Replace("</workbook>", "<definedNames><definedName name=\"InputRange\">'数据'!$A$4:$E$8</definedName></definedNames></workbook>"));
                if (feature == "drawing") { parts["xl/worksheets/_rels/sheet1.xml.rels"] = Bytes(Relationships(Relationship("rDrawing", Rel + "/drawing", "../drawings/drawing1.xml", false))); parts["xl/drawings/drawing1.xml"] = Bytes("<wsDr xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"/>"); }
                if (feature == "unknown-relation" || feature == "spoofed-safe-relation" || feature == "external-relation")
                {
                    string type = feature == "unknown-relation" ? Rel + "/customXml" : feature == "spoofed-safe-relation" ? "urn:unsafe/worksheet" : Rel + "/worksheet";
                    bool external = feature == "external-relation"; string target = external ? "file:///C:/fixture-never-open.xlsx" : "metadata.xml";
                    string rels = Encoding.UTF8.GetString(parts["xl/_rels/workbook.xml.rels"]); parts["xl/_rels/workbook.xml.rels"] = Bytes(rels.Replace("</Relationships>", Relationship("rUnsafe", type, target, external) + "</Relationships>"));
                    if (!external) parts["xl/metadata.xml"] = Bytes("<metadata xmlns=\"urn:unsafe\">unknown relationship semantics</metadata>");
                }
                if (feature == "opaque-binary") parts["customXml/opaque.bin"] = new byte[] { 0, 255, 1, 13, 10, 42 };
                if (feature == "other-formula" || feature == "other-formula-with-extension") Check(Document(parts[Other]).SelectSingleNode("//*[local-name()='f']").InnerText == "'数据'!A4", "fixture contains a real formula on the unselected sheet referring to the edited target");
                Write(path, parts); if (feature == "other-formula" || feature == "other-formula-with-extension") RejectBoth(path, feature, "公式"); else RejectBoth(path, feature);
            }
        }
        private static void InvalidPanes(string root)
        {
            string[] states = { "frozen", "frozen", "frozen", "frozenSplit", "split", "split", "unknown" };
            string[] xs = { "1.5", "-1", "16385", "1", "NaN", "1", "1" };
            string[] ys = { "2", "2", "2", "1048577", "2", "Infinity", "2" };
            for (int i = 0; i < states.Length; i++)
            {
                string path = PathFor(root, "invalid-pane-" + i.ToString(Inv)); Write(path, Fixture(Sheet(View(states[i], xs[i], ys[i], "E6", "E3", "A1:B2 C3:E5 E8"), false, "")));
                RejectBoth(path, "invalid pane " + states[i] + " " + xs[i] + "/" + ys[i]);
            }
        }

        private sealed class Applied
        {
            internal string Path; internal Dictionary<string, byte[]> BeforeParts, AfterParts; internal XmlDocument Before, After; internal SimpleHeaderEditOutcome Outcome;
        }
        private static Applied Apply(string path, string operation)
        {
            byte[] original = File.ReadAllBytes(path); string hash = Hash(original); DateTime time = File.GetLastWriteTimeUtc(path); string dir = Path.GetDirectoryName(path); string[] entries = Entries(dir);
            Dictionary<string, byte[]> beforeParts = ReadParts(path); XmlDocument before = Document(beforeParts[Target]); SimpleSheet selected = Selected(path);
            IList<string> names = operation == "delete" ? (IList<string>)new List<string>(selected.Headers) : new[] { "新\r\nID", "", "名称\u200B" };
            WorkbookIO io = new WorkbookIO(); SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, names, operation == "insert", operation == "delete", None);
            EqualBytes(File.ReadAllBytes(path), original, operation + " preview leaves the entire workbook unchanged"); Check(File.GetLastWriteTimeUtc(path) == time && Hash(File.ReadAllBytes(path)) == hash, "preview preserves mtime and SHA256"); EqualStrings(Entries(dir), entries, "preview creates no staging or backup entry");
            Check(String.Equals(plan.SourceSha256, hash, StringComparison.OrdinalIgnoreCase), "preview fingerprint binds the complete OOXML archive");
            Check(plan.FirstDeletedColumn == (operation == "delete" ? 4 : 0) && plan.DeletedColumns == (operation == "delete" ? 2 : 0), "plan includes only the explicit trailing D/E deletion");
            SimpleHeaderEditOutcome outcome = io.EditSimpleHeaders(plan, None); Check(!String.IsNullOrEmpty(outcome.BackupPath) && File.Exists(outcome.BackupPath), "real write supplies an existing backup");
            Check(Path.GetDirectoryName(Path.GetFullPath(outcome.BackupPath)) == Path.GetDirectoryName(Path.GetFullPath(path)) && Path.GetFullPath(outcome.BackupPath) != Path.GetFullPath(path), "backup is a distinct adjacent path");
            EqualBytes(File.ReadAllBytes(outcome.BackupPath), original, "backup contains every original ZIP byte"); Check(Hash(File.ReadAllBytes(outcome.BackupPath)) == hash, "backup SHA256 is the pre-write source SHA256");
            string[] afterEntries = Entries(dir); Check(afterEntries.Length == entries.Length + 1, "successful commit leaves only one adjacent backup, no staging artifacts");
            foreach (string entry in afterEntries) Check(Array.IndexOf(entries, entry) >= 0 || entry == Path.GetFullPath(outcome.BackupPath), "no unexpected artifact remains after a successful commit");
            Dictionary<string, byte[]> afterParts = ReadParts(path); Check(beforeParts.Count == afterParts.Count, "all package parts survive, without adding a substitute workbook");
            foreach (KeyValuePair<string, byte[]> part in beforeParts) { Check(afterParts.ContainsKey(part.Key), "part retained " + part.Key); if (part.Key != Target) EqualBytes(afterParts[part.Key], part.Value, "unselected/relationship/style/property part stays byte-identical " + part.Key); }
            Check(Hash(File.ReadAllBytes(path)) != hash, "successful non-no-op changes the source archive");
            return new Applied { Path = path, BeforeParts = beforeParts, AfterParts = afterParts, Before = before, After = Document(afterParts[Target]), Outcome = outcome };
        }
        private static void CheckBody(Applied result, string operation)
        {
            foreach (int oldRow in new[] { 1, 2, 4, 8 })
            {
                XmlElement expected = (XmlElement)Row(result.Before, oldRow).CloneNode(true); int newRow = operation == "insert" && oldRow >= 3 ? oldRow + 1 : oldRow;
                if (newRow != oldRow) { expected.SetAttribute("r", newRow.ToString(Inv)); foreach (XmlElement cell in expected.SelectNodes("*[local-name()='c']")) cell.SetAttribute("r", Regex.Replace(cell.GetAttribute("r"), "[0-9]+$", newRow.ToString(Inv))); }
                if (operation == "delete") for (int i = expected.ChildNodes.Count - 1; i >= 0; i--) { XmlElement cell = expected.ChildNodes[i] as XmlElement; if (cell != null && cell.LocalName == "c" && Column(cell.GetAttribute("r")) > 3) expected.RemoveChild(cell); }
                Check(Signature(expected) == Signature(Row(result.After, newRow)), "whole retained physical row preserves styles, XML text, escaping and raw kinds " + oldRow.ToString(Inv));
            }
            if (operation == "insert")
            {
                XmlElement expectedHeader = (XmlElement)Row(result.Before, 3).CloneNode(true); expectedHeader.SetAttribute("r", "4"); foreach (XmlElement cell in expectedHeader.SelectNodes("*[local-name()='c']")) cell.SetAttribute("r", Regex.Replace(cell.GetAttribute("r"), "3$", "4"));
                Check(Signature(expectedHeader) == Signature(Row(result.After, 4)), "insert preserves the entire old header as the next physical row");
            }
            int rowNumber = operation == "insert" ? 5 : 4; Check(Raw(result.After, "A" + rowNumber.ToString(Inv)) == RawId, "leading zeros and more than eighteen text digits remain text");
            Check(Raw(result.After, "C" + rowNumber.ToString(Inv)) == RawNote, "CR/LF/CRLF, literal Excel escape and actual escaped control remain distinguishable");
            Check(Cell(result.After, "A" + rowNumber.ToString(Inv)).GetAttribute("t") == "inlineStr" && Cell(result.After, "A" + rowNumber.ToString(Inv)).GetAttribute("s") == "1", "identifier remains native text with its original number-format style");
            Check(Raw(result.After, "B" + rowNumber.ToString(Inv)) == "12300" && Cell(result.After, "B" + rowNumber.ToString(Inv)).GetAttribute("s") == "2", "scientific-display numeric raw value and style do not change");
            if (operation == "delete") { foreach (XmlElement cell in result.After.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c']")) Check(Column(cell.GetAttribute("r")) <= 3, "only confirmed tail columns are removed"); Check(Raw(result.After, "B3") == "\t\u200B", "the interior invisible-only header column remains"); }
            else Check(Raw(result.After, "A3") == "新\r\nID" && Raw(result.After, "C3") == "名称\u200B", "write-back stores requested raw header spelling, not its comparison normalization");
        }
        private static void CheckViews(XmlDocument before, XmlDocument after, string viewTop, string paneTop, string active, string sqref, string x, string y, bool removePane)
        {
            XmlElement expected = (XmlElement)Node(before, "sheetViews").CloneNode(true); XmlElement view = (XmlElement)expected.FirstChild; XmlElement pane = (XmlElement)view.SelectSingleNode("*[local-name()='pane']"); XmlElement selection = (XmlElement)view.SelectSingleNode("*[local-name()='selection']");
            view.SetAttribute("topLeftCell", viewTop); selection.SetAttribute("activeCell", active); selection.SetAttribute("sqref", sqref);
            XmlElement actual = (XmlElement)Node(after, "sheetViews").CloneNode(true);
            if (removePane)
            {
                view.RemoveChild(pane); selection.RemoveAttribute("pane"); XmlElement actualSelection = (XmlElement)actual.SelectSingleNode("*[local-name()='sheetView']/*[local-name()='selection']");
                Check(actualSelection != null && (actualSelection.GetAttribute("pane") == "" || actualSelection.GetAttribute("pane") == "topLeft"), "selection never points at a removed bottom/right pane"); actualSelection.RemoveAttribute("pane"); Check(Pane(after) == null, "zero-axis pane was removed");
            }
            else { pane.SetAttribute("topLeftCell", paneTop); pane.SetAttribute("xSplit", x); pane.SetAttribute("ySplit", y); }
            Check(Signature(expected) == Signature(actual), "only the agreed pane-count/display-coordinate fields change, all view/selection attributes survive");
            Check(Node(after, "sheetView").GetAttribute("topLeftCell") == viewTop && Node(after, "selection").GetAttribute("activeCell") == active && Node(after, "selection").GetAttribute("sqref") == sqref, "explicit expected display coordinates and ordered multi-ranges");
        }
        private static void RejectBoth(string path, string why, params string[] messageFragments)
        {
            Console.WriteLine("HeaderCompatibilityAcceptanceTests refusal variant: " + why);
            SimpleSheet selected = Selected(path); foreach (bool insert in new[] { true, false })
            {
                RejectUnchanged(path, delegate { new WorkbookIO().PreviewSimpleHeaderEdit(selected, selected.Headers, insert, !insert, None); }, why + " preview", messageFragments);
                RejectUnchanged(path, delegate { new WorkbookIO().EditSimpleHeaders(selected, selected.Headers, insert, !insert, None); }, why + " direct commit", messageFragments);
            }
        }
        private static void RejectUnchanged(string path, Action action, string why, params string[] messageFragments)
        {
            byte[] bytes = File.ReadAllBytes(path); string hash = Hash(bytes); DateTime time = File.GetLastWriteTimeUtc(path); string[] entries = Entries(Path.GetDirectoryName(path)); Exception failure = null;
            try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure is NotSupportedException || failure is InvalidDataException, why + " must explicitly reject an unsafe structure, not fail for absent APIs or an unrelated exception");
            foreach (string fragment in messageFragments) Check(failure.Message.IndexOf(fragment, StringComparison.Ordinal) >= 0, why + " identifies unsupported node/URI: " + fragment + "; actual=" + failure.Message);
            EqualBytes(File.ReadAllBytes(path), bytes, why + " preserves every source byte"); Check(Hash(File.ReadAllBytes(path)) == hash && File.GetLastWriteTimeUtc(path) == time, why + " preserves SHA256 and mtime"); EqualStrings(Entries(Path.GetDirectoryName(path)), entries, why + " creates no backup/staging/directory");
        }
        private static SimpleSheet Selected(string path)
        {
            WorkbookMetadata metadata = new WorkbookIO().InspectSimple(path, 3, 0, None); foreach (SheetMetadata sheet in metadata.Sheets) if (sheet.Name == "数据") return new SimpleSheet { FilePath = path, SheetName = sheet.Name, HeaderRow = 3, Headers = new List<string>(sheet.Headers) };
            throw new InvalidOperationException("OOXML fixture selection is missing");
        }

        private static string View(string state, string x, string y, string topLeft, string active, string sqref)
        {
            string pane = x == "0" ? y == "0" ? "topLeft" : "bottomLeft" : y == "0" ? "topRight" : "bottomRight";
            return "<sheetViews><sheetView workbookViewId=\"0\" tabSelected=\"1\" topLeftCell=\"" + topLeft + "\" showGridLines=\"0\" zoomScale=\"85\"><pane state=\"" + state + "\" xSplit=\"" + x + "\" ySplit=\"" + y + "\" topLeftCell=\"" + topLeft + "\" activePane=\"" + pane + "\"/><selection pane=\"" + pane + "\" activeCell=\"" + active + "\" activeCellId=\"1\" sqref=\"" + sqref + "\"/></sheetView></sheetViews>";
        }
        private static string NoPaneView()
        { return "<sheetViews><sheetView workbookViewId=\"0\" topLeftCell=\"E6\" showGridLines=\"0\" zoomScale=\"85\"><selection activeCell=\"E3\" activeCellId=\"1\" sqref=\"A1:B2 C3:E5 E8\"/></sheetView></sheetViews>"; }
        private static string Sheet(string views, bool metadata, string after)
        {
            string attrs = metadata ? " xmlns:x14ac=\"" + X14ac + "\" xmlns:xr=\"" + Revision + "\" xmlns:mc=\"" + Mc + "\" mc:Ignorable=\"x14ac xr\" xr:uid=\"{11111111-2222-3333-4444-555555555555}\"" : "";
            string rowMeta = metadata ? " x14ac:dyDescent=\"0.25\"" : "";
            return "<worksheet xmlns=\"" + Main + "\" xmlns:r=\"" + Rel + "\"" + attrs + "><dimension ref=\"A1:E8\"/>" + views + "<sheetFormatPr defaultRowHeight=\"15\"" + rowMeta + "/><cols><col min=\"1\" max=\"3\" width=\"20\" customWidth=\"1\"/><col min=\"4\" max=\"5\" width=\"12\" customWidth=\"1\"/></cols><sheetData>" +
                "<row r=\"1\">" + TextCell("A1", "前置说明\r\n不移动\r", 1) + "</row><row r=\"2\" s=\"1\" customFormat=\"1\"/>" +
                "<row r=\"3\"><c r=\"A3\" t=\"s\" s=\"1\"><v>0</v></c>" + TextCell("B3", "\t\u200B", 0) + TextCell("C3", "Named", 1) + "</row>" +
                "<row r=\"4\" ht=\"21\" customHeight=\"1\"" + rowMeta + ">" + TextCell("A4", RawId, 1) + "<c r=\"B4\" s=\"2\"><v>12300</v></c>" + TextCell("C4", RawNote, 0) + TextCell("D4", "tail D", 0) + "<c r=\"E4\" t=\"e\"><v>#N/A</v></c></row>" +
                "<row r=\"8\">" + TextCell("A8", "later raw", 1) + "<c r=\"C8\" s=\"2\"/><c r=\"E8\" s=\"1\"/></row></sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>" + after + "</worksheet>";
        }
        private static Dictionary<string, byte[]> Fixture(string target)
        {
            Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            string overrides = Override("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml") + Override("/" + Target, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") + Override("/" + Other, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") + Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml") + Override("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml") + Override("/xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml") + Override("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml") + Override("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml") + Override("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml");
            parts["[Content_Types].xml"] = Bytes("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"bin\" ContentType=\"application/octet-stream\"/>" + overrides + "</Types>");
            parts["_rels/.rels"] = Bytes(Relationships(Relationship("rBook", Rel + "/officeDocument", "xl/workbook.xml", false) + Relationship("rCore", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml", false) + Relationship("rApp", Rel + "/extended-properties", "docProps/app.xml", false) + Relationship("rCustom", Rel + "/custom-properties", "docProps/custom.xml", false)));
            parts["xl/workbook.xml"] = Bytes("<workbook xmlns=\"" + Main + "\" xmlns:r=\"" + Rel + "\"><bookViews><workbookView activeTab=\"0\"/></bookViews><sheets><sheet name=\"数据\" sheetId=\"1\" r:id=\"r1\"/><sheet name=\"未选择\" sheetId=\"2\" state=\"hidden\" r:id=\"r2\"/></sheets></workbook>");
            parts["xl/_rels/workbook.xml.rels"] = Bytes(Relationships(Relationship("r1", Rel + "/worksheet", "worksheets/sheet1.xml", false) + Relationship("r2", Rel + "/worksheet", "worksheets/sheet2.xml", false) + Relationship("rStyles", Rel + "/styles", "styles.xml", false) + Relationship("rStrings", Rel + "/sharedStrings", "sharedStrings.xml", false) + Relationship("rTheme", Rel + "/theme", "theme/theme1.xml", false)));
            parts[Target] = Bytes(target); parts[Other] = Bytes("<worksheet xmlns=\"" + Main + "\"><dimension ref=\"A1:A3\"/><sheetData><row r=\"1\">" + TextCell("A1", "其他表", 0) + "</row><row r=\"2\">" + TextCell("A2", "其他原文\r\n保持", 1) + "</row><row r=\"3\">" + TextCell("A3", "OtherHeader", 0) + "</row></sheetData></worksheet>");
            parts["xl/sharedStrings.xml"] = Bytes("<sst xmlns=\"" + Main + "\" count=\"1\" uniqueCount=\"1\"><si><r><rPr><b/></rPr><t xml:space=\"preserve\">Raw </t></r><r><t>ID</t></r></si></sst>");
            parts["xl/styles.xml"] = Bytes("<styleSheet xmlns=\"" + Main + "\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00E+00\"/></numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
            parts["xl/theme/theme1.xml"] = Bytes("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Fixture\"><a:themeElements><a:clrScheme name=\"Fixture\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"44546A\"/></a:dk2><a:lt2><a:srgbClr val=\"E7E6E6\"/></a:lt2><a:accent1><a:srgbClr val=\"4472C4\"/></a:accent1><a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2><a:accent3><a:srgbClr val=\"A5A5A5\"/></a:accent3><a:accent4><a:srgbClr val=\"FFC000\"/></a:accent4><a:accent5><a:srgbClr val=\"5B9BD5\"/></a:accent5><a:accent6><a:srgbClr val=\"70AD47\"/></a:accent6><a:hlink><a:srgbClr val=\"0563C1\"/></a:hlink><a:folHlink><a:srgbClr val=\"954F72\"/></a:folHlink></a:clrScheme>" +
                "<a:fontScheme name=\"Fixture\"><a:majorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"Fixture\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>");
            parts["docProps/core.xml"] = Bytes("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>中文原始属性&#13;\n保持</dc:title><dc:creator>OOXML fixture</dc:creator></cp:coreProperties>");
            parts["docProps/app.xml"] = Bytes("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>Microsoft Excel</Application><AppVersion>16.0300</AppVersion></Properties>");
            parts["docProps/custom.xml"] = Bytes("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"保留备注\"><vt:lpwstr>其他部件不能重写</vt:lpwstr></property></Properties>");
            return parts;
        }
        private static string TextCell(string address, string value, int style)
        { return "<c r=\"" + address + "\" t=\"inlineStr\"" + (style == 0 ? "" : " s=\"" + style.ToString(Inv) + "\"") + "><is><t xml:space=\"preserve\">" + Escape(value) + "</t></is></c>"; }
        private static string Escape(string value)
        {
            value = Regex.Replace(value ?? "", "_x[0-9A-Fa-f]{4}_", delegate(Match m) { return "_x005F_" + m.Value.Substring(1); }); StringBuilder result = new StringBuilder();
            foreach (char c in value) { if (c < 32 && c != '\t' && c != '\n' && c != '\r') result.Append("_x").Append(((int)c).ToString("X4", Inv)).Append("_"); else if (c == '&') result.Append("&amp;"); else if (c == '<') result.Append("&lt;"); else if (c == '>') result.Append("&gt;"); else if (c == '\r') result.Append("&#13;"); else if (c == '\t') result.Append("&#9;"); else result.Append(c); } return result.ToString();
        }
        private static string Override(string name, string type) { return "<Override PartName=\"" + name + "\" ContentType=\"" + type + "\"/>"; }
        private static string Relationship(string id, string type, string target, bool external) { return "<Relationship Id=\"" + id + "\" Type=\"" + type + "\" Target=\"" + target + "\"" + (external ? " TargetMode=\"External\"" : "") + "/>"; }
        private static string Relationships(string rows) { return "<Relationships xmlns=\"" + PackageRel + "\">" + rows + "</Relationships>"; }
        private static byte[] Bytes(string value) { return new UTF8Encoding(false).GetBytes(value); }
        private static void Write(string path, Dictionary<string, byte[]> parts)
        {
            string[] names = new string[parts.Count]; parts.Keys.CopyTo(names, 0); Array.Sort(names, StringComparer.Ordinal);
            using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None)) using (ZipArchive zip = new ZipArchive(output, ZipArchiveMode.Create)) foreach (string name in names) { ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.NoCompression); entry.LastWriteTime = new DateTimeOffset(2020, 1, 2, 3, 4, 6, TimeSpan.Zero); using (Stream stream = entry.Open()) stream.Write(parts[name], 0, parts[name].Length); }
        }
        private static Dictionary<string, byte[]> ReadParts(string path)
        {
            Dictionary<string, byte[]> result = new Dictionary<string, byte[]>(StringComparer.Ordinal); using (FileStream stream = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read)) foreach (ZipArchiveEntry entry in zip.Entries) using (Stream input = entry.Open()) using (MemoryStream bytes = new MemoryStream()) { input.CopyTo(bytes); result.Add(entry.FullName, bytes.ToArray()); } return result;
        }
        private static XmlDocument Document(byte[] bytes) { XmlDocument doc = new XmlDocument(); doc.XmlResolver = null; using (MemoryStream stream = new MemoryStream(bytes)) doc.Load(stream); return doc; }
        private static XmlElement Node(XmlDocument doc, string local) { return (XmlElement)doc.SelectSingleNode("//*[local-name()='" + local + "']"); }
        private static XmlElement Row(XmlDocument doc, int number) { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row'][@r='" + number.ToString(Inv) + "']"); }
        private static XmlElement Cell(XmlDocument doc, string address) { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c'][@r='" + address + "']"); }
        private static XmlElement Pane(XmlDocument doc) { return Node(doc, "pane"); }
        private static int Column(string address) { int value = 0; foreach (char c in address) { if (c < 'A' || c > 'Z') break; value = value * 26 + c - 'A' + 1; } return value; }
        private static string Raw(XmlDocument doc, string address)
        {
            XmlElement cell = Cell(doc, address); if (cell == null) return "";
            if (cell.GetAttribute("t") != "inlineStr") { XmlNode v = cell.SelectSingleNode("*[local-name()='v']"); return v == null ? "" : v.InnerText; }
            StringBuilder result = new StringBuilder(); foreach (XmlNode text in cell.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")) result.Append(text.InnerText);
            return Regex.Replace(result.ToString(), "_x([0-9A-Fa-f]{4})_", delegate(Match m) { return ((char)Int32.Parse(m.Groups[1].Value, NumberStyles.HexNumber, Inv)).ToString(); });
        }
        private static string Signature(XmlNode node)
        {
            if (node == null) return "<missing>"; if (node is XmlText || node is XmlCDataSection) return "T:" + node.Value; if (!(node is XmlElement)) return "";
            StringBuilder result = new StringBuilder(); result.Append("<").Append(node.NamespaceURI).Append(":").Append(node.LocalName); List<string> attributes = new List<string>(); foreach (XmlAttribute attribute in node.Attributes) if (attribute.NamespaceURI != "http://www.w3.org/2000/xmlns/" && attribute.Name != "xmlns") attributes.Add(attribute.NamespaceURI + ":" + attribute.LocalName + "=" + attribute.Value); attributes.Sort(StringComparer.Ordinal); foreach (string attribute in attributes) result.Append("|").Append(attribute); result.Append(">"); foreach (XmlNode child in node.ChildNodes) result.Append(Signature(child)); return result.Append("</>").ToString();
        }
        private static string Hash(byte[] bytes) { using (SHA256 sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", ""); }
        private static string[] Entries(string dir) { string[] entries = Directory.GetFileSystemEntries(dir, "*", SearchOption.AllDirectories); Array.Sort(entries, StringComparer.Ordinal); return entries; }
        private static void EqualStrings(IList<string> actual, IList<string> expected, string why) { Check(actual.Count == expected.Count, why + " count"); for (int i = 0; i < expected.Count; i++) Check(String.Equals(actual[i], expected[i], StringComparison.Ordinal), why + " index " + i.ToString(Inv)); }
        private static void EqualBytes(byte[] actual, byte[] expected, string why) { Check(actual.Length == expected.Length, why + " length"); for (int i = 0; i < expected.Length; i++) if (actual[i] != expected[i]) throw new InvalidOperationException("HeaderCompatibilityAcceptanceTests: " + why + " byte " + i.ToString(Inv)); assertions++; }
    }
}

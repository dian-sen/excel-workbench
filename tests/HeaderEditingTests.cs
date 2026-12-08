using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Real OOXML regressions. No Excel, shell, network, or user files are used.</summary>
    public static class HeaderEditingTests
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string DataSheet = "数据";
        private const string TargetPart = "xl/worksheets/sheet1.xml";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly CancellationToken None = CancellationToken.None;
        private static int checks;

        public static void Run()
        {
            checks = 0;
            string root = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "H-" + Guid.NewGuid().ToString("N").Substring(0, 12)));
            Directory.CreateDirectory(root);
            List<string> failures = new List<string>();
            try
            {
                Case("required-public-edit-contract", RequiredApi, failures);
                Case("comparison-only-unicode-normalization-and-ui-parity", Normalization, failures);
                Case("invisible-header-merge-cleans-output-keeps-raw-source-and-data", delegate { NormalizedMerge(root); }, failures);
                Case("visible-mismatch-position-and-count-remain-atomic", delegate { VisibleMismatch(root); }, failures);
                Case("rename-selected-row-backup-and-all-other-parts", delegate { RenameAndPreserve(root); }, failures);
                Case("insert-row-shifts-sparse-physical-rows-not-data-values", delegate { InsertHeader(root); }, failures);
                Case("delete-only-trailing-headerless-columns", delegate { DeleteTrailing(root); }, failures);
                Case("sheet-view-coordinates-follow-insertion-and-tail-deletion", delegate { ViewCoordinates(root); }, failures);
                Case("frozen-counts-and-split-twips-follow-safe-display-mapping", delegate { PaneSafety(root); }, failures);
                Case("confirmed-plan-display-fields-cannot-enlarge-deletion", delegate { ConfirmedPlanIgnoresDisplayMutation(root); }, failures);
                Case("confirmed-plan-detects-same-length-same-mtime-body-change", delegate { ConfirmedPlanDetectsBodyChange(root); }, failures);
                Case("stale-raw-header-even-if-normalized-equal-is-rejected", delegate { StaleRawHeaders(root); }, failures);
                Case("cancel-lock-readonly-and-invalid-headers-are-safe", delegate { FailedWrites(root); }, failures);
                Case("newline-and-excel-escape-original-text-survives-all-write-paths", delegate { NewlineAndEscapePreservation(root); }, failures);
                Case("unknown-relations-and-opaque-binaries-explicitly-fail-closed", delegate { UnknownExtrasFailClosed(root); }, failures);
                Case("complex-reference-shifts-explicitly-fail-closed", delegate { ComplexStructures(root); }, failures);
                if (failures.Count != 0) throw new InvalidOperationException("HeaderEditingTests failures (" + failures.Count + "):\n" + String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("HeaderEditingTests PASS assertions=" + checks.ToString(Invariant) + " (real ZIP/XML fixtures, exact backups and independent package/cell readback)");
            }
            finally
            {
                // root is the unique directory created by this invocation; never clean a supplied path.
                if (Directory.Exists(root)) Directory.Delete(root, true);
            }
        }

        private static void Check(bool value, string reason)
        { checks++; if (!value) throw new InvalidOperationException("HeaderEditingTests: " + reason); }
        private static void Case(string name, Action action, List<string> failures)
        {
            try { action(); Console.WriteLine("HeaderEditingTests " + name + " PASS"); }
            catch (Exception ex) { failures.Add(name + ": " + ex); Console.WriteLine("HeaderEditingTests " + name + " FAIL: " + ex.Message); }
        }
        private static string CaseRoot(string root, string name)
        { string path = Path.Combine(root, name); Directory.CreateDirectory(path); return path; }
        private static Type SourceType(string name)
        {
            Type type = typeof(WorkbookIO).Assembly.GetType("ExcelWorkbench." + name, false);
            if (type == null) throw new TypeLoadException("Required source API missing: ExcelWorkbench." + name);
            return type;
        }
        private static MethodInfo Method(Type type, string name, params Type[] parameters)
        {
            MethodInfo method = type.GetMethod(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static, null, parameters, null);
            if (method == null) throw new MissingMethodException("Required source API missing: " + type.FullName + "." + name);
            return method;
        }
        private static object Invoke(object target, MethodInfo method, params object[] arguments)
        {
            try { return method.Invoke(target, arguments); }
            catch (TargetInvocationException ex) { if (ex.InnerException != null) throw ex.InnerException; throw; }
        }
        private static T Field<T>(object value, string name)
        {
            FieldInfo field = value.GetType().GetField(name, BindingFlags.Public | BindingFlags.Instance);
            if (field == null) throw new MissingFieldException("Required edit result field missing: " + name);
            return (T)field.GetValue(value);
        }
        private static void SetDisplayField(object value, string name, object replacement)
        {
            FieldInfo field = value.GetType().GetField(name, BindingFlags.Public | BindingFlags.Instance);
            if (field == null) throw new MissingFieldException("Required public edit display field missing: " + name);
            field.SetValue(value, replacement);
        }
        private static object Preview(SimpleSheet selected, IList<string> names, bool insert, bool delete, CancellationToken token)
        {
            return Invoke(new WorkbookIO(), Method(typeof(WorkbookIO), "PreviewSimpleHeaderEdit", typeof(SimpleSheet), typeof(IList<string>), typeof(bool), typeof(bool), typeof(CancellationToken)), selected, names, insert, delete, token);
        }
        private static object Edit(SimpleSheet selected, IList<string> names, bool insert, bool delete, CancellationToken token)
        {
            return Invoke(new WorkbookIO(), Method(typeof(WorkbookIO), "EditSimpleHeaders", typeof(SimpleSheet), typeof(IList<string>), typeof(bool), typeof(bool), typeof(CancellationToken)), selected, names, insert, delete, token);
        }
        private static object Commit(object plan, CancellationToken token)
        { return Invoke(new WorkbookIO(), Method(typeof(WorkbookIO), "EditSimpleHeaders", SourceType("SimpleHeaderEditPlan"), typeof(CancellationToken)), plan, token); }
        private static string Normalize(string value)
        { return (string)Invoke(null, Method(SourceType("HeaderNormalizer"), "Normalize", typeof(string)), value); }
        private static void RequiredApi()
        {
            Type plan = SourceType("SimpleHeaderEditPlan"), outcome = SourceType("SimpleHeaderEditOutcome");
            Check(Method(typeof(WorkbookIO), "PreviewSimpleHeaderEdit", typeof(SimpleSheet), typeof(IList<string>), typeof(bool), typeof(bool), typeof(CancellationToken)).ReturnType == plan, "preview returns the agreed plan type");
            Check(Method(typeof(WorkbookIO), "EditSimpleHeaders", typeof(SimpleSheet), typeof(IList<string>), typeof(bool), typeof(bool), typeof(CancellationToken)).ReturnType == outcome, "direct edit returns the agreed outcome type");
            Check(Method(typeof(WorkbookIO), "EditSimpleHeaders", plan, typeof(CancellationToken)).ReturnType == outcome, "confirmed-plan overload exists");
            Check(Method(SourceType("HeaderNormalizer"), "Normalize", typeof(string)).ReturnType == typeof(string), "comparison normalizer exists");
        }
        private static Exception Reject(Action action, string reason)
        {
            Exception failure = null; try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure != null, reason + " must reject");
            Check(!(failure is MissingMethodException) && !(failure is MissingFieldException) && !(failure is TypeLoadException), reason + " must fail for validation, not a missing source API");
            return failure;
        }
        private static string[] DirectoryEntries(string root)
        { string[] entries = Directory.GetFileSystemEntries(root, "*", SearchOption.AllDirectories); Array.Sort(entries, StringComparer.Ordinal); return entries; }
        private static void EqualStrings(IList<string> actual, IList<string> expected, string reason)
        { Check(actual.Count == expected.Count, reason + " count"); for (int i = 0; i < expected.Count; i++) Check(String.Equals(actual[i], expected[i], StringComparison.Ordinal), reason + " column " + (i + 1)); }
        private static void EqualBytes(byte[] actual, byte[] expected, string reason)
        {
            Check(actual.Length == expected.Length, reason + " length");
            for (int i = 0; i < expected.Length; i++) if (actual[i] != expected[i]) throw new InvalidOperationException("HeaderEditingTests: " + reason + " byte " + i);
            checks++;
        }
        private static Exception FailureUnchanged(string path, Action action, string reason)
        {
            byte[] before = File.ReadAllBytes(path); DateTime time = File.GetLastWriteTimeUtc(path); string[] entries = DirectoryEntries(Path.GetDirectoryName(path));
            Exception failure = Reject(action, reason);
            EqualBytes(File.ReadAllBytes(path), before, reason + " leaves source bytes unchanged");
            Check(File.GetLastWriteTimeUtc(path) == time, reason + " leaves source mtime unchanged");
            EqualStrings(DirectoryEntries(Path.GetDirectoryName(path)), entries, reason + " leaves no backup/staging files or directories");
            return failure;
        }
        private static SimpleSheet Selection(string path, int headerRow)
        {
            WorkbookMetadata metadata = new WorkbookIO().InspectSimple(path, headerRow, 0, None);
            foreach (SheetMetadata sheet in metadata.Sheets)
                if (sheet.Name == DataSheet) return new SimpleSheet { FilePath = path, SheetName = DataSheet, HeaderRow = headerRow, Headers = new List<string>(sheet.Headers) };
            throw new InvalidOperationException("Fixture sheet not found");
        }

        private static void Normalization()
        {
            Check(Normalize(null) == "" && Normalize("") == "", "null/empty normalize to empty");
            Check(Normalize("\t I\u00A0D\u200B\uFEFF\r\n\u2028\u2029\u200E\u2060\u0001") == "ID", "Unicode whitespace, control and format characters are ignored everywhere");
            Check(Normalize("A\u200CB\u200D") == "A\u200CB\u200D", "ZWNJ/ZWJ are retained rather than over-cleaned");
            Check(Normalize("Name.ID(-)/_，：") == "Name.ID(-)/_，：", "visible punctuation remains significant");
            Check(Normalize("name") != Normalize("Name"), "header case is not folded");
            Check(Normalize("ＩＤ") != Normalize("ID"), "visible full-width characters are not folded");
            Check(Normalize("A\uD83D\uDE00B") == "A\uD83D\uDE00B", "visible supplementary characters retain their surrogate pair");
            Check(Normalize("A\uDB40\uDC01B") == "AB", "supplementary Unicode format characters are removed as a pair");
            MethodInfo compare = Method(SourceType("SimpleUi"), "CompareHeaders", typeof(IList<string>), typeof(IList<string>));
            Check((string)Invoke(null, compare, new[] { "ID", "", "dup", "dup" }, new[] { " I\u200BD\n", "\t\uFEFF", "d u p", "dup" }) == "", "UI schema check uses the same comparison-only rule and preserves blank/duplicate positions");
            Check(!String.IsNullOrEmpty((string)Invoke(null, compare, new[] { "ID", "", "dup" }, new[] { "ID", "dup", "" })), "UI must not remap physical columns");
            Check(!String.IsNullOrEmpty((string)Invoke(null, compare, new[] { "ID", "Name" }, new[] { "ID", "Name", "" })), "UI still rejects differing column counts");
        }
        private static string MergeSheet(string[] headers, int headerRow, params string[][] body)
        {
            StringBuilder rows = new StringBuilder();
            if (headerRow > 1) rows.Append(Row(1, CellText("A1", "说明行", 0)));
            StringBuilder cells = new StringBuilder(); for (int i = 0; i < headers.Length; i++) cells.Append(CellText(Letter(i + 1) + headerRow.ToString(Invariant), headers[i], 0));
            rows.Append(Row(headerRow, cells.ToString()));
            for (int r = 0; r < body.Length; r++)
            {
                cells.Length = 0; for (int c = 0; c < body[r].Length; c++) cells.Append(CellText(Letter(c + 1) + (headerRow + r + 1).ToString(Invariant), body[r][c], 0));
                rows.Append(Row(headerRow + r + 1, cells.ToString()));
            }
            return Worksheet(rows.ToString(), Letter(headers.Length) + (headerRow + body.Length).ToString(Invariant), "", "");
        }
        private static SimpleRequest Append(string root, string output, params SimpleSheet[] sheets)
        { SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append, OutputPath = output, TempDirectory = root }; request.Sheets.AddRange(sheets); return request; }
        private static void NormalizedMerge(string root)
        {
            string dir = CaseRoot(root, "merge"), a = Path.Combine(dir, "first.xlsx"), b = Path.Combine(dir, "second.xlsx"), output = Path.Combine(dir, "merged.xlsx");
            string[] first = { " \uFEFF I\u200BD \r\n", "", "dup", "dup", "Last" }, second = { "I\u00A0D", "\t\u200B", "d\u200Bup", "dup", "L a s t" };
            string[][] firstRows = { new[] { "000000123456789012345", "interior-blank-header-data", " x \u200B y ", "=1+2", "line1\r\nline2" } };
            string[][] secondRows = { new[] { "second", "keep physical B", "left", "right", "tail" } };
            WriteFixture(a, MergeSheet(first, 1, firstRows), false, null, "", null, "", "");
            WriteFixture(b, MergeSheet(second, 3, secondRows), false, null, "", null, "", "");
            byte[] aBytes = File.ReadAllBytes(a), bBytes = File.ReadAllBytes(b);
            SimpleRequest request = Append(root, output, Selection(a, 1), Selection(b, 3));
            request.TrimEdges = false; request.IgnoreCase = false; request.RemoveInvisible = false; request.IgnoreInnerWhitespace = false;
            SimpleOutcome outcome = new SimpleWorkflow().Run(request, null, None);
            string[] cleaned = new string[first.Length]; for (int c = 0; c < first.Length; c++) cleaned[c] = Normalize(first[c]);
            Check(outcome.Rows == 2, "tolerant schema comparison does not duplicate or drop rows"); EqualStrings(outcome.Headers, cleaned, "merged metadata contains the first normalized headers in physical order");
            XmlDocument sheet = Document(Parts(output)[TargetPart]);
            for (int c = 0; c < first.Length; c++) Check(RawCell(output, sheet, Letter(c + 1) + "1") == cleaned[c], "merged file contains normalized first header " + c);
            for (int c = 0; c < first.Length; c++) { Check(RawCell(output, sheet, Letter(c + 1) + "2") == firstRows[0][c], "first raw business value " + c); Check(RawCell(output, sheet, Letter(c + 1) + "3") == secondRows[0][c], "second physical business value " + c); }
            Check(sheet.SelectNodes("//*[local-name()='f']").Count == 0, "formula-looking business text remains text");
            EqualBytes(File.ReadAllBytes(a), aBytes, "merge first source untouched"); EqualBytes(File.ReadAllBytes(b), bBytes, "merge second source untouched");
        }
        private static void VisibleMismatch(string root)
        {
            string dir = CaseRoot(root, "mismatch"), a = Path.Combine(dir, "base.xlsx"), b = Path.Combine(dir, "other.xlsx"), output = Path.Combine(dir, "previous.xlsx");
            string[] first = { "ID", "", "Name", "Name", "Last" };
            WriteFixture(a, MergeSheet(first, 1, new[] { "1", "keep", "a", "b", "last" }), false, null, "", null, "", "");
            string[][] variants = { new[] { "id", "", "Name", "Name", "Last" }, new[] { "ID", "", "Name-", "Name", "Last" }, new[] { "ID", "", "Na\u200Cme", "Name", "Last" }, new[] { "ＩＤ", "", "Name", "Name", "Last" }, new[] { "ID", "Name", "", "Name", "Last" }, new[] { "ID", "", "Name", "Last" } };
            foreach (string[] names in variants)
            {
                WriteFixture(b, MergeSheet(names, 1, new string[names.Length]), false, null, "", null, "", ""); File.Copy(a, output, true);
                byte[] aBytes = File.ReadAllBytes(a), bBytes = File.ReadAllBytes(b), oldOutput = File.ReadAllBytes(output);
                Exception failure = Reject(delegate { new SimpleWorkflow().Run(Append(root, output, Selection(a, 1), Selection(b, 1)), null, None); }, "visible schema mismatch");
                Check(failure is InvalidDataException, "schema mismatch is a validation error, not a successful remap");
                EqualBytes(File.ReadAllBytes(a), aBytes, "mismatch first source intact"); EqualBytes(File.ReadAllBytes(b), bBytes, "mismatch second source intact"); EqualBytes(File.ReadAllBytes(output), oldOutput, "mismatch previous result intact");
            }
        }
        private static void RenameAndPreserve(string root)
        {
            string dir = CaseRoot(root, "rename"), path = Path.Combine(dir, "source.xlsm");
            string headers = "<c r=\"A3\" t=\"s\" s=\"1\"><v>0</v></c>" + CellText("B3", "\uFEFF Name \n", 1) + CellText("C3", "", 0) + CellText("D3", "dup", 0) + CellText("E3", "dup", 0) + CellText("F3", "Last", 0);
            string body = CellText("A4", "0001234567890123456789", 0) + "<c r=\"B4\" s=\"1\"><v>12345.678</v></c><c r=\"C4\" t=\"b\"><v>1</v></c><c r=\"D4\" s=\"1\"><f>SUM(B4,2)</f><v>12347.678</v></c><c r=\"E4\" t=\"e\"><v>#N/A</v></c>" + CellText("F4", "=2+2", 0);
            string rows = Row(1, CellText("A1", "说明不在表头行", 0)) + "<row r=\"3\" ht=\"25\" customHeight=\"1\">" + headers + "</row><row r=\"4\" ht=\"31\" customHeight=\"1\">" + body + "</row><row r=\"8\" ht=\"22\" customHeight=\"1\"/>";
            string columns = "<cols><col min=\"1\" max=\"1\" width=\"21\" customWidth=\"1\"/><col min=\"5\" max=\"5\" hidden=\"1\" width=\"13\" customWidth=\"1\"/></cols>";
            string other = Worksheet(Row(1, CellText("A1", "不改动", 0)) + Row(2, "<c r=\"A2\"><f>SUM(1,2)</f><v>3</v></c>"), "A2", "", "");
            WriteFixture(path, Worksheet(rows, "F8", columns, "<autoFilter ref=\"A3:F4\"/>"), true, other, "", null, "", "");
            byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> originalParts = Parts(path); XmlDocument before = Document(originalParts[TargetPart]);
            Check(originalParts.ContainsKey("customXml/item1.xml") && originalParts.ContainsKey("customXml/opaque.bin") && originalParts.ContainsKey("xl/vbaProject.bin"), "rename fixture explicitly includes opaque custom XML/binary/VBA sentinels");
            Check(Encoding.UTF8.GetString(originalParts["_rels/.rels"]).Contains("/customXml"), "rename fixture explicitly retains the unknown customXml relationship");
            SimpleSheet selected = Selection(path, 3); string[] oldHeaders = selected.Headers.ToArray(); string[] names = { "编号", "新\r\n名\u200B", "_x0001_\u0001", "dup", "dup", "=显示列" };
            string[] entries = DirectoryEntries(dir); object plan = Preview(selected, names, false, false, None);
            EqualBytes(File.ReadAllBytes(path), original, "preview does not write source"); EqualStrings(DirectoryEntries(dir), entries, "preview creates no backup or staging files");
            EqualStrings(Field<List<string>>(plan, "Headers"), names, "preview physical header names"); Check(Field<int>(plan, "HeaderRow") == 3 && Field<int>(plan, "DeletedColumns") == 0 && Field<int>(plan, "FirstDeletedColumn") == 0, "rename plan does not delete columns or change selected row");
            Check(Field<long>(plan, "SourceLength") == original.Length && String.Equals(Field<string>(plan, "SourceSha256"), Hash(original), StringComparison.OrdinalIgnoreCase), "preview binds original length and SHA256");
            object saved = Commit(plan, None); CheckBackup(path, saved, original); EqualStrings(selected.Headers, oldHeaders, "edit never mutates caller selection"); EqualStrings(Field<List<string>>(saved, "Headers"), names, "saved raw headers");
            Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(originalParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
            foreach (int row in new[] { 1, 4, 8 }) Check(Signature(RowNode(before, row)) == Signature(RowNode(after, row)), "non-header physical row preserved " + row);
            Check(Signature(before.DocumentElement.SelectSingleNode("*[local-name()='cols']")) == Signature(after.DocumentElement.SelectSingleNode("*[local-name()='cols']")), "column widths/hidden flags retained");
            Check(Signature(before.DocumentElement.SelectSingleNode("*[local-name()='autoFilter']")) == Signature(after.DocumentElement.SelectSingleNode("*[local-name()='autoFilter']")), "unshifted filter range retained");
            for (int c = 0; c < names.Length; c++) { XmlElement cell = Cell(after, Letter(c + 1) + "3"); Check(RawCell(path, after, Letter(c + 1) + "3") == names[c], "edited string round-trips exactly " + c); Check(cell.SelectSingleNode("*[local-name()='f']") == null, "header string never becomes a formula " + c); }
            Check(Cell(after, "A3").GetAttribute("s") == "1" && Cell(after, "B3").GetAttribute("s") == "1", "shared/inline header styles retained");
            EqualStrings(Selection(path, 3).Headers, names, "independent source reload sees edited headers");
            string firstBackup = Field<string>(saved, "BackupPath"); byte[] firstEdit = File.ReadAllBytes(path); string[] next = (string[])names.Clone(); next[5] = "Last2";
            object second = Edit(Selection(path, 3), next, false, false, None); CheckBackup(path, second, firstEdit); Check(Field<string>(second, "BackupPath") != firstBackup, "successive edits do not overwrite previous backup"); EqualBytes(File.ReadAllBytes(firstBackup), original, "first backup remains intact after second edit");
        }
        private static void InsertHeader(string root)
        {
            string dir = CaseRoot(root, "insert"), path = Path.Combine(dir, "source.xlsx");
            string rows = Row(1, CellText("A1", "说明", 0)) + Row(2, "") + Row(3, CellText("A3", "原第一行\u200B", 1) + CellText("C3", "原末列", 0)) + "<row r=\"4\" ht=\"30\" customHeight=\"1\">" + CellText("A4", "001234567890123456789", 0) + "<c r=\"B4\" s=\"1\"><v>100.25</v></c>" + CellText("C4", "数据", 0) + "</row>" + Row(8, "<c r=\"C8\" s=\"1\"/>");
            WriteFixture(path, Worksheet(rows, "C8", "<cols><col min=\"1\" max=\"3\" width=\"18\" customWidth=\"1\"/></cols>", ""), false, null, "", null, "", "");
            byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> beforeParts = Parts(path); XmlDocument before = Document(beforeParts[TargetPart]); string[] names = { "编号", "空列", "备注" };
            object plan = Preview(Selection(path, 3), names, true, false, None); Check(Field<long>(plan, "AffectedRows") == 3, "insert counts three physical rows shifted, not missing row gaps"); EqualBytes(File.ReadAllBytes(path), original, "insert preview is read only");
            object saved = Commit(plan, None); CheckBackup(path, saved, original); Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(beforeParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
            foreach (int row in new[] { 1, 2 }) Check(Signature(RowNode(before, row)) == Signature(RowNode(after, row)), "rows before insertion untouched " + row);
            foreach (int row in new[] { 3, 4, 8 }) Check(Signature(ShiftRow(RowNode(before, row), 1)) == Signature(RowNode(after, row + 1)), "sparse row/cell references shift with all values/style attributes intact " + row);
            for (int c = 0; c < names.Length; c++) Check(RawCell(path, after, Letter(c + 1) + "3") == names[c], "inserted header cell " + c);
            Check(Cell(after, "C9").GetAttribute("s") == "1", "styled empty sparse cell is moved rather than lost");
            Check(after.DocumentElement.SelectSingleNode("*[local-name()='dimension']").Attributes["ref"].Value.EndsWith("C9", StringComparison.Ordinal), "dimension follows physical inserted row"); EqualStrings(Selection(path, 3).Headers, names, "inserted row reload");
        }
        private static void DeleteTrailing(string root)
        {
            string dir = CaseRoot(root, "delete"), path = Path.Combine(dir, "source.xlsx");
            string rows = Row(1, CellText("A1", "ID", 0) + CellText("B1", "\t\u200B", 0) + CellText("C1", "Named", 0) + "<c r=\"D1\" s=\"1\"/><c r=\"E1\" s=\"1\"/>") + Row(2, CellText("A2", "1", 0) + CellText("B2", "必须保留的中间空表头列", 0) + CellText("C2", "name2", 0) + CellText("D2", "尾部数据待删除", 0) + "<c r=\"E2\"><v>999</v></c>") + Row(5, CellText("A5", "2", 0) + CellText("B5", "still B", 0) + CellText("C5", "name5", 0) + "<c r=\"E5\" t=\"e\"><v>#N/A</v></c>") + Row(7, "<c r=\"E7\" s=\"1\"/>");
            WriteFixture(path, Worksheet(rows, "E7", "<cols><col min=\"1\" max=\"3\" width=\"18\" customWidth=\"1\"/><col min=\"4\" max=\"5\" hidden=\"1\"/></cols>", ""), false, null, "", null, "", "");
            string styledOnly = Path.Combine(dir, "styled-only.xlsx");
            string styledRows = Row(1, CellText("A1", "ID", 0) + CellText("B1", "\t\u200B", 0) + CellText("C1", "Named", 0) + "<c r=\"D1\" s=\"1\"/><c r=\"E1\" s=\"1\"/>") + Row(2, CellText("A2", "data", 0) + CellText("C2", "retained", 0));
            WriteFixture(styledOnly, Worksheet(styledRows, "E2", "", ""), false, null, "", null, "", ""); EqualStrings(Selection(styledOnly, 1).Headers, new[] { "ID", "\t\u200B", "Named" }, "styled empty trailing cells alone do not invent imported columns without real body values");
            SimpleSheet selected = Selection(path, 1); EqualStrings(selected.Headers, new[] { "ID", "\t\u200B", "Named", "", "" }, "real D/E body values extend imported headers with exact-empty placeholders"); byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> beforeParts = Parts(path);
            object plan = Preview(selected, new List<string>(selected.Headers), false, true, None); Check(Field<int>(plan, "FirstDeletedColumn") == 4 && Field<int>(plan, "DeletedColumns") == 2, "only D/E are deleted, not interior B"); Check(Field<long>(plan, "AffectedRows") == 2, "only two non-empty/error business rows are affected; styled blank row not counted");
            EqualStrings(Field<List<string>>(plan, "Headers"), new[] { "ID", "\t\u200B", "Named" }, "delete plan retains interior blank physical names and removes only trailing imported placeholders"); EqualBytes(File.ReadAllBytes(path), original, "delete preview leaves source unchanged");
            object saved = Commit(plan, None); CheckBackup(path, saved, original); Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(beforeParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
            Check(RawCell(path, after, "B1") == "\t\u200B" && RawCell(path, after, "B2") == "必须保留的中间空表头列" && RawCell(path, after, "C5") == "name5", "named and interior blank columns retain original positions/data");
            foreach (XmlElement cell in after.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c']")) Check(ColumnNumber(cell.GetAttribute("r")) <= 3, "no trailing cell survives deletion " + cell.GetAttribute("r"));
            foreach (XmlElement col in after.SelectNodes("//*[local-name()='cols']/*[local-name()='col']")) Check(Int32.Parse(col.GetAttribute("max"), Invariant) <= 3, "trailing column metadata is removed");
            EqualStrings(Selection(path, 1).Headers, new[] { "ID", "\t\u200B", "Named" }, "delete source reload retains three columns");
            string output = Path.Combine(dir, "after-delete.xlsx"); SimpleOutcome merged = new SimpleWorkflow().Run(Append(root, output, Selection(path, 1)), null, None); Check(merged.Headers.Count == 3 && File.Exists(output), "edited source can subsequently be exported without late extra-column failure");
            string invisibleDir = CaseRoot(root, "delete-invisible"), invisible = Path.Combine(invisibleDir, "source.xlsx");
            WriteFixture(invisible, MergeSheet(new[] { "ID", "", "Last", " \uFEFF\u200B\r\n" }, 1, new[] { "1", "keep", "last", "drop" }), false, null, "", null, "", "");
            object invisiblePlan = Preview(Selection(invisible, 1), Selection(invisible, 1).Headers, false, true, None); Check(Field<int>(invisiblePlan, "FirstDeletedColumn") == 4 && Field<int>(invisiblePlan, "DeletedColumns") == 1, "invisible-only trailing raw header is headerless for explicit deletion");
            object invisibleSaved = Commit(invisiblePlan, None); Check(Field<List<string>>(invisibleSaved, "Headers").Count == 3 && Cell(Document(Parts(invisible)[TargetPart]), "D2") == null, "explicit trailing invisible-header deletion writes back");
            byte[] noOp = File.ReadAllBytes(invisible); string noOpHash = Hash(noOp); DateTime noOpTime = File.GetLastWriteTimeUtc(invisible); string[] noOpEntries = DirectoryEntries(invisibleDir);
            object noOpPlan = Preview(Selection(invisible, 1), Selection(invisible, 1).Headers, false, true, None);
            Check(Field<int>(noOpPlan, "DeletedColumns") == 0 && Field<int>(noOpPlan, "FirstDeletedColumn") == 0, "no trailing columns produces a zero-delete preview"); EqualBytes(File.ReadAllBytes(invisible), noOp, "zero-delete preview is read only"); EqualStrings(DirectoryEntries(invisibleDir), noOpEntries, "zero-delete preview creates nothing");
            object noOpSaved = Commit(noOpPlan, None);
            Check(String.IsNullOrEmpty(Field<string>(noOpSaved, "BackupPath")), "same-name zero-delete commit creates no backup");
            Check(Field<int>(noOpSaved, "FirstDeletedColumn") == 0 && Field<int>(noOpSaved, "DeletedColumns") == 0 && Field<long>(noOpSaved, "AffectedRows") == 0, "no-op outcome does not report phantom edits");
            EqualBytes(File.ReadAllBytes(invisible), noOp, "zero-delete commit preserves complete archive bytes");
            Check(Hash(File.ReadAllBytes(invisible)) == noOpHash && File.GetLastWriteTimeUtc(invisible) == noOpTime, "zero-delete commit preserves source SHA256 and mtime");
            EqualStrings(DirectoryEntries(invisibleDir), noOpEntries, "zero-delete commit creates no backup or staging artifact");
        }
        private static void ViewCoordinates(string root)
        {
            string insertDir = CaseRoot(root, "view-insert"), insertPath = Path.Combine(insertDir, "source.xlsx");
            string rows = Row(1, CellText("A1", "说明不变", 0)) + Row(2, "") + Row(3, CellText("A3", "原表头", 1) + CellText("C3", "原末列", 0)) + Row(4, CellText("A4", "001234567890123456789", 0) + "<c r=\"B4\" s=\"1\"><v>100.25</v></c>" + CellText("C4", "原文\r\n_x0001_\u0001\u200B", 0)) + Row(8, "<c r=\"C8\" s=\"1\"/>");
            string insertViews = "<sheetView workbookViewId=\"0\" topLeftCell=\"C4\" tabSelected=\"1\" showGridLines=\"0\" zoomScale=\"75\"><selection activeCell=\"E3\" activeCellId=\"1\" sqref=\"A1:B2 C3:E5 E8\"/></sheetView>";
            WriteFixture(insertPath, WithSheetViews(Worksheet(rows, "C8", "", ""), insertViews), false, null, "", null, "", "");
            byte[] insertOriginal = File.ReadAllBytes(insertPath); Dictionary<string, byte[]> insertParts = Parts(insertPath); XmlDocument insertBefore = Document(insertParts[TargetPart]);
            object insertPlan = Preview(Selection(insertPath, 3), new[] { "编号", "空列", "备注" }, true, false, None);
            EqualBytes(File.ReadAllBytes(insertPath), insertOriginal, "view insertion preview is read only");
            object inserted = Commit(insertPlan, None); CheckBackup(insertPath, inserted, insertOriginal); Dictionary<string, byte[]> insertedParts = Parts(insertPath); PreserveOtherParts(insertParts, insertedParts); XmlDocument insertAfter = Document(insertedParts[TargetPart]);
            CheckViewMapping(insertBefore, insertAfter, "C5", "E4", "A1:B2 C4:E6 E9", "insert at row three");
            foreach (int row in new[] { 1, 2 }) Check(Signature(RowNode(insertBefore, row)) == Signature(RowNode(insertAfter, row)), "view insertion retains earlier physical row " + row);
            foreach (int row in new[] { 3, 4, 8 }) Check(Signature(ShiftRow(RowNode(insertBefore, row), 1)) == Signature(RowNode(insertAfter, row + 1)), "view insertion moves raw body and style without reinterpreting values " + row);
            Check(RawCell(insertPath, insertAfter, "A5") == "001234567890123456789" && RawCell(insertPath, insertAfter, "C5") == "原文\r\n_x0001_\u0001\u200B", "view insertion preserves long identifiers, line breaks and escaped text");

            string deleteDir = CaseRoot(root, "view-delete"), deletePath = Path.Combine(deleteDir, "source.xlsx");
            rows = Row(1, CellText("A1", "ID", 0) + CellText("B1", "\t\u200B", 0) + CellText("C1", "Named", 0)) + Row(2, CellText("A2", "000000000000000123", 1) + CellText("B2", "raw \u200B blank-header value", 0) + CellText("C2", "must survive", 0) + CellText("D2", "drop D", 0) + CellText("E2", "drop E", 0)) + Row(5, CellText("C5", "kept late row", 0) + "<c r=\"E5\" t=\"e\"><v>#N/A</v></c>") + Row(7, "<c r=\"E7\" s=\"1\"/>");
            string deleteViews = "<sheetView workbookViewId=\"0\" topLeftCell=\"E5\" showGridLines=\"0\" zoomScale=\"85\"><selection activeCell=\"D2\" activeCellId=\"1\" sqref=\"A1:E5 D2:E5 E7\"/></sheetView>";
            WriteFixture(deletePath, WithSheetViews(Worksheet(rows, "E7", "", ""), deleteViews), false, null, "", null, "", "");
            byte[] deleteOriginal = File.ReadAllBytes(deletePath); Dictionary<string, byte[]> deleteParts = Parts(deletePath); XmlDocument deleteBefore = Document(deleteParts[TargetPart]); SimpleSheet selected = Selection(deletePath, 1);
            object deletePlan = Preview(selected, new List<string>(selected.Headers), false, true, None);
            Check(Field<int>(deletePlan, "FirstDeletedColumn") == 4 && Field<int>(deletePlan, "DeletedColumns") == 2, "view deletion confirms only trailing D/E");
            object deleted = Commit(deletePlan, None); CheckBackup(deletePath, deleted, deleteOriginal); Dictionary<string, byte[]> deletedParts = Parts(deletePath); PreserveOtherParts(deleteParts, deletedParts); XmlDocument deleteAfter = Document(deletedParts[TargetPart]);
            CheckViewMapping(deleteBefore, deleteAfter, "C5", "C2", "A1:C5 C2:C5 C7", "delete trailing D/E");
            foreach (int row in new[] { 2, 5, 7 })
            {
                XmlElement kept = (XmlElement)RowNode(deleteBefore, row).CloneNode(true);
                for (int i = kept.ChildNodes.Count - 1; i >= 0; i--) { XmlElement cell = kept.ChildNodes[i] as XmlElement; if (cell != null && cell.LocalName == "c" && ColumnNumber(cell.GetAttribute("r")) > 3) kept.RemoveChild(cell); }
                Check(Signature(kept) == Signature(RowNode(deleteAfter, row)), "view deletion keeps all retained body-cell values and style attributes " + row);
            }
            Check(RawCell(deletePath, deleteAfter, "B1") == "\t\u200B" && RawCell(deletePath, deleteAfter, "B2") == "raw \u200B blank-header value", "view clipping never deletes an interior blank-header column");
            foreach (XmlElement cell in deleteAfter.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c']")) Check(ColumnNumber(cell.GetAttribute("r")) <= 3, "view deletion removes exactly the confirmed trailing cell range");
        }
        private static string WithSheetViews(string worksheet, string views)
        { return worksheet.Replace("<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>", "<sheetViews>" + views + "</sheetViews>"); }
        private static void CheckViewMapping(XmlDocument before, XmlDocument after, string topLeft, string active, string sqref, string reason)
        {
            XmlElement expected = (XmlElement)before.SelectSingleNode("//*[local-name()='sheetViews']").CloneNode(true);
            XmlElement view = (XmlElement)expected.SelectSingleNode("*[local-name()='sheetView']"); view.SetAttribute("topLeftCell", topLeft);
            XmlElement selection = (XmlElement)view.SelectSingleNode("*[local-name()='selection']"); selection.SetAttribute("activeCell", active); selection.SetAttribute("sqref", sqref);
            Check(Signature(expected) == Signature(after.SelectSingleNode("//*[local-name()='sheetViews']")), reason + " maps view references only, preserving activeCellId/zoom/grid settings");
            view = (XmlElement)after.SelectSingleNode("//*[local-name()='sheetView']"); selection = (XmlElement)view.SelectSingleNode("*[local-name()='selection']");
            Check(view.GetAttribute("topLeftCell") == topLeft, reason + " topLeftCell"); Check(selection.GetAttribute("activeCell") == active, reason + " activeCell"); Check(selection.GetAttribute("sqref") == sqref, reason + " ordered multi-range sqref clips endpoints without dropping selections");
        }
        private static void PaneSafety(string root)
        {
            foreach (string state in new[] { "frozen", "frozenSplit", "split" })
            foreach (string operation in new[] { "insert", "delete", "rename" })
            {
                string dir = CaseRoot(root, "pane-" + state + "-" + operation), path = Path.Combine(dir, "source.xlsx");
                string splits = state == "split" ? "xSplit=\"2400\" ySplit=\"900\"" : "xSplit=\"1\" ySplit=\"1\"";
                string views = "<sheetView workbookViewId=\"0\" topLeftCell=\"B2\" showGridLines=\"0\"><pane " + splits + " topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"" + state + "\"/><selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2:C2\"/></sheetView>";
                string rows = Row(1, CellText("A1", "ID", 1) + CellText("B1", "Name", 0)) + Row(2, CellText("A2", "001234567890123456789", 0) + CellText("B2", "raw\u200Bdata", 0) + CellText("C2", "tail without header", 1));
                WriteFixture(path, WithSheetViews(Worksheet(rows, "C2", "", ""), views), false, null, "", null, "", "");
                SimpleSheet selected = Selection(path, 1); byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> originalParts = Parts(path); XmlDocument before = Document(originalParts[TargetPart]); DateTime time = File.GetLastWriteTimeUtc(path); string[] entries = DirectoryEntries(dir);
                bool insert = operation == "insert", delete = operation == "delete"; IList<string> names = operation == "rename" ? (IList<string>)new[] { "编号", "名称", "" } : selected.Headers;
                object plan = Preview(selected, names, insert, delete, None); EqualBytes(File.ReadAllBytes(path), original, state + " " + operation + " preview is read only"); Check(File.GetLastWriteTimeUtc(path) == time, "pane preview preserves mtime"); EqualStrings(DirectoryEntries(dir), entries, "pane preview creates nothing");
                object saved = Commit(plan, None); CheckBackup(path, saved, original); Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(originalParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
                XmlElement expectedViews = (XmlElement)before.SelectSingleNode("//*[local-name()='sheetViews']").CloneNode(true); XmlElement view = (XmlElement)expectedViews.FirstChild; XmlElement pane = (XmlElement)view.SelectSingleNode("*[local-name()='pane']"); XmlElement selection = (XmlElement)view.SelectSingleNode("*[local-name()='selection']");
                if (insert) { view.SetAttribute("topLeftCell", "B3"); pane.SetAttribute("topLeftCell", "B3"); selection.SetAttribute("activeCell", "B3"); selection.SetAttribute("sqref", "B3:C3"); if (state != "split") pane.SetAttribute("ySplit", "2"); }
                if (delete) selection.SetAttribute("sqref", "B2:B2");
                Check(Signature(expectedViews) == Signature(after.SelectSingleNode("//*[local-name()='sheetViews']")), state + " " + operation + " changes only frozen counts or display references, never split twips/settings");
                XmlElement expectedBody = (XmlElement)RowNode(before, 2).CloneNode(true); if (insert) expectedBody = ShiftRow(expectedBody, 1); if (delete) expectedBody.RemoveChild(expectedBody.SelectSingleNode("*[local-name()='c'][@r='C2']"));
                Check(Signature(expectedBody) == Signature(RowNode(after, insert ? 3 : 2)), state + " " + operation + " preserves every retained raw cell/type/style");
                Check(RawCell(path, after, insert ? "A3" : "A2") == "001234567890123456789" && RawCell(path, after, insert ? "B3" : "B2") == "raw\u200Bdata", state + " " + operation + " keeps long identifiers and invisible business text");
                if (operation == "rename") Check(RawCell(path, after, "A1") == "编号" && RawCell(path, after, "B1") == "名称" && RawCell(path, after, "C2") == "tail without header", state + " rename does not implicitly delete a blank header column");
                if (delete) Check(Field<int>(saved, "FirstDeletedColumn") == 3 && Field<int>(saved, "DeletedColumns") == 1 && Cell(after, "C2") == null, state + " deletion removes only the confirmed trailing column");
            }
        }
        private static void ConfirmedPlanIgnoresDisplayMutation(string root)
        {
            string dir = CaseRoot(root, "display-plan"), path = Path.Combine(dir, "source.xlsx");
            string decoyDir = CaseRoot(root, "display-plan-decoy"), decoy = Path.Combine(decoyDir, "unrelated.xlsx");
            string rows = Row(1, CellText("A1", "ID", 0) + CellText("B1", "\t\u200B", 1) + CellText("C1", "Named", 0)) + Row(2, CellText("A2", "0001234567890123456789", 0) + CellText("B2", "interior column must survive", 1) + CellText("C2", "named column must survive", 0) + CellText("D2", "confirmed D deletion", 0) + CellText("E2", "confirmed E deletion", 0));
            WriteFixture(path, Worksheet(rows, "E2", "", ""), false, null, "", null, "", ""); WriteFixture(decoy, MergeSheet(new[] { "Unrelated" }, 1, new[] { "never touched" }), false, null, "", null, "", "");
            byte[] original = File.ReadAllBytes(path), decoyOriginal = File.ReadAllBytes(decoy); Dictionary<string, byte[]> originalParts = Parts(path); DateTime decoyTime = File.GetLastWriteTimeUtc(decoy); string[] decoyEntries = DirectoryEntries(decoyDir);
            SimpleSheet selected = Selection(path, 1); object plan = Preview(selected, new List<string>(selected.Headers), false, true, None);
            Check(Field<int>(plan, "FirstDeletedColumn") == 4 && Field<int>(plan, "DeletedColumns") == 2, "immutable execution plan initially confirms only D/E deletion");
            // Deliberately forge every mutable public display field, including an alias mutation of Headers.
            List<string> displayNames = Field<List<string>>(plan, "Headers"); displayNames.Clear(); displayNames.Add("ID");
            SetDisplayField(plan, "FilePath", decoy); SetDisplayField(plan, "HeaderRow", 99); SetDisplayField(plan, "FirstDeletedColumn", 2); SetDisplayField(plan, "DeletedColumns", 4); SetDisplayField(plan, "AffectedRows", Int64.MaxValue);
            SetDisplayField(plan, "SourceLength", -1L); SetDisplayField(plan, "SourceLastWriteTimeUtc", DateTime.MinValue); SetDisplayField(plan, "SourceSha256", Hash(decoyOriginal));
            object saved = Commit(plan, None); CheckBackup(path, saved, original); Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(originalParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
            Check(Field<string>(saved, "FilePath") == Path.GetFullPath(path) && Field<int>(saved, "HeaderRow") == 1, "display path/header-row cannot redirect an authorized write");
            Check(Field<int>(saved, "FirstDeletedColumn") == 4 && Field<int>(saved, "DeletedColumns") == 2 && Field<long>(saved, "AffectedRows") == 1, "display tampering cannot enlarge or relabel confirmed deletion");
            EqualStrings(Field<List<string>>(saved, "Headers"), new[] { "ID", "\t\u200B", "Named" }, "public header-list alias is not executable input"); EqualStrings(selected.Headers, new[] { "ID", "\t\u200B", "Named", "", "" }, "confirmed execution leaves the original imported padded selection unchanged"); Check(Field<long>(saved, "SourceLength") == original.Length && Field<string>(saved, "SourceSha256") == Hash(original), "tampered display fingerprint is not trusted");
            Check(RawCell(path, after, "B1") == "\t\u200B" && RawCell(path, after, "B2") == "interior column must survive" && RawCell(path, after, "C2") == "named column must survive", "forged B-through-E range cannot remove retained physical columns");
            Check(Cell(after, "D2") == null && Cell(after, "E2") == null && Cell(after, "B2").GetAttribute("s") == "1", "original D/E confirmation still executes with retained styles intact");
            EqualBytes(File.ReadAllBytes(decoy), decoyOriginal, "forged public FilePath leaves unrelated workbook bytes intact"); Check(File.GetLastWriteTimeUtc(decoy) == decoyTime, "forged FilePath leaves unrelated mtime intact"); EqualStrings(DirectoryEntries(decoyDir), decoyEntries, "forged FilePath creates no adjacent artifacts in unrelated directory");
        }
        private static void ConfirmedPlanDetectsBodyChange(string root)
        {
            string dir = CaseRoot(root, "confirmed-plan"), path = Path.Combine(dir, "source.xlsx");
            WriteFixture(path, MergeSheet(new[] { "ID", "Name" }, 1, new[] { "1", "alpha000" }), false, null, "", null, "", "");
            object plan = Preview(Selection(path, 1), new[] { "编号", "名称" }, false, false, None); long length = new FileInfo(path).Length; DateTime mtime = File.GetLastWriteTimeUtc(path); string oldHash = Hash(File.ReadAllBytes(path));
            Dictionary<string, byte[]> parts = Parts(path); string sheet = Encoding.UTF8.GetString(parts[TargetPart]); Check(sheet.Contains("alpha000"), "body-mutation fixture contains the sentinel"); parts[TargetPart] = Encoding.UTF8.GetBytes(sheet.Replace("alpha000", "bravo000")); WritePackage(path, parts); File.SetLastWriteTimeUtc(path, mtime);
            Check(new FileInfo(path).Length == length && File.GetLastWriteTimeUtc(path) == mtime, "body changed with identical archive length and mtime"); Check(Hash(File.ReadAllBytes(path)) != oldHash, "body-mutation fixture changes actual bytes"); EqualStrings(Selection(path, 1).Headers, new[] { "ID", "Name" }, "body-only mutation keeps raw headers identical");
            FailureUnchanged(path, delegate { Commit(plan, None); }, "confirmed plan after body-only change");
        }
        private static void StaleRawHeaders(string root)
        {
            string dir = CaseRoot(root, "stale-raw"), path = Path.Combine(dir, "source.xlsx"); WriteFixture(path, MergeSheet(new[] { " ID ", "Name" }, 1, new[] { "1", "keep" }), false, null, "", null, "", ""); SimpleSheet selected = Selection(path, 1);
            WriteFixture(path, MergeSheet(new[] { "ID", "Name" }, 1, new[] { "1", "keep" }), false, null, "", null, "", ""); Check(Normalize(selected.Headers[0]) == Normalize(Selection(path, 1).Headers[0]), "stale fixture differs only in raw invisible/whitespace header");
            FailureUnchanged(path, delegate { Preview(selected, new[] { "编号", "名称" }, false, false, None); }, "raw stale preview"); FailureUnchanged(path, delegate { Edit(selected, new[] { "编号", "名称" }, false, false, None); }, "raw stale direct write");
        }
        private static void FailedWrites(string root)
        {
            string dir = CaseRoot(root, "failures"), path = Path.Combine(dir, "source.xlsx"); WriteFixture(path, MergeSheet(new[] { "ID", "Name" }, 1, new[] { "1", "keep" }), false, null, "", null, "", ""); SimpleSheet selected = Selection(path, 1); string[] names = { "编号", "名称" }; object plan = Preview(selected, names, false, false, None);
            using (CancellationTokenSource cancel = new CancellationTokenSource())
            {
                cancel.Cancel(); Exception previewFailure = FailureUnchanged(path, delegate { Preview(selected, names, false, false, cancel.Token); }, "pre-cancelled preview"); Check(previewFailure is OperationCanceledException, "preview cancellation keeps cancellation identity");
                Exception commitFailure = FailureUnchanged(path, delegate { Commit(plan, cancel.Token); }, "pre-cancelled confirmed write"); Check(commitFailure is OperationCanceledException, "commit cancellation keeps cancellation identity");
            }
            byte[] lockedBytes = File.ReadAllBytes(path); string[] lockedEntries = DirectoryEntries(dir);
            using (FileStream held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None)) Reject(delegate { Commit(plan, None); }, "locked source writeback");
            EqualBytes(File.ReadAllBytes(path), lockedBytes, "locked source bytes unchanged"); EqualStrings(DirectoryEntries(dir), lockedEntries, "locked source leaves no backup/staging artifacts");
            FileAttributes attributes = File.GetAttributes(path); try { File.SetAttributes(path, attributes | FileAttributes.ReadOnly); FailureUnchanged(path, delegate { Commit(plan, None); }, "read-only source writeback"); } finally { File.SetAttributes(path, attributes); }
            string[][] invalid = { new string[0], new[] { "ID", new string('x', 32768) }, new[] { "ID", "bad\uD800" }, new[] { "ID", "bad\uDC00" }, new string[257] };
            foreach (string[] bad in invalid) FailureUnchanged(path, delegate { Edit(selected, bad, false, false, None); }, "invalid header contract");
            string nullDir = CaseRoot(root, "null-header"), nullPath = Path.Combine(nullDir, "source.xlsx");
            WriteFixture(nullPath, MergeSheet(new[] { "ID", "Name" }, 1, new[] { "1", "keep" }), false, null, "", null, "", "");
            byte[] nullOriginal = File.ReadAllBytes(nullPath); object nullSaved = Edit(Selection(nullPath, 1), new[] { "ID", (string)null }, false, false, None);
            CheckBackup(nullPath, nullSaved, nullOriginal); EqualStrings(Field<List<string>>(nullSaved, "Headers"), new[] { "ID", "" }, "null column name follows the empty-header contract");
            XmlDocument nullAfter = Document(Parts(nullPath)[TargetPart]); Check(RawCell(nullPath, nullAfter, "B1") == "" && RawCell(nullPath, nullAfter, "B2") == "keep", "empty raw header does not implicitly drop its data column");
            string overflowDir = CaseRoot(root, "overflow"), overflow = Path.Combine(overflowDir, "source.xlsx"); WriteFixture(overflow, Worksheet(Row(1, CellText("A1", "ID", 0)) + Row(1048576, CellText("A1048576", "last physical row", 0)), "A1048576", "", ""), false, null, "", null, "", ""); FailureUnchanged(overflow, delegate { Edit(Selection(overflow, 1), new[] { "编号" }, true, false, None); }, "insert past Excel row limit");
        }
        private static void NewlineAndEscapePreservation(string root)
        {
            string[] logical = { "lone\rcarriage", "line\nfeed", "both\r\npair", "literal:_x000D_:end", "excel:\r:end", "combo:XML\r|LF\n|PAIR\r\n|EXCEL\r\n|LITERAL_x000D_|CTRL\u0001:end" };
            // These are the XML parser's text values before applying Excel's one-pass _xNNNN_ decoding.
            string[] xmlSemantic = { logical[0], logical[1], logical[2], "literal:_x005F_x000D_:end", "excel:_x000D_:end", "combo:XML\r|LF\n|PAIR\r\n|EXCEL_x000D__x000A_|LITERAL_x005F_x000D_|CTRL_x0001_:end" };
            foreach (string operation in new[] { "insert", "rename", "delete" })
            {
                bool insert = operation == "insert", delete = operation == "delete";
                string dir = CaseRoot(root, "newline-" + operation), path = Path.Combine(dir, "source.xlsx"); StringBuilder headers = new StringBuilder(), body = new StringBuilder();
                for (int c = 0; c < logical.Length; c++) headers.Append(CellText(Letter(c + 1) + "2", "Header" + (c + 1).ToString(Invariant), 0));
                for (int c = 0; c < 4; c++) body.Append(CellText(Letter(c + 1) + "3", logical[c], c == 0 ? 1 : 0));
                // Encode actual Excel escapes by hand: CellText would correctly shield them as literal text.
                body.Append("<c r=\"E3\" t=\"inlineStr\" s=\"1\"><is><t xml:space=\"preserve\">excel:_x000D_:end</t></is></c>");
                body.Append("<c r=\"F3\" t=\"inlineStr\"><is><t xml:space=\"preserve\">combo:XML&#13;|LF\n|PAIR&#13;\n|EXCEL_x000D__x000A_|LITERAL_x005F_x000D_|CTRL_x0001_:end</t></is></c>");
                if (delete) body.Append(CellText("G3", "explicitly confirmed trailing deletion", 0));
                string rows = Row(1, CellText("A1", "prefix\rnotes", 0)) + Row(2, headers.ToString()) + Row(3, body.ToString());
                WriteFixture(path, Worksheet(rows, delete ? "G3" : "F3", "", ""), false, null, "", null, "", "");
                byte[] original = File.ReadAllBytes(path); Dictionary<string, byte[]> beforeParts = Parts(path); XmlDocument before = Document(beforeParts[TargetPart]);
                for (int c = 0; c < logical.Length; c++)
                {
                    string address = Letter(c + 1) + "3";
                    Check(RawCell(path, before, address) == logical[c], operation + " fixture has the intended decoded CR/LF/Excel text in " + address);
                    Check(InlineXmlSemanticText(beforeParts[TargetPart], address) == xmlSemantic[c], operation + " fixture independently distinguishes XML references from literal Excel escapes in " + address);
                }
                SimpleSheet selected = Selection(path, 2); IList<string> names = delete ? (IList<string>)new List<string>(selected.Headers) : new[] { "列一", "列二", "列三", "列四", "列五", "列六" };
                object plan = Preview(selected, names, insert, delete, None);
                EqualBytes(File.ReadAllBytes(path), original, operation + " newline preview is read only");
                if (delete) Check(Field<int>(plan, "FirstDeletedColumn") == 7 && Field<int>(plan, "DeletedColumns") == 1, "newline deletion confirms only headerless G");
                object saved = Commit(plan, None); CheckBackup(path, saved, original); Dictionary<string, byte[]> afterParts = Parts(path); PreserveOtherParts(beforeParts, afterParts); XmlDocument after = Document(afterParts[TargetPart]);
                int outputRow = insert ? 4 : 3;
                for (int c = 0; c < logical.Length; c++)
                {
                    string originalAddress = Letter(c + 1) + "3", address = Letter(c + 1) + outputRow.ToString(Invariant);
                    Check(RawCell(path, after, address) == logical[c], operation + " preserves lone CR, LF, CRLF and Excel/literal escape distinctions in " + address);
                    Check(InlineXmlSemanticText(afterParts[TargetPart], address) == xmlSemantic[c], operation + " preserves independent raw XML text semantics in " + address);
                    XmlElement expected = (XmlElement)Cell(before, originalAddress).CloneNode(true); expected.SetAttribute("r", address);
                    Check(Signature(expected) == Signature(Cell(after, address)), operation + " changes no body text, type, style or Excel escape spelling in " + address);
                }
                Check(InlineXmlSemanticText(afterParts[TargetPart], "A1") == "prefix\rnotes" && RawCell(path, after, "A1") == "prefix\rnotes", operation + " also preserves lone CR in a row before the selected header");
                if (delete) Check(Cell(after, "G3") == null && Field<int>(saved, "DeletedColumns") == 1, "newline preservation does not suppress confirmed tail deletion");
                else if (insert) Check(Signature(ShiftRow(RowNode(before, 2), 1)) == Signature(RowNode(after, 3)), "newline insertion retains the original header as a shifted raw row");
            }
        }
        private static string InlineXmlSemanticText(byte[] worksheet, string address)
        {
            // A second independent XML read path: deliberately do not call RawCell/DecodeText or source APIs.
            using (MemoryStream stream = new MemoryStream(worksheet))
            using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = false }))
            {
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "c" || reader.GetAttribute("r") != address) continue;
                    using (XmlReader cell = reader.ReadSubtree())
                        while (cell.Read()) if (cell.NodeType == XmlNodeType.Element && cell.LocalName == "t") return cell.ReadElementContentAsString();
                    throw new InvalidDataException("Expected a single inline text run in fixture cell " + address);
                }
            }
            throw new InvalidDataException("Expected fixture cell " + address);
        }
        private static void UnknownExtrasFailClosed(string root)
        {
            foreach (string kind in new[] { "custom-xml-relation", "opaque-binary" })
            {
                string dir = CaseRoot(root, "unknown-" + kind), path = Path.Combine(dir, "source.xlsx");
                string rows = Row(1, CellText("A1", "ID", 0) + CellText("B1", "Name", 0)) + Row(2, CellText("A2", "1", 0) + CellText("B2", "retained body", 1) + CellText("C2", "would be deleted", 0));
                WriteFixture(path, Worksheet(rows, "C2", "", ""), false, null, "", null, "", "");
                Dictionary<string, byte[]> parts = Parts(path);
                Check(!parts.ContainsKey("customXml/item1.xml") && !parts.ContainsKey("customXml/opaque.bin") && !Encoding.UTF8.GetString(parts["_rels/.rels"]).Contains("/customXml"), "ordinary fixture has no unrelated unsafe extras");
                string expectedReason;
                if (kind == "custom-xml-relation")
                {
                    parts["customXml/item1.xml"] = Bytes("<fixture xmlns=\"urn:header-tests\">unknown range semantics</fixture>");
                    string rootRelations = Encoding.UTF8.GetString(parts["_rels/.rels"]);
                    parts["_rels/.rels"] = Bytes(rootRelations.Replace("</Relationships>", "<Relationship Id=\"rCustom\" Type=\"" + RelNs + "/customXml\" Target=\"customXml/item1.xml\"/></Relationships>"));
                    expectedReason = "未知关系";
                }
                else
                {
                    // An unreferenced opaque binary must itself block structural changes.
                    parts["customXml/opaque.bin"] = new byte[] { 0, 1, 255, 8, 13, 10, 127, 42 };
                    expectedReason = "二进制附加部件";
                }
                WritePackage(path, parts); SimpleSheet selected = Selection(path, 1);
                foreach (bool insert in new[] { true, false })
                {
                    string reason = kind + (insert ? " insertion" : " trailing deletion");
                    Exception preview = FailureUnchanged(path, delegate { Preview(selected, selected.Headers, insert, !insert, None); }, reason + " preview");
                    Check(preview is NotSupportedException && preview.Message.Contains(expectedReason), reason + " preview specifically rejects the isolated unknown feature");
                    Exception direct = FailureUnchanged(path, delegate { Edit(selected, selected.Headers, insert, !insert, None); }, reason + " direct edit");
                    Check(direct is NotSupportedException && direct.Message.Contains(expectedReason), reason + " direct edit specifically rejects the isolated unknown feature");
                }
            }
        }
        private static void ComplexStructures(string root)
        {
            foreach (string kind in new[] { "target-formula", "other-formula", "defined-name", "merge", "table", "chart", "external-link" })
            {
                string dir = CaseRoot(root, "complex-" + kind), path = Path.Combine(dir, "source.xlsx"); string prefix = "", suffix = "", bookExtra = "", bookRels = "", types = "", other = null; Dictionary<string, byte[]> extras = new Dictionary<string, byte[]>(StringComparer.Ordinal);
                string body = CellText("A2", "1", 0) + CellText("B2", "keep", 0) + CellText("C2", "would be deleted", 0);
                if (kind == "target-formula") body += "<c r=\"D2\"><f>SUM(1,2)</f><v>3</v></c>";
                if (kind == "other-formula") other = Worksheet(Row(1, CellText("A1", "Other", 0)) + Row(2, "<c r=\"A2\"><f>SUM(1,2)</f><v>3</v></c>"), "A2", "", "");
                if (kind == "defined-name") bookExtra = "<definedNames><definedName name=\"Keep\">'数据'!$A$2</definedName></definedNames>";
                if (kind == "merge") suffix = "<mergeCells count=\"1\"><mergeCell ref=\"A2:B2\"/></mergeCells>";
                if (kind == "table")
                {
                    suffix = "<tableParts count=\"1\"><tablePart r:id=\"rTable\"/></tableParts>";
                    extras["xl/worksheets/_rels/sheet1.xml.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"rTable\" Type=\"" + RelNs + "/table\" Target=\"../tables/table1.xml\"/></Relationships>");
                    extras["xl/tables/table1.xml"] = Bytes("<table xmlns=\"" + MainNs + "\" id=\"1\" name=\"KeepTable\" displayName=\"KeepTable\" ref=\"A1:B2\" totalsRowShown=\"0\"><autoFilter ref=\"A1:B2\"/><tableColumns count=\"2\"><tableColumn id=\"1\" name=\"ID\"/><tableColumn id=\"2\" name=\"Name\"/></tableColumns></table>"); types = Override("/xl/tables/table1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
                }
                if (kind == "chart")
                {
                    suffix = "<drawing r:id=\"rDrawing\"/>";
                    extras["xl/worksheets/_rels/sheet1.xml.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"rDrawing\" Type=\"" + RelNs + "/drawing\" Target=\"../drawings/drawing1.xml\"/></Relationships>");
                    extras["xl/drawings/drawing1.xml"] = Bytes("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"" + RelNs + "\"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rChart\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>");
                    extras["xl/drawings/_rels/drawing1.xml.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"rChart\" Type=\"" + RelNs + "/chart\" Target=\"../charts/chart1.xml\"/></Relationships>");
                    extras["xl/charts/chart1.xml"] = Bytes("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart><c:plotArea><c:layout/><c:pieChart><c:varyColors val=\"1\"/></c:pieChart></c:plotArea><c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>"); types = Override("/xl/drawings/drawing1.xml", "application/vnd.openxmlformats-officedocument.drawing+xml") + Override("/xl/charts/chart1.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
                }
                if (kind == "external-link")
                {
                    bookExtra = "<externalReferences><externalReference r:id=\"rExternal\"/></externalReferences>"; bookRels = "<Relationship Id=\"rExternal\" Type=\"" + RelNs + "/externalLink\" Target=\"externalLinks/externalLink1.xml\"/>";
                    extras["xl/externalLinks/externalLink1.xml"] = Bytes("<externalLink xmlns=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\"><externalBook r:id=\"rBook\"><sheetNames><sheetName val=\"Remote\"/></sheetNames></externalBook></externalLink>");
                    extras["xl/externalLinks/_rels/externalLink1.xml.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"rBook\" Type=\"" + RelNs + "/externalLinkPath\" Target=\"file:///C:/fixture-only-never-open.xlsx\" TargetMode=\"External\"/></Relationships>"); types = Override("/xl/externalLinks/externalLink1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
                }
                WriteFixture(path, Worksheet(Row(1, CellText("A1", "ID", 0) + CellText("B1", "Name", 0)) + Row(2, body), "D2", prefix, suffix), false, other, bookExtra, extras, types, bookRels); SimpleSheet selected = Selection(path, 1);
                foreach (bool insert in new[] { true, false })
                {
                    bool delete = !insert; string reason = kind + (insert ? " insertion" : " deletion");
                    Exception failure = FailureUnchanged(path, delegate { Preview(selected, new[] { "ID", "Name" }, insert, delete, None); }, reason + " preview"); Check(!(failure is OperationCanceledException), reason + " explicitly reports unsupported structure");
                    FailureUnchanged(path, delegate { Edit(selected, new[] { "ID", "Name" }, insert, delete, None); }, reason + " direct write");
                }
            }
        }

        private static void CheckBackup(string path, object result, byte[] original)
        {
            string backup = Field<string>(result, "BackupPath"); Check(!String.IsNullOrEmpty(backup) && File.Exists(backup), "successful edit exposes an existing backup"); Check(Path.GetDirectoryName(Path.GetFullPath(backup)) == Path.GetDirectoryName(Path.GetFullPath(path)) && Path.GetFullPath(backup) != Path.GetFullPath(path), "backup is a distinct adjacent file"); EqualBytes(File.ReadAllBytes(backup), original, "backup preserves complete pre-edit ZIP bytes");
        }
        private static void PreserveOtherParts(Dictionary<string, byte[]> before, Dictionary<string, byte[]> after)
        {
            Check(before.Count == after.Count, "no package part is added or dropped");
            foreach (KeyValuePair<string, byte[]> part in before) { Check(after.ContainsKey(part.Key), "package keeps part " + part.Key); if (part.Key != TargetPart) EqualBytes(after[part.Key], part.Value, "non-target part is byte-preserved " + part.Key); }
        }
        private static string Hash(byte[] bytes)
        { using (SHA256 hash = SHA256.Create()) return BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", ""); }
        private static byte[] Bytes(string text) { return new UTF8Encoding(false).GetBytes(text); }
        private static string Override(string name, string type) { return "<Override PartName=\"" + name + "\" ContentType=\"" + type + "\"/>"; }
        private static void WriteFixture(string path, string data, bool macro, string other, string workbookExtra, Dictionary<string, byte[]> extras, string extraTypes, string workbookRels)
        {
            Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            string content = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"bin\" ContentType=\"application/octet-stream\"/>" + Override("/xl/workbook.xml", macro ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml") + Override("/xl/worksheets/sheet1.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") + Override("/xl/worksheets/sheet2.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") + Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml") + Override("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml") + (macro ? Override("/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject") : "") + extraTypes + "</Types>";
            parts["[Content_Types].xml"] = Bytes(content); parts["_rels/.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"rBook\" Type=\"" + RelNs + "/officeDocument\" Target=\"xl/workbook.xml\"/>" + (macro ? "<Relationship Id=\"rCustom\" Type=\"" + RelNs + "/customXml\" Target=\"customXml/item1.xml\"/>" : "") + "</Relationships>");
            parts["xl/workbook.xml"] = Bytes("<workbook xmlns=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\"><bookViews><workbookView activeTab=\"0\"/></bookViews><sheets><sheet name=\"数据\" sheetId=\"1\" r:id=\"r1\"/><sheet name=\"未选择\" sheetId=\"2\" state=\"hidden\" r:id=\"r2\"/></sheets>" + workbookExtra + "</workbook>");
            parts["xl/_rels/workbook.xml.rels"] = Bytes("<Relationships xmlns=\"" + PackageNs + "\"><Relationship Id=\"r1\" Type=\"" + RelNs + "/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"r2\" Type=\"" + RelNs + "/worksheet\" Target=\"worksheets/sheet2.xml\"/><Relationship Id=\"rStyle\" Type=\"" + RelNs + "/styles\" Target=\"styles.xml\"/><Relationship Id=\"rStrings\" Type=\"" + RelNs + "/sharedStrings\" Target=\"sharedStrings.xml\"/>" + (macro ? "<Relationship Id=\"rVba\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/>" : "") + workbookRels + "</Relationships>");
            parts[TargetPart] = Bytes(data); parts["xl/worksheets/sheet2.xml"] = Bytes(other ?? Worksheet(Row(1, CellText("A1", "不改动", 0)) + Row(2, CellText("A2", "opaque other-sheet data", 0)), "A2", "", ""));
            parts["xl/sharedStrings.xml"] = Bytes("<sst xmlns=\"" + MainNs + "\" count=\"1\" uniqueCount=\"1\"><si><t>Shared old</t></si></sst>");
            parts["xl/styles.xml"] = Bytes("<styleSheet xmlns=\"" + MainNs + "\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00E+00\"/></numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
            // The macro rename fixture alone opts into opaque parts and an unknown customXml relation.
            // Ordinary structural fixtures contain no unsafe extras; refusal cases add them explicitly.
            if (macro)
            {
                parts["customXml/item1.xml"] = Bytes("<fixture xmlns=\"urn:header-tests\" keep=\"yes\">中文 metadata must stay byte-identical</fixture>"); parts["customXml/opaque.bin"] = new byte[] { 0, 1, 255, 8, 13, 10, 127, 42 };
                // This opaque sentinel tests part preservation only; no VBA is executed or synthesized.
                parts["xl/vbaProject.bin"] = new byte[] { 208, 207, 17, 224, 161, 177, 26, 225, 0, 255, 31, 42 };
            }
            if (extras != null) foreach (KeyValuePair<string, byte[]> part in extras) parts[part.Key] = part.Value;
            WritePackage(path, parts);
        }
        private static void WritePackage(string path, Dictionary<string, byte[]> parts)
        {
            string[] names = new string[parts.Count]; parts.Keys.CopyTo(names, 0); Array.Sort(names, StringComparer.Ordinal);
            using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None)) using (ZipArchive zip = new ZipArchive(output, ZipArchiveMode.Create))
                foreach (string name in names) { ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.NoCompression); entry.LastWriteTime = new DateTimeOffset(2020, 1, 2, 3, 4, 6, TimeSpan.Zero); using (Stream stream = entry.Open()) stream.Write(parts[name], 0, parts[name].Length); }
        }
        private static Dictionary<string, byte[]> Parts(string path)
        {
            Dictionary<string, byte[]> result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            using (FileStream input = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(input, ZipArchiveMode.Read))
                foreach (ZipArchiveEntry entry in zip.Entries) using (Stream stream = entry.Open()) using (MemoryStream bytes = new MemoryStream()) { stream.CopyTo(bytes); result.Add(entry.FullName, bytes.ToArray()); }
            return result;
        }
        private static string Worksheet(string rows, string dimension, string before, string after)
        { return "<worksheet xmlns=\"" + MainNs + "\" xmlns:r=\"" + RelNs + "\"><dimension ref=\"A1:" + dimension + "\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/>" + before + "<sheetData>" + rows + "</sheetData>" + after + "</worksheet>"; }
        private static string Row(int number, string cells) { return "<row r=\"" + number.ToString(Invariant) + "\">" + cells + "</row>"; }
        private static string CellText(string address, string value, int style)
        { return "<c r=\"" + address + "\" t=\"inlineStr\"" + (style != 0 ? " s=\"" + style.ToString(Invariant) + "\"" : "") + "><is><t xml:space=\"preserve\">" + EscapeText(value ?? "") + "</t></is></c>"; }
        private static string EscapeText(string value)
        {
            value = Regex.Replace(value, "_x[0-9A-Fa-f]{4}_", delegate(Match match) { return "_x005F_" + match.Value.Substring(1); }); StringBuilder text = new StringBuilder();
            foreach (char c in value) { if ((c < 32 && c != '\t' && c != '\n' && c != '\r') || c == '\uFFFE' || c == '\uFFFF') text.Append("_x" + ((int)c).ToString("X4", Invariant) + "_"); else if (c == '&') text.Append("&amp;"); else if (c == '<') text.Append("&lt;"); else if (c == '>') text.Append("&gt;"); else if (c == '\r') text.Append("&#13;"); else if (c == '\t') text.Append("&#9;"); else text.Append(c); }
            return text.ToString();
        }
        private static string DecodeText(string value)
        { return Regex.Replace(value ?? "", "_x([0-9A-Fa-f]{4})_", delegate(Match match) { return ((char)Int32.Parse(match.Groups[1].Value, NumberStyles.HexNumber, Invariant)).ToString(); }); }
        private static string Letter(int column)
        { string value = ""; for (int n = column; n > 0; n = (n - 1) / 26) value = (char)('A' + (n - 1) % 26) + value; return value; }
        private static int ColumnNumber(string address)
        { int result = 0; foreach (char c in address) { if (c < 'A' || c > 'Z') break; result = result * 26 + c - 'A' + 1; } return result; }
        private static XmlDocument Document(byte[] bytes)
        { XmlDocument doc = new XmlDocument(); doc.XmlResolver = null; using (MemoryStream stream = new MemoryStream(bytes)) doc.Load(stream); return doc; }
        private static XmlElement Cell(XmlDocument doc, string address)
        { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c'][@r='" + address + "']"); }
        private static XmlElement RowNode(XmlDocument doc, int row)
        { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row'][@r='" + row.ToString(Invariant) + "']"); }
        private static string TextRuns(XmlNode node)
        { StringBuilder value = new StringBuilder(); foreach (XmlNode text in node.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")) value.Append(text.InnerText); return DecodeText(value.ToString()); }
        private static string RawCell(string path, XmlDocument doc, string address)
        {
            XmlElement cell = Cell(doc, address); if (cell == null) return ""; string kind = cell.GetAttribute("t"); if (kind == "inlineStr") return TextRuns(cell); XmlNode value = cell.SelectSingleNode("*[local-name()='v']"); if (value == null) return "";
            if (kind == "s") { XmlDocument strings = Document(Parts(path)["xl/sharedStrings.xml"]); return TextRuns(strings.DocumentElement.ChildNodes[Int32.Parse(value.InnerText, Invariant)]); } return kind == "str" ? DecodeText(value.InnerText) : value.InnerText;
        }
        private static XmlElement ShiftRow(XmlElement row, int delta)
        {
            XmlElement copy = (XmlElement)row.CloneNode(true); copy.SetAttribute("r", (Int32.Parse(copy.GetAttribute("r"), Invariant) + delta).ToString(Invariant));
            foreach (XmlElement cell in copy.SelectNodes("*[local-name()='c']")) { string address = cell.GetAttribute("r"); Match match = Regex.Match(address, "^([A-Z]+)([0-9]+)$"); cell.SetAttribute("r", match.Groups[1].Value + (Int32.Parse(match.Groups[2].Value, Invariant) + delta).ToString(Invariant)); } return copy;
        }
        private static string Signature(XmlNode node)
        {
            if (node == null) return "<missing>"; if (node is XmlText || node is XmlCDataSection) return "T:" + node.Value; if (!(node is XmlElement)) return "";
            StringBuilder text = new StringBuilder(); text.Append("<").Append(node.NamespaceURI).Append(":").Append(node.LocalName); List<string> attributes = new List<string>();
            foreach (XmlAttribute attribute in node.Attributes) if (attribute.NamespaceURI != "http://www.w3.org/2000/xmlns/" && attribute.Name != "xmlns") attributes.Add(attribute.NamespaceURI + ":" + attribute.LocalName + "=" + attribute.Value); attributes.Sort(StringComparer.Ordinal);
            foreach (string attribute in attributes) text.Append("|").Append(attribute); text.Append(">"); foreach (XmlNode child in node.ChildNodes) text.Append(Signature(child)); text.Append("</>"); return text.ToString();
        }
    }
}

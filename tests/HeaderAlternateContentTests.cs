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
    /// <summary>Independent synthetic OOXML tail-deletion acceptance. Existing suites cover basic insertion; formulas/chains still reject insertion. Never opens user workbooks or invokes Excel/shell.</summary>
    public static class HeaderAlternateContentTests
    {
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private const string X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        private const string X15ac = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac";
        private const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string Xm = "http://schemas.microsoft.com/office/excel/2006/main";
        private const string X14ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
        private const string Xr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string Xr2 = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2";
        private const string CalcFeaturesNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
        private const string CalcFeaturesUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}";
        private const string ValidationUri = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
        private const string Target = "xl/worksheets/sheet1.xml", Other = "xl/worksheets/sheet2.xml", Book = "xl/workbook.xml";
        private const string Id = "0001234567890123456789", Note = "保留\r\nCR\rLF\n_x000D_\u0001\u200B";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static readonly CancellationToken None = CancellationToken.None;
        private static int assertions;

        public static void Run()
        {
            assertions = 0;
            string root = Path.GetFullPath(Path.Combine(Path.GetTempPath(), "HA-" + Guid.NewGuid().ToString("N").Substring(0, 12)));
            Directory.CreateDirectory(root); List<string> failures = new List<string>();
            try
            {
                Case("workbook-absPath-exact-namespace-whitelist", delegate { AbsolutePath(root); }, failures);
                Case("alternate-content-choice-fallback-and-namespace-spoofs-reject", delegate { UnsafeAlternateContent(root); }, failures);
                Case("revision-pointer-is-removed-but-revision-relations-reject", delegate { Revisions(root); }, failures);
                Case("calc-features-exact-extension-preserves-only-known-coordinate-free-metadata", delegate { CalculationFeatures(root); }, failures);
                Case("guid-metadata-requires-exact-namespace-valid-value-and-allowed-context", delegate { GuidMetadata(root); }, failures);
                Case("filter-database-clips-removes-and-validates-sheet-binding", delegate { FilterDatabase(root); }, failures);
                Case("duplicate-unique-formatting-intersects-sqref-and-removes-empty-rules", delegate { ConditionalFormatting(root); }, failures);
                Case("ordinary-list-validation-clips-count-and-rejects-nesting", delegate { PlainValidation(root); }, failures);
                Case("x14-list-validation-clips-count-and-rejects-spoofed-extension", delegate { ExtendedValidation(root); }, failures);
                Case("row-sort-keeps-retained-keys-and-rejects-deleted-keys", delegate { SortState(root); }, failures);
                Case("numeric-arithmetic-preserves-formulas-cache-and-calculation-chain", delegate { Arithmetic(root); }, failures);
                Case("references-functions-shared-array-and-malformed-arithmetic-reject", delegate { UnsafeArithmetic(root); }, failures);
                Case("calculation-chain-must-match-real-formula-locations", delegate { CalculationChain(root); }, failures);
                Case("combined-metadata-edit-preserves-raw-data-and-complete-backup", delegate { Combined(root); }, failures);
                if (failures.Count != 0) throw new InvalidOperationException("HeaderAlternateContentTests failures (" + failures.Count.ToString(Inv) + "):\n" + String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("HeaderAlternateContentTests PASS assertions=" + assertions.ToString(Inv) + " (synthetic OOXML, independent XML/part comparison, complete backup SHA)");
            }
            finally { if (Directory.Exists(root)) Directory.Delete(root, true); }
        }
        private static void Case(string name, Action run, List<string> failures)
        { try { run(); Console.WriteLine("HeaderAlternateContentTests " + name + " PASS"); } catch (Exception ex) { failures.Add(name + ": " + ex); Console.WriteLine("HeaderAlternateContentTests " + name + " FAIL: " + ex.Message); } }
        private static void Check(bool value, string why)
        { assertions++; if (!value) throw new InvalidOperationException("HeaderAlternateContentTests: " + why); }
        private static string FileFor(string root, string label)
        { string dir = Path.Combine(root, label); Directory.CreateDirectory(dir); return Path.Combine(dir, "s.xlsx"); }

        private static void AbsolutePath(string root)
        {
            foreach (bool fallback in new[] { false, true }) foreach (bool insert in new[] { false })
            {
                string path = FileFor(root, "abs-" + fallback + "-" + insert); string alternate = AbsPath(fallback);
                Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, alternate, ""); Write(path, parts);
                Applied result = Apply(path, insert);
                Check(Signature(Find(result.BeforeParts, Book, Mc, "AlternateContent")) == Signature(Find(result.Parts, Book, Mc, "AlternateContent")), "whitelisted absPath including path spelling and branch shape is retained");
                EqualBytes(result.Parts[Book], parts[Book], "absPath-only workbook metadata is byte-identical");
            }
        }
        private static void UnsafeAlternateContent(string root)
        {
            string[] invalid = {
                AbsPath(false).Replace("</mc:Choice>", "<f xmlns=\"" + Main + "\">A4</f></mc:Choice>"),
                AbsPath(false).Replace("</mc:AlternateContent>", "<mc:Fallback><f xmlns=\"" + Main + "\">A4</f></mc:Fallback></mc:AlternateContent>"),
                AbsPath(false).Replace("url=", "ref=\"A4:E8\" url="),
                AbsPath(false).Replace(X15ac, "urn:spoof:absPath"),
                AbsPath(false).Replace(X15, "urn:spoof:requires"),
                AbsPath(false).Replace("Requires=\"x15\"", "Requires=\"x15 unknown\""),
                AbsPath(false).Replace("</mc:Choice>", "<x15ac:absPath url=\"C:\\fixture-only\\\"/></mc:Choice>"),
                "<mc:AlternateContent xmlns:mc=\"" + Mc + "\"><mc:Fallback><absPath xmlns=\"" + X15ac + "\" url=\"C:\\fixture-only\\\"/></mc:Fallback></mc:AlternateContent>",
                AbsPath(false).Replace("<x15ac:absPath ", "<x15ac:absPath x15ac:sqref=\"A4:E8\" "),
                AbsPath(false).Replace("<x15ac:absPath ", "<x15ac:absPath xmlns:evil=\"urn:evil\" evil:ref=\"A4:E8\" ")
            };
            for (int i = 0; i < invalid.Length; i++) { Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, invalid[i], ""); string path = FileFor(root, "bad-abs-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "alternate branch " + i.ToString(Inv)); }
            Dictionary<string, byte[]> wrongContext = Fixture(); PutSheet(wrongContext, AbsPath(false)); string wrongPath = FileFor(root, "abs-sheet-context"); Write(wrongPath, wrongContext); RejectBoth(wrongPath, "workbook-only absPath cannot authorize sheet AlternateContent");
        }
        private static void Revisions(string root)
        {
            string pointer = "<xr:revisionPtr xmlns:xr=\"" + Xr + "\" revIDLastSave=\"0\" documentId=\"13_ncr:1_{11111111-2222-3333-4444-555555555555}\"/>";
            foreach (bool insert in new[] { false })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, AbsPath(false), pointer); string path = FileFor(root, "revision-" + insert); Write(path, parts);
                RevisionWarnings(path); Applied result = Apply(path, insert, Book); Check(Find(result.Parts, Book, Xr, "revisionPtr") == null, "stale revision pointer is explicitly removed");
                XmlDocument expected = Document(parts[Book]); XmlNode node = Find(expected, Xr, "revisionPtr"); node.ParentNode.RemoveChild(node);
                Check(Signature(expected.DocumentElement) == Signature(Document(result.Parts[Book]).DocumentElement), "only revisionPtr is removed from workbook metadata");
            }
            foreach (string kind in new[] { "revisionHeaders", "revisionLog", "userNames" })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, AbsPath(false), pointer);
                AddRelation(parts, "rHistory", Rel + "/" + kind, "revisions/history.xml"); parts["xl/revisions/history.xml"] = Bytes("<headers xmlns=\"" + Main + "\"/>");
                string path = FileFor(root, "history-" + kind); Write(path, parts); RejectBoth(path, "revision relationship " + kind + " cannot be hidden by removing pointer");
            }
            string[] orphanPaths = { "xl/revisions/history.xml", "xl/metadata/history.xml", "xl/metadata/users.xml" };
            string[] orphanRoots = { "headers", "revisions", "users" }, orphanLabels = { "standard-path", "override-mime", "default-mime" };
            const string mimePrefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
            Dictionary<string, byte[]> untouched = Fixture();
            for (int i = 0; i < orphanPaths.Length; i++)
            {
                Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, AbsPath(false), pointer);
                parts[orphanPaths[i]] = Bytes("<" + orphanRoots[i] + " xmlns=\"" + Main + "\"/>");
                if (i == 1) OverridePart(parts, "/" + orphanPaths[i], mimePrefix + "revisionLog+xml");
                else if (i == 2)
                {
                    string original = "<Default Extension=\"xml\" ContentType=\"application/xml\"/>", types = Encoding.UTF8.GetString(parts["[Content_Types].xml"]);
                    Check(types.IndexOf(original, StringComparison.Ordinal) >= 0, "orphan Default MIME fixture has an existing XML default declaration");
                    parts["[Content_Types].xml"] = Bytes(types.Replace(original, "<Default Extension=\"xml\" ContentType=\"" + mimePrefix + "userNames+xml\"/>"));
                }
                Check(Find(parts, Book, Xr, "revisionPtr") != null && parts.ContainsKey(orphanPaths[i]), "orphan history fixture combines a real part with a removable revision pointer " + orphanLabels[i]);
                EqualBytes(parts["_rels/.rels"], untouched["_rels/.rels"], "orphan history has no package relationship " + orphanLabels[i]);
                EqualBytes(parts["xl/_rels/workbook.xml.rels"], untouched["xl/_rels/workbook.xml.rels"], "orphan history has no workbook relationship " + orphanLabels[i]);
                string path = FileFor(root, "orphan-history-" + orphanLabels[i]); Write(path, parts);
                RejectBoth(path, "unreferenced revision history must not be hidden by pointer removal " + orphanLabels[i]);
            }
        }
        private static void RevisionWarnings(string path)
        {
            Snapshot original = Capture(path); SimpleSheet selected = Selected(path);
            SimpleHeaderEditPlan plan = new WorkbookIO().PreviewSimpleHeaderEdit(selected, new List<string>(selected.Headers), false, true, None);
            Unchanged(path, original, "revision warning preview");
            System.Reflection.MethodInfo getter = typeof(WorkbookIO).GetMethod("GetSimpleHeaderEditWarnings", System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static, null, new Type[] { typeof(SimpleHeaderEditPlan) }, null);
            Check(getter != null && getter.ReturnType == typeof(List<string>), "public warning accessor returns a typed List<string> for the confirmed header plan");
            List<string> first = (List<string>)getter.Invoke(null, new object[] { plan });
            Check(first != null && first.Count > 0 && !String.IsNullOrWhiteSpace(String.Join("\n", first.ToArray())), "removing a real revision pointer produces a nonempty confirmation warning");
            List<string> expected = new List<string>(first); first.Clear(); first.Add("test-only replacement warning");
            List<string> second = (List<string>)getter.Invoke(null, new object[] { plan });
            Check(second != null && !Object.ReferenceEquals(first, second), "each warning accessor call returns an independent mutable list");
            EqualStrings(second, expected, "mutating a returned warning list cannot change the confirmed revision warning");
            Unchanged(path, original, "warning-list mutation and reread");
        }
        private static void CalculationFeatures(string root)
        {
            string[] names = { "microsoft.com:RD", "microsoft.com:Single", "microsoft.com:FV", "microsoft.com:CNMTM", "microsoft.com:LET_WF", "microsoft.com:LAMBDA_WF", "microsoft.com:ARRAYTEXT_WF" };
            StringBuilder children = new StringBuilder(); foreach (string name in names) children.Append("<cf:feature name=\"").Append(name).Append("\"/>");
            string extension = CalcFeatures(children.ToString());
            foreach (bool rewriteBook in new[] { false, true })
            {
                Dictionary<string, byte[]> parts = Fixture();
                if (rewriteBook) PutBook(parts, "", Filter("_xlnm._FilterDatabase", "0", "'数据'!$A$3:$E$8"));
                parts[Book] = Bytes(Encoding.UTF8.GetString(parts[Book]).Replace("</workbook>", extension + "</workbook>"));
                string path = FileFor(root, "calc-features-" + rewriteBook); Write(path, parts);
                Applied result = rewriteBook ? Apply(path, false, Book) : Apply(path, false);
                XmlDocument before = Document(parts[Book]), after = Document(result.Parts[Book]);
                XmlElement features = Find(after, CalcFeaturesNamespace, "calcFeatures"); XmlNodeList values = Nodes(after, CalcFeaturesNamespace, "feature");
                Check(features != null && values.Count == names.Length, "known calculation-feature metadata retains all seven exact names");
                for (int i = 0; i < names.Length; i++) Check(((XmlElement)values[i]).GetAttribute("name") == names[i], "calculation-feature order and name remain exact " + i.ToString(Inv));
                Check(Signature(Find(before, Main, "extLst")) == Signature(Find(after, Main, "extLst")), "calcFeatures retains every namespace, attribute, and child through the workbook write path");
                if (rewriteBook) Find(before, Main, "definedName").InnerText = "'数据'!$A$3:$C$8";
                else EqualBytes(result.Parts[Book], parts[Book], "coordinate-free calculation metadata needs no workbook-part rewrite");
                Check(Signature(before.DocumentElement) == Signature(after.DocumentElement), "workbook may only clip the explicitly selected filter name");
            }
            string one = "<cf:feature name=\"microsoft.com:RD\"/>", valid = CalcFeatures(one);
            string[] invalid = {
                valid.Replace(CalcFeaturesUri, "{B58B0392-4F1F-4190-BB64-5DF3571DCE50}"), valid.Replace(CalcFeaturesNamespace, "urn:spoofed-calcfeatures"),
                valid.Replace("<cf:feature ", "<cf:unknown "), valid.Replace("<cf:calcFeatures ", "<cf:calcFeatures ref=\"A4:E8\" "),
                valid.Replace("<cf:feature ", "<cf:feature sqref=\"A4:E8\" "), valid.Replace("<ext uri=", "<ext colId=\"3\" uri="),
                valid.Replace("microsoft.com:RD", "microsoft.com:UNKNOWN"), valid.Replace(one, one + one),
                valid.Replace(one, "<cf:feature name=\"microsoft.com:RD\"><cf:f>A4</cf:f></cf:feature>"),
                valid.Replace(one, "<evil:feature xmlns:evil=\"urn:spoofed-calcfeatures\" name=\"microsoft.com:RD\"/>")
            };
            for (int i = 0; i < invalid.Length; i++)
            {
                Check(invalid[i] != valid, "calcFeatures refusal fixture actually changes the allowed extension " + i.ToString(Inv));
                Dictionary<string, byte[]> parts = Fixture(); parts[Book] = Bytes(Encoding.UTF8.GetString(parts[Book]).Replace("</workbook>", invalid[i] + "</workbook>"));
                string path = FileFor(root, "bad-calc-features-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "calcFeatures whitelist variant " + i.ToString(Inv));
            }
            Dictionary<string, byte[]> wrong = Fixture(); PutSheet(wrong, valid); string wrongPath = FileFor(root, "calc-features-sheet-context"); Write(wrongPath, wrong); RejectBoth(wrongPath, "workbook-only calculation extension cannot authorize a worksheet extension");
        }
        private static string CalcFeatures(string children)
        { return "<extLst><ext uri=\"" + CalcFeaturesUri + "\"><cf:calcFeatures xmlns:cf=\"" + CalcFeaturesNamespace + "\">" + children + "</cf:calcFeatures></ext></extLst>"; }
        private static void GuidMetadata(string root)
        {
            const string uid = "{12345678-1234-4321-ABCD-1234567890AB}";
            Dictionary<string, byte[]> positive = Fixture();
            InjectUid(positive, Book, "<workbookView ", "viewRevision", Xr2, uid);
            PutSheet(positive, "<autoFilter ref=\"A3:E8\"/><dataValidations count=\"1\">" + Dv("B4:E8", "\"甲,乙\"") + "</dataValidations>" + XDvs(XDv("C4:E8", "\"yes,no\""), 1));
            InjectUid(positive, Target, "<autoFilter ", "filterRevision", Xr, uid);
            InjectUid(positive, Target, "<dataValidation ", "validationRevision", Xr, uid);
            InjectUid(positive, Target, "<x14:dataValidation ", "extendedRevision", Xr, uid);
            string path = FileFor(root, "guid-known-contexts"); Write(path, positive); Applied result = Apply(path, false); XmlDocument after = Document(result.Parts[Target]);
            Check(Signature(Find(Document(positive[Book]), Main, "workbookView")) == Signature(Find(Document(result.Parts[Book]), Main, "workbookView")), "workbookView retains its exact revision2 GUID without modifying the workbook part");
            Check(Find(Document(result.Parts[Book]), Main, "workbookView").GetAttribute("uid", Xr2) == uid, "workbookView GUID uses precisely the 2015/revision2 namespace");
            string[] locals = { "autoFilter", "dataValidation", "dataValidation" }, namespaces = { Main, Main, X14 }, mapped = { "A3:C8", "B4:C8", "C4:C8" };
            for (int i = 0; i < locals.Length; i++)
            {
                XmlElement expected = (XmlElement)Find(Document(positive[Target]), namespaces[i], locals[i]).CloneNode(true), actual = Find(after, namespaces[i], locals[i]);
                if (i == 2) Find(expected, Xm, "sqref").InnerText = mapped[i]; else expected.SetAttribute(i == 0 ? "ref" : "sqref", mapped[i]);
                Check(actual != null && actual.GetAttribute("uid", Xr) == uid, "retained filter or validation keeps its exact revision GUID " + i.ToString(Inv));
                Check(Signature(expected) == Signature(actual), "GUID metadata survives while only the explicit retained range clips " + i.ToString(Inv));
            }
            for (int context = 0; context < 4; context++) foreach (string invalid in new[] { "", "not-a-guid" })
            {
                Dictionary<string, byte[]> parts = GuidFixture(context, context == 0 ? Xr2 : Xr, invalid); string bad = FileFor(root, "bad-guid-" + context.ToString(Inv) + "-" + (invalid.Length == 0 ? "empty" : "text")); Write(bad, parts); RejectBoth(bad, "invalid GUID in an otherwise allowed metadata context " + context.ToString(Inv));
            }
            for (int context = 0; context < 4; context++)
            {
                Dictionary<string, byte[]> parts = GuidFixture(context, context == 0 ? Xr : Xr2, uid); string bad = FileFor(root, "wrong-guid-namespace-" + context.ToString(Inv)); Write(bad, parts); RejectBoth(bad, "a valid GUID does not authorize a different revision namespace " + context.ToString(Inv));
            }
            string[][] wrongContexts = {
                new[] { Book, "<workbookPr ", Xr2 }, new[] { Book, "<bookViews", Xr2 }, new[] { Target, "<sheetView ", Xr },
                new[] { Target, "<dataValidations ", Xr }, new[] { Target, "<formula1", Xr }, new[] { Target, "<x14:dataValidations ", Xr }, new[] { Target, "<x14:formula1", Xr }
            };
            for (int i = 0; i < wrongContexts.Length; i++)
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, "<dataValidations count=\"1\">" + Dv("B4:E8", "\"甲,乙\"") + "</dataValidations>" + XDvs(XDv("C4:E8", "\"yes,no\""), 1));
                InjectUid(parts, wrongContexts[i][0], wrongContexts[i][1], "wrongRevision", wrongContexts[i][2], uid);
                string bad = FileFor(root, "wrong-guid-context-" + i.ToString(Inv)); Write(bad, parts); RejectBoth(bad, "a valid GUID is not an allowlist for its enclosing element " + i.ToString(Inv));
            }
            Dictionary<string, byte[]> spoof = GuidFixture(0, "urn:spoofed-revision2", uid); string spoofPath = FileFor(root, "guid-foreign-namespace"); Write(spoofPath, spoof); RejectBoth(spoofPath, "a familiar uid attribute name in a foreign namespace remains unsupported");
        }
        private static Dictionary<string, byte[]> GuidFixture(int context, string ns, string uid)
        {
            Dictionary<string, byte[]> parts = Fixture();
            if (context == 0) InjectUid(parts, Book, "<workbookView ", "revisionMetadata", ns, uid);
            else if (context == 1) { PutSheet(parts, "<autoFilter ref=\"A3:E8\"/>"); InjectUid(parts, Target, "<autoFilter ", "revisionMetadata", ns, uid); }
            else if (context == 2) { PutSheet(parts, "<dataValidations count=\"1\">" + Dv("B4:E8", "\"甲,乙\"") + "</dataValidations>"); InjectUid(parts, Target, "<dataValidation ", "revisionMetadata", ns, uid); }
            else { PutSheet(parts, XDvs(XDv("C4:E8", "\"yes,no\""), 1)); InjectUid(parts, Target, "<x14:dataValidation ", "revisionMetadata", ns, uid); }
            return parts;
        }
        private static void InjectUid(Dictionary<string, byte[]> parts, string part, string marker, string prefix, string ns, string uid)
        {
            string xml = Encoding.UTF8.GetString(parts[part]); int index = xml.IndexOf(marker, StringComparison.Ordinal);
            Check(index >= 0 && xml.IndexOf(marker, index + marker.Length, StringComparison.Ordinal) < 0, "GUID fixture has one exact metadata context " + marker);
            string attribute = " xmlns:" + prefix + "=\"" + ns + "\" " + prefix + ":uid=\"" + uid + "\" "; parts[part] = Bytes(xml.Insert(index + marker.Length, attribute));
        }
        private static void FilterDatabase(string root)
        {
            foreach (bool insert in new[] { false })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, "", Filter("_xlnm._FilterDatabase", "0", "'数据'!$A$3:$E$8")); PutSheet(parts, "<autoFilter ref=\"A3:E8\"/>");
                string path = FileFor(root, "filter-" + insert); Write(path, parts); Applied result = Apply(path, insert, Book);
                XmlElement name = Find(result.Parts, Book, Main, "definedName");
                Check(name != null && name.InnerText == (insert ? "'数据'!$A$4:$E$9" : "'数据'!$A$3:$C$8"), "filter database has exact absolute target coordinates");
                Check(name.GetAttribute("hidden") == "1" && name.GetAttribute("localSheetId") == "0", "filter name binding and noncoordinate attributes survive");
                Check(Find(result.Parts, Target, Main, "autoFilter").GetAttribute("ref") == (insert ? "A4:E9" : "A3:C8"), "autoFilter and its defined name agree");
            }
            Dictionary<string, byte[]> removed = Fixture(); PutBook(removed, "", Filter("_xlnm._FilterDatabase", "0", "'数据'!$D$3:$E$8")); PutSheet(removed, "<autoFilter ref=\"D3:E8\"/>");
            string all = FileFor(root, "filter-all-deleted"); Write(all, removed); Applied clipped = Apply(all, false, Book);
            Check(Find(clipped.Parts, Book, Main, "definedName") == null && Find(clipped.Parts, Target, Main, "autoFilter") == null, "a wholly deleted filter/name is removed, never clamped onto retained business columns");
            Dictionary<string, byte[]> both = Fixture(); string pairedNames = Filter("_xlnm._FilterDatabase", "0", "'数据'!$A$3:$E$8").Replace("</definedNames>", "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"1\" hidden=\"1\">'未选择'!$A$3:$A$4</definedName></definedNames>");
            PutBook(both, "", pairedNames); string paired = FileFor(root, "filter-other-sheet-retained"); Write(paired, both); Applied pairedResult = Apply(paired, false, Book);
            XmlNodeList oldBindings = Nodes(Document(both[Book]), Main, "definedName"), newBindings = Nodes(Document(pairedResult.Parts[Book]), Main, "definedName");
            Check(newBindings.Count == 2 && ((XmlElement)newBindings[0]).InnerText == "'数据'!$A$3:$C$8" && Signature(oldBindings[1]) == Signature(newBindings[1]), "a legal other-sheet local binding survives exactly while the selected binding clips");
            string[] names = {
                Filter("_xlnm._FilterDatabase", "0", "'未选择'!$A$3:$E$8"), Filter("_xlnm._FilterDatabase", "1", "'数据'!$A$3:$E$8"),
                Filter("_xlnm._FilterDatabase", "2", "'数据'!$A$3:$E$8"), Filter("_xlnm._FilterDatabase", "bad", "'数据'!$A$3:$E$8"),
                Filter("InputRange", "0", "'数据'!$A$3:$E$8"), Filter("_xlnm._Print_Area", "0", "'数据'!$A$3:$E$8"),
                Filter("_xlnm._FilterDatabase", "0", "'数据'!$A$3:$E$8,'数据'!$A$1"), Filter("_xlnm._FilterDatabase", "0", "OFFSET('数据'!$A$3,0,0,6,5)"),
                "<definedNames><definedName name=\"_xlnm._FilterDatabase\" hidden=\"1\">'数据'!$A$3:$E$8</definedName></definedNames>"
            };
            for (int i = 0; i < names.Length; i++) { Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, "", names[i]); string path = FileFor(root, "bad-name-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "unproven defined name binding " + i.ToString(Inv)); }
        }
        private static void ConditionalFormatting(string root)
        {
            string rules = Cf("A4:E8 D4:E5 E8 B4:B8", "duplicateValues", "1") + Cf("D4:E8", "uniqueValues", "2");
            foreach (bool insert in new[] { false })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, rules); string path = FileFor(root, "cf-" + insert); Write(path, parts); Applied result = Apply(path, insert);
                XmlNodeList blocks = Nodes(Document(result.Parts[Target]), Main, "conditionalFormatting"); Check(blocks.Count == (insert ? 2 : 1), "only rules whose sqref has a real retained intersection survive");
                Check(((XmlElement)blocks[0]).GetAttribute("sqref") == (insert ? "A5:E9 D5:E6 E9 B5:B9" : "A4:C8 B4:B8"), "sqref is ordered range intersection, not endpoint clamping");
                Check(Signature(Find((XmlElement)blocks[0], Main, "cfRule")) == Signature(Find(Document(parts[Target]), Main, "cfRule")), "duplicate/unique rule attributes stay exact");
            }
            string[] invalid = {
                "<conditionalFormatting sqref=\"A4:E8\"><cfRule type=\"expression\" priority=\"1\"><formula>A4&gt;0</formula></cfRule></conditionalFormatting>",
                Cf("A4:E8", "duplicateValues", "1").Replace("/></conditionalFormatting>", "><formula>1+1</formula></cfRule></conditionalFormatting>"),
                Cf("D4:E8", "uniqueValues", "1").Replace("/></conditionalFormatting>", "><unknown ref=\"A4\"/></cfRule></conditionalFormatting>"),
                Cf("A4:E8", "cellIs", "1"), Cf("A4:E8", "duplicateValues", "1").Replace("sqref=", "xmlns:evil=\"urn:evil\" evil:ref=\"A4\" sqref=")
            };
            RejectSheets(root, "bad-cf", invalid);
        }
        private static void PlainValidation(string root)
        {
            string first = Dv("A4:E8 D4:E5 C8", "\"甲,乙\""), last = Dv("B4:B8", "\"one,two\"");
            foreach (bool insert in new[] { false })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, "<dataValidations count=\"3\" disablePrompts=\"1\" xWindow=\"5\" yWindow=\"7\">" + first + Dv("D4:E8", "\"gone,list\"") + last + "</dataValidations>");
                string path = FileFor(root, "dv-" + insert); Write(path, parts); Applied result = Apply(path, insert);
                XmlDocument after = Document(result.Parts[Target]); XmlElement container = Find(after, Main, "dataValidations"); XmlNodeList validations = Nodes(after, Main, "dataValidation");
                Check(container.GetAttribute("count") == (insert ? "3" : "2") && validations.Count == (insert ? 3 : 2), "ordinary validation count equals surviving nodes");
                Check(((XmlElement)validations[0]).GetAttribute("sqref") == (insert ? "A5:E9 D5:E6 C9" : "A4:C8 C8"), "ordinary list validation clips each sqref intersection");
                Check(Find((XmlElement)validations[0], Main, "formula1").InnerText == "\"甲,乙\"", "quoted list literal is not interpreted as a formula or rewritten");
                Check(container.GetAttribute("disablePrompts") == "1" && container.GetAttribute("xWindow") == "5" && container.GetAttribute("yWindow") == "7", "ordinary validation display metadata survives");
            }
            Dictionary<string, byte[]> empty = Fixture(); PutSheet(empty, "<dataValidations count=\"1\">" + Dv("D4:E8", "\"gone\"") + "</dataValidations>");
            string gone = FileFor(root, "dv-all-deleted"); Write(gone, empty); Applied all = Apply(gone, false); NoStaleCount(Document(all.Parts[Target]), Main, "ordinary all-deleted validation");
            string[] invalid = {
                Dv("A4:E8", "A4:A8"), Dv("D4:E8", "\"甲,乙\"&A4"), Dv("A4:E8", "\"甲,乙\"").Replace("type=\"list\"", "type=\"whole\""),
                Dv("A4:E8", "\"甲,乙\"").Replace("<formula1>", "<formula1><f>A4</f>"), Dv("A4:E8", "\"甲,乙\"").Replace("</formula1>", "</formula1><formula2>1</formula2>"),
                Dv("A4:E8", "\"甲,乙\"").Replace("</dataValidation>", "<extLst><ext uri=\"urn:evil\"/></extLst></dataValidation>"),
                Dv("A4:E8", "\"甲,乙\"").Replace("<formula1>", "<formula1 xmlns=\"urn:spoof\">")
            };
            for (int i = 0; i < invalid.Length; i++) { Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, "<dataValidations count=\"1\">" + invalid[i] + "</dataValidations>"); string path = FileFor(root, "bad-dv-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "ordinary validation unsafe nesting/formula " + i.ToString(Inv)); }
        }
        private static void ExtendedValidation(string root)
        {
            foreach (bool insert in new[] { false })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, XDvs(XDv("A4:E8 D4:E5 C8", "\"甲,乙\"") + XDv("D4:E8", "\"gone\""), 2));
                string path = FileFor(root, "xdv-" + insert); Write(path, parts); Applied result = Apply(path, insert); XmlDocument after = Document(result.Parts[Target]);
                XmlElement validation = Find(after, X14, "dataValidation"), container = Find(after, X14, "dataValidations");
                Check(container != null && container.GetAttribute("count") == (insert ? "2" : "1"), "x14 validation container count equals retained child count");
                Check(Nodes(after, X14, "dataValidation").Count == (insert ? 2 : 1), "x14 wholly deleted rules disappear");
                Check(Find(validation, Xm, "sqref").InnerText == (insert ? "A5:E9 D5:E6 C9" : "A4:C8 C8"), "x14 xm:sqref has exact ordered retained intersections");
                Check(Find(validation, Xm, "f").InnerText == "\"甲,乙\"", "x14 xm:f quoted list literal remains exact");
            }
            Dictionary<string, byte[]> empty = Fixture(); PutSheet(empty, XDvs(XDv("D4:E8", "\"gone\""), 1)); string gone = FileFor(root, "xdv-all-deleted"); Write(gone, empty); Applied all = Apply(gone, false); NoStaleCount(Document(all.Parts[Target]), X14, "x14 all-deleted validation");
            string valid = XDvs(XDv("A4:E8", "\"甲,乙\""), 1);
            string[] invalid = {
                valid.Replace(ValidationUri, "{11111111-1111-1111-1111-111111111111}"), valid.Replace(X14, "urn:spoof:x14"), valid.Replace(Xm, "urn:spoof:xm"),
                valid.Replace("&quot;甲,乙&quot;", "A4:A8"), valid.Replace("<xm:f>", "<xm:f><xm:f>A4</xm:f>"),
                valid.Replace("</x14:dataValidation>", "<xm:unknown ref=\"A4\"/></x14:dataValidation>"),
                valid.Replace("type=\"list\"", "type=\"custom\""), valid.Replace("</x14:dataValidations>", "<x14:formula>A4</x14:formula></x14:dataValidations>"),
                valid.Replace("<x14:dataValidation ", "<x14:dataValidation xmlns:evil=\"urn:evil\" evil:ref=\"A4\" ")
            };
            RejectSheets(root, "bad-xdv", invalid);
        }
        private static void SortState(string root)
        {
            string sort = "<sortState ref=\"A3:E8\" columnSort=\"0\" caseSensitive=\"1\"><sortCondition ref=\"B4:B8\" descending=\"1\" sortBy=\"value\"/><sortCondition ref=\"C4:C8\" descending=\"0\"/></sortState>";
            foreach (bool insert in new[] { false }) foreach (bool nested in new[] { false, true })
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, nested ? "<autoFilter ref=\"A3:E8\">" + sort + "</autoFilter>" : sort);
                string path = FileFor(root, "sort-" + insert + "-" + nested); Write(path, parts); Applied result = Apply(path, insert); XmlElement state = Find(result.Parts, Target, Main, "sortState");
                Check(state.GetAttribute("ref") == (insert ? "A4:E9" : "A3:C8"), "row-sort data rectangle maps exactly");
                Check(state.GetAttribute("columnSort") == "0" && state.GetAttribute("caseSensitive") == "1", "row-sort metadata is preserved");
                XmlNodeList keys = Nodes(state, Main, "sortCondition"); Check(keys.Count == 2, "retained sort key order/count is unchanged");
                Check(((XmlElement)keys[0]).GetAttribute("ref") == (insert ? "B5:B9" : "B4:B8") && ((XmlElement)keys[1]).GetAttribute("ref") == (insert ? "C5:C9" : "C4:C8"), "retained sort keys are not retargeted to another business column");
            }
            string[] invalid = { sort.Replace("B4:B8", "D4:D8"), sort.Replace("columnSort=\"0\"", "columnSort=\"1\""), sort.Replace("sortBy=\"value\"", "sortBy=\"cellColor\""), sort.Replace("B4:B8", "B4:D8"), sort.Replace("</sortState>", "<formula>A4</formula></sortState>") };
            for (int i = 0; i < invalid.Length; i++)
            {
                Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, invalid[i]); string path = FileFor(root, "bad-sort-" + i.ToString(Inv)); Write(path, parts);
                // A key in D is legal for insertion; it must be rejected specifically when D/E are deleted.
                if (i == 0) Reject(path, false, "deleted sort key cannot be dropped or clamped"); else RejectBoth(path, "unsupported row-sort structure " + i.ToString(Inv));
            }
        }
        private static void Arithmetic(string root)
        {
            string[] extents = { "A1:E800", "A1:C800" }, labels = { "wide", "already-clipped" };
            for (int extentIndex = 0; extentIndex < extents.Length; extentIndex++)
            {
                string extent = extents[extentIndex]; Dictionary<string, byte[]> inflated = Fixture(); ReplaceCell(inflated, Target, "B4", Formula("B4", "1+2", "", "3"));
                inflated[Target] = Bytes(Encoding.UTF8.GetString(inflated[Target]).Replace("<dimension ref=\"A1:E8\"/>", "<dimension ref=\"" + extent + "\"/>"));
                Check(Find(Document(inflated[Target]), Main, "dimension").GetAttribute("ref") == extent, "inflated fixture distinguishes original dimension height from stored row 8 " + labels[extentIndex]);
                string path = FileFor(root, "inflated-dimension-" + labels[extentIndex]); Write(path, inflated); Applied result = Apply(path, false); XmlDocument after = Document(result.Parts[Target]);
                XmlElement expected = (XmlElement)Find(Document(inflated[Target]), Main, "dimension").CloneNode(true); expected.SetAttribute("ref", "A1:C800");
                Check(Signature(expected) == Signature(Find(after, Main, "dimension")), "tail deletion preserves max(original dimension row, header row, last stored row), including an already matching C width " + labels[extentIndex]);
                Check(Nodes(after, Main, "row").Count == 5, "inflated dimension metadata never invents additional physical data rows " + labels[extentIndex]);
            }
            string[] formulas = { "1+2", "-(3.5+4)*2/5", "+(10-2)/4", "1 + 2 * (3 - 4)", "0.25/(2+3)" };
            for (int i = 0; i < formulas.Length; i++)
            {
                bool insert = false; Dictionary<string, byte[]> parts = Fixture(); ReplaceCell(parts, Target, "B4", Formula("B4", formulas[i], i == 0 ? " t=\"normal\"" : "", "9876.500"));
                ReplaceCell(parts, Target, "D4", Formula("D4", "7-2", "", "5"));
                string path = FileFor(root, "arithmetic-" + i.ToString(Inv)); Write(path, parts); Reject(path, true, "insertion with numeric formulas still fails closed"); Applied result = Apply(path, insert);
                string address = insert ? "B5" : "B4"; XmlElement after = Cell(Document(result.Parts[Target]), address);
                Check(Find(after, Main, "f").InnerText == formulas[i] && Find(after, Main, "v").InnerText == "9876.500", "arithmetic expression spelling/cache is preserved, never evaluated by tests or production edit");
                Check(after.GetAttribute("s") == "2" && after.GetAttribute("t") == "", "arithmetic cell retains numeric kind and scientific-display format");
                if (!insert) Check(Cell(Document(result.Parts[Target]), "D4") == null, "a safe tail arithmetic formula is deleted only in the confirmed tail");
            }
        }
        private static void UnsafeArithmetic(string root)
        {
            string[] expressions = { "A4+1", "SUM(1,2)", "'数据'!A4", "[1]数据!A4", "1+", "(1+2", "1 2", "1;2", "1^2", "1%", "1+2&amp;\"x\"", "\"A1\"", "1+HYPERLINK(\"https://fixture.invalid\",1)" };
            for (int i = 0; i < expressions.Length; i++)
            {
                Dictionary<string, byte[]> parts = Fixture(); ReplaceCell(parts, Target, "B4", Formula("B4", expressions[i].Replace("&amp;", "&"), "", "3"));
                string path = FileFor(root, "bad-formula-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "unsafe/malformed arithmetic " + i.ToString(Inv));
            }
            string[] attributes = { " t=\"shared\" si=\"0\" ref=\"B4:B8\"", " t=\"array\" ref=\"B4:C8\"", " t=\"dataTable\" ref=\"B4:C8\"", " ref=\"B4:B8\"", " si=\"0\"" };
            for (int i = 0; i < attributes.Length; i++)
            {
                Dictionary<string, byte[]> parts = Fixture(); ReplaceCell(parts, Target, "D4", Formula("D4", "1+2", attributes[i], "3")); string path = FileFor(root, "bad-formula-attrs-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "formula attributes are unsafe even in a deleted tail " + i.ToString(Inv));
            }
            Dictionary<string, byte[]> nested = Fixture(); ReplaceCell(nested, Target, "B4", Formula("B4", "1+2", "", "3").Replace("<f>", "<f><f>A4</f>")); string badNested = FileFor(root, "bad-nested-f"); Write(badNested, nested); RejectBoth(badNested, "nested formula XML is not flat arithmetic text");
            Dictionary<string, byte[]> other = Fixture(); ReplaceCell(other, Other, "A4", Formula("A4", "'数据'!A4", "", "3")); string cross = FileFor(root, "bad-other-ref"); Write(cross, other); RejectBoth(cross, "cross-sheet reference from an unselected sheet is still rejected");
        }
        private static void CalculationChain(string root)
        {
            bool insert = false;
            {
                Dictionary<string, byte[]> parts = FormulaFixture(); AddChain(parts, "<c r=\"B4\" i=\"1\"/><c r=\"D4\"/><c r=\"A4\" i=\"2\"/>");
                string path = FileFor(root, "chain-delete"); Write(path, parts); Reject(path, true, "insertion with a calculation chain remains unsupported"); Applied result = Apply(path, insert, "xl/calcChain.xml");
                XmlNodeList cells = Nodes(Document(result.Parts["xl/calcChain.xml"]), Main, "c"); Check(cells.Count == (insert ? 3 : 2), "calcChain removes exactly formula entries in the deleted tail");
                Check(((XmlElement)cells[0]).GetAttribute("r") == (insert ? "B5" : "B4") && ((XmlElement)cells[0]).GetAttribute("i") == "1", "target calcChain row follows the same physical mapping");
                Check(((XmlElement)cells[cells.Count - 1]).GetAttribute("r") == "A4" && ((XmlElement)cells[cells.Count - 1]).GetAttribute("i") == "2", "other-sheet calculation location stays unchanged");
                XmlDocument expected = Document(parts["xl/calcChain.xml"]); XmlElement first = (XmlElement)Nodes(expected, Main, "c")[0], second = (XmlElement)Nodes(expected, Main, "c")[1];
                if (insert) { first.SetAttribute("r", "B5"); second.SetAttribute("r", "D5"); } else second.ParentNode.RemoveChild(second);
                Check(Signature(expected.DocumentElement) == Signature(Document(result.Parts["xl/calcChain.xml"]).DocumentElement), "calculation chain preserves every other namespace/attribute and its original order");
            }
            InheritedCalculationChain(root);
            Dictionary<string, byte[]> allDeleted = Fixture();
            ReplaceCell(allDeleted, Target, "D4", Formula("D4", "1+2", "", "3")); ReplaceCell(allDeleted, Target, "E8", Formula("E8", "7-2", "", "5"));
            AddChain(allDeleted, "<c r=\"D4\" i=\"1\"/><c r=\"E8\"/>");
            string allDeletedPath = FileFor(root, "chain-all-formulas-deleted"); Write(allDeletedPath, allDeleted);
            Check(Nodes(Document(allDeleted[Target]), Main, "f").Count == 2 && Nodes(Document(allDeleted[Other]), Main, "f").Count == 0, "all formula locations in this fixture are precisely the two deleted tail cells");
            Reject(allDeletedPath, false, "all calculation-chain entries would be removed, so reject before creating an invalid empty chain");
            string[] bad = { "<c r=\"B8\" i=\"1\"/>", "<c r=\"B4\" i=\"99\"/>", "<c r=\"B4\" i=\"1\"/><c r=\"B4\"/>", "<c r=\"A4\" i=\"1\"/>", "<c r=\"B4\" i=\"1\"/><c r=\"D4\"/><c r=\"A4\" i=\"2\"/><c r=\"B4\" i=\"1\"/>" };
            for (int i = 0; i < bad.Length; i++) { Dictionary<string, byte[]> parts = FormulaFixture(); AddChain(parts, bad[i]); string path = FileFor(root, "bad-chain-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, "calcChain is not a matching unique formula-location set " + i.ToString(Inv)); }
        }
        private static void InheritedCalculationChain(string root)
        {
            Dictionary<string, byte[]> parts = FormulaFixture(); AddChain(parts, "<c r=\"D4\" i=\"1\"/><c r=\"B4\"/><c r=\"A4\" i=\"2\"/>");
            string path = FileFor(root, "chain-inherited-sheet-binding"); Write(path, parts); Snapshot original = Capture(path); Applied result;
            try { result = Apply(path, false, "xl/calcChain.xml"); }
            catch (Exception ex)
            {
                if (!(ex is NotSupportedException) && !(ex is InvalidDataException)) throw;
                Unchanged(path, original, "unsupported inherited calcChain binding");
                Reject(path, false, "inherited calcChain binding must be rejected before any publication");
                return;
            }
            XmlDocument after = Document(result.Parts["xl/calcChain.xml"]); XmlNodeList remaining = Nodes(after, Main, "c");
            Check(remaining.Count == 2, "deleting the sheet-id-bearing leading chain entry retains exactly two real formulas");
            XmlElement first = (XmlElement)remaining[0], second = (XmlElement)remaining[1];
            Check(first.GetAttribute("r") == "B4" && first.HasAttribute("i") && first.GetAttribute("i") == "1", "first retained B4 must explicitly bind sheet1 after its inherited-i predecessor is deleted");
            Check(second.GetAttribute("r") == "A4" && second.GetAttribute("i") == "2", "subsequent explicit sheet2 binding and formula order remain intact");
            XmlDocument expected = Document(parts["xl/calcChain.xml"]); XmlNodeList originals = Nodes(expected, Main, "c");
            XmlElement inherited = (XmlElement)originals[1]; originals[0].ParentNode.RemoveChild(originals[0]); inherited.SetAttribute("i", "1");
            Check(Signature(expected.DocumentElement) == Signature(after.DocumentElement), "calcChain may only remove deleted D4 and materialize the necessary inherited sheet id on B4");
        }
        private static void Combined(string root)
        {
            Dictionary<string, byte[]> parts = Fixture(); PutBook(parts, AbsPath(true), "<xr:revisionPtr xmlns:xr=\"" + Xr + "\" revIDLastSave=\"0\" documentId=\"fixture-only\"/>" + Filter("_xlnm._FilterDatabase", "0", "'数据'!$A$3:$E$8"));
            PutSheet(parts, "<autoFilter ref=\"A3:E8\"/>" + Cf("A4:E8 D4:E8", "duplicateValues", "1") + "<dataValidations count=\"1\">" + Dv("A4:E8", "\"甲,乙\"") + "</dataValidations>" + XDvs(XDv("B4:E8", "\"yes,no\""), 1));
            string path = FileFor(root, "combined"); Write(path, parts); Applied result = Apply(path, false, Book); XmlDocument after = Document(result.Parts[Target]);
            Check(Find(result.Parts, Book, Xr, "revisionPtr") == null, "combined edit removes stale revision pointer");
            Check(Find(result.Parts, Book, X15ac, "absPath").GetAttribute("url") == "C:\\fixture-only\\中文 空格\\", "combined metadata path is not used as a filesystem target");
            Check(Find(after, Main, "conditionalFormatting").GetAttribute("sqref") == "A4:C8" && Find(after, Xm, "sqref").InnerText == "B4:C8", "combined native and extension range mapping agree");
        }

        private sealed class Applied
        { internal Dictionary<string, byte[]> BeforeParts, Parts; }
        private static Applied Apply(string path, bool insert, params string[] changedParts)
        {
            Snapshot original = Capture(path); Dictionary<string, byte[]> before = ReadParts(path); SimpleSheet selected = Selected(path); List<string> oldNames = new List<string>(selected.Headers);
            Check(oldNames.Count == 5 && oldNames[0] == "ID" && oldNames[1] == "\t\u200B" && oldNames[2] == "Named" && oldNames[3] == "" && oldNames[4] == "", "real inspection imports physical five columns, including exact empty trailing placeholders");
            WorkbookIO io = new WorkbookIO(); SimpleHeaderEditPlan plan = io.PreviewSimpleHeaderEdit(selected, new List<string>(oldNames), insert, !insert, None);
            Unchanged(path, original, "preview"); Check(String.Equals(plan.SourceSha256, Hash(original.Bytes), StringComparison.OrdinalIgnoreCase), "preview SHA256 binds the complete source archive");
            Check(plan.FirstDeletedColumn == (insert ? 0 : 4) && plan.DeletedColumns == (insert ? 0 : 2), "only the explicit D/E trailing range is confirmed");
            SimpleHeaderEditOutcome outcome = io.EditSimpleHeaders(plan, None);
            Check(!String.IsNullOrEmpty(outcome.BackupPath) && File.Exists(outcome.BackupPath), "commit provides an existing backup");
            Check(Path.GetDirectoryName(Path.GetFullPath(outcome.BackupPath)) == Path.GetDirectoryName(Path.GetFullPath(path)) && Path.GetFullPath(outcome.BackupPath) != Path.GetFullPath(path), "backup is distinct and adjacent to the tested source");
            EqualBytes(File.ReadAllBytes(outcome.BackupPath), original.Bytes, "backup is the complete original ZIP archive"); Check(Hash(File.ReadAllBytes(outcome.BackupPath)) == Hash(original.Bytes), "backup SHA256 equals the readonly preview source");
            string[] entries = Entries(Path.GetDirectoryName(path)); Check(entries.Length == original.Entries.Length + 1, "successful publication leaves one backup and no staging artifacts");
            foreach (string entry in entries) Check(Array.IndexOf(original.Entries, entry) >= 0 || entry == Path.GetFullPath(outcome.BackupPath), "only the known backup may be added");
            Dictionary<string, byte[]> after = ReadParts(path); Check(before.Count == after.Count, "all package parts are retained");
            foreach (KeyValuePair<string, byte[]> part in before)
            {
                Check(after.ContainsKey(part.Key), "original package part is present " + part.Key);
                if (part.Key != Target && Array.IndexOf(changedParts, part.Key) < 0) EqualBytes(after[part.Key], part.Value, "unaffected relationship/style/property/other-sheet part is byte-identical " + part.Key);
            }
            EqualStrings(selected.Headers, oldNames, "confirmed commit never mutates imported selection headers");
            CheckBody(Document(before[Target]), Document(after[Target]), insert);
            return new Applied { BeforeParts = before, Parts = after };
        }
        private static void CheckBody(XmlDocument before, XmlDocument after, bool insert)
        {
            foreach (int oldRow in new[] { 1, 2, 3, 4, 8 })
            {
                if (!insert && oldRow == 3) continue;
                XmlElement expected = (XmlElement)Row(before, oldRow).CloneNode(true); int row = insert && oldRow >= 3 ? oldRow + 1 : oldRow;
                expected.SetAttribute("r", row.ToString(Inv));
                for (int i = expected.ChildNodes.Count - 1; i >= 0; i--)
                {
                    XmlElement cell = expected.ChildNodes[i] as XmlElement; if (cell == null || cell.LocalName != "c") continue;
                    if (!insert && Column(cell.GetAttribute("r")) > 3) expected.RemoveChild(cell);
                    else cell.SetAttribute("r", Regex.Replace(cell.GetAttribute("r"), "[0-9]+$", row.ToString(Inv)));
                }
                Check(Signature(expected) == Signature(Row(after, row)), "retained whole physical row preserves raw values/types/styles/formulas/cache " + oldRow.ToString(Inv));
            }
            Check(Raw(after, "A3") == "ID" && Raw(after, "B3") == "\t\u200B" && Raw(after, "C3") == "Named", "header writeback preserves raw names and interior invisible-only blank position");
            int first = insert ? 5 : 4; Check(Raw(after, "A" + first.ToString(Inv)) == Id && Cell(after, "A" + first.ToString(Inv)).GetAttribute("t") == "inlineStr", "long leading-zero identifier remains exact native text");
            Check(Raw(after, "C" + first.ToString(Inv)) == Note, "CR LF CRLF literal Excel escape actual control and invisible characters remain distinguishable");
            XmlElement metadata = after.DocumentElement; Check(metadata.GetAttribute("uid", Xr) == "{11111111-2222-3333-4444-555555555555}" && metadata.GetAttribute("Ignorable", Mc) == "x14ac xr x14", "worksheet metadata attributes survive");
            Check(Signature(Find(before, Main, "sheetFormatPr")) == Signature(Find(after, Main, "sheetFormatPr")), "known row sizing metadata is retained");
            if (!insert) foreach (XmlElement cell in Nodes(Find(after, Main, "sheetData"), Main, "c")) Check(Column(cell.GetAttribute("r")) <= 3, "no cell beyond the confirmed retained C column remains");
        }
        private static SimpleSheet Selected(string path)
        {
            WorkbookMetadata metadata = new WorkbookIO().InspectSimple(path, 3, 0, None);
            foreach (SheetMetadata sheet in metadata.Sheets) if (sheet.Name == "数据") return new SimpleSheet { FilePath = path, SheetName = sheet.Name, HeaderRow = 3, Headers = new List<string>(sheet.Headers) };
            throw new InvalidOperationException("Synthetic target sheet was not inspected");
        }
        private static void RejectSheets(string root, string label, string[] fragments)
        { for (int i = 0; i < fragments.Length; i++) { Dictionary<string, byte[]> parts = Fixture(); PutSheet(parts, fragments[i]); string path = FileFor(root, label + "-" + i.ToString(Inv)); Write(path, parts); RejectBoth(path, label + " " + i.ToString(Inv)); } }
        private static void RejectBoth(string path, string why)
        { Reject(path, false, why + " delete"); Reject(path, true, why + " insert"); }
        private static void Reject(string path, bool insert, string why)
        {
            Console.WriteLine("HeaderAlternateContentTests refusal variant: " + why); SimpleSheet selected = Selected(path);
            foreach (bool direct in new[] { false, true })
            {
                Snapshot original = Capture(path); Exception failure = null;
                try { WorkbookIO io = new WorkbookIO(); if (direct) io.EditSimpleHeaders(selected, new List<string>(selected.Headers), insert, !insert, None); else io.PreviewSimpleHeaderEdit(selected, new List<string>(selected.Headers), insert, !insert, None); }
                catch (Exception ex) { failure = ex; }
                Check(failure is NotSupportedException || failure is InvalidDataException, why + (direct ? " direct commit" : " preview") + " must explicitly reject unsupported OOXML, not fail through absent APIs or unrelated exceptions");
                Unchanged(path, original, why + (direct ? " direct commit" : " preview"));
            }
        }
        private sealed class Snapshot
        { internal byte[] Bytes; internal DateTime Time; internal string[] Entries; }
        private static Snapshot Capture(string path)
        { return new Snapshot { Bytes = File.ReadAllBytes(path), Time = File.GetLastWriteTimeUtc(path), Entries = Entries(Path.GetDirectoryName(path)) }; }
        private static void Unchanged(string path, Snapshot original, string why)
        { byte[] current = File.ReadAllBytes(path); EqualBytes(current, original.Bytes, why + " leaves every source byte unchanged"); Check(Hash(current) == Hash(original.Bytes) && File.GetLastWriteTimeUtc(path) == original.Time, why + " preserves source SHA and mtime"); EqualStrings(Entries(Path.GetDirectoryName(path)), original.Entries, why + " creates no backup/staging/directory"); }
        private static void NoStaleCount(XmlDocument doc, string ns, string why)
        { Check(Nodes(doc, ns, "dataValidation").Count == 0, why + " removes every fully deleted rule"); XmlElement container = Find(doc, ns, "dataValidations"); Check(container == null || container.GetAttribute("count") == "0", why + " removes the container or updates its count to zero"); }

        private static string AbsPath(bool fallback)
        { return "<mc:AlternateContent xmlns:mc=\"" + Mc + "\" xmlns:x15=\"" + X15 + "\" xmlns:x15ac=\"" + X15ac + "\"><mc:Choice Requires=\"x15\"><x15ac:absPath url=\"C:\\fixture-only\\中文 空格\\\"/></mc:Choice>" + (fallback ? "<mc:Fallback/>" : "") + "</mc:AlternateContent>"; }
        private static string Filter(string name, string localSheet, string value)
        { return "<definedNames><definedName name=\"" + name + "\" localSheetId=\"" + localSheet + "\" hidden=\"1\">" + Escape(value) + "</definedName></definedNames>"; }
        private static string Cf(string sqref, string type, string priority)
        { return "<conditionalFormatting sqref=\"" + sqref + "\"><cfRule type=\"" + type + "\" dxfId=\"0\" priority=\"" + priority + "\" stopIfTrue=\"1\"/></conditionalFormatting>"; }
        private static string Dv(string sqref, string literal)
        { return "<dataValidation type=\"list\" allowBlank=\"1\" showErrorMessage=\"1\" errorTitle=\"fixture\" sqref=\"" + sqref + "\"><formula1>" + Escape(literal) + "</formula1></dataValidation>"; }
        private static string XDv(string sqref, string literal)
        { return "<x14:dataValidation type=\"list\" allowBlank=\"1\"><x14:formula1><xm:f>" + Escape(literal) + "</xm:f></x14:formula1><xm:sqref>" + sqref + "</xm:sqref></x14:dataValidation>"; }
        private static string XDvs(string children, int count)
        { return "<extLst><ext uri=\"" + ValidationUri + "\"><x14:dataValidations xmlns:x14=\"" + X14 + "\" xmlns:xm=\"" + Xm + "\" count=\"" + count.ToString(Inv) + "\">" + children + "</x14:dataValidations></ext></extLst>"; }
        private static string Formula(string address, string formula, string attributes, string cache)
        { return "<c r=\"" + address + "\" s=\"2\"><f" + attributes + ">" + Escape(formula) + "</f><v>" + cache + "</v></c>"; }
        private static Dictionary<string, byte[]> FormulaFixture()
        { Dictionary<string, byte[]> parts = Fixture(); ReplaceCell(parts, Target, "B4", Formula("B4", "1+2", "", "3")); ReplaceCell(parts, Target, "D4", Formula("D4", "7-2", "", "5")); ReplaceCell(parts, Other, "A4", Formula("A4", "9+1", "", "10")); return parts; }
        private static void AddChain(Dictionary<string, byte[]> parts, string cells)
        { AddRelation(parts, "rCalc", Rel + "/calcChain", "calcChain.xml"); parts["xl/calcChain.xml"] = Bytes("<calcChain xmlns=\"" + Main + "\">" + cells + "</calcChain>"); OverridePart(parts, "/xl/calcChain.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"); }
        private static void PutSheet(Dictionary<string, byte[]> parts, string after)
        { string xml = Encoding.UTF8.GetString(parts[Target]); int extension = after.IndexOf("<extLst>", StringComparison.Ordinal); string ordinary = extension < 0 ? after : after.Substring(0, extension), tail = extension < 0 ? "" : after.Substring(extension); parts[Target] = Bytes(xml.Replace("<pageMargins ", ordinary + "<pageMargins ").Replace("</worksheet>", tail + "</worksheet>")); }
        private static void PutBook(Dictionary<string, byte[]> parts, string alternate, string after)
        { string xml = Encoding.UTF8.GetString(parts[Book]); Match pointer = Regex.Match(after, "<xr:revisionPtr[^>]*/>"); if (pointer.Success) { alternate += pointer.Value; after = after.Remove(pointer.Index, pointer.Length); } parts[Book] = Bytes(xml.Replace("<bookViews>", alternate + "<bookViews>").Replace("<calcPr ", after + "<calcPr ")); }
        private static void ReplaceCell(Dictionary<string, byte[]> parts, string part, string address, string replacement)
        { string xml = Encoding.UTF8.GetString(parts[part]); string pattern = "<c r=\"" + address + "\"[^>]*>.*?</c>"; Check(Regex.Matches(xml, pattern, RegexOptions.Singleline).Count == 1, "fixture replacement has exactly one physical target"); parts[part] = Bytes(Regex.Replace(xml, pattern, delegate(Match unused) { return replacement; }, RegexOptions.Singleline)); }
        private static void AddRelation(Dictionary<string, byte[]> parts, string id, string type, string target)
        { string name = "xl/_rels/workbook.xml.rels"; parts[name] = Bytes(Encoding.UTF8.GetString(parts[name]).Replace("</Relationships>", Relationship(id, type, target) + "</Relationships>")); }
        private static void OverridePart(Dictionary<string, byte[]> parts, string path, string type)
        { parts["[Content_Types].xml"] = Bytes(Encoding.UTF8.GetString(parts["[Content_Types].xml"]).Replace("</Types>", Override(path, type) + "</Types>")); }
        private static Dictionary<string, byte[]> Fixture()
        {
            Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            parts["[Content_Types].xml"] = Bytes("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                Override("/" + Book, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml") + Override("/" + Target, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") + Override("/" + Other, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml") +
                Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml") + Override("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml") + "</Types>");
            parts["_rels/.rels"] = Bytes(Relationships(Relationship("rBook", Rel + "/officeDocument", Book) + Relationship("rCustom", Rel + "/custom-properties", "docProps/custom.xml")));
            parts[Book] = Bytes("<workbook xmlns=\"" + Main + "\" xmlns:r=\"" + Rel + "\"><fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"28101\"/><workbookPr date1904=\"0\"/><bookViews><workbookView activeTab=\"0\"/></bookViews><sheets><sheet name=\"数据\" sheetId=\"1\" r:id=\"r1\"/><sheet name=\"未选择\" sheetId=\"2\" state=\"hidden\" r:id=\"r2\"/></sheets><calcPr calcId=\"191029\"/></workbook>");
            parts["xl/_rels/workbook.xml.rels"] = Bytes(Relationships(Relationship("r1", Rel + "/worksheet", "worksheets/sheet1.xml") + Relationship("r2", Rel + "/worksheet", "worksheets/sheet2.xml") + Relationship("rStyles", Rel + "/styles", "styles.xml")));
            string attrs = " xmlns:x14ac=\"" + X14ac + "\" xmlns:xr=\"" + Xr + "\" xmlns:mc=\"" + Mc + "\" xmlns:x14=\"" + X14 + "\" mc:Ignorable=\"x14ac xr x14\" xr:uid=\"{11111111-2222-3333-4444-555555555555}\"";
            parts[Target] = Bytes("<worksheet xmlns=\"" + Main + "\"" + attrs + "><dimension ref=\"A1:E8\"/><sheetViews><sheetView workbookViewId=\"0\" showGridLines=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\" x14ac:dyDescent=\"0.25\"/><cols><col min=\"1\" max=\"3\" width=\"24\" customWidth=\"1\"/><col min=\"4\" max=\"5\" width=\"12\" customWidth=\"1\"/></cols><sheetData>" +
                "<row r=\"1\">" + TextCell("A1", "合成说明\r\n不移动\r", 1) + "</row><row r=\"2\" s=\"1\" customFormat=\"1\"/>" +
                "<row r=\"3\">" + TextCell("A3", "ID", 1) + TextCell("B3", "\t\u200B", 0) + TextCell("C3", "Named", 1) + "</row>" +
                "<row r=\"4\" ht=\"22\" customHeight=\"1\" x14ac:dyDescent=\"0.25\">" + TextCell("A4", Id, 1) + "<c r=\"B4\" s=\"2\"><v>12300</v></c>" + TextCell("C4", Note, 0) + TextCell("D4", "explicit tail", 0) + "<c r=\"E4\" t=\"e\"><v>#N/A</v></c></row>" +
                "<row r=\"8\">" + TextCell("A8", "稀疏行 保留\u200B", 1) + "<c r=\"C8\" s=\"2\"/>" + TextCell("E8", "tail late", 0) + "</row></sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
            parts[Other] = Bytes("<worksheet xmlns=\"" + Main + "\"><dimension ref=\"A1:A4\"/><sheetData><row r=\"1\">" + TextCell("A1", "其他表\r\n原文", 1) + "</row><row r=\"3\">" + TextCell("A3", "OtherHeader", 0) + "</row><row r=\"4\">" + TextCell("A4", "其他业务不变", 1) + "</row></sheetData></worksheet>");
            parts["xl/styles.xml"] = Bytes("<styleSheet xmlns=\"" + Main + "\"><numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00E+00\"/></numFmts><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/><xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles><dxfs count=\"1\"><dxf><font><color rgb=\"FFFF0000\"/></font></dxf></dxfs></styleSheet>");
            parts["docProps/custom.xml"] = Bytes("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"合成属性\"><vt:lpwstr>保留原始部件&#13;\n</vt:lpwstr></property></Properties>");
            return parts;
        }
        private static string TextCell(string address, string text, int style)
        { return "<c r=\"" + address + "\" t=\"inlineStr\"" + (style == 0 ? "" : " s=\"" + style.ToString(Inv) + "\"") + "><is><t xml:space=\"preserve\">" + Escape(text) + "</t></is></c>"; }
        private static string Escape(string value)
        {
            value = Regex.Replace(value ?? "", "_x[0-9A-Fa-f]{4}_", delegate(Match m) { return "_x005F_" + m.Value.Substring(1); }); StringBuilder result = new StringBuilder();
            foreach (char c in value) { if (c < 32 && c != '\t' && c != '\n' && c != '\r') result.Append("_x").Append(((int)c).ToString("X4", Inv)).Append("_"); else if (c == '&') result.Append("&amp;"); else if (c == '<') result.Append("&lt;"); else if (c == '>') result.Append("&gt;"); else if (c == '"') result.Append("&quot;"); else if (c == '\r') result.Append("&#13;"); else if (c == '\t') result.Append("&#9;"); else result.Append(c); } return result.ToString();
        }
        private static string Override(string name, string type) { return "<Override PartName=\"" + name + "\" ContentType=\"" + type + "\"/>"; }
        private static string Relationship(string id, string type, string target) { return "<Relationship Id=\"" + id + "\" Type=\"" + type + "\" Target=\"" + target + "\"/>"; }
        private static string Relationships(string children) { return "<Relationships xmlns=\"" + PackageRel + "\">" + children + "</Relationships>"; }
        private static byte[] Bytes(string text) { return new UTF8Encoding(false).GetBytes(text); }
        private static void Write(string path, Dictionary<string, byte[]> parts)
        {
            string[] names = new string[parts.Count]; parts.Keys.CopyTo(names, 0); Array.Sort(names, StringComparer.Ordinal);
            using (FileStream output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) using (ZipArchive zip = new ZipArchive(output, ZipArchiveMode.Create))
                foreach (string name in names) { ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.NoCompression); entry.LastWriteTime = new DateTimeOffset(2020, 1, 2, 3, 4, 6, TimeSpan.Zero); using (Stream stream = entry.Open()) stream.Write(parts[name], 0, parts[name].Length); }
        }
        private static Dictionary<string, byte[]> ReadParts(string path)
        { Dictionary<string, byte[]> parts = new Dictionary<string, byte[]>(StringComparer.Ordinal); using (FileStream stream = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read)) foreach (ZipArchiveEntry entry in zip.Entries) using (Stream input = entry.Open()) using (MemoryStream bytes = new MemoryStream()) { input.CopyTo(bytes); parts.Add(entry.FullName, bytes.ToArray()); } return parts; }
        private static XmlDocument Document(byte[] bytes)
        { XmlDocument doc = new XmlDocument(); doc.XmlResolver = null; using (MemoryStream stream = new MemoryStream(bytes)) using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) doc.Load(reader); return doc; }
        private static XmlNodeList Nodes(XmlNode node, string ns, string local)
        { return node.SelectNodes(".//*[namespace-uri()='" + ns + "' and local-name()='" + local + "']"); }
        private static XmlElement Find(XmlNode node, string ns, string local)
        { if (node == null) return null; return (XmlElement)node.SelectSingleNode(".//*[namespace-uri()='" + ns + "' and local-name()='" + local + "']"); }
        private static XmlElement Find(Dictionary<string, byte[]> parts, string part, string ns, string local) { return Find(Document(parts[part]), ns, local); }
        private static XmlElement Row(XmlDocument doc, int row) { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData' and namespace-uri()='" + Main + "']/*[local-name()='row' and @r='" + row.ToString(Inv) + "']"); }
        private static XmlElement Cell(XmlDocument doc, string address) { return (XmlElement)doc.SelectSingleNode("//*[local-name()='sheetData' and namespace-uri()='" + Main + "']/*[local-name()='row']/*[local-name()='c' and @r='" + address + "']"); }
        private static int Column(string address) { int column = 0; foreach (char c in address) { if (c < 'A' || c > 'Z') break; column = column * 26 + c - 'A' + 1; } return column; }
        private static string Raw(XmlDocument doc, string address)
        {
            XmlElement cell = Cell(doc, address); if (cell == null) return ""; if (cell.GetAttribute("t") != "inlineStr") { XmlElement value = Find(cell, Main, "v"); return value == null ? "" : value.InnerText; }
            StringBuilder text = new StringBuilder(); foreach (XmlNode item in Nodes(cell, Main, "t")) text.Append(item.InnerText);
            return Regex.Replace(text.ToString(), "_x([0-9A-Fa-f]{4})_", delegate(Match m) { return ((char)Int32.Parse(m.Groups[1].Value, NumberStyles.HexNumber, Inv)).ToString(); });
        }
        private static string Signature(XmlNode node)
        {
            if (node == null) return "<missing>"; if (node is XmlText || node is XmlCDataSection || node is XmlSignificantWhitespace) return "T:" + node.Value; if (!(node is XmlElement)) return "";
            StringBuilder text = new StringBuilder(); text.Append("<").Append(node.NamespaceURI).Append(":").Append(node.LocalName); List<string> attributes = new List<string>();
            foreach (XmlAttribute attr in node.Attributes) if (attr.NamespaceURI != "http://www.w3.org/2000/xmlns/" && attr.Name != "xmlns") attributes.Add(attr.NamespaceURI + ":" + attr.LocalName + "=" + attr.Value);
            attributes.Sort(StringComparer.Ordinal); foreach (string attr in attributes) text.Append("|").Append(attr); text.Append(">"); foreach (XmlNode child in node.ChildNodes) text.Append(Signature(child)); return text.Append("</>").ToString();
        }
        private static string Hash(byte[] bytes) { using (SHA256 sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", ""); }
        private static string[] Entries(string dir) { string[] entries = Directory.GetFileSystemEntries(dir, "*", SearchOption.AllDirectories); Array.Sort(entries, StringComparer.Ordinal); return entries; }
        private static void EqualStrings(IList<string> actual, IList<string> expected, string why) { Check(actual.Count == expected.Count, why + " count"); for (int i = 0; i < expected.Count; i++) Check(String.Equals(actual[i], expected[i], StringComparison.Ordinal), why + " index " + i.ToString(Inv)); }
        private static void EqualBytes(byte[] actual, byte[] expected, string why)
        { Check(actual.Length == expected.Length, why + " length"); for (int i = 0; i < expected.Length; i++) if (actual[i] != expected[i]) throw new InvalidOperationException("HeaderAlternateContentTests: " + why + " byte " + i.ToString(Inv)); assertions++; }
    }
}

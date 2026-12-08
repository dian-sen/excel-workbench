using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>Independent real-XLSX acceptance tests for the two simple workflows. RunScale is opt-in.</summary>
    public static class SimpleWorkflowTests
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly string[] Formats = { "", "0.00E+00", "yyyy-mm-dd", "0.000000000000000", "#,##0.00", "000000", "yyyy-mm-dd hh:mm:ss", "hh:mm:ss", "[h]:mm:ss", "0.00;yyyy-mm-dd", "MMM h:mm", "mm", "[m]", "[mm]", "[s]", "mm:[ss]", "yyyy-mm-dd [h]", "yyyy-mm-dd [m]" };
        private static int checks;

        private sealed class Value
        {
            public string Kind = "Text", Raw = "", Formula;
            public int Style;
            public bool Cache = true, Date1904;
        }
        private sealed class Sheet
        {
            public string Name;
            public string[] Headers;
            public int HeaderRow = 1, RowCount, BodyColumns, TrailingBlankRow, StyledHeaderColumn;
            public Func<int, int, Value> Get;
        }
        private sealed class InlineProgress : IProgress<WorkProgress>
        {
            private readonly Action<WorkProgress> action;
            public InlineProgress(Action<WorkProgress> callback) { action = callback; }
            public void Report(WorkProgress progress) { action(progress); }
        }
        private static Value T(string raw) { return new Value { Raw = raw ?? "" }; }
        private static Value N(string raw, int style) { return new Value { Kind = "Number", Raw = raw, Style = style }; }
        private static Value D(string raw) { return new Value { Kind = "Date", Raw = raw }; }
        private static Value B(bool value) { return new Value { Kind = "Boolean", Raw = value ? "TRUE" : "FALSE" }; }
        private static Value E(string raw) { return new Value { Kind = "Error", Raw = raw }; }
        private static Value F(string kind, string cache, string formula, bool hasCache)
        { return new Value { Kind = kind, Raw = cache ?? "", Formula = formula, Cache = hasCache }; }
        private static Value[] Texts(params string[] values)
        { Value[] row = new Value[values.Length]; for (int i = 0; i < row.Length; i++) row[i] = T(values[i]); return row; }
        private static Sheet Matrix(string name, string[] headers, params Value[][] rows)
        {
            return new Sheet { Name = name, Headers = headers, RowCount = rows.Length, BodyColumns = headers.Length,
                Get = delegate(int row, int column) { return rows[row] == null || column >= rows[row].Length ? null : rows[row][column]; } };
        }
        private static void Check(bool condition, string reason)
        { checks++; if (!condition) throw new InvalidOperationException("SimpleWorkflowTests: " + reason); }
        private static string NewRoot(string suffix)
        {
            string root = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-SimpleTests-" + suffix + "-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root); return root;
        }
        private static void RemoveRoot(string root)
        {
            // Only remove the unique directory this test invocation created.
            if (Directory.Exists(root)) Directory.Delete(root, true);
        }
        private static void Case(string name, Action action, List<string> failures)
        {
            try { action(); Console.WriteLine("SimpleWorkflowTests " + name + " PASS"); }
            catch (Exception ex) { failures.Add(name + ": " + ex.ToString()); Console.WriteLine("SimpleWorkflowTests " + name + " FAIL: " + ex.Message); }
        }

        /// <summary>Small tests only. This method never calls legacy modes or the scale workload.</summary>
        public static void Run()
        {
            checks = 0;
            string root = NewRoot("small");
            List<string> failures = new List<string>();
            try
            {
                Case("lookup-original-columns-selected-reference-no-cartesian", delegate { LookupShape(root); }, failures);
                Case("same-workbook-and-same-sheet", delegate { SameWorkbook(root); }, failures);
                Case("exact-identifiers-and-numeric-risk", delegate { Identifiers(root); }, failures);
                Case("decimal-canonical-and-exact-text-precision", delegate { DecimalLookup(root); }, failures);
                Case("risky-reference-is-conservative", delegate { RiskyReference(root); }, failures);
                Case("cleanup-opt-in-no-interior-overclean", delegate { Cleaning(root); }, failures);
                Case("append-order-headers-duplicates-internal-blanks", delegate { AppendOrder(root); }, failures);
                Case("schema-mismatch-is-atomic", delegate { HeaderFailures(root); }, failures);
                Case("input-output-path-protection", delegate { PathProtection(root); }, failures);
                Case("cancellation-preserves-existing-output", delegate { Cancellation(root); }, failures);
                Case("physical-rows-and-late-extra-column", delegate { PhysicalBounds(root); }, failures);
                Case("typed-cells-dates-precision-text-injection", delegate { TypedCells(root); }, failures);
                Case("date-format-and-iso-fail-closed", delegate { DateSafety(root); }, failures);
                Case("formula-cache-only-and-missing-cache-aborts", delegate { Formulas(root); }, failures);
                Case("preview-bound-and-256-input-columns", delegate { PreviewAndColumnLimit(root); }, failures);
                if (failures.Count > 0) throw new InvalidOperationException("SimpleWorkflowTests failures (" + failures.Count + "):\n" + String.Join("\n\n", failures.ToArray()));
                Console.WriteLine("SimpleWorkflowTests PASS assertions=" + checks.ToString(Invariant) + " (independent OOXML fixtures and complete result reload)");
            }
            finally { RemoveRoot(root); }
        }

        private static SimpleSheet Select(string path, Sheet sheet)
        { return new SimpleSheet { FilePath = path, SheetName = sheet.Name, HeaderRow = sheet.HeaderRow, Headers = new List<string>(sheet.Headers) }; }
        private static SimpleRequest Lookup(string root, string name, string referencePath, Sheet reference, int referenceColumn, string targetPath, Sheet target, int targetColumn)
        {
            return new SimpleRequest { Mode = SimpleMode.Lookup, Reference = Select(referencePath, reference), Target = Select(targetPath, target),
                ReferenceColumn = referenceColumn, TargetColumn = targetColumn, TempDirectory = root, OutputPath = Path.Combine(root, name + ".xlsx") };
        }
        private static SimpleRequest Append(string root, string name, params SimpleSheet[] sheets)
        { SimpleRequest r = new SimpleRequest { Mode = SimpleMode.Append, TempDirectory = root, OutputPath = Path.Combine(root, name + ".xlsx") }; r.Sheets.AddRange(sheets); return r; }
        private static SimpleOutcome Execute(SimpleRequest request)
        {
            SimpleOutcome result = new SimpleWorkflow().Run(request, null, CancellationToken.None);
            Check(File.Exists(request.OutputPath), "Run must finish export before returning");
            Check(result.OutputPath == Path.GetFullPath(request.OutputPath), "outcome output path");
            Check(result.ElapsedSeconds >= 0 && !String.IsNullOrEmpty(result.Summary), "outcome timing and summary");
            return result;
        }
        private static string[] WithStatus(string[] headers, string name)
        { string[] result = new string[headers.Length + 1]; Array.Copy(headers, result, headers.Length); result[headers.Length] = name; return result; }
        private static void VerifyLookup(SimpleRequest request, Sheet target, string[] statuses, string statusHeader)
        {
            SimpleOutcome result = Execute(request);
            Check(result.Rows == statuses.Length, "one result per target physical row, no Cartesian expansion");
            long duplicate = 0, unique = 0, empty = 0, review = 0;
            foreach (string status in statuses) { if (status == "重复") duplicate++; else if (status == "未重复") unique++; else if (status == "空白") empty++; else if (status == "需核对") review++; }
            Check(result.DuplicateRows == duplicate && result.UniqueRows == unique && result.EmptyRows == empty && result.ReviewRows == review, "lookup status totals");
            string[] headers = WithStatus(target.Headers, statusHeader);
            EqualHeaders(result.Headers, headers, "outcome headers");
            Verify(request.OutputPath, headers, statuses.Length, delegate(int r, int c) { return c < target.Headers.Length ? target.Get(r, c) : T(statuses[r]); });
            Check(result.Preview.Count == Math.Min(100, statuses.Length), "bounded preview count");
            for (int i = 0; i < result.Preview.Count; i++)
            { Check(result.Preview[i].Length == headers.Length, "preview complete width"); Check(result.Preview[i][headers.Length - 1] == statuses[i], "preview status in target order"); }
        }
        private static void LookupShape(string root)
        {
            Sheet reference = Matrix("Reference", new[] { "Unselected", "Selected" }, Texts("Z", "K1"), Texts("ignored", "K1"), Texts("also ignored", "K2"));
            Sheet target = Matrix("Target", new[] { " Name ", "", "dup", "dup", "TargetKey", "查重结果", "查重结果(2)" },
                Texts("row0", "blank-header-value", "left0", "right0", "K1", "old0", "old20"),
                Texts("row1", "", "left1", "right1", "K1", "old1", "old21"),
                Texts("row2", "keep", "left2", "right2", "K2", "old2", "old22"),
                Texts("row3", "keep", "left3", "right3", "Z", "old3", "old23"));
            target.HeaderRow = 2; target.StyledHeaderColumn = 12; target.TrailingBlankRow = 60;
            string a = Path.Combine(root, "shape-A.xlsx"), b = Path.Combine(root, "shape-B.xlsx");
            WriteBook(a, false, reference); WriteBook(b, false, target);
            byte[] beforeA = File.ReadAllBytes(a), beforeB = File.ReadAllBytes(b);
            WorkbookMetadata inspected = new WorkbookIO().InspectSimple(b, target.HeaderRow, 1, CancellationToken.None);
            EqualHeaders(inspected.Sheets[0].Headers, target.Headers, "exact inspected blanks and duplicate headers; styled tail excluded");
            VerifyLookup(Lookup(root, "shape-result", a, reference, 1, b, target, 4), target, new[] { "重复", "重复", "重复", "未重复" }, "查重结果(3)");
            EqualBytes(File.ReadAllBytes(a), beforeA, "reference remains unchanged"); EqualBytes(File.ReadAllBytes(b), beforeB, "target remains unchanged");
        }
        private static void SameWorkbook(string root)
        {
            Sheet a = Matrix("List", new[] { "Key" }, Texts("A"), Texts("B"), Texts("A"));
            Sheet b = Matrix("Rows", new[] { "Payload", "Other", "Key" }, Texts("first", "keep", "B"), Texts("second", "keep", "missing"));
            string path = Path.Combine(root, "same-book.xlsx"); WriteBook(path, false, a, b);
            VerifyLookup(Lookup(root, "same-book-result", path, a, 0, path, b, 2), b, new[] { "重复", "未重复" }, "查重结果");
            Sheet both = Matrix("Both", new[] { "A", "B", "Payload" }, Texts("A", "B", "one"), Texts("B", "A", "two"), Texts("unused", "missing", "three"), Texts("C", "C", "four"));
            string bothPath = Path.Combine(root, "same-sheet.xlsx"); WriteBook(bothPath, false, both);
            SimpleRequest request = Lookup(root, "same-sheet-result", bothPath, both, 0, bothPath, both, 1);
            request.Reference = request.Target; // Even aliasing the selected descriptor must not prohibit two chosen columns.
            VerifyLookup(request, both, new[] { "重复", "重复", "未重复", "重复" }, "查重结果");
        }
        private static void Identifiers(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("123456789012345678"), Texts("123"), Texts("123456789012345"), Texts("1.5"));
            Sheet b = Matrix("B", new[] { "Key", "Payload" },
                Texts("123456789012345678", "text18 exact"), Texts("123456789012345679", "text18 last digit differs"), Texts("00123", "leading zeros remain"),
                new[] { N("123", 1), T("numeric scientific display") }, Texts("123", "text123"), Texts("1.23E+02", "scientific literal"),
                new[] { N("123456789012345678", 0), T("long numeric risk") }, new[] { N("123456789012345", 1), T("safe15") },
                new[] { N("0.5", 0), T("ordinary decimal unmatched") }, new[] { N("1.5", 0), T("ordinary decimal matches text") },
                new[] { N("1.234567890123456", 0), T("sixteen significant decimal risk") }, Texts("", "blank key with nonempty payload"));
            string ap = Path.Combine(root, "identifiers-A.xlsx"), bp = Path.Combine(root, "identifiers-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            VerifyLookup(Lookup(root, "identifiers-result", ap, a, 0, bp, b, 0), b,
                new[] { "重复", "未重复", "未重复", "重复", "重复", "未重复", "需核对", "重复", "未重复", "重复", "需核对", "空白" }, "查重结果");
        }
        private static void DecimalLookup(string root)
        {
            // The oracle states the user contract directly: canonicalize NUMBERS only; never parse literal text.
            Sheet reference = Matrix("DecimalReference", new[] { "Key" }, new[] { N("1.50", 3) }, Texts("0.123456789012345"), Texts("1.23456789012345"));
            Sheet target = Matrix("DecimalTarget", new[] { "Key", "Payload" },
                new[] { N("1.5", 0), T("numeric decimal") }, new[] { N("1.50", 4), T("numeric decimal trailing zero") },
                new[] { N("15E-1", 1), T("scientific numeric representation") }, Texts("1.5", "text canonical exact"),
                Texts("1.50", "text trailing zero stays literal"), Texts("1.5E+0", "scientific text stays literal"), Texts("01.5", "text leading zero stays literal"),
                new[] { N("0.123456789012345", 3), T("fifteen significant fractional digits") },
                new[] { N("1.23456789012345", 3), T("fifteen significant digits including integer digit") },
                new[] { N("1.234567890123456", 3), T("sixteen significant digits must review") },
                new[] { N("1000000000000000", 0), T("sixteen integer digits even with trailing zeros must review") },
                new[] { N("0.5", 0), T("safe decimal absent from reference") });
            string referencePath = Path.Combine(root, "decimal-reference.xlsx"), targetPath = Path.Combine(root, "decimal-target.xlsx");
            WriteBook(referencePath, false, reference); WriteBook(targetPath, false, target);
            VerifyLookup(Lookup(root, "decimal-result", referencePath, reference, 0, targetPath, target, 0), target,
                new[] { "重复", "重复", "重复", "重复", "未重复", "未重复", "未重复", "重复", "重复", "需核对", "需核对", "未重复" }, "查重结果");
        }
        private static void RiskyReference(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, new[] { N("123456789012345678", 0) }, Texts("safe"));
            Sheet b = Matrix("B", new[] { "Key", "Payload" }, Texts("safe", "trusted hit"), Texts("123456789012345678", "untrusted A cannot prove equal"), Texts("unknown", "untrusted A cannot prove absent"), Texts("", "empty"), new[] { N("123456789012345678", 0), T("risky target") });
            string ap = Path.Combine(root, "risky-A.xlsx"), bp = Path.Combine(root, "risky-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            SimpleRequest request = Lookup(root, "risky-result", ap, a, 0, bp, b, 0);
            VerifyLookup(request, b, new[] { "重复", "需核对", "需核对", "空白", "需核对" }, "查重结果");
        }
        private static void Cleaning(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("AB"), Texts("A B"), Texts("A\r\nB"), Texts("Case"));
            Sheet b = Matrix("B", new[] { "Key", "Payload" }, Texts(" AB ", "0"), Texts("A  B", "1"), Texts("A\tB", "2"), Texts("A\r\nB", "3"),
                Texts("\u200BAB", "4"), Texts("\uFEFFAB", "5"), Texts("ＡＢ", "6"), Texts("Case", "7"), Texts("case", "8"), Texts("\u00A0AB\u3000", "9"), Texts("A\rB", "10"), Texts("AB\u200C", "11"));
            string ap = Path.Combine(root, "clean-A.xlsx"), bp = Path.Combine(root, "clean-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            string[] defaults = { "重复", "未重复", "未重复", "重复", "未重复", "未重复", "未重复", "重复", "重复", "重复", "未重复", "未重复" };
            VerifyLookup(Lookup(root, "clean-default", ap, a, 0, bp, b, 0), b, defaults, "查重结果");
            SimpleRequest invisible = Lookup(root, "clean-invisible", ap, a, 0, bp, b, 0); invisible.RemoveInvisible = true;
            string[] remove = (string[])defaults.Clone(); remove[4] = remove[5] = "重复"; VerifyLookup(invisible, b, remove, "查重结果");
            SimpleRequest inner = Lookup(root, "clean-inner", ap, a, 0, bp, b, 0); inner.IgnoreInnerWhitespace = true;
            string[] compact = (string[])defaults.Clone(); compact[1] = compact[2] = compact[10] = "重复"; VerifyLookup(inner, b, compact, "查重结果");
            SimpleRequest strict = Lookup(root, "clean-strict", ap, a, 0, bp, b, 0); strict.TrimEdges = false; strict.IgnoreCase = false;
            string[] exact = (string[])defaults.Clone(); exact[0] = exact[8] = exact[9] = "未重复"; VerifyLookup(strict, b, exact, "查重结果");
        }
        private static void AppendOrder(string root)
        {
            string[] headers = { "ID", "", "dup", "dup", "Last " };
            Sheet first = Matrix("First", headers, Texts("same", "", "x", "y", "one"), Texts("same", "", "x", "y", "one"));
            Sheet second = Matrix("Second", headers, Texts("second0", "keep", "2x", "2y", "two"), null, Texts("second2", "keep", "2x2", "2y2", "two2"));
            second.HeaderRow = 3; second.TrailingBlankRow = 90;
            Sheet third = Matrix("Third", headers, Texts("third", "keep", "3x", "3y", "three"));
            string one = Path.Combine(root, "append-one.xlsx"), two = Path.Combine(root, "append-two.xlsx"); WriteBook(one, false, first, second); WriteBook(two, false, third);
            SimpleRequest request = Append(root, "append-result", Select(two, third), Select(one, second), Select(one, first));
            byte[] beforeOne = File.ReadAllBytes(one), beforeTwo = File.ReadAllBytes(two);
            string[] expectedHeaders = { "ID", "", "dup", "dup", "Last" };
            SimpleOutcome result = Execute(request); Check(result.Rows == 6, "append counts internal blank rows but not trailing formatted area"); EqualHeaders(result.Headers, expectedHeaders, "append cleans headers and adds no status columns");
            Verify(request.OutputPath, expectedHeaders, 6, delegate(int r, int c) { if (r == 0) return third.Get(0, c); if (r <= 3) return second.Get(r - 1, c); return first.Get(r - 4, c); });
            EqualBytes(File.ReadAllBytes(one), beforeOne, "merge header cleaning never modifies first source");
            EqualBytes(File.ReadAllBytes(two), beforeTwo, "merge header cleaning never modifies second source");
            Check(result.DuplicateRows == 0 && result.ReviewRows == 0, "append does not classify or deduplicate rows");
        }

        private static void SeedOld(string path)
        { WriteBook(path, false, Matrix("Previous", new[] { "Old" }, Texts("DO NOT REPLACE ON FAILURE"))); }
        private static Exception MustFail(Action action, string reason)
        {
            try { action(); }
            catch (Exception ex) { Check(!(ex is OperationCanceledException), reason + " must report validation error, not cancellation"); Check(!String.IsNullOrWhiteSpace(ex.Message), reason + " has actionable message"); return ex; }
            throw new InvalidOperationException("SimpleWorkflowTests: expected failure: " + reason);
        }
        private static Exception FailPreserving(SimpleRequest request, string reason)
        {
            SeedOld(request.OutputPath); byte[] before = File.ReadAllBytes(request.OutputPath);
            Exception ex = MustFail(delegate { new SimpleWorkflow().Run(request, null, CancellationToken.None); }, reason);
            EqualBytes(File.ReadAllBytes(request.OutputPath), before, reason + " preserves old output byte for byte");
            Check(Directory.GetDirectories(request.TempDirectory, "ExcelWorkbench-simple-*").Length == 0, reason + " cleans work directory");
            return ex;
        }
        private static void HeaderFailures(string root)
        {
            Sheet good = Matrix("Good", new[] { "ID", "Name", "Last" }, Texts("1", "one", "last"));
            string goodPath = Path.Combine(root, "schema-good.xlsx"); WriteBook(goodPath, false, good);
            string[][] schemas = { new[] { "ID", "Name" }, new[] { "Name", "ID", "Last" }, new[] { "ID", "Other", "Last" }, new[] { "ID", "Name!", "Last" }, new[] { "id", "Name", "Last" } };
            for (int i = 0; i < schemas.Length; i++)
            {
                Sheet bad = Matrix("Mismatch", schemas[i], Texts("2", "two", "tail")); string badPath = Path.Combine(root, "schema-bad-" + i.ToString(Invariant) + ".xlsx"); WriteBook(badPath, false, bad);
                SimpleRequest request = Append(root, "schema-abort-" + i.ToString(Invariant), Select(goodPath, good), Select(badPath, bad));
                Exception ex = FailPreserving(request, "append header mismatch " + i.ToString(Invariant));
                Check(ex.Message.Contains(Path.GetFileName(badPath)) && ex.Message.Contains(bad.Name) && ex.Message.Contains("列"), "schema abort identifies file/sheet/column");
                Check(ex.Message.Contains("表头") || ex.Message.Contains("列数"), "schema abort explains header mismatch");
            }
            Sheet stale = Matrix("Actual", new[] { "ID", "Name", "Last" }, Texts("1", "a", "z")); string stalePath = Path.Combine(root, "stale-selection.xlsx"); WriteBook(stalePath, false, stale);
            SimpleSheet selection = Select(stalePath, stale); selection.Headers[1] = "PreviouslySelectedName";
            Exception changed = FailPreserving(Append(root, "stale-result", selection), "selected headers changed on disk");
            Check(changed.Message.Contains("表头"), "revalidate exact selected headers at execution time");
        }
        private static void PathProtection(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("x")), b = Matrix("B", new[] { "Key" }, Texts("x"));
            string ap = Path.Combine(root, "path-A.xlsx"), bp = Path.Combine(root, "path-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            foreach (string protectedPath in new[] { ap, bp })
            {
                byte[] before = File.ReadAllBytes(protectedPath); SimpleRequest request = Lookup(root, "unused", ap, a, 0, bp, b, 0);
                request.OutputPath = Path.Combine(root, ".", Path.GetFileName(protectedPath));
                Exception ex = MustFail(delegate { new SimpleWorkflow().Run(request, null, CancellationToken.None); }, "lookup cannot overwrite input");
                Check(ex.Message.Contains("源文件") || ex.Message.Contains("覆盖"), "path protection message"); EqualBytes(File.ReadAllBytes(protectedPath), before, "lookup input path intact");
            }
            byte[] appendBefore = File.ReadAllBytes(ap); SimpleRequest append = Append(root, "unused", Select(ap, a), Select(bp, b)); append.OutputPath = ap;
            MustFail(delegate { new SimpleWorkflow().Run(append, null, CancellationToken.None); }, "append cannot overwrite any selected input"); EqualBytes(File.ReadAllBytes(ap), appendBefore, "append input path intact");
        }
        private static void ExpectCancelled(SimpleRequest request, CancellationTokenSource source, IProgress<WorkProgress> progress, string reason)
        {
            SeedOld(request.OutputPath); byte[] before = File.ReadAllBytes(request.OutputPath); bool cancelled = false;
            try { new SimpleWorkflow().Run(request, progress, source.Token); }
            catch (OperationCanceledException) { cancelled = true; }
            Check(cancelled, reason + " must propagate OperationCanceledException"); EqualBytes(File.ReadAllBytes(request.OutputPath), before, reason + " preserves old output");
            Check(Directory.GetDirectories(request.TempDirectory, "ExcelWorkbench-simple-*").Length == 0, reason + " cleans temporary data");
            Check(Directory.GetFiles(request.TempDirectory, ".*.tmp.xlsx").Length == 0, reason + " cleans uncommitted export files");
        }
        private static void Cancellation(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("x")), b = Matrix("B", new[] { "Key", "Value" }, Texts("x", "first"), Texts("y", "second"));
            string ap = Path.Combine(root, "cancel-A.xlsx"), bp = Path.Combine(root, "cancel-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            using (CancellationTokenSource start = new CancellationTokenSource())
            { start.Cancel(); ExpectCancelled(Lookup(root, "cancel-start", ap, a, 0, bp, b, 0), start, null, "pre-cancelled request"); }
            foreach (string stage in new[] { "查重", "导出", "核对结果" })
            {
                using (CancellationTokenSource source = new CancellationTokenSource())
                {
                    bool observed = false; string wanted = stage;
                    InlineProgress progress = new InlineProgress(delegate(WorkProgress value) { if (value.Stage == wanted) { observed = true; source.Cancel(); } });
                    ExpectCancelled(Lookup(root, "cancel-" + stage, ap, a, 0, bp, b, 0), source, progress, "cancellation at " + stage);
                    Check(observed, "requested cancellation stage actually reached: " + stage);
                }
            }
            using (CancellationTokenSource source = new CancellationTokenSource())
            {
                InlineProgress progress = new InlineProgress(delegate(WorkProgress value) { if (value.Stage == "追加") source.Cancel(); });
                ExpectCancelled(Append(root, "cancel-append", Select(bp, b)), source, progress, "append cancellation");
            }
        }
        private static void PhysicalBounds(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("x")); string ap = Path.Combine(root, "bounds-A.xlsx"); WriteBook(ap, false, a);
            Sheet sparse = Matrix("Sparse", new[] { "Key", "Data" }, Texts("x", "first"), null, null, Texts("z", "last"), Texts("w", "after-gap"));
            sparse.HeaderRow = 3; sparse.TrailingBlankRow = 700; string sparsePath = Path.Combine(root, "sparse.xlsx"); WriteBook(sparsePath, false, sparse);
            SimpleSheet selected = Select(sparsePath, sparse);
            WorkbookMetadata sparseMeta = new WorkbookIO().InspectSimple(sparsePath, sparse.HeaderRow, 5, CancellationToken.None);
            List<List<CellData>> preview = sparseMeta.Sheets[0].Preview;
            Check(preview.Count == 5, "sparse preview includes exactly five physical rows, not styled trailing row 700");
            Check(preview[0][0].Raw == "x" && preview[3][0].Raw == "z" && preview[4][0].Raw == "w", "sparse preview keeps real row 4/7/8 values at their physical indexes");
            Check(String.IsNullOrEmpty(preview[1][0].Raw) && String.IsNullOrEmpty(preview[2][0].Raw), "sparse preview fills internal physical rows 5/6 with blanks");
            List<SourceRow> raw = new List<SourceRow>(new WorkbookIO().ReadSimple(selected, root, 5, CancellationToken.None));
            Check(raw.Count == 3 && raw[0].RowNumber == 4 && raw[1].RowNumber == 7 && raw[2].RowNumber == 8, "simple reader emits real rows at original physical coordinates");
            Check(raw[0].Cells.Count == 2 && raw[1].Cells.Count == 2 && raw[2].Cells.Count == 2, "simple reader full selected width");
            SimpleRequest ok = Lookup(root, "sparse-result", ap, a, 0, sparsePath, sparse, 0); ok.MaxRows = 5;
            VerifyLookup(ok, sparse, new[] { "重复", "空白", "空白", "未重复", "未重复" }, "查重结果");
            SimpleRequest limited = Lookup(root, "sparse-limit", ap, a, 0, sparsePath, sparse, 0); limited.MaxRows = 4;
            FailPreserving(limited, "physical row limit counts internal blank rows");
            Sheet late = new Sheet { Name = "LateExtra", Headers = new[] { "Key", "Payload" }, BodyColumns = 3, RowCount = 106,
                Get = delegate(int r, int c) { if (c == 2) return r == 105 ? T("MUST NOT DROP") : null; return T(c == 0 ? "x" : "row" + r.ToString(Invariant)); } };
            string latePath = Path.Combine(root, "late-extra.xlsx"); WriteBook(latePath, false, late);
            WorkbookMetadata inspected = new WorkbookIO().InspectSimple(latePath, 1, 1, CancellationToken.None);
            Check(inspected.Sheets[0].Headers.Count == 3 && inspected.Sheets[0].Headers[2] == "" && inspected.Sheets[0].Preview[0].Count == 3, "full inspection discovers late data width and pads only empty physical header positions");
            Check(inspected.Warnings.Count > 0, "late headerless data columns are disclosed during import");
            Exception extra = FailPreserving(Lookup(root, "late-extra-result", ap, a, 0, latePath, late, 0), "manually stale narrow selection still rejects late data instead of dropping it");
            Check(extra.Message.Contains("列") || extra.Message.Contains("表头"), "extra column abort explains width instead of truncating");
            Sheet three = Matrix("Three", new[] { "Key" }, Texts("1"), null, Texts("3")); string threePath = Path.Combine(root, "three.xlsx"); WriteBook(threePath, false, three);
            SimpleRequest total = Append(root, "append-total-limit", Select(ap, a), Select(threePath, three)); total.MaxRows = 3;
            FailPreserving(total, "append physical total exceeds configured maximum");
            SimpleRequest referenceLimit = Lookup(root, "reference-limit", threePath, three, 0, ap, a, 0); referenceLimit.MaxRows = 2;
            FailPreserving(referenceLimit, "reference physical row limit");
        }
        private static void TypedCells(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("x")); string ap = Path.Combine(root, "types-A.xlsx"); WriteBook(ap, false, a);
            Sheet b = Matrix("Typed", new[] { "Key", "Text18", "LeadingZero", "Scientific", "Precise", "Amount", "1900Date", "IsoDate", "Bool", "Error", "TextFormula" },
                new[] { T("x"), T("123456789012345678"), T("000123"), N("123456789012345", 1), N("0.123456789012345", 3), N("1234.5", 4), N("60", 2), D("2020-02-29T12:30:00"), B(true), E("#DIV/0!"), T("=SUM(1,2)") },
                new[] { T("missing"), T("123456789012345679"), T("000000"), N("1.23E+2", 1), N("123456789012345678", 0), N("-0.125", 4), N("61", 2), D("2024-01-02T03:04:05"), B(false), E("#N/A"), T("+cmd|' /C calc'!A0") });
            string bp = Path.Combine(root, "types-B.xlsx"); WriteBook(bp, false, b);
            VerifyLookup(Lookup(root, "types-result", ap, a, 0, bp, b, 0), b, new[] { "重复", "未重复" }, "查重结果");
            Sheet oldDates = Matrix("1900", new[] { "Date", "Literal", "TimeOrNumber" },
                new[] { N("1", 2), T("=1+1"), N("0.5", 7) }, new[] { N("60", 2), T("-1+2"), N("1.75", 8) }, new[] { N("61.5", 6), T("@SUM(A1)"), N("42.5", 0) });
            Value d0 = N("0", 2), d1 = N("1.25", 6); d0.Date1904 = d1.Date1904 = true;
            Sheet macDates = Matrix("1904", oldDates.Headers, new[] { d0, T("_x000A_"), N("0.5", 7) }, new[] { d1, T("\t=HYPERLINK(\"http://invalid\",\"text\")"), N("1.75", 8) }, new[] { N("42.5", 0), T("general is not a date"), N("42.5", 0) });
            Sheet isoEdges = Matrix("ISO", oldDates.Headers,
                new[] { D("1900-01-01T00:00:00"), T("ISO serial1"), N("0.5", 7) },
                new[] { D("1900-02-28T00:00:00"), T("ISO serial59, not60"), N("1.75", 8) },
                new[] { D("1900-03-01T00:00:00"), T("ISO serial61"), N("42.5", 0) });
            string oldPath = Path.Combine(root, "date-1900.xlsx"), macPath = Path.Combine(root, "date-1904.xlsx"); WriteBook(oldPath, false, oldDates, isoEdges); WriteBook(macPath, true, macDates);
            SimpleRequest append = Append(root, "dates-result", Select(oldPath, oldDates), Select(macPath, macDates), Select(oldPath, isoEdges)); SimpleOutcome result = Execute(append); Check(result.Rows == 9, "mixed date-system append row count");
            Verify(append.OutputPath, oldDates.Headers, 9, delegate(int r, int c) { return r < 3 ? oldDates.Get(r, c) : r < 6 ? macDates.Get(r - 3, c) : isoEdges.Get(r - 6, c); });

            // Lookup canonicalizes a 1904 serial to the same date as a 1900 serial and an ISO date.
            Sheet epochReference = Matrix("EpochReference", new[] { "Date" }, new[] { N("1463", 2) });
            Value epochNumber = N("1", 2); epochNumber.Date1904 = true;
            Sheet epochTarget = Matrix("EpochTarget", new[] { "Date" }, new[] { epochNumber }, new[] { D("1904-01-02T00:00:00") });
            string epochReferencePath = Path.Combine(root, "epoch-reference.xlsx"), epochTargetPath = Path.Combine(root, "epoch-target.xlsx");
            WriteBook(epochReferencePath, false, epochReference); WriteBook(epochTargetPath, true, epochTarget);
            VerifyLookup(Lookup(root, "epoch-lookup", epochReferencePath, epochReference, 0, epochTargetPath, epochTarget, 0), epochTarget, new[] { "重复", "重复" }, "查重结果");

            // Excel's 1900 serial 60 is the fictitious 1900-02-29 and must be reviewed, not matched.
            Sheet serialReference = Matrix("SerialReference", new[] { "Date" }, new[] { N("61", 2) });
            Sheet serialTarget = Matrix("SerialTarget", new[] { "Date" }, new[] { N("60", 2) });
            string serialReferencePath = Path.Combine(root, "serial-reference.xlsx"), serialTargetPath = Path.Combine(root, "serial-target.xlsx");
            WriteBook(serialReferencePath, false, serialReference); WriteBook(serialTargetPath, false, serialTarget);
            VerifyLookup(Lookup(root, "serial60-lookup", serialReferencePath, serialReference, 0, serialTargetPath, serialTarget, 0), serialTarget, new[] { "需核对" }, "查重结果");
        }
        private static void DateSafety(string root)
        {
            // Month names remain calendar dates even when a time token also contains m.
            Value monthDate = N("1.5", 10), monthOnly = N("1.5", 11); monthDate.Date1904 = monthOnly.Date1904 = true;
            Sheet calendar = Matrix("MonthAndTime", new[] { "Calendar", "MonthOnly", "TimeOnly", "Number" }, new[] { monthDate, monthOnly, N("0.5", 7), N("123", 0) });
            string calendarPath = Path.Combine(root, "date-month-and-time.xlsx"); WriteBook(calendarPath, true, calendar);
            SimpleRequest calendarAppend = Append(root, "date-month-and-time-result", Select(calendarPath, calendar));
            SimpleOutcome calendarResult = Execute(calendarAppend); Check(calendarResult.Rows == 1, "MMM h:mm calendar export succeeds");
            Verify(calendarAppend.OutputPath, calendar.Headers, 1, delegate(int r, int c) { return calendar.Get(r, c); });
            Sheet reference = Matrix("MonthReference", new[] { "Calendar" }, new[] { N("1463.5", 10) });
            string referencePath = Path.Combine(root, "date-month-reference.xlsx"); WriteBook(referencePath, false, reference);
            VerifyLookup(Lookup(root, "date-month-lookup", referencePath, reference, 0, calendarPath, calendar, 0), calendar, new[] { "重复" }, "查重结果");

            // Standalone elapsed minutes/seconds must never receive the 1904 calendar offset.
            Sheet elapsed = Matrix("Elapsed", new[] { "Minutes", "DoubleMinutes", "Seconds", "MinuteSecond" },
                new[] { N("1.5", 12), N("1.5", 13), N("1.5", 14), N("1.5", 15) });
            string elapsedPath = Path.Combine(root, "date-elapsed.xlsx"); WriteBook(elapsedPath, true, elapsed);
            SimpleRequest elapsedAppend = Append(root, "date-elapsed-result", Select(elapsedPath, elapsed));
            Execute(elapsedAppend); Verify(elapsedAppend.OutputPath, elapsed.Headers, 1, delegate(int r, int c) { return elapsed.Get(r, c); });
            for (int style = 16; style <= 17; style++)
            {
                Sheet mixed = Matrix("MixedElapsed", new[] { "Value" }, new[] { N("1.5", style) });
                string mixedPath = Path.Combine(root, "date-mixed-elapsed-" + style.ToString(Invariant) + ".xlsx"); WriteBook(mixedPath, true, mixed);
                FailPreserving(Append(root, "date-mixed-elapsed-abort-" + style.ToString(Invariant), Select(mixedPath, mixed)), "calendar and elapsed in same section must reject");
            }

            // Sections with incompatible numeric/calendar semantics are explicitly unsupported, never guessed.
            Sheet sectioned = Matrix("SectionedFormat", new[] { "Value" }, new[] { N("123", 9) });
            string sectionedPath = Path.Combine(root, "date-sectioned-format.xlsx"); WriteBook(sectionedPath, true, sectioned);
            FailPreserving(Append(root, "date-sectioned-abort", Select(sectionedPath, sectioned)), "1904 mixed numeric/calendar sections must reject, not shift positive 123");
            Sheet negative = Matrix("Negative1904Calendar", new[] { "Value" }, new[] { N("-0.5", 10) });
            string negativePath = Path.Combine(root, "date-negative-1904.xlsx"); WriteBook(negativePath, true, negative);
            FailPreserving(Append(root, "date-negative-1904-abort", Select(negativePath, negative)), "negative 1904 calendar serial must reject instead of silently inventing a supported date");

            // Excel has no timezone and cannot reliably display pre-1900 ISO dates: fail the whole export.
            string[] unsupportedIso = { "1899-12-30T00:00:00", "2020-01-02T03:04:05+08:00", "2020-01-02T03:04:05Z" };
            for (int i = 0; i < unsupportedIso.Length; i++)
            {
                Sheet unsupported = Matrix("UnsupportedISO", new[] { "Value" }, new[] { D(unsupportedIso[i]) });
                string path = Path.Combine(root, "date-unsupported-iso-" + i.ToString(Invariant) + ".xlsx"); WriteBook(path, false, unsupported);
                FailPreserving(Append(root, "date-unsupported-iso-result-" + i.ToString(Invariant), Select(path, unsupported)), "ISO date must reject instead of negative serial or machine-local conversion: " + unsupportedIso[i]);
            }
        }
        private static void Formulas(string root)
        {
            Sheet a = Matrix("A", new[] { "Key", "UnusedFormula" }, new[] { T("x"), F("Number", "7", "1000+1000", true) });
            Sheet b = Matrix("B", new[] { "Key", "CachedNumber", "CachedText", "Payload" },
                new[] { T("x"), F("Number", "2", "1+1000", true), F("Text", "saved, not recalculated", "\"DIFFERENT\"", true), T("=must stay text") },
                new[] { F("Text", "x", "\"not x\"", true), N("1", 0), T("plain"), T("formula key must review") });
            string ap = Path.Combine(root, "formula-A.xlsx"), bp = Path.Combine(root, "formula-B.xlsx"); WriteBook(ap, false, a); WriteBook(bp, false, b);
            SimpleRequest lookup = Lookup(root, "formula-result", ap, a, 0, bp, b, 0);
            SimpleOutcome outcome = Execute(lookup); Check(outcome.Rows == 2 && outcome.DuplicateRows == 1 && outcome.ReviewRows == 1, "formula keys conservative; non-key formula does not taint reliable keys");
            Check(String.Join("\n", outcome.Warnings.ToArray()).Contains("公式"), "cache-only formula warning visible");
            Verify(lookup.OutputPath, WithStatus(b.Headers, "查重结果"), 2, delegate(int r, int c) { return c < 4 ? b.Get(r, c) : T(r == 0 ? "重复" : "需核对"); });
            Sheet riskyA = Matrix("A", new[] { "Key" }, new[] { F("Text", "x", "\"x\"", true) }); string riskyPath = Path.Combine(root, "formula-key-A.xlsx"); WriteBook(riskyPath, false, riskyA);
            Sheet target = Matrix("B", new[] { "Key" }, Texts("x")); string targetPath = Path.Combine(root, "formula-key-B.xlsx"); WriteBook(targetPath, false, target);
            VerifyLookup(Lookup(root, "formula-risky-A-result", riskyPath, riskyA, 0, targetPath, target, 0), target, new[] { "需核对" }, "查重结果");
            Sheet missing = Matrix("Missing", new[] { "Key", "Unused" }, new[] { T("x"), F("Number", "", "1+1", false) }); string missingPath = Path.Combine(root, "formula-no-cache.xlsx"); WriteBook(missingPath, false, missing);
            Exception noCache = FailPreserving(Lookup(root, "formula-missing-target", ap, a, 0, missingPath, missing, 0), "missing cache in non-selected target cell");
            Check(noCache.Message.Contains("缓存") && noCache.Message.Contains(missing.Name), "missing cache names affected sheet and remedy");
            FailPreserving(Lookup(root, "formula-missing-reference", missingPath, missing, 0, targetPath, target, 0), "missing cache even in unselected reference column");
            FailPreserving(Append(root, "formula-missing-append", Select(missingPath, missing)), "append missing formula cache");
        }
        private static void PreviewAndColumnLimit(string root)
        {
            Sheet a = Matrix("A", new[] { "Key" }, Texts("x")); string ap = Path.Combine(root, "preview-A.xlsx"); WriteBook(ap, false, a);
            Sheet b = new Sheet { Name = "Rows", Headers = new[] { "Key", "Payload" }, BodyColumns = 2, RowCount = 125,
                Get = delegate(int r, int c) { return T(c == 0 ? "x" : "row-" + r.ToString(Invariant)); } };
            string bp = Path.Combine(root, "preview-B.xlsx"); WriteBook(bp, false, b); string[] statuses = new string[125]; for (int i = 0; i < statuses.Length; i++) statuses[i] = "重复";
            VerifyLookup(Lookup(root, "preview-result", ap, a, 0, bp, b, 0), b, statuses, "查重结果");
            string[] headers = new string[256]; for (int i = 0; i < headers.Length; i++) headers[i] = "Column" + i.ToString(Invariant);
            Sheet wide = new Sheet { Name = "Wide", Headers = headers, BodyColumns = 256, RowCount = 1, Get = delegate(int r, int c) { return T(c == 0 ? "x" : "v" + c.ToString(Invariant)); } };
            string widePath = Path.Combine(root, "wide256.xlsx"); WriteBook(widePath, false, wide);
            VerifyLookup(Lookup(root, "wide257-output", ap, a, 0, widePath, wide, 0), wide, new[] { "重复" }, "查重结果");
            string[] tooMany = new string[257]; Array.Copy(headers, tooMany, 256); tooMany[256] = "Excess";
            Sheet bad = new Sheet { Name = "TooWide", Headers = tooMany, BodyColumns = 257, RowCount = 1, Get = delegate(int r, int c) { return T("x"); } };
            string badPath = Path.Combine(root, "wide257-input.xlsx"); WriteBook(badPath, false, bad);
            FailPreserving(Lookup(root, "wide-input-abort", ap, a, 0, badPath, bad, 0), "257 physical input columns are rejected, not truncated");
        }

        private static void EqualHeaders(IList<string> actual, IList<string> expected, string reason)
        {
            Check(actual.Count == expected.Count, reason + ": exact width (no raw:: or canonical:: extra columns)");
            for (int i = 0; i < expected.Count; i++) Check(actual[i] == expected[i], reason + ": unchanged column " + (i + 1).ToString(Invariant));
        }
        private static void EqualBytes(byte[] actual, byte[] expected, string reason)
        {
            Check(actual.Length == expected.Length, reason + ": length");
            for (int i = 0; i < expected.Length; i++) if (actual[i] != expected[i]) throw new InvalidOperationException("SimpleWorkflowTests: " + reason + " at byte " + i.ToString(Invariant));
            checks++;
        }
        private static void WriteEntry(ZipArchive archive, string path, Action<XmlWriter> body)
        {
            using (Stream stream = archive.CreateEntry(path, CompressionLevel.Fastest).Open())
            using (XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, NewLineHandling = NewLineHandling.Entitize }))
            { writer.WriteStartDocument(); body(writer); writer.WriteEndDocument(); }
        }
        private static void Relationship(XmlWriter x, string id, string type, string target)
        { x.WriteStartElement("Relationship", PackageRelNs); x.WriteAttributeString("Id", id); x.WriteAttributeString("Type", RelNs + "/" + type); x.WriteAttributeString("Target", target); x.WriteEndElement(); }
        private static string Address(int column, int row)
        {
            string letters = ""; int c = column + 1;
            while (c > 0) { c--; letters = ((char)('A' + c % 26)).ToString() + letters; c /= 26; }
            return letters + row.ToString(Invariant);
        }
        private static string EncodeText(string text)
        { return Regex.Replace(text, @"_x[0-9A-Fa-f]{4}_", delegate(Match match) { return "_x005F_" + match.Value.Substring(1); }); }
        private static string DecodeText(string text)
        { return Regex.Replace(text, @"_x([0-9A-Fa-f]{4})_", delegate(Match match) { return ((char)Int32.Parse(match.Groups[1].Value, NumberStyles.HexNumber, Invariant)).ToString(); }); }
        private static void WriteCell(XmlWriter x, int column, int row, Value value)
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
        private static void WriteBook(string path, bool date1904, params Sheet[] sheets)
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
        private static void WriteXf(XmlWriter x, int numFmt)
        {
            x.WriteStartElement("xf", MainNs); x.WriteAttributeString("numFmtId", numFmt.ToString(Invariant)); x.WriteAttributeString("fontId", "0"); x.WriteAttributeString("fillId", "0"); x.WriteAttributeString("borderId", "0");
            if (numFmt != 0) x.WriteAttributeString("applyNumberFormat", "1"); x.WriteEndElement();
        }
        private sealed class ReadCell
        {
            public string Kind = "Empty", Raw = "", Format = "";
            public bool Formula;
        }
        private static XmlReaderSettings ReaderSettings()
        { return new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }; }
        private static XmlDocument LoadPart(ZipArchive zip, string part)
        {
            ZipArchiveEntry entry = zip.GetEntry(part); Check(entry != null, "XLSX part exists: " + part);
            XmlDocument result = new XmlDocument(); result.XmlResolver = null;
            using (Stream stream = entry.Open()) using (XmlReader reader = XmlReader.Create(stream, ReaderSettings())) result.Load(reader);
            return result;
        }
        private static string TextRuns(XmlNode node)
        {
            StringBuilder text = new StringBuilder();
            foreach (XmlNode run in node.SelectNodes(".//*[local-name()='t' and not(ancestor::*[local-name()='rPh'])]")) text.Append(run.InnerText);
            return DecodeText(text.ToString());
        }
        private static List<string> ReadStyles(ZipArchive zip)
        {
            List<string> result = new List<string>(); if (zip.GetEntry("xl/styles.xml") == null) { result.Add(""); return result; }
            XmlDocument styles = LoadPart(zip, "xl/styles.xml"); Dictionary<int, string> formats = new Dictionary<int, string>();
            formats[0] = ""; formats[1] = "0"; formats[2] = "0.00"; formats[3] = "#,##0"; formats[4] = "#,##0.00"; formats[11] = "0.00E+00"; formats[14] = "mm-dd-yy"; formats[22] = "m/d/yy h:mm"; formats[49] = "@";
            foreach (XmlElement format in styles.SelectNodes("//*[local-name()='numFmt']")) formats[Int32.Parse(format.GetAttribute("numFmtId"), Invariant)] = format.GetAttribute("formatCode");
            foreach (XmlElement xf in styles.SelectNodes("//*[local-name()='cellXfs']/*[local-name()='xf']"))
            { string value; int id = Int32.Parse(xf.GetAttribute("numFmtId"), Invariant); result.Add(formats.TryGetValue(id, out value) ? value : "builtin:" + id.ToString(Invariant)); }
            return result;
        }
        private static int ColumnIndex(string reference)
        {
            int result = 0, letters = 0;
            foreach (char character in reference) { if (character < 'A' || character > 'Z') break; result = checked(result * 26 + character - 'A' + 1); letters++; }
            Check(letters > 0, "cell has coordinate: " + reference); return result - 1;
        }
        private static ReadCell ReadValue(XmlElement element, IList<string> styles, IList<string> shared)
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
        private static void Verify(string path, IList<string> headers, int rowCount, Func<int, int, Value> expected)
        {
            using (FileStream file = File.OpenRead(path)) using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                XmlDocument book = LoadPart(zip, "xl/workbook.xml"); XmlNodeList sheets = book.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']");
                Check(sheets.Count == 1, "output has exactly ONE worksheet; no audit/raw/canonical detail sheets");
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
                        XmlDocument row = new XmlDocument(); row.XmlResolver = null; using (XmlReader subtree = reader.ReadSubtree()) row.Load(subtree);
                        ReadCell[] cells = new ReadCell[headers.Count];
                        foreach (XmlElement cell in row.SelectNodes("/*[local-name()='row']/*[local-name()='c']"))
                        {
                            int column = ColumnIndex(cell.GetAttribute("r")); Check(column < headers.Count, "no extra output columns"); Check(cells[column] == null, "no duplicate output cell coordinate");
                            cells[column] = ReadValue(cell, styles, shared);
                        }
                        VerifyRow(cells, physical, headers, expected, date1904); previous = physical;
                    }
                }
                Check(previous == rowCount + 1, "complete output reload row count including internal blanks");
            }
        }
        private static void VerifyRow(ReadCell[] cells, int physical, IList<string> headers, Func<int, int, Value> expected, bool date1904)
        {
            for (int c = 0; c < headers.Count; c++) VerifyCell(cells[c], physical == 1 ? T(headers[c]) : expected(physical - 2, c), date1904, Address(c, physical));
        }
        private static decimal Numeric(string raw) { return Decimal.Parse(raw, NumberStyles.Float, Invariant); }
        private static void VerifyCell(ReadCell actual, Value expected, bool date1904, string at)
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

        /// <summary>Explicit-only 100k x 20 lookup and append. Includes Run's export and independent full readback.</summary>
        public static void RunScale()
        {
            checks = 0; string root = NewRoot("scale");
            try
            {
                const int count = 100000; string[] headers = new string[20];
                for (int c = 0; c < headers.Length; c++) headers[c] = c == 0 ? "Key" : "Column" + c.ToString("D2", Invariant);
                Sheet reference = new Sheet { Name = "Reference", Headers = headers, RowCount = count, BodyColumns = 20, Get = delegate(int r, int c) { return ScaleReference(r, c); } };
                Sheet target = new Sheet { Name = "Target", Headers = headers, RowCount = count, BodyColumns = 20, Get = delegate(int r, int c) { return ScaleTarget(r, c); } };
                string ap = Path.Combine(root, "scale-reference.xlsx"), bp = Path.Combine(root, "scale-target.xlsx"); WriteBook(ap, false, reference); WriteBook(bp, false, target);
                MeasureScale("lookup", Lookup(root, "scale-lookup-result", ap, reference, 7, bp, target, 0), WithStatus(headers, "查重结果"), count,
                    delegate(int r, int c) { return c == 20 ? T(r % 5 == 0 ? "未重复" : "重复") : ScaleTarget(r, c); });
                Sheet first = new Sheet { Name = "First", Headers = headers, RowCount = count / 2, BodyColumns = 20, Get = delegate(int r, int c) { return ScaleAppend(r, c); } };
                Sheet second = new Sheet { Name = "Second", Headers = headers, RowCount = count / 2, BodyColumns = 20, Get = delegate(int r, int c) { return ScaleAppend(r + count / 2, c); } };
                string firstPath = Path.Combine(root, "scale-append-first.xlsx"), secondPath = Path.Combine(root, "scale-append-second.xlsx"); WriteBook(firstPath, false, first); WriteBook(secondPath, false, second);
                MeasureScale("append", Append(root, "scale-append-result", Select(firstPath, first), Select(secondPath, second)), headers, count, ScaleAppend);
                Console.WriteLine("SimpleWorkflowTests.RunScale PASS assertions=" + checks.ToString(Invariant) + "; deterministic full readback; host measurements are not Server 2008 certification; OS cache not flushed.");
            }
            finally { RemoveRoot(root); }
        }
        private static string ScaleKey(int row) { return "K" + row.ToString("D10", Invariant); }
        private static Value ScalePayload(int row, int column)
        {
            if (column == 2) return N((row % 1000).ToString(Invariant) + ".125", 3);
            if (column == 3) return T("00" + row.ToString("D10", Invariant));
            if (column == 4) return T("123456789012345678");
            if (column == 5) return T("=literal-" + row.ToString(Invariant));
            return T(("R" + row.ToString("D10", Invariant) + "C" + column.ToString("D2", Invariant)).PadRight(32, 'X'));
        }
        private static Value ScaleReference(int row, int column)
        { return column == 7 ? T(ScaleKey(row / 2)) : ScalePayload(row, column); }
        private static Value ScaleTarget(int row, int column)
        { return column == 0 ? T(row % 5 == 0 ? "MISS" + row.ToString("D10", Invariant) : ScaleKey(row / 2)) : ScalePayload(row, column); }
        private static Value ScaleAppend(int row, int column)
        { int repeated = row / 2; return column == 0 ? T(ScaleKey(repeated)) : ScalePayload(repeated, column); }
        private static void MeasureScale(string mode, SimpleRequest request, IList<string> headers, int rows, Func<int, int, Value> expected)
        {
            Console.WriteLine("SIMPLE WORKLOAD mode=" + mode + " outputRows=100000 sourceColumns=20 deterministic=true includesExport=true");
            Stopwatch elapsed = Stopwatch.StartNew(); Process process = Process.GetCurrentProcess(); TimeSpan cpu = process.TotalProcessorTime;
            long sampledPeak = process.WorkingSet64; bool readingOrWriting = false;
            SimpleOutcome outcome = new SimpleWorkflow().Run(request, new InlineProgress(delegate(WorkProgress value)
            { process.Refresh(); sampledPeak = Math.Max(sampledPeak, process.WorkingSet64); if (value.Stage == "导出") readingOrWriting = true; }), CancellationToken.None);
            double processing = elapsed.Elapsed.TotalSeconds; Check(readingOrWriting, "scale includes application export stage");
            Check(outcome.Rows == rows && outcome.Preview.Count == 100, "scale row totals and bounded preview");
            if (mode == "lookup") Check(outcome.DuplicateRows == 80000 && outcome.UniqueRows == 20000 && outcome.EmptyRows == 0 && outcome.ReviewRows == 0, "scale lookup exact status totals");
            EqualHeaders(outcome.Headers, headers, "scale headers"); Verify(request.OutputPath, headers, rows, expected); elapsed.Stop(); process.Refresh();
            sampledPeak = Math.Max(sampledPeak, process.WorkingSet64);
            Console.WriteLine("SIMPLE SCALE " + mode + " PASS runIncludingExportSeconds=" + processing.ToString("F3", Invariant) +
                " independentReadbackSeconds=" + (elapsed.Elapsed.TotalSeconds - processing).ToString("F3", Invariant) + " totalSeconds=" + elapsed.Elapsed.TotalSeconds.ToString("F3", Invariant) +
                " cpuSeconds=" + (process.TotalProcessorTime - cpu).TotalSeconds.ToString("F3", Invariant) + " sampledWorkingSetMiB=" + (sampledPeak / 1048576.0).ToString("F1", Invariant) +
                " processLifetimePeakMiB=" + (process.PeakWorkingSet64 / 1048576.0).ToString("F1", Invariant) + " allRowsAndCellsVerified=" + (rows * headers.Count).ToString(Invariant));
            process.Dispose();
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>
    /// Manual, opt-in acceptance against four externally supplied workbooks. Originals are read-only inputs.
    /// No default path, production-private oracle, shell, Excel automation, or business-value diagnostics.
    /// Set EWB_REAL_INPUT_ROOT and EWB_REAL_WORK_ROOT (a new, disjoint absolute directory), then run this suite explicitly.
    /// Originals receive preview only. Each editable DERIVED_COPY adds exactly one independently verified marker cell.
    /// Artifacts, including untouched preview clones and full derived-baseline backups, remain for independent inspection.
    /// </summary>
    public static class HeaderRealWorkbookTests
    {
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string StrictMain = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string StrictRel = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        private const string PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string Xm = "http://schemas.microsoft.com/office/excel/2006/main";
        private const string X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        private const string X15ac = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac";
        private const string Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string ValidationUri = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
        private const string ControlledMarker = "EWB_CONTROLLED_TAIL_DELETE_ONLY_001";
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static readonly CancellationToken None = CancellationToken.None;
        private static int assertions;

        private sealed class Failure : Exception
        {
            internal readonly string Code;
            internal readonly int Row, Column;
            internal Failure(string code, int row, int column) : base(code) { Code = code; Row = row; Column = column; }
        }
        private sealed class Original
        {
            internal string Path, Hash;
            internal long Length;
            internal DateTime Modified;
        }
        private sealed class Sheet
        {
            internal string Name, Id, Path;
        }
        private sealed class Relation
        {
            internal string Id, Type, Target;
            internal bool External;
        }
        private sealed class Row
        {
            internal int Number;
            internal XmlElement Xml;
            internal readonly SortedDictionary<int, XmlElement> Cells = new SortedDictionary<int, XmlElement>();
        }
        private sealed class Stats
        {
            internal int Rows, BaselineColumns, BeforeColumns, AfterColumns, Formulas, Chain, Cf, Duplicate, Unique, Plain, Extended;
            internal int AbsPath, CalcFeatures, FilterNames, RevisionPointers;
            internal double PreviewSeconds, EditSeconds, VerifySeconds;
            internal string BaselineStatus = "", DerivedBaselineHash = "", BackupHash = "", EditedHash = "";
        }
        private sealed class Package
        {
            internal readonly Dictionary<string, byte[]> Parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            internal readonly List<Sheet> Sheets = new List<Sheet>();
            internal readonly List<string> Shared = new List<string>();
            internal readonly List<Relation> BookRelations = new List<Relation>();
            internal string BookPath, ChainPath;
            internal XmlDocument Book, Target;
            internal List<Row> Rows;
            internal bool Comments, Vml, RevisionRecords;
        }
        private sealed class Rect
        {
            internal int Left, Top, Right, Bottom;
            internal Rect(int left, int top, int right, int bottom) { Left = left; Top = top; Right = right; Bottom = bottom; }
            internal string Key() { return Column(Left) + Top.ToString(Inv) + ":" + Column(Right) + Bottom.ToString(Inv); }
        }

        public static void Run()
        {
            assertions = 0;
            string input = Environment.GetEnvironmentVariable("EWB_REAL_INPUT_ROOT");
            string work = Environment.GetEnvironmentVariable("EWB_REAL_WORK_ROOT");
            if (String.IsNullOrWhiteSpace(input) || String.IsNullOrWhiteSpace(work))
            {
                Console.WriteLine("HeaderRealWorkbookTests SKIP status=ENV_NOT_CONFIGURED; manual suite requires EWB_REAL_INPUT_ROOT and EWB_REAL_WORK_ROOT; no default/Desktop access performed.");
                return;
            }
            try { RunConfigured(input, work); }
            catch (Failure ex) { throw new InvalidOperationException("HeaderRealWorkbookTests " + Describe("setup", "validation", ex)); }
            catch (Exception ex) { throw new InvalidOperationException("HeaderRealWorkbookTests setup status=" + ex.GetType().Name + "; original diagnostic suppressed."); }
        }
        private static void RunConfigured(string inputValue, string workValue)
        {
            string input = Absolute(inputValue), work = Absolute(workValue);
            Check(Directory.Exists(input), "PRECONDITION_INPUT_DIRECTORY");
            Check(!Directory.Exists(work) && !File.Exists(work), "PRECONDITION_WORK_DIRECTORY_MUST_NOT_EXIST");
            Check(!Within(input, work) && !Within(work, input), "PRECONDITION_ROOTS_MUST_BE_DISJOINT");
            Check(!String.Equals(work, Trim(Path.GetPathRoot(work)), StringComparison.OrdinalIgnoreCase), "PRECONDITION_WORK_IS_VOLUME_ROOT");
            NoReparseAncestors(input); NoReparseAncestors(work);
            string physicalInput = ProjectedPath(input), physicalWork = ProjectedPath(work);
            Check(!Within(physicalInput, physicalWork) && !Within(physicalWork, physicalInput), "PRECONDITION_PHYSICAL_ROOTS_MUST_BE_DISJOINT");
            List<string> files = new List<string>();
            foreach (string path in Directory.GetFiles(input, "*", SearchOption.TopDirectoryOnly))
                if (String.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase)) files.Add(path);
            // Fixed corpus order is ordinal filename order, not locale order, creation time, or worksheet name.
            files.Sort(delegate(string a, string b) { return StringComparer.Ordinal.Compare(Path.GetFileName(a), Path.GetFileName(b)); });
            Check(files.Count == 4, "PRECONDITION_EXACTLY_FOUR_TOP_LEVEL_XLSX");
            List<Original> originals = new List<Original>();
            foreach (string path in files)
            {
                Check((File.GetAttributes(path) & FileAttributes.ReparsePoint) == 0, "PRECONDITION_INPUT_REPARSE_FILE");
                originals.Add(Capture(path));
            }
            Directory.CreateDirectory(work); NoReparseAncestors(work);
            List<string> failures = new List<string>(); Stats coverage = new Stats();
            try
            {
                for (int i = 0; i < originals.Count; i++)
                {
                    string source = "source" + (i + 1).ToString("00", Inv), stage = "copy";
                    Stats stats = new Stats(); Stopwatch total = Stopwatch.StartNew(); bool accepted = false;
                    try
                    {
                        RunSource(originals[i], work, i, stats, ref stage); accepted = true;
                        if (i < 3) AddCoverage(coverage, stats);
                        Console.WriteLine("HeaderRealWorkbookTests " + source + " status=" + (i == 3 ? "EXPECTED_NOT_SUPPORTED" : "PASS") +
                            " specimen=" + (i == 3 ? "ORIGINAL_PREVIEW_ONLY" : "DERIVED_COPY") + " baselineStatus=" + stats.BaselineStatus +
                            " rows=" + stats.Rows.ToString(Inv) + " baselineColumns=" + stats.BaselineColumns.ToString(Inv) +
                            " columnsBefore=" + stats.BeforeColumns.ToString(Inv) + " columnsAfter=" + stats.AfterColumns.ToString(Inv) +
                            " formulas=" + stats.Formulas.ToString(Inv) + " calcChain=" + stats.Chain.ToString(Inv) + " cfRules=" + stats.Cf.ToString(Inv) +
                            " ordinaryRules=" + stats.Plain.ToString(Inv) + " x14Rules=" + stats.Extended.ToString(Inv) +
                            " previewSeconds=" + stats.PreviewSeconds.ToString("F3", Inv) + " editSeconds=" + stats.EditSeconds.ToString("F3", Inv) +
                            " verifySeconds=" + stats.VerifySeconds.ToString("F3", Inv) + " totalSeconds=" + total.Elapsed.TotalSeconds.ToString("F3", Inv) +
                            " originalSha256=" + originals[i].Hash + " derivedBaselineSha256=" + stats.DerivedBaselineHash +
                            " backupSha256=" + stats.BackupHash + " editedSha256=" + stats.EditedHash);
                    }
                    catch (Exception ex)
                    {
                        string diagnostic = Describe(source, stage, ex); failures.Add(diagnostic);
                        Console.WriteLine("HeaderRealWorkbookTests " + diagnostic);
                    }
                    finally
                    {
                        // Even a refused preview or failed independent oracle must leave every original unchanged.
                        VerifyOriginals(originals);
                    }
                    if (!accepted) continue;
                }
                Console.WriteLine("HeaderRealWorkbookTests coverage absPath=" + coverage.AbsPath.ToString(Inv) + " calcFeatures=" + coverage.CalcFeatures.ToString(Inv) +
                    " filterNames=" + coverage.FilterNames.ToString(Inv) + " duplicateCF=" + coverage.Duplicate.ToString(Inv) + " uniqueCF=" + coverage.Unique.ToString(Inv) +
                    " ordinaryDV=" + coverage.Plain.ToString(Inv) + " x14DV=" + coverage.Extended.ToString(Inv) + "; missing=" + CoverageGaps(coverage) + "; missing families require synthetic-suite evidence.");
                if (failures.Count != 0) throw new Failure("ANONYMOUS_SOURCE_FAILURES_" + failures.Count.ToString(Inv), 0, 0);
                Console.WriteLine("HeaderRealWorkbookTests PASS sources=4 originalPreviewOnly=4 derivedEdited=3 refused=1 assertions=" + assertions.ToString(Inv) +
                    "; row-spans is the sole removable/clippable row-attribute cache; other retained XML and untouched expanded parts independently verified.");
            }
            finally { VerifyOriginals(originals); }
        }
        private static void RunSource(Original original, string work, int index, Stats stats, ref string stage)
        {
            string source = "source" + (index + 1).ToString("00", Inv);
            string directory = Path.Combine(work, (index + 1).ToString("00", Inv));
            Check(!Directory.Exists(directory) && !File.Exists(directory), "COPY_DIRECTORY_ALREADY_EXISTS");
            Directory.CreateDirectory(directory); string originalDirectory = Path.Combine(directory, "original-preview");
            Directory.CreateDirectory(originalDirectory); string copy = Path.Combine(originalDirectory, "input.xlsx");
            File.Copy(original.Path, copy, false);
            File.SetAttributes(copy, File.GetAttributes(copy) & ~FileAttributes.ReadOnly);
            Original before = Capture(copy); Check(before.Hash == original.Hash && before.Length == original.Length, "COPY_SNAPSHOT_MISMATCH");
            string[] originalEntries = Directory.GetFileSystemEntries(originalDirectory);
            try
            {
                stage = "original-independent-baseline"; Package baseline = ReadPackage(copy);
                stats.Rows = baseline.Rows.Count; stats.BaselineColumns = DataWidth(baseline); CountFeatures(baseline, stats);
                Check(index == 3 ? baseline.Comments || baseline.Vml : !baseline.Comments && !baseline.Vml, "PRECONDITION_COMMENTS_VML_CORPUS_ORDER");
                stage = "original-inspect"; WorkbookIO io = new WorkbookIO(); SimpleSheet selected = InspectSelection(io, copy, baseline);
                int keep = RetainedHeaders(selected.Headers); stats.AfterColumns = keep;
                if (index < 3)
                {
                    Check(!baseline.RevisionRecords, "PRECONDITION_ACTUAL_REVISION_RECORDS");
                    VerifyFormulasAndChain(baseline, keep, new int[] { 3, 197, 0 }[index], stats);
                    ValidateRuleKinds(baseline.Target);
                }
                stage = "original-preview"; SimpleHeaderEditPlan plan = null; Exception refused = null;
                Stopwatch timer = Stopwatch.StartNew();
                try { plan = io.PreviewSimpleHeaderEdit(selected, new List<string>(selected.Headers), false, true, None); }
                catch (Exception ex) { refused = ex; }
                finally
                {
                    stats.PreviewSeconds = timer.Elapsed.TotalSeconds;
                    Unchanged(before, "PREVIEW_CHANGED_ORIGINAL_COPY");
                    Check(SameEntries(originalEntries, Directory.GetFileSystemEntries(originalDirectory)), "PREVIEW_CREATED_ARTIFACT");
                }
                if (index == 3)
                {
                    stats.BaselineStatus = "EXPECTED_NOT_SUPPORTED";
                    Check(refused != null && ContainsNotSupported(refused), "COMMENTS_VML_MUST_REFUSE_BEFORE_WRITE");
                    Check(plan == null, "COMMENTS_VML_MUST_NOT_CONFIRM_PLAN"); return;
                }
                if (refused != null) throw new Failure("ORIGINAL_PREVIEW_" + refused.GetType().Name, 0, 0);
                Check(plan != null, "ORIGINAL_PREVIEW_PLAN_MISSING");
                if (plan.DeletedColumns == 0)
                {
                    Check(stats.BaselineColumns == keep, "BASELINE_NO_OP_HAS_UNEXPECTED_DATA_TAIL");
                    Check(plan.FirstDeletedColumn == 0, "BASELINE_NO_OP_DELETE_BOUNDARY");
                    stats.BaselineStatus = "BASELINE_NO_DATA_TAIL";
                }
                else
                {
                    stats.BaselineStatus = "BASELINE_HAS_DATA_TAIL";
                    throw new Failure("PRECONDITION_CONTROLLED_DERIVATION_REQUIRES_NO_ORIGINAL_DATA_TAIL", 0, 0);
                }
                VerifyPlan(plan, before, selected.Headers, keep, 0);
                Console.WriteLine("HeaderRealWorkbookTests " + source + " specimen=ORIGINAL_PREVIEW_ONLY status=" + stats.BaselineStatus +
                    " columns=" + stats.BaselineColumns.ToString(Inv) + " deletedColumns=0 originalSha256=" + before.Hash + "; edit API not invoked on original clone.");
                // Only the independently augmented sibling is ever committed. The untouched clone remains evidence.
                RunDerived(source, directory, baseline, selected.Headers, keep, index, stats, ref stage);
            }
            finally
            {
                Unchanged(before, "ORIGINAL_PREVIEW_CLONE_CHANGED");
                Check(SameEntries(originalEntries, Directory.GetFileSystemEntries(originalDirectory)), "ORIGINAL_PREVIEW_CLONE_ARTIFACT");
            }
        }
        private static SimpleSheet InspectSelection(WorkbookIO io, string path, Package baseline)
        {
            WorkbookMetadata metadata = io.InspectSimple(path, 1, 0, None);
            Check(metadata.Sheets.Count == baseline.Sheets.Count && metadata.Sheets.Count > 0, "INSPECT_SHEET_COUNT");
            Check(metadata.Sheets[0].Name == baseline.Sheets[0].Name, "INSPECT_FIRST_SHEET_BINDING");
            SimpleSheet selected = new SimpleSheet { FilePath = path, SheetName = metadata.Sheets[0].Name, HeaderRow = 1, Headers = new List<string>(metadata.Sheets[0].Headers) };
            VerifyImportedHeaders(baseline, selected.Headers); return selected;
        }
        private static int RetainedHeaders(IList<string> headers)
        {
            int keep = headers.Count; while (keep > 0 && BlankHeader(headers[keep - 1])) keep--;
            Check(keep > 0, "PRECONDITION_NO_RETAINED_HEADERS"); return keep;
        }
        private static void VerifyPlan(SimpleHeaderEditPlan plan, Original before, IList<string> headers, int keep, int deleted)
        {
            Check(plan.Headers.Count == keep && plan.FirstDeletedColumn == (deleted == 0 ? 0 : keep + 1), "PLAN_RETAINED_BOUNDARY");
            Check(plan.DeletedColumns == deleted, "PLAN_DELETE_COUNT");
            Check(plan.SourceSha256 == before.Hash && plan.SourceLength == before.Length && plan.SourceLastWriteTimeUtc == before.Modified, "PLAN_SOURCE_SNAPSHOT");
            for (int c = 0; c < keep; c++) CheckAt(plan.Headers[c] == headers[c], "PLAN_HEADER_VALUE", 1, c + 1);
        }
        private static void RunDerived(string source, string parent, Package original, IList<string> originalHeaders, int keep, int index, Stats stats, ref string stage)
        {
            stage = "derived-create"; string directory = Path.Combine(parent, "derived-copy");
            Check(!Directory.Exists(directory) && !File.Exists(directory), "DERIVED_DIRECTORY_ALREADY_EXISTS");
            Directory.CreateDirectory(directory); string copy = Path.Combine(directory, "input.xlsx");
            int markerRow = WriteDerivedCopy(original, copy, keep);
            stage = "derived-augmentation-readback"; Package baseline = ReadPackage(copy);
            VerifyAugmentation(original, baseline, keep, markerRow);
            Original before = Capture(copy); stats.DerivedBaselineHash = before.Hash;
            Check(stats.DerivedBaselineHash != Hash(Path.Combine(parent, "original-preview", "input.xlsx")), "DERIVED_BASELINE_SHA_NOT_DISTINCT");
            stats.BeforeColumns = DataWidth(baseline); Check(stats.BeforeColumns == keep + 1, "DERIVED_DATA_WIDTH");
            Check(!baseline.Comments && !baseline.Vml && !baseline.RevisionRecords, "DERIVED_UNSUPPORTED_FEATURE_ADDED");
            Stats derived = new Stats(); CountFeatures(baseline, derived);
            VerifyFormulasAndChain(baseline, keep, new int[] { 3, 197, 0 }[index], derived); ValidateRuleKinds(baseline.Target);
            Check(derived.Formulas == stats.Formulas && derived.Chain == stats.Chain, "DERIVED_FORMULA_CHAIN_CHANGED");
            stage = "derived-inspect"; WorkbookIO io = new WorkbookIO(); SimpleSheet selected = InspectSelection(io, copy, baseline);
            Check(RetainedHeaders(selected.Headers) == keep && selected.Headers.Count >= originalHeaders.Count && selected.Headers.Count <= keep + 1, "DERIVED_HEADER_BOUNDARY_CHANGED");
            for (int c = 0; c < originalHeaders.Count; c++) CheckAt(selected.Headers[c] == originalHeaders[c], "DERIVED_HEADER_VALUE_CHANGED", 1, c + 1);
            for (int c = originalHeaders.Count; c < selected.Headers.Count; c++) CheckAt(selected.Headers[c] == "", "DERIVED_NONEMPTY_HEADER_ADDED", 1, c + 1);
            stage = "derived-preview"; string[] entriesBefore = Directory.GetFileSystemEntries(directory); Stopwatch timer = Stopwatch.StartNew();
            SimpleHeaderEditPlan plan;
            try { plan = io.PreviewSimpleHeaderEdit(selected, new List<string>(selected.Headers), false, true, None); }
            finally
            {
                stats.PreviewSeconds += timer.Elapsed.TotalSeconds; Unchanged(before, "PREVIEW_CHANGED_DERIVED_COPY");
                Check(SameEntries(entriesBefore, Directory.GetFileSystemEntries(directory)), "DERIVED_PREVIEW_CREATED_ARTIFACT");
            }
            Check(plan != null, "DERIVED_PREVIEW_PLAN_MISSING"); VerifyPlan(plan, before, selected.Headers, keep, 1);
            Console.WriteLine("HeaderRealWorkbookTests " + source + " specimen=DERIVED_COPY status=CONTROLLED_ONE_COLUMN_PLAN" +
                " markerRow=" + markerRow.ToString(Inv) + " markerColumn=" + (keep + 1).ToString(Inv) + " deletedColumns=1 derivedBaselineSha256=" + before.Hash);
            stage = "derived-commit"; timer.Restart(); SimpleHeaderEditOutcome outcome = io.EditSimpleHeaders(plan, None); stats.EditSeconds = timer.Elapsed.TotalSeconds;
            stage = "derived-backup";
            Check(outcome.DeletedColumns == 1 && outcome.FirstDeletedColumn == keep + 1, "OUTCOME_DELETE_BOUNDARY");
            Check(!String.IsNullOrEmpty(outcome.BackupPath) && File.Exists(outcome.BackupPath), "BACKUP_MISSING");
            Check(String.Equals(Path.GetDirectoryName(Path.GetFullPath(outcome.BackupPath)), directory, StringComparison.OrdinalIgnoreCase), "BACKUP_OUTSIDE_COPY_DIRECTORY");
            Check(!String.Equals(Path.GetFullPath(outcome.BackupPath), copy, StringComparison.OrdinalIgnoreCase), "BACKUP_EQUALS_COPY");
            stats.BackupHash = Hash(outcome.BackupPath);
            Check(stats.BackupHash == before.Hash && new FileInfo(outcome.BackupPath).Length == before.Length, "BACKUP_DERIVED_BASELINE_PACKAGE_SHA");
            string[] remaining = Directory.GetFileSystemEntries(directory);
            Check(remaining.Length == 2 && ContainsPath(remaining, copy) && ContainsPath(remaining, outcome.BackupPath), "UNEXPECTED_TEMPORARY_ARTIFACT");
            stage = "derived-independent-readback"; timer.Restart(); Package edited = ReadPackage(copy);
            VerifyParts(baseline, edited); VerifyRows(baseline, edited, selected.Headers, keep);
            VerifyWorkbook(baseline, edited, keep); VerifySheetMetadata(baseline, edited, keep);
            Check(DataWidth(edited) == keep, "CONTROLLED_TAIL_COLUMN_SURVIVED");
            foreach (Row row in edited.Rows) foreach (XmlElement cell in row.Cells.Values)
                Check(LogicalValue(edited, cell) != ControlledMarker, "CONTROLLED_MARKER_SURVIVED");
            // A second retained-cell comparison ties the result directly to the unmodified real specimen as well.
            VerifyRows(original, edited, originalHeaders, keep);
            Stats final = new Stats(); VerifyFormulasAndChain(edited, keep, new int[] { 3, 197, 0 }[index], final);
            Check(final.Formulas == stats.Formulas && final.Chain == stats.Chain, "READBACK_FORMULA_CHAIN_COUNT");
            stats.EditedHash = Hash(copy); Check(stats.EditedHash != before.Hash, "DERIVED_COMMIT_PACKAGE_UNCHANGED");
            stats.VerifySeconds = timer.Elapsed.TotalSeconds;
        }
        private static int WriteDerivedCopy(Package original, string path, int keep)
        {
            Check(keep < 256 && DataWidth(original) == keep, "PRECONDITION_CONTROLLED_TAIL_SPACE");
            Check(!File.Exists(path), "DERIVED_FILE_ALREADY_EXISTS");
            XmlDocument target = (XmlDocument)original.Target.CloneNode(true); List<Row> rows = ReadRows(target); Row selected = null;
            foreach (Row row in rows)
            {
                foreach (XmlElement cell in row.Cells.Values) Check(LogicalValue(original, cell) != ControlledMarker, "PRECONDITION_MARKER_ALREADY_PRESENT");
                if (selected == null && row.Number > 1 && row.Cells.Count > 0 && !row.Cells.ContainsKey(keep + 1)) selected = row;
            }
            Check(selected != null, "PRECONDITION_NO_EXISTING_NONHEADER_MARKER_ROW");
            string ns = target.DocumentElement.NamespaceURI, prefix = selected.Xml.Prefix;
            XmlElement marker = target.CreateElement(prefix, "c", ns); marker.SetAttribute("r", Column(keep + 1) + selected.Number.ToString(Inv)); marker.SetAttribute("t", "inlineStr");
            XmlElement inline = target.CreateElement(prefix, "is", ns), text = target.CreateElement(prefix, "t", ns); text.InnerText = ControlledMarker; inline.AppendChild(text); marker.AppendChild(inline);
            XmlNode following = null;
            foreach (KeyValuePair<int, XmlElement> cell in selected.Cells) if (cell.Key > keep + 1) { following = cell.Value; break; }
            if (following == null) foreach (XmlNode child in selected.Xml.ChildNodes)
                if (child is XmlElement && !(IsMain(child) && child.LocalName == "c")) { following = child; break; }
            if (following == null) selected.Xml.AppendChild(marker); else selected.Xml.InsertBefore(marker, following);
            byte[] replacement;
            using (MemoryStream memory = new MemoryStream())
            {
                using (XmlWriter writer = XmlWriter.Create(memory, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, CloseOutput = false, NewLineHandling = NewLineHandling.None })) target.Save(writer);
                replacement = memory.ToArray();
            }
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Create))
                foreach (KeyValuePair<string, byte[]> part in original.Parts)
                {
                    ZipArchiveEntry entry = archive.CreateEntry(part.Key, CompressionLevel.Optimal); byte[] bytes = part.Key == original.Sheets[0].Path ? replacement : part.Value;
                    using (Stream output = entry.Open()) output.Write(bytes, 0, bytes.Length);
                }
            return selected.Number;
        }
        private static void VerifyAugmentation(Package original, Package derived, int keep, int markerRow)
        {
            VerifyParts(original, derived);
            foreach (KeyValuePair<string, byte[]> part in original.Parts)
            {
                byte[] bytes; Check(derived.Parts.TryGetValue(part.Key, out bytes), "AUGMENTATION_PART_MISSING");
                if (part.Key != original.Sheets[0].Path) Check(BytesEqual(part.Value, bytes), "AUGMENTATION_CHANGED_OTHER_EXPANDED_PART");
            }
            Check(original.Rows.Count == derived.Rows.Count, "AUGMENTATION_CHANGED_ROW_COUNT"); int additions = 0;
            for (int i = 0; i < original.Rows.Count; i++)
            {
                Row before = original.Rows[i], after = derived.Rows[i]; CheckAt(before.Number == after.Number, "AUGMENTATION_CHANGED_ROW_NUMBER", before.Number, 0);
                CheckAt(Attributes(before.Xml) == Attributes(after.Xml), "AUGMENTATION_CHANGED_ROW_ATTRIBUTES", before.Number, 0);
                foreach (KeyValuePair<int, XmlElement> cell in before.Cells)
                {
                    XmlElement actual; CheckAt(after.Cells.TryGetValue(cell.Key, out actual), "AUGMENTATION_REMOVED_CELL", before.Number, cell.Key);
                    CheckAt(Canonical(cell.Value, true) == Canonical(actual, true), "AUGMENTATION_CHANGED_ORIGINAL_RAW_CELL", before.Number, cell.Key);
                }
                foreach (KeyValuePair<int, XmlElement> cell in after.Cells)
                    if (!before.Cells.ContainsKey(cell.Key))
                    {
                        additions++; CheckAt(before.Number == markerRow && markerRow > 1 && cell.Key == keep + 1, "AUGMENTATION_WRONG_ADDED_CELL", before.Number, cell.Key);
                        XmlElement inline = OptionalChild(cell.Value, "is");
                        CheckAt(cell.Value.GetAttribute("r") == Column(keep + 1) + markerRow.ToString(Inv) && cell.Value.GetAttribute("t") == "inlineStr" &&
                            cell.Value.Attributes.Count == 2 && inline != null && OptionalChild(cell.Value, "f") == null && LogicalValue(derived, cell.Value) == ControlledMarker,
                            "AUGMENTATION_MARKER_SHAPE", before.Number, cell.Key);
                    }
            }
            Check(additions == 1, "AUGMENTATION_NOT_EXACTLY_ONE_CELL");
            XmlDocument restored = (XmlDocument)derived.Target.CloneNode(true); int removed = 0;
            foreach (Row row in ReadRows(restored))
            {
                XmlElement marker; if (row.Number == markerRow && row.Cells.TryGetValue(keep + 1, out marker)) { row.Xml.RemoveChild(marker); removed++; }
            }
            Check(removed == 1 && Canonical(original.Target, true) == Canonical(restored, true), "AUGMENTATION_CHANGED_OTHER_TARGET_XML");
        }
        private static string Describe(string source, string stage, Exception exception)
        {
            Failure failure = exception as Failure;
            return source + " stage=" + stage + " status=" + (failure == null ? exception.GetType().Name : failure.Code) +
                (failure != null && failure.Row > 0 ? " row=" + failure.Row.ToString(Inv) : "") +
                (failure != null && failure.Column > 0 ? " column=" + failure.Column.ToString(Inv) : "");
        }
        private static void Check(bool value, string code) { assertions++; if (!value) throw new Failure(code, 0, 0); }
        private static void CheckAt(bool value, string code, int row, int column) { assertions++; if (!value) throw new Failure(code, row, column); }
        private static bool ContainsNotSupported(Exception ex)
        { for (Exception current = ex; current != null; current = current.InnerException) if (current is NotSupportedException) return true; return false; }
        private static string Trim(string path)
        { string root = Path.GetPathRoot(path); return String.Equals(path, root, StringComparison.OrdinalIgnoreCase) ? root : path.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar); }
        private static string Absolute(string value)
        {
            Check(!String.IsNullOrWhiteSpace(value), "PRECONDITION_ABSOLUTE_ROOT"); string spelling = value.Replace('/', '\\');
            bool drive = spelling.Length >= 3 && Char.IsLetter(spelling[0]) && spelling[1] == ':' && spelling[2] == '\\';
            bool unc = spelling.StartsWith(@"\\", StringComparison.Ordinal) && !spelling.StartsWith(@"\\?\", StringComparison.Ordinal) && !spelling.StartsWith(@"\\.\", StringComparison.Ordinal);
            if (unc) { string[] names = spelling.Substring(2).Split('\\'); unc = names.Length >= 2 && names[0].Length > 0 && names[1].Length > 0; }
            Check(drive || unc, "PRECONDITION_FULLY_QUALIFIED_ROOT");
            string full = Path.GetFullPath(value), root = Path.GetPathRoot(full);
            foreach (string component in full.Substring(root.Length).Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries))
                Check(component.IndexOf(':') < 0 && !component.EndsWith(".", StringComparison.Ordinal) && !component.EndsWith(" ", StringComparison.Ordinal), "PRECONDITION_AMBIGUOUS_PATH_COMPONENT");
            return Trim(full);
        }
        private static bool Within(string ancestor, string path)
        { return String.Equals(ancestor, path, StringComparison.OrdinalIgnoreCase) || path.StartsWith(ancestor.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase); }
        private static void NoReparseAncestors(string path)
        {
            string current = path;
            while (!String.IsNullOrEmpty(current))
            {
                if (Directory.Exists(current) || File.Exists(current)) Check((File.GetAttributes(current) & FileAttributes.ReparsePoint) == 0, "PRECONDITION_REPARSE_ROOT_COMPONENT");
                current = Path.GetDirectoryName(current);
            }
        }
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFileW(string fileName, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetFinalPathNameByHandleW(SafeFileHandle file, StringBuilder path, uint length, uint flags);
        private static string ProjectedPath(string path)
        {
            List<string> missing = new List<string>(); string existing = path;
            while (!Directory.Exists(existing) && !File.Exists(existing))
            {
                string component = Path.GetFileName(existing); Check(component.Length > 0, "PRECONDITION_RESOLVABLE_PATH_ANCESTOR"); missing.Add(component); existing = Path.GetDirectoryName(existing);
                Check(!String.IsNullOrEmpty(existing), "PRECONDITION_RESOLVABLE_PATH_ANCESTOR");
            }
            string physical;
            using (SafeFileHandle handle = CreateFileW(existing, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
            {
                Check(!handle.IsInvalid, "PRECONDITION_PATH_METADATA_ACCESS"); StringBuilder buffer = new StringBuilder(32768);
                uint length = GetFinalPathNameByHandleW(handle, buffer, (uint)buffer.Capacity, 0);
                Check(length > 0 && length < buffer.Capacity, "PRECONDITION_FINAL_PATH_AVAILABLE"); physical = buffer.ToString();
            }
            if (physical.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) physical = @"\\" + physical.Substring(8);
            else if (physical.StartsWith(@"\\?\", StringComparison.Ordinal)) physical = physical.Substring(4);
            for (int i = missing.Count - 1; i >= 0; i--) physical = Path.Combine(physical, missing[i]); return Trim(physical);
        }
        private static string Hash(string path)
        { using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)) using (SHA256 sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", ""); }
        private static Original Capture(string path)
        {
            Original item = new Original { Path = path, Length = new FileInfo(path).Length, Modified = File.GetLastWriteTimeUtc(path) };
            item.Hash = Hash(path); Check(new FileInfo(path).Length == item.Length && File.GetLastWriteTimeUtc(path) == item.Modified, "INPUT_CHANGED_DURING_SNAPSHOT"); return item;
        }
        private static void Unchanged(Original original, string code)
        { Check(File.Exists(original.Path) && new FileInfo(original.Path).Length == original.Length && File.GetLastWriteTimeUtc(original.Path) == original.Modified && Hash(original.Path) == original.Hash, code); }
        private static void VerifyOriginals(List<Original> originals)
        { foreach (Original original in originals) Unchanged(original, "ORIGINAL_HASH_OR_MTIME_CHANGED"); }
        private static bool ContainsPath(string[] paths, string path)
        { foreach (string candidate in paths) if (String.Equals(Path.GetFullPath(candidate), Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase)) return true; return false; }
        private static bool SameEntries(string[] a, string[] b)
        { if (a.Length != b.Length) return false; Array.Sort(a, StringComparer.Ordinal); Array.Sort(b, StringComparer.Ordinal); for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) return false; return true; }

        private static Package ReadPackage(string path)
        {
            Package result = new Package(); long expanded = 0;
            using (FileStream file = File.OpenRead(path)) using (ZipArchive archive = new ZipArchive(file, ZipArchiveMode.Read))
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    Check(!result.Parts.ContainsKey(entry.FullName), "PRECONDITION_DUPLICATE_ZIP_PART");
                    Check(entry.Length >= 0 && entry.Length <= Int32.MaxValue && expanded <= 1073741824L - entry.Length, "PRECONDITION_EXPANDED_PACKAGE_LIMIT"); expanded += entry.Length;
                    using (Stream source = entry.Open()) using (MemoryStream memory = new MemoryStream()) { source.CopyTo(memory); result.Parts.Add(entry.FullName, memory.ToArray()); }
                    if (entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase)) result.Vml = true;
                    if (entry.FullName.StartsWith("xl/revisions/", StringComparison.OrdinalIgnoreCase)) result.RevisionRecords = true;
                }
            foreach (Relation relation in Relations(result, ""))
                if (!relation.External && Relationship(relation.Type, "officeDocument")) { Check(result.BookPath == null, "PRECONDITION_MULTIPLE_WORKBOOKS"); result.BookPath = Resolve("", relation.Target); }
            Check(result.BookPath != null, "PRECONDITION_WORKBOOK_RELATION"); result.Book = Document(result.Parts, result.BookPath);
            result.BookRelations.AddRange(Relations(result, result.BookPath));
            foreach (Relation relation in result.BookRelations)
            {
                if (!relation.External && Relationship(relation.Type, "sharedStrings"))
                    foreach (XmlElement item in Elements(Document(result.Parts, Resolve(result.BookPath, relation.Target)), "si")) result.Shared.Add(DecodedRuns(item));
                if (!relation.External && Relationship(relation.Type, "calcChain")) { Check(result.ChainPath == null, "PRECONDITION_MULTIPLE_CALCULATION_CHAINS"); result.ChainPath = Resolve(result.BookPath, relation.Target); }
            }
            foreach (XmlElement element in Elements(result.Book, "sheet"))
            {
                string id = element.GetAttribute("id", Rel); if (id.Length == 0) id = element.GetAttribute("id", StrictRel);
                Sheet sheet = new Sheet { Id = element.GetAttribute("sheetId"), Name = element.GetAttribute("name") };
                foreach (Relation relation in result.BookRelations) if (relation.Id == id && !relation.External && Relationship(relation.Type, "worksheet")) sheet.Path = Resolve(result.BookPath, relation.Target);
                Check(sheet.Path != null && sheet.Id.Length > 0 && sheet.Name.Length > 0, "PRECONDITION_WORKSHEET_RELATION"); result.Sheets.Add(sheet);
            }
            Check(result.Sheets.Count > 0, "PRECONDITION_WORKSHEETS_MISSING");
            foreach (string name in result.Parts.Keys)
                if (name.EndsWith(".rels", StringComparison.Ordinal))
                    foreach (XmlElement relation in ExactElements(Document(result.Parts, name), PackageRel, "Relationship"))
                    {
                        string type = relation.GetAttribute("Type");
                        if (Relationship(type, "comments")) result.Comments = true;
                        if (Relationship(type, "vmlDrawing")) result.Vml = true;
                        if (Relationship(type, "revisionHeaders") || Relationship(type, "revisionLog") || Relationship(type, "userNames")) result.RevisionRecords = true;
                    }
            result.Target = Document(result.Parts, result.Sheets[0].Path); result.Rows = ReadRows(result.Target); return result;
        }
        private static bool Relationship(string type, string suffix) { return type == Rel + "/" + suffix || type == StrictRel + "/" + suffix; }
        private static List<Relation> Relations(Package package, string owner)
        {
            string path = owner.Length == 0 ? "_rels/.rels" : owner.Substring(0, owner.LastIndexOf('/') + 1) + "_rels/" + owner.Substring(owner.LastIndexOf('/') + 1) + ".rels";
            List<Relation> result = new List<Relation>(); if (!package.Parts.ContainsKey(path)) return result;
            foreach (XmlElement item in ExactElements(Document(package.Parts, path), PackageRel, "Relationship")) result.Add(new Relation { Id = item.GetAttribute("Id"), Type = item.GetAttribute("Type"), Target = item.GetAttribute("Target"), External = item.GetAttribute("TargetMode") == "External" }); return result;
        }
        private static string Resolve(string owner, string target)
        {
            Uri root = new Uri("http://independent.invalid/"); Uri resolved = new Uri(new Uri(root, owner), target);
            Check(resolved.Host == root.Host && String.IsNullOrEmpty(resolved.Query) && String.IsNullOrEmpty(resolved.Fragment), "PRECONDITION_EXTERNAL_OR_INVALID_PART");
            return Uri.UnescapeDataString(resolved.AbsolutePath.TrimStart('/'));
        }
        private static XmlDocument Document(Dictionary<string, byte[]> parts, string path)
        {
            Check(parts.ContainsKey(path), "PRECONDITION_MISSING_XML_PART"); XmlDocument document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (MemoryStream stream = new MemoryStream(parts[path], false)) using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null })) document.Load(reader); return document;
        }
        private static bool IsMain(XmlNode node) { return node.NamespaceURI == Main || node.NamespaceURI == StrictMain; }
        private static List<XmlElement> Elements(XmlNode node, string local)
        { List<XmlElement> result = new List<XmlElement>(); foreach (XmlNode item in node.SelectNodes(".//*[local-name()='" + local + "']")) if (IsMain(item)) result.Add((XmlElement)item); return result; }
        private static List<XmlElement> ExactElements(XmlNode node, string ns, string local)
        { List<XmlElement> result = new List<XmlElement>(); foreach (XmlNode item in node.SelectNodes(".//*[local-name()='" + local + "']")) if (item.NamespaceURI == ns) result.Add((XmlElement)item); return result; }
        private static List<XmlElement> Children(XmlNode node, string local, string ns)
        { List<XmlElement> result = new List<XmlElement>(); foreach (XmlNode item in node.ChildNodes) if (item is XmlElement && item.LocalName == local && (ns == null ? IsMain(item) : item.NamespaceURI == ns)) result.Add((XmlElement)item); return result; }
        private static XmlElement OnlyChild(XmlNode node, string local, string ns)
        { List<XmlElement> result = Children(node, local, ns); Check(result.Count == 1, "PRECONDITION_XML_CHILD_COUNT"); return result[0]; }
        private static XmlElement OptionalChild(XmlNode node, string local)
        { List<XmlElement> result = Children(node, local, null); Check(result.Count <= 1, "PRECONDITION_XML_CHILD_COUNT"); return result.Count == 0 ? null : result[0]; }
        private static List<Row> ReadRows(XmlDocument document)
        {
            List<XmlElement> data = Elements(document, "sheetData"); Check(data.Count == 1, "PRECONDITION_SHEET_DATA");
            List<Row> result = new List<Row>(); int previous = 0;
            foreach (XmlElement element in Children(data[0], "row", null))
            {
                int number = element.HasAttribute("r") ? Integer(element.GetAttribute("r"), 1, 1048576) : previous + 1;
                Check(number > previous, "PRECONDITION_ROW_ORDER"); previous = number; Row row = new Row { Number = number, Xml = element }; int column = 0;
                foreach (XmlElement cell in Children(element, "c", null))
                {
                    int current = column + 1;
                    if (cell.HasAttribute("r")) { Rect coordinate = Area(cell.GetAttribute("r")); Check(coordinate.Left == coordinate.Right && coordinate.Top == number && coordinate.Bottom == number, "PRECONDITION_CELL_ROW"); current = coordinate.Left; }
                    Check(current > column && current <= 16384, "PRECONDITION_CELL_ORDER"); column = current; row.Cells.Add(column, cell);
                }
                result.Add(row);
            }
            return result;
        }
        private static int Integer(string text, int min, int max)
        { int value; Check(Int32.TryParse(text, NumberStyles.None, Inv, out value) && value >= min && value <= max, "PRECONDITION_INTEGER"); return value; }
        private static string DecodedRuns(XmlElement parent)
        {
            StringBuilder result = new StringBuilder();
            foreach (XmlElement text in Children(parent, "t", null)) result.Append(text.InnerText);
            foreach (XmlElement run in Children(parent, "r", null)) foreach (XmlElement text in Children(run, "t", null)) result.Append(text.InnerText);
            return DecodeText(result.ToString());
        }
        private static string DecodeText(string value)
        { return Regex.Replace(value, "_x([0-9A-Fa-f]{4})_", delegate(Match match) { return ((char)Int32.Parse(match.Groups[1].Value, NumberStyles.HexNumber, Inv)).ToString(); }); }
        private static string LogicalValue(Package package, XmlElement cell)
        {
            string type = cell.GetAttribute("t"); XmlElement value = OptionalChild(cell, "v");
            if (type == "inlineStr") { XmlElement inline = OptionalChild(cell, "is"); return inline == null ? "" : DecodedRuns(inline); }
            if (type == "s") { Check(value != null, "PRECONDITION_SHARED_STRING_VALUE"); int index = Integer(value.InnerText, 0, Int32.MaxValue); Check(index < package.Shared.Count, "PRECONDITION_SHARED_STRING_INDEX"); return package.Shared[index]; }
            return value == null ? "" : type == "str" ? DecodeText(value.InnerText) : value.InnerText;
        }
        private static int DataWidth(Package package)
        { int width = 0; foreach (Row row in package.Rows) foreach (KeyValuePair<int, XmlElement> cell in row.Cells) if (OptionalChild(cell.Value, "f") != null || cell.Value.GetAttribute("t") == "e" || LogicalValue(package, cell.Value).Length > 0) width = Math.Max(width, cell.Key); return width; }
        private static bool BlankHeader(string value)
        {
            if (String.IsNullOrEmpty(value)) return true;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i]; if (c == '\u200C' || c == '\u200D') return false;
                bool pair = Char.IsHighSurrogate(c) && i + 1 < value.Length && Char.IsLowSurrogate(value[i + 1]);
                UnicodeCategory category = pair ? Char.GetUnicodeCategory(value, i) : Char.GetUnicodeCategory(c);
                if (!Char.IsWhiteSpace(c) && category != UnicodeCategory.Control && category != UnicodeCategory.Format) return false;
                if (pair) i++;
            }
            return true;
        }
        private static void VerifyImportedHeaders(Package package, IList<string> headers)
        {
            Check(package.Rows.Count > 0 && package.Rows[0].Number == 1, "PRECONDITION_STORED_HEADER_ROW"); int width = 0;
            foreach (KeyValuePair<int, XmlElement> cell in package.Rows[0].Cells) if (OptionalChild(cell.Value, "f") != null || LogicalValue(package, cell.Value).Length > 0) width = Math.Max(width, cell.Key);
            Check(headers.Count >= width && headers.Count <= 256, "INSPECT_HEADER_WIDTH");
            for (int c = 1; c <= headers.Count; c++) { XmlElement cell; string actual = package.Rows[0].Cells.TryGetValue(c, out cell) ? LogicalValue(package, cell) : ""; CheckAt(actual == headers[c - 1], "INSPECT_HEADER_LOGICAL_VALUE", 1, c); }
        }
        // Independent formula, XML, range and metadata oracles follow. No production-private helper is called.
        private static void AddCoverage(Stats total, Stats item)
        {
            total.AbsPath += item.AbsPath; total.CalcFeatures += item.CalcFeatures; total.FilterNames += item.FilterNames;
            total.Duplicate += item.Duplicate; total.Unique += item.Unique; total.Plain += item.Plain; total.Extended += item.Extended;
        }
        private static string CoverageGaps(Stats coverage)
        {
            List<string> gaps = new List<string>();
            if (coverage.AbsPath == 0) gaps.Add("absPath");
            if (coverage.CalcFeatures == 0) gaps.Add("calcFeatures");
            if (coverage.FilterNames == 0) gaps.Add("FilterDatabase");
            if (coverage.Plain == 0) gaps.Add("ordinaryDV");
            if (coverage.Extended == 0) gaps.Add("x14DV");
            if (coverage.Unique == 0) gaps.Add("uniqueCF");
            if (coverage.Duplicate == 0) gaps.Add("duplicateCF");
            return gaps.Count == 0 ? "none" : String.Join(",", gaps.ToArray());
        }
        private static void CountFeatures(Package package, Stats stats)
        {
            List<XmlElement> formulas = FormulaCells(package); stats.Formulas = formulas.Count;
            stats.Chain = ChainCells(package).Count;
            foreach (XmlElement item in Elements(package.Target, "conditionalFormatting"))
            {
                stats.Cf += Children(item, "cfRule", null).Count;
                foreach (XmlElement rule in Children(item, "cfRule", null))
                {
                    string type = rule.GetAttribute("type"); if (type == "duplicateValues") stats.Duplicate++;
                    if (type == "uniqueValues") stats.Unique++;
                }
            }
            XmlElement validations = OptionalChild(OnlyChild(package.Target, "worksheet", package.Target.DocumentElement.NamespaceURI), "dataValidations");
            if (validations != null) stats.Plain = Children(validations, "dataValidation", null).Count;
            foreach (XmlElement item in X14Validations(package.Target)) stats.Extended++;
            stats.AbsPath = ExactElements(package.Book, X15ac, "absPath").Count;
            stats.CalcFeatures = package.Book.SelectNodes(".//*[local-name()='calcFeatures']").Count;
            foreach (XmlElement item in Elements(package.Book, "definedName")) if (item.GetAttribute("name") == "_xlnm._FilterDatabase") stats.FilterNames++;
            stats.RevisionPointers = ExactElements(package.Book, Revision, "revisionPtr").Count;
        }
        private static List<XmlElement> FormulaCells(Package package)
        {
            List<XmlElement> result = new List<XmlElement>();
            foreach (Sheet sheet in package.Sheets)
                foreach (XmlElement cell in Elements(Document(package.Parts, sheet.Path), "c"))
                    if (OptionalChild(cell, "f") != null) result.Add(cell);
            return result;
        }
        private static List<string> FormulaKeys(Package package)
        {
            List<string> result = new List<string>();
            foreach (Sheet sheet in package.Sheets)
            {
                XmlDocument document = Document(package.Parts, sheet.Path);
                foreach (XmlElement cell in Elements(document, "c"))
                {
                    XmlElement formula = OptionalChild(cell, "f"); if (formula == null) continue;
                    string reference = cell.GetAttribute("r"); Check(reference.Length > 0, "FORMULA_REFERENCE_MISSING");
                    string expression = formula.InnerText; Check(IsArithmetic(expression), "FORMULA_OUTSIDE_NUMERIC_ARITHMETIC");
                    Check(OptionalChild(cell, "v") != null, "FORMULA_CACHE_MISSING"); Rect area = Area(reference);
                    Check(area.Left == area.Right && area.Top == area.Bottom, "FORMULA_NOT_CELL");
                    result.Add(sheet.Id + "|" + Column(area.Left) + area.Top.ToString(Inv));
                }
            }
            result.Sort(StringComparer.Ordinal); return result;
        }
        private static List<string> ChainCells(Package package)
        {
            List<string> result = new List<string>(); if (package.ChainPath == null) return result;
            XmlDocument chain = Document(package.Parts, package.ChainPath); string inheritedSheet = package.Sheets[0].Id;
            HashSet<string> found = new HashSet<string>(StringComparer.Ordinal);
            foreach (XmlElement cell in Elements(chain, "c"))
            {
                string reference = cell.GetAttribute("r"), sheetId = cell.GetAttribute("i");
                Check(reference.Length > 0, "CALC_CHAIN_REFERENCE_MISSING");
                if (sheetId.Length == 0) sheetId = inheritedSheet; else inheritedSheet = sheetId;
                bool known = false; foreach (Sheet sheet in package.Sheets) if (sheet.Id == sheetId) known = true;
                Check(known, "CALC_CHAIN_SHEET_BINDING"); Rect area = Area(reference); Check(area.Left == area.Right && area.Top == area.Bottom, "CALC_CHAIN_NOT_CELL");
                string key = sheetId + "|" + Column(area.Left) + area.Top.ToString(Inv); Check(found.Add(key), "CALC_CHAIN_DUPLICATE"); result.Add(key);
            }
            result.Sort(StringComparer.Ordinal); return result;
        }
        private static void VerifyFormulasAndChain(Package package, int keep, int expected, Stats stats)
        {
            List<string> formulas = FormulaKeys(package), chain = ChainCells(package);
            Check(formulas.Count == expected, "FORMULA_COUNT_EXPECTATION");
            Check(expected == 0 ? package.ChainPath == null : package.ChainPath != null, "CALC_CHAIN_PRESENCE_EXPECTATION");
            Check(chain.Count == formulas.Count, "CALC_CHAIN_COUNT");
            for (int i = 0; i < formulas.Count; i++) Check(formulas[i] == chain[i], "CALC_CHAIN_FORMULA_LOCATION");
            stats.Formulas = formulas.Count; stats.Chain = chain.Count;
            foreach (XmlElement cell in FormulaCells(package))
            {
                XmlElement formula = OptionalChild(cell, "f"); Check(formula != null && IsArithmetic(formula.InnerText), "FORMULA_EXPRESSION");
                Check(OptionalChild(cell, "v") != null, "FORMULA_CACHE");
            }
        }
        private static bool IsArithmetic(string expression)
        {
            if (String.IsNullOrWhiteSpace(expression) || expression.IndexOfAny(new[] { '+', '-', '*', '/' }) < 0) return false;
            for (int i = 0; i < expression.Length; i++)
            {
                char c = expression[i];
                if (!(Char.IsDigit(c) || Char.IsWhiteSpace(c) || c == '.' || c == '+' || c == '-' || c == '*' || c == '/' || c == '(' || c == ')')) return false;
            }
            return true;
        }
        private static void ValidateRuleKinds(XmlDocument target)
        {
            foreach (XmlElement rule in Elements(target, "cfRule"))
            {
                string type = rule.GetAttribute("type");
                Check(type == "duplicateValues" || type == "uniqueValues", "CF_RULE_NOT_VALUE_ONLY");
                Check(Children(rule, "formula", null).Count == 0, "CF_RULE_NOT_VALUE_ONLY");
            }
            foreach (XmlElement validation in Children(OnlyChild(target, "worksheet", target.DocumentElement.NamespaceURI), "dataValidations", null))
                foreach (XmlElement item in Children(validation, "dataValidation", null)) Check(item.GetAttribute("type") == "list", "ORDINARY_VALIDATION_NOT_LIST");
            foreach (XmlElement validation in X14Validations(target)) Check(validation.GetAttribute("type") == "list", "X14_VALIDATION_NOT_LIST");
        }
        private static List<XmlElement> X14Validations(XmlDocument target)
        {
            List<XmlElement> result = new List<XmlElement>();
            foreach (XmlNode node in target.SelectNodes(".//*[local-name()='dataValidation' and namespace-uri()='" + X14 + "']")) result.Add((XmlElement)node);
            return result;
        }

        private static Rect Area(string text)
        {
            Check(!String.IsNullOrEmpty(text), "RANGE_MISSING");
            string[] pair = text.Split(':'); Check(pair.Length == 1 || pair.Length == 2, "RANGE_NOT_RECTANGLE");
            int c1, r1, c2, r2; Coordinate(pair[0], out c1, out r1); Coordinate(pair[pair.Length - 1], out c2, out r2);
            Check(c1 <= c2 && r1 <= r2, "RANGE_REVERSED"); return new Rect(c1, r1, c2, r2);
        }
        private static void Coordinate(string text, out int column, out int row)
        {
            Match match = Regex.Match(text ?? "", @"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$");
            Check(match.Success, "RANGE_INVALID_COORDINATE"); column = 0;
            foreach (char c in match.Groups[1].Value.ToUpperInvariant()) column = column * 26 + c - 'A' + 1;
            Check(column >= 1 && column <= 16384, "RANGE_COLUMN_LIMIT"); row = Integer(match.Groups[2].Value, 1, 1048576);
        }
        private static string Column(int number)
        {
            Check(number >= 1 && number <= 16384, "COLUMN_LIMIT"); string result = "";
            while (number > 0) { number--; result = (char)('A' + number % 26) + result; number /= 26; } return result;
        }
        private static Rect Intersection(Rect area, int keep)
        {
            // Data/rule ranges are rectangle intersections, never endpoint clamping onto the last retained business column.
            return area.Left > keep ? null : new Rect(area.Left, area.Top, Math.Min(area.Right, keep), area.Bottom);
        }
        private static string RangeList(string text, int keep, bool intersect)
        {
            Check(!String.IsNullOrWhiteSpace(text), "RANGE_LIST_EMPTY"); List<string> result = new List<string>();
            foreach (string token in text.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                Rect area = Area(token); if (intersect) area = Intersection(area, keep); if (area != null) result.Add(area.Key());
            }
            return String.Join(" ", result.ToArray());
        }
        private static string AbsoluteRange(Rect area)
        { return "$" + Column(area.Left) + "$" + area.Top.ToString(Inv) + ":$" + Column(area.Right) + "$" + area.Bottom.ToString(Inv); }
        private static string NamedRange(string expression, IList<Sheet> sheets, int local, int keep, bool intersect)
        {
            int bang = expression == null ? -1 : expression.LastIndexOf('!'); Check(bang > 0 && bang < expression.Length - 1, "FILTER_NAME_NOT_SHEET_RECTANGLE");
            string spelling = expression.Substring(0, bang), sheet = spelling;
            if (spelling.StartsWith("'", StringComparison.Ordinal))
            {
                Check(Regex.IsMatch(spelling, @"^'(?:[^']|'')+'$"), "FILTER_NAME_QUOTING"); sheet = spelling.Substring(1, spelling.Length - 2).Replace("''", "'");
            }
            else Check(spelling.IndexOfAny(new[] { '[', ']', '\'', '!', ',', '(', ')' }) < 0, "FILTER_NAME_UNSAFE_BINDING");
            Check(local >= 0 && local < sheets.Count && sheet == sheets[local].Name, "FILTER_NAME_SHEET_BINDING");
            Rect area = Area(expression.Substring(bang + 1)); if (intersect) area = Intersection(area, keep);
            return area == null ? null : "'" + sheet.Replace("'", "''") + "'!" + AbsoluteRange(area);
        }
        private static bool BytesEqual(byte[] a, byte[] b)
        { if (a.Length != b.Length) return false; for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) return false; return true; }
        private static string Attributes(XmlElement element, params string[] excluded)
        {
            List<string> values = new List<string>();
            foreach (XmlAttribute attribute in element.Attributes)
            {
                if (attribute.NamespaceURI == "http://www.w3.org/2000/xmlns/" || attribute.Name == "xmlns") continue;
                bool skip = false; foreach (string name in excluded) if (attribute.NamespaceURI.Length == 0 && attribute.LocalName == name) skip = true;
                if (!skip) values.Add(attribute.NamespaceURI + "\0" + attribute.LocalName + "\0" + attribute.Value);
            }
            values.Sort(StringComparer.Ordinal); StringBuilder result = new StringBuilder(); foreach (string value in values) Token(result, value); return result.ToString();
        }
        private static void Token(StringBuilder result, string value)
        { result.Append(value.Length.ToString(Inv)).Append(':').Append(value); }
        private static string Canonical(XmlNode node, bool raw)
        { StringBuilder result = new StringBuilder(); Canonical(node, raw, result); return result.ToString(); }
        private static void Canonical(XmlNode node, bool raw, StringBuilder result)
        {
            XmlElement element = node as XmlElement;
            if (element != null)
            {
                Token(result, "element"); Token(result, element.NamespaceURI); Token(result, element.LocalName); Token(result, Attributes(element));
                bool content = raw || element.GetAttribute("space", "http://www.w3.org/XML/1998/namespace") == "preserve" ||
                    element.LocalName == "t" || element.LocalName == "v" || element.LocalName == "f" || element.LocalName == "formula1" || element.LocalName == "formula2";
                foreach (XmlNode child in element.ChildNodes) Canonical(child, content, result); Token(result, "end"); return;
            }
            if (node is XmlDocument) { foreach (XmlNode child in node.ChildNodes) if (!(child is XmlDeclaration)) Canonical(child, raw, result); return; }
            if (node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA || node.NodeType == XmlNodeType.Whitespace || node.NodeType == XmlNodeType.SignificantWhitespace)
            { if (raw || !String.IsNullOrWhiteSpace(node.Value)) { Token(result, "text"); Token(result, node.Value ?? ""); } return; }
            if (node.NodeType == XmlNodeType.Comment || node.NodeType == XmlNodeType.ProcessingInstruction)
            { Token(result, node.NodeType.ToString()); Token(result, node.Name); Token(result, node.Value ?? ""); return; }
            Check(node.NodeType == XmlNodeType.XmlDeclaration, "CANONICAL_UNSUPPORTED_NODE");
        }
        private static void VerifyParts(Package before, Package after)
        {
            Check(before.BookPath == after.BookPath && before.ChainPath == after.ChainPath && before.Parts.Count == after.Parts.Count, "PACKAGE_PART_STRUCTURE_CHANGED");
            Check(before.Sheets.Count == after.Sheets.Count, "PACKAGE_SHEET_COUNT_CHANGED");
            for (int i = 0; i < before.Sheets.Count; i++) Check(before.Sheets[i].Name == after.Sheets[i].Name && before.Sheets[i].Id == after.Sheets[i].Id && before.Sheets[i].Path == after.Sheets[i].Path, "PACKAGE_SHEET_BINDING_CHANGED");
            foreach (KeyValuePair<string, byte[]> part in before.Parts)
            {
                byte[] value; Check(after.Parts.TryGetValue(part.Key, out value), "PACKAGE_PART_PATH_CHANGED");
                if (part.Key != before.BookPath && part.Key != before.Sheets[0].Path) Check(BytesEqual(part.Value, value), "UNTOUCHED_EXPANDED_PART_CHANGED");
            }
        }
        private static void VerifyRows(Package before, Package after, IList<string> headers, int keep)
        {
            Check(before.Rows.Count == after.Rows.Count, "PHYSICAL_ROW_COUNT_CHANGED");
            for (int i = 0; i < before.Rows.Count; i++)
            {
                Row left = before.Rows[i], right = after.Rows[i]; CheckAt(left.Number == right.Number, "PHYSICAL_ROW_NUMBER_CHANGED", left.Number, 0);
                CheckAt(Attributes(left.Xml, "spans") == Attributes(right.Xml, "spans"), "RETAINED_ROW_ATTRIBUTES_CHANGED", left.Number, 0);
                VerifySpans(left.Xml, right.Xml, keep, left.Number);
                XmlElement a = (XmlElement)left.Xml.CloneNode(true), b = (XmlElement)right.Xml.CloneNode(true);
                foreach (XmlElement cell in Children(a, "c", null)) a.RemoveChild(cell); foreach (XmlElement cell in Children(b, "c", null)) b.RemoveChild(cell);
                a.RemoveAttribute("spans"); b.RemoveAttribute("spans"); CheckAt(Canonical(a, false) == Canonical(b, false), "NONCELL_ROW_XML_CHANGED", left.Number, 0);
                if (left.Number == 1)
                {
                    CheckAt(right.Cells.Count == keep, "HEADER_CELL_COUNT", 1, 0);
                    for (int c = 1; c <= keep; c++)
                    {
                        XmlElement oldCell, cell; left.Cells.TryGetValue(c, out oldCell); CheckAt(right.Cells.TryGetValue(c, out cell), "HEADER_CELL_MISSING", 1, c);
                        CheckAt(cell.GetAttribute("r") == Column(c) + "1" && cell.GetAttribute("t") == "inlineStr" && OptionalChild(cell, "f") == null && LogicalValue(after, cell) == headers[c - 1], "HEADER_VALUE_TYPE_OR_POSITION", 1, c);
                        CheckAt(Attributes(cell, "r", "t") == (oldCell == null ? "" : Attributes(oldCell, "r", "t")), "HEADER_STYLE_OR_METADATA_CHANGED", 1, c);
                    }
                }
                else
                {
                    int retained = 0;
                    foreach (KeyValuePair<int, XmlElement> cell in left.Cells)
                    {
                        if (cell.Key > keep) continue; retained++; XmlElement actual;
                        CheckAt(right.Cells.TryGetValue(cell.Key, out actual), "RETAINED_CELL_MISSING", left.Number, cell.Key);
                        CheckAt(Canonical(cell.Value, true) == Canonical(actual, true), "RETAINED_RAW_CELL_CHANGED", left.Number, cell.Key);
                    }
                    CheckAt(right.Cells.Count == retained, "BODY_EXTRA_OR_DELETED_COLUMN_CELL", left.Number, 0);
                }
                foreach (int column in right.Cells.Keys) CheckAt(column <= keep, "DELETED_COLUMN_SURVIVED", right.Number, column);
            }
        }
        private static void VerifySpans(XmlElement before, XmlElement after, int keep, int row)
        {
            if (!after.HasAttribute("spans")) return;
            CheckAt(before.HasAttribute("spans"), "ROW_SPANS_ADDED", row, 0); List<string> expected = new List<string>();
            foreach (string part in before.GetAttribute("spans").Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string[] range = part.Split(':'); Check(range.Length == 2, "ROW_SPANS_INVALID"); int min = Integer(range[0], 1, 16384), max = Integer(range[1], min, 16384);
                if (min <= keep) expected.Add(min.ToString(Inv) + ":" + Math.Min(max, keep).ToString(Inv));
            }
            CheckAt(after.GetAttribute("spans") == String.Join(" ", expected.ToArray()), "ROW_SPANS_NOT_CLIPPED", row, 0);
        }
        private static void VerifyWorkbook(Package before, Package after, int keep)
        {
            XmlDocument expected = (XmlDocument)before.Book.CloneNode(true), actual = (XmlDocument)after.Book.CloneNode(true);
            foreach (XmlElement pointer in ExactElements(expected, Revision, "revisionPtr")) pointer.ParentNode.RemoveChild(pointer);
            Check(ExactElements(actual, Revision, "revisionPtr").Count == 0, "STALE_REVISION_POINTER_SURVIVED");
            NormalizeFilterNames(expected, before.Sheets, keep, true); NormalizeFilterNames(actual, after.Sheets, keep, false);
            PruneEmpty(expected); PruneEmpty(actual);
            Check(Canonical(expected, false) == Canonical(actual, false), "WORKBOOK_METADATA_CHANGED_OUTSIDE_ALLOWED_MAPPING");
        }
        private static void NormalizeFilterNames(XmlDocument document, IList<Sheet> sheets, int keep, bool intersect)
        {
            foreach (XmlElement name in Elements(document, "definedName"))
            {
                if (name.GetAttribute("name") != "_xlnm._FilterDatabase") continue;
                Check(name.HasAttribute("localSheetId"), "FILTER_NAME_LOCAL_BINDING_MISSING"); int local = Integer(name.GetAttribute("localSheetId"), 0, sheets.Count - 1);
                if (local != 0) continue; string mapped = NamedRange(name.InnerText, sheets, local, keep, intersect);
                if (mapped == null) name.ParentNode.RemoveChild(name); else name.InnerText = mapped;
            }
        }
        private static void VerifySheetMetadata(Package before, Package after, int keep)
        {
            XmlDocument expected = (XmlDocument)before.Target.CloneNode(true), actual = (XmlDocument)after.Target.CloneNode(true);
            foreach (XmlElement data in Elements(expected, "sheetData")) data.ParentNode.RemoveChild(data);
            foreach (XmlElement data in Elements(actual, "sheetData")) data.ParentNode.RemoveChild(data);
            int last = before.Rows.Count == 0 ? 1 : Math.Max(1, before.Rows[before.Rows.Count - 1].Number);
            foreach (XmlElement dimension in Elements(expected, "dimension")) dimension.SetAttribute("ref", new Rect(1, 1, keep, last).Key());
            foreach (XmlElement dimension in Elements(actual, "dimension")) dimension.SetAttribute("ref", Area(dimension.GetAttribute("ref")).Key());
            NormalizeColumns(expected, keep, true); NormalizeColumns(actual, keep, false);
            NormalizeFilters(expected, keep, true); NormalizeFilters(actual, keep, false);
            NormalizeRules(expected, keep, true); NormalizeRules(actual, keep, false);
            NormalizeViews(expected, keep, true); NormalizeViews(actual, keep, false);
            PruneEmpty(expected); PruneEmpty(actual);
            Check(Canonical(expected, false) == Canonical(actual, false), "SHEET_METADATA_CHANGED_OUTSIDE_ALLOWED_MAPPING");
        }
        private static void NormalizeColumns(XmlDocument document, int keep, bool intersect)
        {
            foreach (XmlElement column in Elements(document, "col"))
            {
                int min = Integer(column.GetAttribute("min"), 1, 16384), max = Integer(column.GetAttribute("max"), min, 16384);
                if (intersect && min > keep) column.ParentNode.RemoveChild(column);
                else { column.SetAttribute("min", min.ToString(Inv)); column.SetAttribute("max", (intersect ? Math.Min(max, keep) : max).ToString(Inv)); }
            }
        }
        private static void NormalizeFilters(XmlDocument document, int keep, bool intersect)
        {
            foreach (XmlElement filter in Elements(document, "autoFilter"))
            {
                Rect area = Area(filter.GetAttribute("ref")); if (intersect) area = Intersection(area, keep);
                if (area == null) { filter.ParentNode.RemoveChild(filter); continue; } filter.SetAttribute("ref", area.Key());
                if (intersect) foreach (XmlElement column in Children(filter, "filterColumn", null))
                    if (Integer(column.GetAttribute("colId"), 0, 16383) >= area.Right - area.Left + 1) filter.RemoveChild(column);
            }
            foreach (XmlElement sort in Elements(document, "sortState"))
            {
                Rect area = Area(sort.GetAttribute("ref")); if (intersect) area = Intersection(area, keep);
                Check(area != null, "SORT_STATE_DELETED"); sort.SetAttribute("ref", area.Key());
                foreach (XmlElement condition in Children(sort, "sortCondition", null))
                {
                    Rect key = Area(condition.GetAttribute("ref")); Check(!intersect || key.Right <= keep, "SORT_KEY_DELETED"); condition.SetAttribute("ref", key.Key());
                }
            }
        }
        private static void NormalizeRules(XmlDocument document, int keep, bool intersect)
        {
            foreach (XmlElement block in Elements(document, "conditionalFormatting"))
            {
                string ranges = RangeList(block.GetAttribute("sqref"), keep, intersect);
                if (ranges.Length == 0) block.ParentNode.RemoveChild(block); else block.SetAttribute("sqref", ranges);
            }
            foreach (XmlElement container in Elements(document, "dataValidations")) NormalizeValidationContainer(container, Main, keep, intersect);
            foreach (XmlElement container in ExactElements(document, X14, "dataValidations"))
            {
                Check(container.ParentNode is XmlElement && ((XmlElement)container.ParentNode).GetAttribute("uri") == ValidationUri, "X14_VALIDATION_EXTENSION_BINDING");
                NormalizeValidationContainer(container, X14, keep, intersect);
            }
        }
        private static void NormalizeValidationContainer(XmlElement container, string ns, int keep, bool intersect)
        {
            if (IsMain(container)) ns = container.NamespaceURI;
            List<XmlElement> validations = Children(container, "dataValidation", ns);
            if (!intersect && container.HasAttribute("count")) Check(Integer(container.GetAttribute("count"), 0, Int32.MaxValue) == validations.Count, "VALIDATION_COUNT_STALE");
            foreach (XmlElement validation in validations)
            {
                string ranges; XmlElement sqref = null;
                if (ns == X14) sqref = OnlyChild(validation, "sqref", Xm);
                ranges = RangeList(sqref == null ? validation.GetAttribute("sqref") : sqref.InnerText, keep, intersect);
                if (ranges.Length == 0) container.RemoveChild(validation);
                else if (sqref == null) validation.SetAttribute("sqref", ranges); else sqref.InnerText = ranges;
            }
            int count = Children(container, "dataValidation", ns).Count;
            if (container.HasAttribute("count")) container.SetAttribute("count", count.ToString(Inv));
        }
        private static void PruneEmpty(XmlDocument document)
        {
            bool changed;
            do
            {
                changed = false; List<XmlElement> candidates = new List<XmlElement>();
                foreach (XmlElement element in Elements(document, "dataValidations")) candidates.Add(element);
                foreach (XmlElement element in ExactElements(document, X14, "dataValidations")) candidates.Add(element);
                foreach (XmlElement element in Elements(document, "definedNames")) candidates.Add(element);
                foreach (XmlElement element in Elements(document, "cols")) candidates.Add(element);
                foreach (XmlElement element in Elements(document, "extLst")) candidates.Add(element);
                foreach (XmlElement element in Elements(document, "ext")) if (element.GetAttribute("uri") == ValidationUri) candidates.Add(element);
                foreach (XmlElement element in candidates)
                {
                    bool empty = true; foreach (XmlNode child in element.ChildNodes) if (child is XmlElement || !String.IsNullOrWhiteSpace(child.Value)) empty = false;
                    if (empty && element.ParentNode != null) { element.ParentNode.RemoveChild(element); changed = true; }
                }
            } while (changed);
        }
        private static string ViewRange(string text, int keep, bool map)
        {
            List<string> result = new List<string>();
            foreach (string part in text.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                Rect area = Area(part); if (map) area = new Rect(Math.Min(area.Left, keep), area.Top, Math.Min(area.Right, keep), area.Bottom); result.Add(area.Key());
            }
            Check(result.Count > 0, "VIEW_RANGE_EMPTY"); return String.Join(" ", result.ToArray());
        }
        private static string PaneName(string text, bool columns, bool rows)
        {
            Check(text == "topLeft" || text == "topRight" || text == "bottomLeft" || text == "bottomRight", "VIEW_PANE_NAME");
            bool right = columns && (text == "topRight" || text == "bottomRight"), bottom = rows && (text == "bottomLeft" || text == "bottomRight");
            return bottom ? right ? "bottomRight" : "bottomLeft" : right ? "topRight" : "topLeft";
        }
        private static double Split(string text)
        {
            double value; Check(Double.TryParse(text.Length == 0 ? "0" : text, NumberStyles.Float, Inv, out value) && !Double.IsNaN(value) && !Double.IsInfinity(value) && value >= 0, "VIEW_SPLIT_INVALID"); return value;
        }
        private static void NormalizeViews(XmlDocument document, int keep, bool map)
        {
            foreach (XmlElement view in Elements(document, "sheetView"))
            {
                List<XmlElement> panes = Children(view, "pane", null); Check(panes.Count <= 1, "VIEW_MULTIPLE_PANES");
                XmlElement pane = panes.Count == 0 ? null : panes[0]; bool columns = false, rows = false, frozen = false; int freezeColumns = 0, freezeRows = 0;
                if (pane != null)
                {
                    string state = pane.GetAttribute("state"); frozen = state == "frozen" || state == "frozenSplit";
                    double x = Split(pane.GetAttribute("xSplit")), y = Split(pane.GetAttribute("ySplit"));
                    if (frozen)
                    {
                        Check(x == Math.Truncate(x) && y == Math.Truncate(y), "VIEW_FROZEN_SPLIT_NOT_INTEGER");
                        freezeColumns = map ? Math.Min((int)x, keep) : (int)x; freezeRows = (int)y;
                        if (pane.HasAttribute("xSplit")) pane.SetAttribute("xSplit", freezeColumns.ToString(Inv));
                        if (pane.HasAttribute("ySplit")) pane.SetAttribute("ySplit", freezeRows.ToString(Inv));
                        columns = freezeColumns > 0; rows = freezeRows > 0;
                    }
                    else { columns = x > 0; rows = y > 0; }
                }
                foreach (XmlElement element in Children(view, "selection", null)) NormalizeViewElement(element, keep, map, columns, rows, false, false, 0, 0);
                NormalizeViewElement(view, keep, map, columns, rows, false, false, 0, 0);
                if (pane != null)
                {
                    NormalizeViewElement(pane, keep, map, columns, rows, true, frozen, freezeColumns, freezeRows);
                    if (map && !columns && !rows) view.RemoveChild(pane);
                }
            }
        }
        private static void NormalizeViewElement(XmlElement element, int keep, bool map, bool columns, bool rows, bool pane, bool frozen, int freezeColumns, int freezeRows)
        {
            foreach (string attribute in new[] { "topLeftCell", "activeCell", "sqref" })
            {
                if (!element.HasAttribute(attribute)) continue; string value = ViewRange(element.GetAttribute(attribute), keep, map);
                if (pane && frozen && attribute == "topLeftCell" && map)
                {
                    Rect area = Area(element.GetAttribute(attribute)); area = new Rect(Math.Max(Math.Min(area.Left, keep), freezeColumns + 1), Math.Max(area.Top, freezeRows + 1), Math.Max(Math.Min(area.Right, keep), freezeColumns + 1), Math.Max(area.Bottom, freezeRows + 1)); value = area.Key();
                }
                element.SetAttribute(attribute, value);
            }
            if (map && pane && frozen && !element.HasAttribute("topLeftCell") && (columns || rows)) element.SetAttribute("topLeftCell", new Rect(freezeColumns + 1, freezeRows + 1, freezeColumns + 1, freezeRows + 1).Key());
            string name = pane ? "activePane" : element.LocalName == "selection" ? "pane" : null;
            if (map && name != null && element.HasAttribute(name)) { if (!columns && !rows) element.RemoveAttribute(name); else element.SetAttribute(name, PaneName(element.GetAttribute(name), columns, rows)); }
        }

    }
}

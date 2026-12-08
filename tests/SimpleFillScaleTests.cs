using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using V = ExcelWorkbench.FillFixture.Value;
using S = ExcelWorkbench.FillFixture.Sheet;

namespace ExcelWorkbench
{
    // Explicit invocation only: TestRunner SimpleFillScaleTests. Root runs architectures sequentially.
    public static class SimpleFillScaleTests
    {
        private const int Rows = 100000, Columns = 20, PerSheet = 25000, SampleMs = 100;
        private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        private static void Check(bool value, string why) { FillFixture.Check(value, "scale: " + why); }
        private static string Id(int row) { return "00" + (1234567890000000L + row).ToString("D16", Inv); }
        private static string Value(int row) { return "000" + (876543210000000L + row).ToString("D15", Inv); }
        private static string[] Headers()
        {
            string[] result = new string[Columns];
            for (int c = 0; c < result.Length; c++) result[c] = c == 0 ? "Key" : c == 16 ? "Output" : "Column" + c.ToString("D2", Inv);
            return result;
        }
        private static V Original(int row, int column)
        {
            if (column == 0) return FillFixture.T(Id(row));
            if (column == 16) return HasExisting(row) ? FillFixture.T("old-" + Id(row)) : null;
            if (column == 2) return FillFixture.T("123456789012345678");
            if (column == 3) return FillFixture.T("=literal-not-formula-" + row.ToString(Inv));
            if (column == 4) return FillFixture.T("line\r\nvalue-" + row.ToString(Inv) + "-literal_x000D_");
            return FillFixture.T(("R" + row.ToString("D10", Inv) + "C" + column.ToString("D2", Inv)).PadRight(32, 'X'));
        }
        // Retain some existing values without conflating the precedence of unmatched and kept.
        private static bool HasExisting(int row) { return row % 97 == 0 && row % 10 != 0; }
        private static string ExpectedStatus(int row)
        {
            // Independent construction rule: no index or Preview data are consulted.
            if (HasExisting(row)) return SimpleFillWorkflowTests.Kept;
            if (row == 1002) return SimpleFillWorkflowTests.Conflict;
            if (row % 10 == 0 || row == 99991 || row == 99992) return SimpleFillWorkflowTests.Missing;
            return SimpleFillWorkflowTests.Filled;
        }
        private static V Expected(int row, int column)
        {
            if (column == Columns) return FillFixture.T(ExpectedStatus(row));
            if (column != 16) return Original(row, column);
            return ExpectedStatus(row) == SimpleFillWorkflowTests.Filled ? FillFixture.T(Value(row)) : Original(row, column);
        }
        private static S SourceSheet(string name, int offset, int key, int value, int filter)
        {
            string[] headers = Headers(); headers[key] = "SourceKey"; headers[value] = "Candidate"; headers[filter] = "Gate";
            return new S { Name = name, Headers = headers, RowCount = PerSheet, BodyColumns = Columns,
                Get = delegate(int row, int column)
                {
                    int index = offset + row;
                    // Two records in the last workbook replace two unique keys with one same-value
                    // duplicate and one different-value conflict. Their original target keys are absent.
                    int selectedKey = index == 99991 ? 1001 : index == 99992 ? 1002 : index;
                    if (column == key) return FillFixture.T(Id(selectedKey));
                    if (column == value) return FillFixture.T(Value(index == 99991 ? 1001 : index));
                    if (column == filter) return FillFixture.T(index % 10 == 0 ? "drop" : "keep");
                    return FillFixture.T("source-" + index.ToString("D6", Inv) + "-" + column.ToString("D2", Inv));
                } };
        }
        private static SimpleFillSource Select(string path, S sheet, int key, int value, int filter)
        {
            SimpleFillSource source = FillFixture.Source(path, sheet, key, value);
            source.Filter = new SimpleFillFilter { Enabled = true, Column = filter, Operator = FilterOperator.Equal, Value = " KEEP " }; return source;
        }
        private sealed class Metrics
        {
            internal double Seconds;
            internal long PrivatePeak, WorkingPeak, Samples;
        }
        private static Metrics Measure(string stage, Action action)
        {
            Metrics result = new Metrics(); object gate = new object(); Exception sampleFailure = null; bool correct = false;
            using (Process process = Process.GetCurrentProcess())
            {
                Action sample = delegate
                {
                    lock (gate)
                    {
                        try
                        {
                            process.Refresh(); result.PrivatePeak = Math.Max(result.PrivatePeak, process.PrivateMemorySize64);
                            result.WorkingPeak = Math.Max(result.WorkingPeak, process.WorkingSet64); result.Samples++;
                        }
                        catch (Exception ex) { if (sampleFailure == null) sampleFailure = ex; }
                    }
                };
                sample(); Stopwatch clock = Stopwatch.StartNew();
                using (ManualResetEvent ended = new ManualResetEvent(false))
                {
                    System.Threading.Timer timer = new System.Threading.Timer(delegate { sample(); }, null, SampleMs, SampleMs);
                    try { action(); correct = true; }
                    finally
                    {
                        clock.Stop(); timer.Dispose(ended); ended.WaitOne(); sample(); result.Seconds = clock.Elapsed.TotalSeconds;
                        Console.WriteLine("FILL SCALE stage=" + stage + " correctness=" + (correct ? "PASS" : "FAIL") + " actualSeconds=" + result.Seconds.ToString("F3", Inv) +
                            " sampledAbsolutePrivateMiB=" + (result.PrivatePeak / 1048576.0).ToString("F2", Inv) + " sampledAbsoluteWorkingMiB=" + (result.WorkingPeak / 1048576.0).ToString("F2", Inv) +
                            " sampleMs=" + SampleMs.ToString(Inv) + " samples=" + result.Samples.ToString(Inv) + "; sampled maxima, not guaranteed instantaneous peaks");
                    }
                }
                if (sampleFailure != null) throw new InvalidOperationException("Process memory sampling failed", sampleFailure);
            }
            return result;
        }
        public static void Run()
        {
            FillFixture.Assertions = 0; string root = FillFixture.Root("scale"); SimpleFillPlan plan = null;
            try
            {
                Console.WriteLine("FILL SCALE parameters targetRows=100000 targetColumns=20 sourceRowsTotal=100000 sourceWorkbooks=2 sourceSheets=4 rowsPerSourceSheet=25000 outputPhysicalColumn=Q maxIndexMiB=64 sampleMs=100");
                Console.WriteLine("FILL SCALE one engineering run per architecture; caller must execute architectures sequentially; OS cache NOT FLUSHED; host measurement is not Server2008/net46 certification");
                Console.WriteLine("FILL SCALE data exact18digit text keys/candidates; source filter drops every10th physical row; key1001 same-value duplicate; key1002 distinct-value conflict; originalkeys99991/99992 absent; existing output every97th nonfiltered key retained");
                Stopwatch generation = Stopwatch.StartNew();
                S target = new S { Name = "Target", Headers = Headers(), RowCount = Rows, BodyColumns = Columns, Get = Original };
                S a = SourceSheet("A", 0, 17, 2, 19), b = SourceSheet("B", PerSheet, 0, 7, 18), c = SourceSheet("C", PerSheet * 2, 5, 1, 19), d = SourceSheet("D", PerSheet * 3, 3, 16, 18);
                string tp = Path.Combine(root, "target.xlsx"), one = Path.Combine(root, "sources-one.xlsx"), two = Path.Combine(root, "sources-two.xlsx");
                FillFixture.WriteBook(tp, false, target); FillFixture.WriteBook(one, false, a, b); FillFixture.WriteBook(two, false, c, d); generation.Stop();
                Console.WriteLine("FILL SCALE generationSeconds=" + generation.Elapsed.TotalSeconds.ToString("F3", Inv) + " (excluded from Preview/Export/readback)");
                FillFixture.Stamp targetStamp = new FillFixture.Stamp(tp), oneStamp = new FillFixture.Stamp(one), twoStamp = new FillFixture.Stamp(two);
                long filled = 0, kept = 0, missing = 0, conflicts = 0;
                for (int r = 0; r < Rows; r++)
                {
                    string expected = ExpectedStatus(r);
                    if (expected == SimpleFillWorkflowTests.Filled) filled++; else if (expected == SimpleFillWorkflowTests.Kept) kept++;
                    else if (expected == SimpleFillWorkflowTests.Missing) missing++; else if (expected == SimpleFillWorkflowTests.Conflict) conflicts++;
                }
                Check(conflicts == 1 && filled + kept + missing + conflicts == Rows, "independent expected partition");
                Console.WriteLine("FILL SCALE expected filled=" + filled.ToString(Inv) + " kept=" + kept.ToString(Inv) + " notFound=" + missing.ToString(Inv) + " conflict=" + conflicts.ToString(Inv) + " review=0 sourceFiltered=10000");
                string cache = Path.Combine(root, "cache"); Directory.CreateDirectory(cache);
                SimpleFillRequest request = new SimpleFillRequest { Target = FillFixture.Select(tp, target), TargetKeyColumn = 0, OutputColumn = 16, TempDirectory = cache,
                    Sources = new List<SimpleFillSource> { Select(one, a, 17, 2, 19), Select(one, b, 0, 7, 18), Select(two, c, 5, 1, 19), Select(two, d, 3, 16, 18) } };
                SimpleFillWorkflow engine = new SimpleFillWorkflow();
                Metrics preview = Measure("Preview", delegate
                {
                    plan = engine.Preview(request, null, CancellationToken.None);
                    Check(plan.Rows == Rows && plan.SourceRows == Rows && plan.FilteredRows == 10000, "all source rows included before filtering");
                    Check(plan.FilledRows == filled && plan.KeptRows == kept && plan.NotFoundRows == missing && plan.ConflictRows == conflicts, "default exact duplicate policy counts");
                    Check(plan.ReviewRows == 0 && plan.EmptyKeyRows == 0 && plan.SourceRiskRows == 0 && plan.SourceEmptyValueRows == 0 && plan.SourceEmptyKeyRows == 0, "no invented risk or empty rows");
                    Check(plan.Preview.Count == 200 && plan.Warnings.Count <= 64, "bounded display summary");
                });
                string output = Path.Combine(root, "result.xlsx");
                Metrics export = Measure("Export", delegate
                {
                    SimpleFillOutcome outcome = engine.Export(plan, output, null, CancellationToken.None);
                    Check(outcome.Rows == Rows && outcome.FilledRows == filled && outcome.ReviewRows == 0 && outcome.OutputPath == Path.GetFullPath(output), "frozen export outcome");
                });
                List<string> headers = new List<string>(Headers()); headers.Add("回填状态");
                Metrics readback = Measure("independent-full-readback", delegate
                { FillFixture.Verify(output, headers, Rows, Expected); });
                plan.Dispose(); plan = null; FillFixture.EmptyCache(cache); targetStamp.AssertSame(); oneStamp.AssertSame(); twoStamp.AssertSame();
                Check(Directory.GetFiles(root, ".*.tmp.xlsx").Length == 0, "no uncommitted output");
                Console.WriteLine("FILL SCALE correctness=PASS independentReadbackRows=100000 independentReadbackCells=" + ((long)(Rows + 1) * (Columns + 1)).ToString(Inv) +
                    " assertions=" + FillFixture.Assertions.ToString(Inv) + " PreviewSeconds=" + preview.Seconds.ToString("F3", Inv) + " ExportSeconds=" + export.Seconds.ToString("F3", Inv) + " independentReadbackSeconds=" + readback.Seconds.ToString("F3", Inv) +
                    " maxSampledAbsolutePrivateMiB=" + (Math.Max(preview.PrivatePeak, Math.Max(export.PrivatePeak, readback.PrivatePeak)) / 1048576.0).ToString("F2", Inv) +
                    " maxSampledAbsoluteWorkingMiB=" + (Math.Max(preview.WorkingPeak, Math.Max(export.WorkingPeak, readback.WorkingPeak)) / 1048576.0).ToString("F2", Inv) + "; oneengineeringrun/cacheunflushed");
            }
            finally { if (plan != null) plan.Dispose(); Directory.Delete(root, true); }
        }
    }
}

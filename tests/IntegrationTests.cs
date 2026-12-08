using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    /// <summary>End-to-end acceptance tests using generated real OOXML workbooks.</summary>
    public static class IntegrationTests
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly IWorkbookIO Io = new WorkbookIO();

        private sealed class Value
        {
            public string Text;
            public bool Numeric;
            public uint Style;
            public static Value T(string value) { return new Value { Text = value ?? "", Numeric = false }; }
            public static Value N(string value, uint style) { return new Value { Text = value ?? "", Numeric = true, Style = style }; }
        }

        public static void Run()
        {
            string root = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-Integration-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            try
            {
                AppendFilters(root);
                MergeConditions(root);
                DuplicateCompositeAndLongText(root);
                LookupEachBRow(root);
                ScientificDisplayAndExactNumbers(root);
                InvisibleCharactersAndOverCleaning(root);
                ExportReloadsText(root);
                Console.WriteLine("IntegrationTests: PASS (real XLSX fixtures, small acceptance scenarios)");
            }
            finally { try { Directory.Delete(root, true); } catch { } }
        }

        /// <summary>Deterministic 100k x 20 workloads, including application export validation and independent result reload.</summary>
        public static void RunPerformance() { RunPerformance("all"); }
        public static void RunPerformance(string selection)
        {
            string root = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-Perf-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            try
            {
                const int rows = 100000;
                List<string> headers = PerfHeaders();
                bool all = String.Equals(selection, "all", StringComparison.OrdinalIgnoreCase);
                bool recognized = all;
                foreach (TaskMode mode in new[] { TaskMode.Append, TaskMode.Merge, TaskMode.Duplicates, TaskMode.Lookup })
                {
                    if (!all && !String.Equals(selection, mode.ToString(), StringComparison.OrdinalIgnoreCase)) continue;
                    recognized = true;
                    string input = Path.Combine(root, mode + "-input.xlsx");
                    CreateWorkbook(input, headers, rows, delegate(int r, int col) { return PerformanceValue(mode, false, r, col); });
                    JobConfig config = PerfConfig(mode, Path.Combine(root, mode + "-output.xlsx"), headers, root);
                    config.Inputs.Clear();
                    config.Inputs.Add(Input(input, mode == TaskMode.Lookup ? "A" : "Input", config.Columns));
                    if (mode == TaskMode.Lookup)
                    {
                        string b = Path.Combine(root, "lookup-B-100k.xlsx");
                        CreateWorkbook(b, headers, rows, delegate(int r, int col) { return PerformanceValue(mode, true, r, col); });
                        config.Inputs.Add(Input(b, "B", config.Columns));
                    }
                    Console.WriteLine("WORKLOAD mode=" + mode + " rowsPerSide=100000 columns=20 deterministic=true meanCharsAbout=30.95 bufferMiB=" + config.MemoryBudgetMb);
                    JobResult result = null;
                    Measure(mode + " 100k x 20 including export", delegate { result = RunAndExport(config); });
                    ValidatePerformanceResult(config, result);
                    Directory.Delete(result.WorkDirectory, true);
                }
                Check(recognized, "unknown performance selection: " + selection);
                Console.WriteLine("Performance fixture completed. Host measurements are not Server 2008 acceptance evidence; OS cache was not flushed.");
            }
            finally { try { Directory.Delete(root, true); } catch { } }
        }

        public static void GenerateSamples(string directory)
        {
            string root = Path.GetFullPath(directory); Directory.CreateDirectory(root);
            string a = Path.Combine(root, "sample-A.xlsx"), b = Path.Combine(root, "sample-B.xlsx");
            string[] headers = { "ID", "Name", "Amount", "Status", "Date" };
            CreateWorkbook(a, headers, new[] {
                new[] { Value.T("001"), Value.T("Alice"), Value.N("10", 0), Value.T("active"), Value.T("2024-01-01") },
                new[] { Value.T("001"), Value.T("Alice Updated"), Value.N("20", 0), Value.T("active"), Value.T("2024-01-02") },
                new[] { Value.T("002"), Value.T("Bob"), Value.N("3", 0), Value.T("inactive"), Value.T("2024-01-02") },
                new[] { Value.T("123456789012345678"), Value.T("Long Text A"), Value.N("40", 0), Value.T("active"), Value.T("2024-01-03") },
                new[] { Value.T("123456789012345679"), Value.T("Long Text B"), Value.N("50", 0), Value.T("active"), Value.T("2024-01-03") },
                new[] { Value.N("123456789012345680", 1), Value.T("Stored numeric risk"), Value.N("60", 0), Value.T("active"), Value.T("2024-01-04") },
                new[] { Value.T("\u200B001"), Value.T("Zero width"), Value.N("5", 0), Value.T("active"), Value.T("2024-01-03") },
                new[] { Value.T(""), Value.T("Empty key"), Value.N("1", 0), Value.T("active"), Value.T("2024-01-01") }
            });
            CreateWorkbook(b, headers, new[] {
                new[] { Value.T("001"), Value.T("Query one"), Value.N("1", 0), Value.T("active"), Value.T("2024-02-01") },
                new[] { Value.T("missing"), Value.T("Missing query"), Value.N("2", 0), Value.T("active"), Value.T("2024-02-01") },
                new[] { Value.T("123456789012345678"), Value.T("Exact text query"), Value.N("3", 0), Value.T("active"), Value.T("2024-02-01") },
                new[] { Value.N("123456789012345680", 1), Value.T("Risk candidate"), Value.N("4", 0), Value.T("active"), Value.T("2024-02-01") },
                new[] { Value.T("001"), Value.T("Repeated query"), Value.N("5", 0), Value.T("active"), Value.T("2024-02-01") }
            });
            foreach (TaskMode mode in new[] { TaskMode.Append, TaskMode.Merge, TaskMode.Duplicates, TaskMode.Lookup })
            {
                JobConfig c = Config(mode, "result-" + mode.ToString().ToLowerInvariant() + ".xlsx", ".",
                    new ColumnSpec { Name = "ID", Kind = ColumnKind.Identifier, Key = true, Clean = new CleanOptions { RemoveZeroWidthSpace = true } },
                    new ColumnSpec { Name = "Name", Kind = ColumnKind.Text, Aggregate = AggregateKind.PreferNonEmpty },
                    new ColumnSpec { Name = "Amount", Kind = ColumnKind.Number, Aggregate = AggregateKind.Sum },
                    new ColumnSpec { Name = "Status", Kind = ColumnKind.Text },
                    new ColumnSpec { Name = "Date", Kind = ColumnKind.Date, Aggregate = AggregateKind.Max });
                c.Inputs.Add(Input("sample-A.xlsx", mode == TaskMode.Lookup ? "A" : "Input", c.Columns));
                if (mode == TaskMode.Lookup) c.Inputs.Add(Input("sample-B.xlsx", "B", c.Columns));
                if (mode == TaskMode.Append || mode == TaskMode.Merge)
                    c.Filter.Children.Add(new FilterNode { Column = "Status", Operator = FilterOperator.Equal, Value = "active" });
                if (mode == TaskMode.Append)
                    c.Filter.Children.Add(new FilterNode { Column = "Amount", Operator = FilterOperator.GreaterOrEqual, Value = "10" });
                ConfigStore.Save(Path.Combine(root, mode.ToString().ToLowerInvariant() + ".rules.json"), c);
            }
            Console.WriteLine("SAMPLES created at " + root + "; A=8 rows, B=5 rows; four relative-path rule files.");
        }

        private static void AppendFilters(string root)
        {
            string path = Path.Combine(root, "append.xlsx");
            string[] headers = { "Status", "Amount", "ID" };
            Value[][] rows = {
                new[] { Value.T("active"), Value.N("10", 0), Value.T("A") },
                new[] { Value.T("active"), Value.N("20", 0), Value.T("B") },
                new[] { Value.T("inactive"), Value.N("30", 0), Value.T("C") },
                new[] { Value.T("active"), Value.N("5", 0), Value.T("D") }
            };
            CreateWorkbook(path, headers, rows);
            JobConfig c = Config(TaskMode.Append, Path.Combine(root, "append-out.xlsx"), root,
                new ColumnSpec { Name = "Status", Kind = ColumnKind.Text },
                new ColumnSpec { Name = "Amount", Kind = ColumnKind.Number },
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Text });
            c.Inputs.Add(Input(path, "Input", c.Columns));
            c.Filter = new FilterNode { IsGroup = true, Any = false };
            c.Filter.Children.Add(new FilterNode { Column = "Status", Operator = FilterOperator.Equal, Value = "active" });
            FilterNode anyAmount = new FilterNode { IsGroup = true, Any = true };
            anyAmount.Children.Add(new FilterNode { Column = "Amount", Operator = FilterOperator.GreaterOrEqual, Value = "10" });
            anyAmount.Children.Add(new FilterNode { Column = "Amount", Operator = FilterOperator.Equal, Value = "5" });
            c.Filter.Children.Add(anyAmount);
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            Check(result.InputRows == 4 && result.FilteredRows == 1 && result.OutputRows == 3, "nested AND/OR filter counts");
            List<string[]> output = ReadTable(result, "结果");
            Check(output.Count == 3, "conditional append outputs only matching rows");
            Check(output[0][2] == "A" && output[1][2] == "B" && output[2][2] == "D", "conditional append preserves source row order");
        }

        private static void MergeConditions(string root)
        {
            string path = Path.Combine(root, "merge.xlsx");
            string[] headers = { "ID", "Amount", "Name", "Include" };
            Value[][] rows = {
                new[] { Value.T("A"), Value.N("1", 0), Value.T(""), Value.T("Y") },
                new[] { Value.T("A"), Value.N("2", 0), Value.T("North"), Value.T("Y") },
                new[] { Value.T("A"), Value.N("100", 0), Value.T("Ignored"), Value.T("N") },
                new[] { Value.T("B"), Value.N("3", 0), Value.T("West"), Value.T("Y") }
            };
            CreateWorkbook(path, headers, rows);
            JobConfig c = Config(TaskMode.Merge, Path.Combine(root, "merge-out.xlsx"), root,
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Text, Key = true },
                new ColumnSpec { Name = "Amount", Kind = ColumnKind.Number, Aggregate = AggregateKind.Sum },
                new ColumnSpec { Name = "Name", Kind = ColumnKind.Text, Aggregate = AggregateKind.PreferNonEmpty },
                new ColumnSpec { Name = "Include", Kind = ColumnKind.Text });
            c.Inputs.Add(Input(path, "Input", c.Columns));
            c.Filter = new FilterNode { IsGroup = false, Column = "Include", Operator = FilterOperator.Equal, Value = "Y" };
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            Check(result.InputRows == 4 && result.FilteredRows == 1 && result.OutputRows == 2, "merge filter runs before grouping");
            List<string[]> output = ReadTable(result, "结果");
            Check(output.Count == 2, "merge emits one row per trusted key");
            Check(output[0][0] == "A" && output[0][1] == "3" && output[0][2] == "North", "merge sums and prefers first nonempty value");
            Check(output[1][0] == "B" && output[1][1] == "3" && output[1][2] == "West", "merge preserves deterministic first-key order");
        }

        private static void DuplicateCompositeAndLongText(string root)
        {
            string path = Path.Combine(root, "duplicates.xlsx");
            string[] headers = { "ID", "Team", "Note" };
            Value[][] rows = {
                new[] { Value.T("00123"), Value.T("Sales"), Value.T("first") },
                new[] { Value.T("00123"), Value.T("Sales"), Value.T("second") },
                new[] { Value.T("123"), Value.T("Sales"), Value.T("separate") },
                new[] { Value.T(""), Value.T("Sales"), Value.T("empty key") },
                new[] { Value.T("123456789012345678"), Value.T("Long"), Value.T("exact text") },
                new[] { Value.T("123456789012345679"), Value.T("Long"), Value.T("different last digit") }
            };
            CreateWorkbook(path, headers, rows);
            JobConfig c = Config(TaskMode.Duplicates, Path.Combine(root, "duplicates-out.xlsx"), root,
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Identifier, Key = true },
                new ColumnSpec { Name = "Team", Kind = ColumnKind.Text, Key = true },
                new ColumnSpec { Name = "Note", Kind = ColumnKind.Text });
            c.Inputs.Add(Input(path, "Input", c.Columns));
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            List<string[]> output = ReadTable(result, "结果");
            Check(output.Count == 6, "dedup annotates every source row");
            Check(output[0][Find(result.ResultHeaders, "状态")] == "重复" && output[1][Find(result.ResultHeaders, "状态")] == "重复", "duplicate group marks the first and later rows");
            Check(output[0][Find(result.ResultHeaders, "是否首次")] == "是" && output[1][Find(result.ResultHeaders, "是否首次")] == "否", "duplicate first marker follows source order");
            Check(output[2][Find(result.ResultHeaders, "状态")] == "唯一", "leading-zero text identifier remains distinct");
            Check(output[3][Find(result.ResultHeaders, "状态")] == "已排除_空键", "empty key is excluded by default");
            Check(output[4][0] == "123456789012345678" && output[5][0] == "123456789012345679", "long text identifiers retain exact final digits");
            Check(output[4][Find(result.ResultHeaders, "状态")] == "唯一" && output[5][Find(result.ResultHeaders, "状态")] == "唯一", "different long text identifiers do not collide");
        }

        private static void LookupEachBRow(string root)
        {
            string a = Path.Combine(root, "lookup-A.xlsx");
            string b = Path.Combine(root, "lookup-B.xlsx");
            string[] headers = { "ID", "Label" };
            CreateWorkbook(a, headers, new[] {
                new[] { Value.T("K1"), Value.T("known one") },
                new[] { Value.T("K2"), Value.T("known two") },
                new[] { Value.N("12345678901234567", 0), Value.T("numeric long id") }
            });
            CreateWorkbook(b, headers, new[] {
                new[] { Value.T("K2"), Value.T("B row 1") },
                new[] { Value.T("missing"), Value.T("B row 2") },
                new[] { Value.N("12345678901234567", 0), Value.T("B long id") }
            });
            JobConfig c = Config(TaskMode.Lookup, Path.Combine(root, "lookup-out.xlsx"), root,
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Identifier, Key = true },
                new ColumnSpec { Name = "Label", Kind = ColumnKind.Text });
            c.Inputs.Add(Input(a, "A", c.Columns));
            c.Inputs.Add(Input(b, "B", c.Columns));
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            List<string[]> output = ReadTable(result, "结果");
            int status = Find(result.ResultHeaders, "状态");
            Check(output.Count == 3, "lookup emits every B row individually");
            Check(output[0][1] == "B row 1" && output[0][status] == "已找到", "lookup found status and B source order");
            Check(output[1][1] == "B row 2" && output[1][status] == "未找到_参照库含风险", "lookup absence is qualified when A contains risky numeric identifiers");
            Check(output[2][1] == "B long id" && output[2][status] == "风险_候选命中", "long numeric identifier is only a risk candidate");
            Check(result.Tables.Exists(delegate(ExportTable table) { return table.Name == "A索引明细"; }), "lookup retains separate A index details");
            Check(ReadTable(result, "A索引明细").Count == 3, "A reference details retain source rows");
        }

        private static void ScientificDisplayAndExactNumbers(string root)
        {
            string path = Path.Combine(root, "scientific-format.xlsx");
            string[] headers = { "Amount" };
            CreateWorkbook(path, headers, new[] {
                new[] { Value.N("12345", 1) },
                new[] { Value.T("1.2345E4") }
            });
            ColumnSpec amount = new ColumnSpec { Name = "Amount", Kind = ColumnKind.Number, Key = true };
            JobConfig c = Config(TaskMode.Duplicates, Path.Combine(root, "scientific-out.xlsx"), root, amount);
            c.Inputs.Add(Input(path, "Input", c.Columns));
            WorkbookMetadata meta = Io.Inspect(path, 1, 5, CancellationToken.None);
            Check(meta.Sheets.Count == 1 && meta.Sheets[0].Preview.Count == 2, "scientific fixture inspection");
            Check(meta.Sheets[0].Preview[0][0].Raw == "12345" && meta.Sheets[0].Preview[0][0].Format == "0.00E+00", "scientific number display is separated from stored numeric XML value");
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            List<string[]> output = ReadTable(result, "结果");
            int status = Find(result.ResultHeaders, "状态");
            Check(output[0][status] == "重复" && output[1][status] == "重复", "exact numeric normalization matches equivalent scientific literal");
        }

        private static void InvisibleCharactersAndOverCleaning(string root)
        {
            string path = Path.Combine(root, "invisible.xlsx");
            string[] headers = { "ID" };
            CreateWorkbook(path, headers, new[] {
                new[] { Value.T("A\u00A0B") }, new[] { Value.T("A B") },
                new[] { Value.T("User\u200B42") }, new[] { Value.T("User42") },
                new[] { Value.T("AB 12") }, new[] { Value.T("AB12") },
                new[] { Value.T("00123") }, new[] { Value.T("123") }
            });
            CleanOptions clean = new CleanOptions { MapNbsp = true, RemoveZeroWidthSpace = true };
            JobConfig c = Config(TaskMode.Duplicates, Path.Combine(root, "invisible-out.xlsx"), root,
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Text, Key = true, Clean = clean });
            c.Inputs.Add(Input(path, "Input", c.Columns));
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            List<string[]> output = ReadTable(result, "结果");
            int status = Find(result.ResultHeaders, "状态");
            Check(output[0][status] == "重复" && output[1][status] == "重复", "configured NBSP normalization catches the intended match");
            Check(output[2][status] == "重复" && output[3][status] == "重复", "configured zero-width removal catches the intended match");
            Check(output[4][status] == "唯一" && output[5][status] == "唯一", "interior ASCII space is not removed by default");
            Check(output[6][status] == "唯一" && output[7][status] == "唯一", "leading zeros are not removed by default");
        }

        private static void ExportReloadsText(string root)
        {
            string path = Path.Combine(root, "export-source.xlsx");
            string outputPath = Path.Combine(root, "export-result.xlsx");
            string exact = "123456789012345678";
            CreateWorkbook(path, new[] { "ID", "Description" }, new[] {
                new[] { Value.T(exact), Value.T("  leading and trailing  ") },
                new[] { Value.T("123456789012345679"), Value.T("second") }
            });
            JobConfig c = Config(TaskMode.Duplicates, outputPath, root,
                new ColumnSpec { Name = "ID", Kind = ColumnKind.Identifier, Key = true },
                new ColumnSpec { Name = "Description", Kind = ColumnKind.Text });
            c.Inputs.Add(Input(path, "Input", c.Columns));
            JobResult result = new Engine(Io).Run(c, null, CancellationToken.None);
            Io.Export(outputPath, result.Tables, c, null, CancellationToken.None);
            Check(File.Exists(outputPath) && new FileInfo(outputPath).Length > 0, "export produces a nonempty XLSX");
            WorkbookMetadata reloaded = Io.Inspect(outputPath, 1, 20, CancellationToken.None);
            SheetMetadata resultSheet = reloaded.Sheets.Find(delegate(SheetMetadata item) { return item.Name == "结果"; });
            Check(resultSheet != null && resultSheet.Preview.Count == 2, "export reload retains result rows");
            Check(resultSheet.Preview[0][0].Kind == "Text" && resultSheet.Preview[0][0].Raw == exact, "export stores the long identifier as exact text");
            Check(resultSheet.Preview[0][1].Raw == "  leading and trailing  ", "export preserves original visible whitespace");
        }

        private static JobConfig Config(TaskMode mode, string output, string temp, params ColumnSpec[] columns)
        {
            JobConfig c = new JobConfig { Mode = mode, OutputPath = output, TempDirectory = temp, MemoryBudgetMb = 32 };
            c.Columns.AddRange(columns);
            return c;
        }

        private static InputSource Input(string path, string role, IList<ColumnSpec> columns)
        {
            InputSource input = new InputSource { Path = path, Role = role };
            SheetInput sheet = new SheetInput { Name = "Data", HeaderRow = 1 };
            for (int i = 0; i < columns.Count; i++) sheet.Columns.Add(columns[i].Name, i);
            input.Sheets.Add(sheet);
            return input;
        }

        private static List<string[]> ReadTable(JobResult result, string name)
        {
            ExportTable table = result.Tables.Find(delegate(ExportTable item) { return item.Name == name; });
            Check(table != null, "expected result table " + name);
            return new List<string[]>(DiskRows.Read(table.RowsPath));
        }

        private static int Find(IList<string> values, string name)
        {
            for (int i = 0; i < values.Count; i++) if (values[i] == name) return i;
            throw new InvalidOperationException("Missing output column: " + name);
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException("Integration test failed: " + message);
        }

        private static JobResult RunAndExport(JobConfig config)
        {
            Stopwatch clock = Stopwatch.StartNew();
            TimeSpan cpuStart = Process.GetCurrentProcess().TotalProcessorTime;
            JobResult result = new Engine(Io).Run(config, null, CancellationToken.None);
            double engineSeconds = clock.Elapsed.TotalSeconds;
            Console.WriteLine("PHASE " + config.Mode + " engineSeconds=" + engineSeconds.ToString("F2", CultureInfo.InvariantCulture));
            Io.Export(config.OutputPath, result.Tables, config, null, CancellationToken.None);
            clock.Stop();
            Console.WriteLine("PHASE " + config.Mode + " exportAndInternalVerifySeconds=" + (clock.Elapsed.TotalSeconds - engineSeconds).ToString("F2", CultureInfo.InvariantCulture) + " cpuSeconds=" + (Process.GetCurrentProcess().TotalProcessorTime - cpuStart).TotalSeconds.ToString("F2", CultureInfo.InvariantCulture));
            Console.WriteLine("  completed input=" + result.InputRows.ToString(CultureInfo.InvariantCulture) +
                " output=" + result.OutputRows.ToString(CultureInfo.InvariantCulture) + " seconds=" +
                clock.Elapsed.TotalSeconds.ToString("F2", CultureInfo.InvariantCulture) + " path=" + config.OutputPath);
            return result;
        }

        private static void Measure(string name, Action action)
        {
            using (PerformanceProbe probe = new PerformanceProbe())
            {
                Stopwatch clock = Stopwatch.StartNew();
                bool passed = false;
                try { action(); passed = true; }
                finally
                {
                    clock.Stop(); probe.Stop();
                    Console.WriteLine("PERF " + name + " completed=" + passed + " seconds=" + clock.Elapsed.TotalSeconds.ToString("F2", CultureInfo.InvariantCulture) +
                        " peakPrivateMiB=" + (probe.PeakPrivate / 1048576.0).ToString("F1", CultureInfo.InvariantCulture) +
                        " peakWorkingMiB=" + (probe.PeakWorking / 1048576.0).ToString("F1", CultureInfo.InvariantCulture));
                }
            }
        }

        private sealed class PerformanceProbe : IDisposable
        {
            private readonly Process process = Process.GetCurrentProcess();
            private readonly Timer timer;
            public long PeakPrivate;
            public long PeakWorking;
            public PerformanceProbe() { Sample(null); timer = new Timer(Sample, null, 0, 100); }
            private void Sample(object state)
            {
                try { process.Refresh(); long p = process.PrivateMemorySize64, w = process.WorkingSet64; if (p > PeakPrivate) PeakPrivate = p; if (w > PeakWorking) PeakWorking = w; }
                catch { }
            }
            public void Stop() { timer.Change(Timeout.Infinite, Timeout.Infinite); Sample(null); }
            public void Dispose() { timer.Dispose(); process.Dispose(); }
        }

        private static Value PerformanceValue(TaskMode mode, bool queryB, int row, int column)
        {
            if (column != 0) return PerfValue(row, column);
            int index = row - 2;
            if (mode == TaskMode.Lookup)
                return Value.T((queryB && index % 5 == 0 ? "M" : "K") + index.ToString("D10", CultureInfo.InvariantCulture));
            return Value.T("K" + (index / 2).ToString("D10", CultureInfo.InvariantCulture));
        }

        private static void ValidatePerformanceResult(JobConfig config, JobResult result)
        {
            long expected = config.Mode == TaskMode.Merge ? 50000 : 100000;
            Check(result.InputRows == (config.Mode == TaskMode.Lookup ? 200000 : 100000), "performance input row count");
            Check(result.OutputRows == expected && result.FilteredRows == 0 && result.RiskRows == 0 && !result.Partial, "performance output accounting");
            int statusIndex = Find(result.ResultHeaders, "状态"), countIndex = Find(result.ResultHeaders, "出现或匹配次数");
            long rowIndex = 0;
            foreach (string[] row in DiskRows.Read(result.ResultRowsPath))
            {
                int source = config.Mode == TaskMode.Merge ? checked((int)rowIndex * 2 + 2) : checked((int)rowIndex + 2);
                for (int col = 0; col < config.Columns.Count; col++)
                    Check(row[col] == PerformanceValue(config.Mode, config.Mode == TaskMode.Lookup, source, col).Text, "performance in-process row order/value " + rowIndex + "/" + col);
                string status = config.Mode == TaskMode.Duplicates ? "重复" : config.Mode == TaskMode.Lookup ? (rowIndex % 5 == 0 ? "未找到" : "已找到") : config.Mode == TaskMode.Append ? "追加" : "已归并";
                if (config.Mode != TaskMode.Merge) Check(row[statusIndex] == status, "performance per-row status " + rowIndex);
                string count = config.Mode == TaskMode.Lookup ? (rowIndex % 5 == 0 ? "0" : "1") : config.Mode == TaskMode.Append ? "1" : "2";
                Check(row[countIndex] == count, "performance per-row count " + rowIndex);
                rowIndex++;
            }
            Check(rowIndex == expected, "performance disk row count");
            JobConfig reload = new JobConfig { MaxRowsPerRole = 100000, MaxExpandedBytes = 4294967296L };
            reload.Columns.AddRange(config.Columns);
            reload.Columns.Add(new ColumnSpec { Name = "__Status" });
            reload.Columns.Add(new ColumnSpec { Name = "__Count" });
            InputSource input = new InputSource { Path = config.OutputPath };
            SheetInput sheet = new SheetInput { Name = "结果", HeaderRow = 1 };
            for (int col = 0; col < config.Columns.Count; col++) sheet.Columns.Add(config.Columns[col].Name, col);
            sheet.Columns.Add("__Status", statusIndex); sheet.Columns.Add("__Count", countIndex); input.Sheets.Add(sheet);
            rowIndex = 0;
            foreach (SourceRow row in Io.Read(input, reload, result.WorkDirectory, CancellationToken.None))
            {
                int source = config.Mode == TaskMode.Merge ? checked((int)rowIndex * 2 + 2) : checked((int)rowIndex + 2);
                for (int col = 0; col < config.Columns.Count; col++)
                {
                    Check(row.Cells[col].Kind == "Text", "performance export cell is actual text");
                    Check(row.Cells[col].Raw == PerformanceValue(config.Mode, config.Mode == TaskMode.Lookup, source, col).Text, "performance exported value " + rowIndex + "/" + col);
                }
                string count = config.Mode == TaskMode.Lookup ? (rowIndex % 5 == 0 ? "0" : "1") : config.Mode == TaskMode.Append ? "1" : "2";
                Check(row.Cells[config.Columns.Count + 1].Raw == count, "performance exported count");
                if (config.Mode != TaskMode.Merge)
                {
                    string status = config.Mode == TaskMode.Duplicates ? "重复" : config.Mode == TaskMode.Lookup ? (rowIndex % 5 == 0 ? "未找到" : "已找到") : "追加";
                    Check(row.Cells[config.Columns.Count].Raw == status, "performance exported status");
                }
                rowIndex++;
            }
            Check(rowIndex == expected, "performance full export reload row count");
            Console.WriteLine("CORRECTNESS " + config.Mode + " PASS rows=" + rowIndex + " businessCells=" + (rowIndex * config.Columns.Count) + " allTrueText=true");
        }

        private static List<string> PerfHeaders()
        {
            List<string> result = new List<string> { "ID" };
            for (int i = 1; i < 20; i++) result.Add("Field" + i.ToString("D2", CultureInfo.InvariantCulture));
            return result;
        }

        private static Value PerfValue(int row, int column)
        {
            if (column == 0) return Value.T("K" + (row - 2).ToString("D10", CultureInfo.InvariantCulture));
            string text = "C" + column.ToString("D2", CultureInfo.InvariantCulture) + "_" + (row - 2).ToString("D10", CultureInfo.InvariantCulture);
            return Value.T(text.PadRight(32, 'X'));
        }

        private static JobConfig PerfConfig(TaskMode mode, string output, IList<string> headers, string temp)
        {
            List<ColumnSpec> columns = new List<ColumnSpec>();
            for (int i = 0; i < headers.Count; i++) columns.Add(new ColumnSpec { Name = headers[i], Kind = ColumnKind.Text, Key = i == 0 });
            JobConfig c = new JobConfig { Mode = mode, OutputPath = output, TempDirectory = temp, MemoryBudgetMb = 128, MaxRowsPerRole = 100000 };
            c.Columns.AddRange(columns);
            return c;
        }

        private static void CreateWorkbook(string path, IList<string> headers, IList<Value[]> rows)
        {
            CreateWorkbook(path, headers, rows.Count, delegate(int row, int column) { return rows[row - 2][column]; });
        }

        private static void CreateWorkbook(string path, IList<string> headers, int rowCount, Func<int, int, Value> getValue)
        {
            using (FileStream file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive zip = new ZipArchive(file, ZipArchiveMode.Create, false))
            {
                WriteEntry(zip, "[Content_Types].xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("Types", "http://schemas.openxmlformats.org/package/2006/content-types");
                    x.WriteStartElement("Default"); x.WriteAttributeString("Extension", "rels"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml"); x.WriteEndElement();
                    x.WriteStartElement("Default"); x.WriteAttributeString("Extension", "xml"); x.WriteAttributeString("ContentType", "application/xml"); x.WriteEndElement();
                    x.WriteStartElement("Override"); x.WriteAttributeString("PartName", "/xl/workbook.xml"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"); x.WriteEndElement();
                    x.WriteStartElement("Override"); x.WriteAttributeString("PartName", "/xl/worksheets/sheet1.xml"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"); x.WriteEndElement();
                    x.WriteStartElement("Override"); x.WriteAttributeString("PartName", "/xl/styles.xml"); x.WriteAttributeString("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"); x.WriteEndElement();
                    x.WriteEndElement();
                });
                WriteEntry(zip, "_rels/.rels", delegate(XmlWriter x)
                {
                    x.WriteStartElement("Relationships", PackageRelNs);
                    Relationship(x, "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "xl/workbook.xml");
                    x.WriteEndElement();
                });
                WriteEntry(zip, "xl/workbook.xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("workbook", MainNs); x.WriteAttributeString("xmlns", "r", null, RelNs);
                    x.WriteStartElement("sheets", MainNs); x.WriteStartElement("sheet", MainNs); x.WriteAttributeString("name", "Data"); x.WriteAttributeString("sheetId", "1"); x.WriteAttributeString("r", "id", RelNs, "rId1"); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
                });
                WriteEntry(zip, "xl/_rels/workbook.xml.rels", delegate(XmlWriter x)
                {
                    x.WriteStartElement("Relationships", PackageRelNs);
                    Relationship(x, "rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", "worksheets/sheet1.xml");
                    Relationship(x, "rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml");
                    x.WriteEndElement();
                });
                WriteEntry(zip, "xl/styles.xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("styleSheet", MainNs);
                    x.WriteStartElement("numFmts", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("numFmt", MainNs); x.WriteAttributeString("numFmtId", "164"); x.WriteAttributeString("formatCode", "0.00E+00"); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("fonts", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("font", MainNs); x.WriteStartElement("sz", MainNs); x.WriteAttributeString("val", "11"); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("fills", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("fill", MainNs); x.WriteStartElement("patternFill", MainNs); x.WriteAttributeString("patternType", "none"); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("borders", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("border", MainNs); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("cellStyleXfs", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("xf", MainNs); x.WriteAttributeString("numFmtId", "0"); x.WriteAttributeString("fontId", "0"); x.WriteAttributeString("fillId", "0"); x.WriteAttributeString("borderId", "0"); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("cellXfs", MainNs); x.WriteAttributeString("count", "2");
                    x.WriteStartElement("xf", MainNs); x.WriteAttributeString("numFmtId", "0"); x.WriteAttributeString("fontId", "0"); x.WriteAttributeString("fillId", "0"); x.WriteAttributeString("borderId", "0"); x.WriteEndElement();
                    x.WriteStartElement("xf", MainNs); x.WriteAttributeString("numFmtId", "164"); x.WriteAttributeString("fontId", "0"); x.WriteAttributeString("fillId", "0"); x.WriteAttributeString("borderId", "0"); x.WriteAttributeString("applyNumberFormat", "1"); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteStartElement("cellStyles", MainNs); x.WriteAttributeString("count", "1"); x.WriteStartElement("cellStyle", MainNs); x.WriteAttributeString("name", "Normal"); x.WriteAttributeString("xfId", "0"); x.WriteAttributeString("builtinId", "0"); x.WriteEndElement(); x.WriteEndElement();
                    x.WriteEndElement();
                });
                WriteEntry(zip, "xl/worksheets/sheet1.xml", delegate(XmlWriter x)
                {
                    x.WriteStartElement("worksheet", MainNs); x.WriteStartElement("sheetData", MainNs);
                    x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", "1");
                    for (int col = 0; col < headers.Count; col++) WriteTextCell(x, CellReference(col + 1, 1), headers[col]);
                    x.WriteEndElement();
                    for (int row = 2; row < rowCount + 2; row++)
                    {
                        x.WriteStartElement("row", MainNs); x.WriteAttributeString("r", row.ToString(CultureInfo.InvariantCulture));
                        for (int col = 0; col < headers.Count; col++)
                        {
                            Value value = getValue(row, col) ?? Value.T("");
                            string reference = CellReference(col + 1, row);
                            if (value.Numeric) WriteNumberCell(x, reference, value.Text, value.Style);
                            else WriteTextCell(x, reference, value.Text);
                        }
                        x.WriteEndElement();
                    }
                    x.WriteEndElement(); x.WriteEndElement();
                });
            }
        }

        private static void WriteEntry(ZipArchive zip, string name, Action<XmlWriter> content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Fastest);
            using (Stream stream = entry.Open())
            using (XmlWriter writer = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, Indent = false, CheckCharacters = true }))
            { writer.WriteStartDocument(); content(writer); writer.WriteEndDocument(); }
        }

        private static void Relationship(XmlWriter x, string id, string type, string target)
        {
            x.WriteStartElement("Relationship", PackageRelNs); x.WriteAttributeString("Id", id); x.WriteAttributeString("Type", type); x.WriteAttributeString("Target", target); x.WriteEndElement();
        }

        private static void WriteTextCell(XmlWriter x, string reference, string value)
        {
            x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", reference); x.WriteAttributeString("t", "inlineStr");
            x.WriteStartElement("is", MainNs); x.WriteStartElement("t", MainNs);
            if (value.Length > 0 && (Char.IsWhiteSpace(value[0]) || Char.IsWhiteSpace(value[value.Length - 1]))) x.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
            x.WriteString(value); x.WriteEndElement(); x.WriteEndElement(); x.WriteEndElement();
        }

        private static void WriteNumberCell(XmlWriter x, string reference, string value, uint style)
        {
            x.WriteStartElement("c", MainNs); x.WriteAttributeString("r", reference); if (style != 0) x.WriteAttributeString("s", style.ToString(CultureInfo.InvariantCulture));
            x.WriteElementString("v", MainNs, value); x.WriteEndElement();
        }

        private static string CellReference(int column, int row)
        {
            StringBuilder letters = new StringBuilder();
            while (column > 0) { column--; letters.Insert(0, (char)('A' + (column % 26))); column /= 26; }
            return letters.ToString() + row.ToString(CultureInfo.InvariantCulture);
        }
    }
}

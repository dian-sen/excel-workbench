using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace ExcelWorkbench
{
    /// <summary>Dependency-free engine/config acceptance tests. Run throws on failure.
    /// Fake streaming workbook contents plus real empty .xlsx placeholders isolate the
    /// disk core from workbook formats. Each fixture deletes temporary inputs/results.</summary>
    public static class EngineTests
    {
        public static void Run()
        {
            Configuration();
            AppendAndFilters();
            DuplicatesAndKeys();
            LookupAndRisk();
            MergeAllRules();
            MergeFailures();
            LongJoin();
            ExternalSortAndPaging();
            LimitsPartialAndCancellation();
        }

        private static void Configuration()
        {
            using (Fixture f = new Fixture(TaskMode.Append, Col("id", ColumnKind.Identifier, false)))
            {
                InputSource input = f.Input("one.xlsx", "Input", Row(Text("0012")));
                Check(ConfigStore.Validate(f.Config).Count == 0, "valid append configuration");
                JobConfig copy = ConfigStore.Deserialize<JobConfig>(ConfigStore.Serialize(f.Config));
                Check(copy.Columns[0].Kind == ColumnKind.Identifier && copy.Inputs[0].Sheets[0].Columns["id"] == 0, "configuration serialization roundtrip");
                f.Config.Mode = TaskMode.Merge;
                Check(HasError(f.Config, "键列"), "merge requires a key");
                f.Config.Columns[0].Key = true;
                f.Config.Columns.Add(new ColumnSpec { Name = "sum", Kind = ColumnKind.Text, Aggregate = AggregateKind.Sum });
                input.Sheets[0].Columns["sum"] = 1;
                Check(HasError(f.Config, "求和列"), "sum requires Number column");
                f.Config.Columns[1].Kind = ColumnKind.Number;
                f.Config.Columns[1].Aggregate = AggregateKind.Latest;
                f.Config.Columns[1].LatestBy = "missing";
                Check(HasError(f.Config, "日期列"), "latest requires a date column");
                f.Config.Columns.RemoveAt(1);
                f.Config.Mode = TaskMode.Append;
                f.Config.MemoryBudgetMb = 7;
                Check(HasError(f.Config, "8至512"), "minimum sort budget validated");
                f.Config.MemoryBudgetMb = 8;
                f.Config.Filter = new FilterNode { Column = "missing", Operator = FilterOperator.Equal, Value = "x" };
                Check(HasError(f.Config, "未知列"), "unknown filter column rejected");
                f.Config.Filter = new FilterNode { IsGroup = true };
                f.Config.OutputPath = input.Path;
                Check(HasError(f.Config, "不能覆盖"), "source overwrite forbidden");
                f.Config.OutputPath = "output.xlsx";
                f.Config.TempDirectory = "temp";
                input.Path = "one.xlsx";
                string rules = Path.Combine(f.Root, "relative.json");
                ConfigStore.Save(rules, f.Config);
                JobConfig loaded = ConfigStore.Load(rules);
                Check(loaded.Inputs[0].Path == Path.Combine(f.Root, "one.xlsx") && loaded.OutputPath == Path.Combine(f.Root, "output.xlsx") && loaded.TempDirectory == Path.Combine(f.Root, "temp"), "relative paths resolve against rules file");
            }
        }

        private static void AppendAndFilters()
        {
            using (Fixture f = new Fixture(TaskMode.Append, Col("label", ColumnKind.Text, false), Col("amount", ColumnKind.Number, false)))
            {
                f.Input("append.xlsx", "Input", Row(Text(" A "), Text("1.0")), Row(Text("skip"), Text("2")), Row(Text("B"), Text("3e0")), Row(Text("bad"), Text("wrong")));
                f.Config.Filter = new FilterNode { IsGroup = true };
                f.Config.Filter.Children.Add(new FilterNode { Column = "amount", Operator = FilterOperator.Between, Value = "1", Value2 = "3" });
                f.Config.Filter.Children.Add(new FilterNode { Column = "label", Operator = FilterOperator.NotEqual, Value = "skip" });
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(result.InputRows == 4 && result.OutputRows == 2 && result.FilteredRows == 2 && rows.Count == 2, "append filters numeric/invalid operands and excludes failed rows");
                Check(rows[0][0] == " A " && rows[0][1] == "1.0" && rows[0][4] == "A" && rows[0][5] == "1", "append preserves business/raw values with independent canonical audit");
                Check(rows[1][0] == "B", "append source order");
                Check(result.RiskRows == 1 && Rows(FindTable(result, "异常与冲突").RowsPath).Count > 0, "invalid filtered data retains issues/risk");
                Check(FindTable(result, "规则与统计") != null, "audit table present");
                f.Config.ExportCleanValues = true;
                rows = Rows(f.Run().ResultRowsPath);
                Check(rows[0][0] == "A" && rows[0][1] == "1" && rows[0][2] == " A ", "clean export does not overwrite raw audit");
            }
        }

        private static void DuplicatesAndKeys()
        {
            using (Fixture f = new Fixture(TaskMode.Duplicates, Col("left", ColumnKind.Identifier, true), Col("right", ColumnKind.Identifier, true), Col("gate", ColumnKind.Text, false)))
            {
                f.Input("duplicates.xlsx", "Input",
                    Row(Text("ab"), Text("c"), Text("keep")), Row(Text("a"), Text("bc"), Text("keep")),
                    Row(Text(" ab "), Text("c"), Text("keep")), Row(Text("ab"), Text("c"), Text("skip")),
                    Row(Empty(), Text("c"), Text("keep")), Row(Text("a\u0000b"), Text("c"), Text("keep")),
                    Row(Text("a\u0001b"), Text("c"), Text("keep")), Row(Text("a\u0000b"), Text("c"), Text("keep")));
                f.Config.Filter = new FilterNode { Column = "gate", Operator = FilterOperator.Equal, Value = "keep" };
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(rows.Count == 8 && result.OutputRows == 8 && result.FilteredRows == 1, "duplicates preserve every source row");
                Check(Cell(result, rows[0], "状态") == "重复" && Cell(result, rows[0], "出现或匹配次数") == "2", "composite duplicates count selected rows");
                Check(Cell(result, rows[0], "是否首次") == "是" && Cell(result, rows[2], "是否首次") == "否" && Cell(result, rows[0], "首次位置").EndsWith("!2", StringComparison.Ordinal), "deterministic first occurrence");
                Check(Cell(result, rows[1], "状态") == "唯一", "composite ab/c versus a/bc cannot collide");
                Check(Cell(result, rows[3], "状态") == "已排除_筛选" && Cell(result, rows[4], "状态") == "已排除_空键", "filtered and empty required keys distinguished");
                Check(Cell(result, rows[5], "出现或匹配次数") == "2" && Cell(result, rows[6], "状态") == "唯一", "control characters in keys remain distinct");
                Check(Cell(result, rows[2], "说明").IndexOf("原始键不同", StringComparison.Ordinal) >= 0, "normalization collision is explained");
            }
            using (Fixture f = new Fixture(TaskMode.Duplicates, Col("id", ColumnKind.Identifier, true)))
            {
                f.Config.Columns[0].Clean.NullTokens.Add("NULL");
                f.Input("empty.xlsx", "Input", Row(Empty()), Row(Text("NULL")), Row(Text("x\u0000y")), Row(Text("xy")), Row(Text("x\u0000y")), Row(Text("x\u0000y\u0000")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(Cell(result, rows[0], "状态") == "已排除_空键" && Cell(result, rows[1], "状态") == "已排除_空键", "null token/empty excluded by default");
                f.Config.IncludeEmptyKeys = true;
                result = f.Run(); rows = Rows(result.ResultRowsPath);
                Check(Cell(result, rows[0], "状态") == "重复" && Cell(result, rows[0], "出现或匹配次数") == "2", "explicit empty key group uses empty tag");
            }
            using (Fixture f = new Fixture(TaskMode.Duplicates, Col("id", ColumnKind.Identifier, true)))
            {
                f.Config.Columns[0].AllowNumericIdentifier = true;
                f.Input("risk.xlsx", "Input", Row(Number("12345678901234567")), Row(Text("12345678901234567")), Row(Text("a\u0000b")), Row(Text("ab")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(Cell(result, rows[0], "状态") == "风险_候选重复" && Cell(result, rows[0], "出现或匹配次数") == "1", "risky numeric identifier candidate only");
                Check(Cell(result, rows[1], "状态") == "唯一_存在风险候选" && Cell(result, rows[1], "出现或匹配次数") == "1", "risk must not increase reliable duplicate count");
                Check(result.RiskRows == 1, "risky source count");
            }
        }

        private static void LookupAndRisk()
        {
            using (Fixture f = new Fixture(TaskMode.Lookup, Col("id", ColumnKind.Identifier, true), Col("gate", ColumnKind.Text, false)))
            {
                f.Config.Columns[0].AllowNumericIdentifier = true; f.Config.UseFormulaCache = true;
                f.Config.Filter = new FilterNode { Column = "gate", Operator = FilterOperator.Equal, Value = "keep" };
                InputSource b1 = f.Input("B-first.xlsx", "B", Row(Text("x"), Text("keep")), Row(Text("missing"), Text("keep")), Row(Text("x"), Text("skip")));
                f.Input("A-one.xlsx", "A", Row(Text("x"), Text("keep")), Row(Number("12345678901234567"), Text("keep")), Row(Text("x"), Text("skip")));
                f.Input("A-two.xlsx", "A", Row(Text("x"), Text("keep")), Row(new CellData { Kind = "Text", Raw = "cached", Formula = true, HasCachedValue = true }, Text("keep")));
                InputSource b2 = f.Input("B-second.xlsx", "B", Row(Text("12345678901234567"), Text("keep")), Row(Text("cached"), Text("keep")), Row(Number("12345678901234567"), Text("keep")), Row(Empty(), Text("keep")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(rows.Count == 7 && result.OutputRows == 7 && result.ReferenceRiskRows == 2, "lookup emits B only and counts risky A");
                Check(Cell(result, rows[0], "状态") == "已找到" && Cell(result, rows[0], "出现或匹配次数") == "2", "lookup counts all selected reliable A hits");
                Check(Cell(result, rows[1], "状态") == "未找到_参照库含风险" && Cell(result, rows[1], "出现或匹配次数") == "0", "unmatched lookup cannot promise absence with risky reference");
                Check(Cell(result, rows[2], "状态") == "已排除_筛选", "B filter excluded row preserved");
                for (int i = 3; i <= 5; i++) Check(Cell(result, rows[i], "状态") == "风险_候选命中" && Cell(result, rows[i], "出现或匹配次数") == "0", "risk/formula cache cannot be reliable hit");
                Check(Cell(result, rows[6], "状态") == "已排除_空键", "empty B key excluded");
                Check(Cell(result, rows[0], "源文件") == b1.Path && Cell(result, rows[3], "源文件") == b2.Path && Cell(result, rows[3], "源行") == "2", "B order follows files/rows regardless A interleaving");
                ExportTable references = FindTable(result, "A索引明细");
                Check(references != null && Rows(references.RowsPath).Count == 5, "A details retain excluded/risky rows");
            }
        }

        private static void MergeAllRules()
        {
            ColumnSpec latest = Agg("latest", ColumnKind.Text, AggregateKind.Latest); latest.LatestBy = "when";
            using (Fixture f = new Fixture(TaskMode.Merge,
                Col("id", ColumnKind.Identifier, true), Agg("first", ColumnKind.Text, AggregateKind.First), Agg("last", ColumnKind.Text, AggregateKind.Last),
                Agg("prefer", ColumnKind.Text, AggregateKind.PreferNonEmpty), latest, Agg("sum", ColumnKind.Number, AggregateKind.Sum),
                Agg("min", ColumnKind.Number, AggregateKind.Min), Agg("max", ColumnKind.Number, AggregateKind.Max), Agg("count", ColumnKind.Text, AggregateKind.Count),
                Agg("join", ColumnKind.Text, AggregateKind.DistinctJoin), Agg("when", ColumnKind.Date, AggregateKind.Max), Col("gate", ColumnKind.Text, false)))
            {
                f.Config.Columns[9].Clean.FoldCase = true; f.Config.Columns[9].JoinSeparator = "|";
                f.Config.Filter = new FilterNode { Column = "gate", Operator = FilterOperator.Equal, Value = "keep" };
                f.Input("merge1.xlsx", "Input",
                    Row(Text("K2"), Text("bfirst"), Text("blast"), Empty(), Text("older"), Text("0.1"), Text("100000000000000000000000000001"), Text("-5"), Empty(), Text("a"), Text("2024-01-01"), Text("keep")),
                    Row(Text("K1"), Text("only"), Text("only"), Empty(), Text("one"), Text("5"), Text("1"), Text("1"), Empty(), Text("x"), Text("2024-01-03"), Text("keep")));
                f.Input("merge2.xlsx", "Input",
                    Row(Text("K2"), Text("second"), Text("newlast"), Text("filled"), Text("newest"), Text("0.2"), Text("99999999999999999999999999999"), Text("1e30"), Empty(), Text("B"), Text("2024-01-02"), Text("keep")),
                    Row(Text("K2"), Text("excluded"), Text("excluded"), Text("conflict"), Text("excluded"), Text("100"), Text("-9"), Text("9e30"), Empty(), Text("excluded"), Text("2024-01-10"), Text("skip")),
                    Row(Text("K2"), Text("third"), Empty(), Text("filled"), Text("newest"), Empty(), Text("100000000000000000000000000000"), Text("2"), Empty(), Text("A"), Text("2024-01-02"), Text("keep")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(rows.Count == 2 && result.InputRows == 5 && result.FilteredRows == 1 && rows[0][0] == "K2" && rows[1][0] == "K1", "merge first-source order and failed filter omission");
                string[] row = rows[0];
                Check(row[1] == "bfirst" && row[2] == "" && row[3] == "filled" && row[4] == "newest", "First/Last/PreferNonEmpty/Latest including final empty Last");
                Check(row[5] == "0.3" && row[6] == "99999999999999999999999999999" && row[7] == "1e30" && row[8] == "3", "exact Sum/Min/Max/Count rules");
                Check(row[9] == "a|B" && Cell(result, row, "比较值::join") == "A|B", "distinct join canonical dedup with first raw/source order");
                Check(row[10] == "2024-01-02" && Cell(result, row, "状态") == "已归并", "date Max and clean group status");
                Check(Cell(result, row, "出现或匹配次数") == "3" && Rows(FindTable(result, "来源明细").RowsPath).Count == 4, "merge source details/counts exclude filtered row");
            }
        }

        private static void MergeFailures()
        {
            using (Fixture f = new Fixture(TaskMode.Merge, Col("id", ColumnKind.Identifier, true), Agg("sum", ColumnKind.Number, AggregateKind.Sum), Agg("prefer", ColumnKind.Text, AggregateKind.PreferNonEmpty), Agg("latest", ColumnKind.Text, AggregateKind.Latest), Col("time", ColumnKind.Date, false)))
            {
                f.Config.Columns[3].LatestBy = "time";
                f.Input("failures.xlsx", "Input",
                    Row(Text("overflow"), Text("79228162514264337593543950335"), Text("a"), Text("a"), Text("2024-01-01")),
                    Row(Text("overflow"), Text("1"), Text("b"), Text("b"), Text("2024-01-01")),
                    Row(Text("rounding"), Text("79228162514264337593543950335"), Empty(), Text("a"), Text("2024-01-01")),
                    Row(Text("rounding"), Text("0.1"), Empty(), Text("b"), Empty()),
                    Row(Text("invalid"), Text("2"), Empty(), Text("a"), Text("2024-01-01")),
                    Row(Text("invalid"), Text("bad"), Empty(), Text("b"), Text("2024-01-02")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(rows.Count == 3, "failed aggregates retain groups");
                for (int i = 0; i < rows.Count; i++)
                {
                    Check(rows[i][1] == "[聚合失败，见异常与冲突]" && Cell(result, rows[i], "原值::sum") == "" && Cell(result, rows[i], "比较值::sum") == "", "overflow/rounding/invalid sums never expose partial values");
                    Check(Cell(result, rows[i], "状态") == "已归并_冲突", "failed aggregate marks group conflict");
                }
                Check(rows[0][2] == "a" && rows[0][3] == "a", "preferred conflict/equal latest timestamp keeps first with issue");
                Check(rows[1][3] == "[聚合失败，见异常与冲突]", "missing latest timestamp cannot determine aggregate");
                Check(ContainsIssue(result, "溢出") && ContainsIssue(result, "舍入") && ContainsIssue(result, "优先非空") && ContainsIssue(result, "时间相同"), "aggregate failure reasons audited");
            }
            using (Fixture f = new Fixture(TaskMode.Merge, Col("id", ColumnKind.Identifier, true), Agg("sum", ColumnKind.Number, AggregateKind.Sum)))
            {
                f.Config.Columns[0].AllowNumericIdentifier = true;
                f.Input("risk-merge.xlsx", "Input", Row(Number("12345678901234567"), Text("1")), Row(Text("12345678901234567"), Text("2")), Row(Empty(), Text("3")));
                JobResult result = f.Run(); List<string[]> rows = Rows(result.ResultRowsPath);
                Check(rows.Count == 3 && rows[0][1] == "1" && rows[1][1] == "2" && Cell(result, rows[0], "状态") == "未归并_风险" && Cell(result, rows[2], "状态") == "未归并_空键", "risky/empty keys never merge into safe group");
            }
        }

        private static void LongJoin()
        {
            using (Fixture f = new Fixture(TaskMode.Merge, Col("id", ColumnKind.Identifier, true), Agg("join", ColumnKind.Text, AggregateKind.DistinctJoin)))
            {
                string a = new String('A', 20000), b = new String('B', 20000); f.Config.Columns[1].JoinSeparator = "|";
                f.Input("long.xlsx", "Input", Row(Text("K"), Text(a)), Row(Text("K"), Text(b)), Row(Text("K"), Text(a)));
                JobResult result = f.Run(); string[] row = Rows(result.ResultRowsPath)[0];
                Check(row[1].IndexOf("超出Excel单元格32767", StringComparison.Ordinal) >= 0, "oversized join yields explicit reference");
                string reference = row[1].Substring(row[1].LastIndexOf('L'), 11); StringBuilder recovered = new StringBuilder();
                foreach (string[] part in DiskRows.Read(FindTable(result, "超长字段明细").RowsPath))
                    if (part[0] == reference) { Check(part[3].Length <= 30000, "long segment bounded"); recovered.Append(part[3]); }
                Check(recovered.ToString() == a + "|" + b, "long-field detail reconstructs complete deduplicated source order");
            }
        }

        private static void ExternalSortAndPaging()
        {
            using (Fixture f = new Fixture(TaskMode.Duplicates, Col("id", ColumnKind.Identifier, true)))
            {
                f.Config.MemoryBudgetMb = 8; InputSource input = f.Input("sort.xlsx", "Input");
                const int total = 6000; string padding = new String('Q', 1100);
                f.IO.Generate = delegate(InputSource source, JobConfig config, CancellationToken token) { return GenerateKeys(source.Path, total, padding); };
                JobResult result = f.Run();
                Check(result.InputRows == total && result.OutputRows == total, "8MiB external sort row count");
                Check(new FileInfo(Path.Combine(result.WorkDirectory, "index.rows")).Length > 4194304L, "fixture exceeds 4MiB sorting half-budget and requires multiple runs");
                using (ResultPager pager = new ResultPager(result.ResultRowsPath))
                {
                    Check(pager.Count == total, "pager count after external sort");
                    string[][] page = pager.GetPage(5, 257);
                    Check(page.Length == 257 && page[0][0] == KeyFor(1285, padding) && page[256][0] == KeyFor(1541, padding), "source order/noncheckpoint-aligned paging");
                    Check(Cell(result, page[0], "出现或匹配次数") == "2", "duplicate counts after multirun merge");
                    Check(pager.GetPage(999, 257).Length == 0, "pager beyond end");
                }
                Check(Rows(result.ResultRowsPath)[0][0] == KeyFor(0, padding), "stable first source row after sorted index");
                f.IO.Generate = null; f.IO.Data[input.Path].Add(Row(Text("again")));
                Check(f.Run().OutputRows == 1, "no retained state between jobs");
            }
        }
        private static IEnumerable<SourceRow> GenerateKeys(string file, int total, string padding)
        { for (int i = 0; i < total; i++) yield return new SourceRow { File = file, Sheet = "Data", RowNumber = i + 2, Cells = Row(Text(KeyFor(i, padding))) }; }
        private static string KeyFor(int index, string padding) { return (2999 - index % 3000).ToString("D4", CultureInfo.InvariantCulture) + padding; }

        private static void LimitsPartialAndCancellation()
        {
            using (Fixture f = new Fixture(TaskMode.Append, Col("x", ColumnKind.Text, false)))
            {
                f.Config.MaxRowsPerRole = 3; f.Config.AllowPartial = true;
                f.Input("limit1.xlsx", "Input", Row(Text("1")), Row(Text("2"))); f.Input("limit2.xlsx", "Input", Row(Text("3")), Row(Text("4")));
                ExpectFailure(delegate { f.Run(); }, "超过配置上限", "row limit spans files and cannot become partial success");
                Check(Directory.GetDirectories(f.Temp).Length == 0, "failed limit removes work directory");
            }
            using (Fixture f = new Fixture(TaskMode.Append, Col("x", ColumnKind.Text, false)))
            {
                InputSource broken = f.Input("broken.xlsx", "Input", Row(Text("before")), Row(Text("after"))); f.IO.ThrowAfterPath = broken.Path; f.IO.ThrowAfter = 1;
                ExpectFailure(delegate { f.Run(); }, "读取失败", "input exception fails closed by default");
                Check(Directory.GetDirectories(f.Temp).Length == 0, "failed read removes work directory");
                f.Config.AllowPartial = true; JobResult result = f.Run();
                Check(result.Partial && result.InputRows == 1 && result.OutputRows == 1 && ContainsIssue(result, "部分结果"), "explicit partial retains read prefix with issue");
            }
            using (Fixture f = new Fixture(TaskMode.Duplicates, Col("x", ColumnKind.Identifier, true)))
            {
                f.Input("cancel.xlsx", "Input", Row(Text("a")), Row(Text("a")));
                using (CancellationTokenSource cancellation = new CancellationTokenSource()) { cancellation.Cancel(); ExpectCancellation(delegate { f.Run(null, cancellation.Token); }, "pre-cancelled job"); }
                Check(Directory.GetDirectories(f.Temp).Length == 0, "pre-cancel cleans work directory");
                using (CancellationTokenSource cancellation = new CancellationTokenSource())
                {
                    StageCancellation progress = new StageCancellation(cancellation, "磁盘排序");
                    ExpectCancellation(delegate { f.Run(progress, cancellation.Token); }, "sorting-stage cancellation"); Check(progress.Seen, "sorting progress reached");
                }
                Check(Directory.GetDirectories(f.Temp).Length == 0, "cancelled sorting cleans disk work");
            }
        }

        private sealed class StageCancellation : IProgress<WorkProgress>
        {
            private readonly CancellationTokenSource source; private readonly string stage; public bool Seen;
            public StageCancellation(CancellationTokenSource cancellation, string expectedStage) { source = cancellation; stage = expectedStage; }
            public void Report(WorkProgress value) { if (value.Stage == stage) { Seen = true; source.Cancel(); } }
        }
        private sealed class FakeIO : IWorkbookIO
        {
            public readonly Dictionary<string, List<List<CellData>>> Data = new Dictionary<string, List<List<CellData>>>(StringComparer.OrdinalIgnoreCase);
            public Func<InputSource, JobConfig, CancellationToken, IEnumerable<SourceRow>> Generate;
            public string ThrowAfterPath; public int ThrowAfter;
            public WorkbookMetadata Inspect(string path, int headerRow, int previewRows, CancellationToken token) { throw new NotSupportedException(); }
            public void Export(string outputPath, IList<ExportTable> tables, JobConfig config, IProgress<WorkProgress> progress, CancellationToken token) { throw new NotSupportedException(); }
            public IEnumerable<SourceRow> Read(InputSource input, JobConfig config, string workDirectory, CancellationToken token)
            {
                if (Generate != null) { foreach (SourceRow row in Generate(input, config, token)) yield return row; yield break; }
                List<List<CellData>> rows = Data[input.Path];
                for (int i = 0; i < rows.Count; i++)
                {
                    token.ThrowIfCancellationRequested(); if (input.Path == ThrowAfterPath && i == ThrowAfter) throw new IOException("fixture input failed");
                    yield return new SourceRow { File = input.Path, Sheet = "Data", RowNumber = i + 2, Cells = rows[i] };
                }
            }
        }
        private sealed class Fixture : IDisposable
        {
            public readonly string Root, Temp; public readonly JobConfig Config; public readonly FakeIO IO = new FakeIO();
            public Fixture(TaskMode mode, params ColumnSpec[] columns)
            {
                Root = Path.Combine(Path.GetTempPath(), "ExcelWorkbench-EngineTests-" + Guid.NewGuid().ToString("N")); Temp = Path.Combine(Root, "work"); Directory.CreateDirectory(Temp);
                Config = new JobConfig { Mode = mode, Columns = new List<ColumnSpec>(columns), TempDirectory = Temp, OutputPath = Path.Combine(Root, "result.xlsx"), MemoryBudgetMb = 8 };
            }
            public InputSource Input(string filename, string role, params List<CellData>[] rows)
            {
                string path = Path.Combine(Root, filename); File.WriteAllBytes(path, new byte[0]); InputSource input = new InputSource { Path = path, Role = role }; SheetInput sheet = new SheetInput { Name = "Data" };
                for (int i = 0; i < Config.Columns.Count; i++) sheet.Columns.Add(Config.Columns[i].Name, i);
                input.Sheets.Add(sheet); Config.Inputs.Add(input); IO.Data.Add(path, new List<List<CellData>>(rows)); return input;
            }
            public JobResult Run() { return Run(null, CancellationToken.None); }
            public JobResult Run(IProgress<WorkProgress> progress, CancellationToken token) { return new Engine(IO).Run(Config, progress, token); }
            public void Dispose() { if (Directory.Exists(Root)) Directory.Delete(Root, true); }
        }
        private static ColumnSpec Col(string name, ColumnKind kind, bool key) { return new ColumnSpec { Name = name, Kind = kind, Key = key }; }
        private static ColumnSpec Agg(string name, ColumnKind kind, AggregateKind aggregate) { ColumnSpec c = Col(name, kind, false); c.Aggregate = aggregate; return c; }
        private static CellData Text(string raw) { return new CellData { Kind = "Text", Raw = raw }; }
        private static CellData Number(string raw) { return new CellData { Kind = "Number", Raw = raw }; }
        private static CellData Empty() { return new CellData(); }
        private static List<CellData> Row(params CellData[] cells) { return new List<CellData>(cells); }
        private static List<string[]> Rows(string path) { return new List<string[]>(DiskRows.Read(path)); }
        private static string Cell(JobResult result, string[] row, string name) { int i = result.ResultHeaders.IndexOf(name); Check(i >= 0, "header " + name); return row[i]; }
        private static ExportTable FindTable(JobResult result, string name) { return result.Tables.Find(delegate(ExportTable table) { return table.Name == name; }); }
        private static bool HasError(JobConfig config, string text) { foreach (string e in ConfigStore.Validate(config)) if (e.IndexOf(text, StringComparison.Ordinal) >= 0) return true; return false; }
        private static bool ContainsIssue(JobResult result, string text) { foreach (string[] row in DiskRows.Read(FindTable(result, "异常与冲突").RowsPath)) foreach (string cell in row) if (cell.IndexOf(text, StringComparison.Ordinal) >= 0) return true; return false; }
        private static void ExpectFailure(Action action, string text, string message) { try { action(); } catch (Exception ex) { Check(ex.Message.IndexOf(text, StringComparison.Ordinal) >= 0, message + " reason: " + ex.Message); return; } throw new InvalidOperationException("EngineTests: expected failure: " + message); }
        private static void ExpectCancellation(Action action, string message) { try { action(); } catch (OperationCanceledException) { return; } throw new InvalidOperationException("EngineTests: expected cancellation: " + message); }
        private static void Check(bool value, string message) { if (!value) throw new InvalidOperationException("EngineTests: " + message); }
    }
}

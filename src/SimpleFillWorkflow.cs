using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace ExcelWorkbench
{
    /// <summary>Preview freezes a typed disk result; Export never replays mutable display data.</summary>
    public sealed class SimpleFillWorkflow
    {
        private const int MaximumRows = 100000;
        private const int MaximumColumns = 256;
        private const int MaximumSources = 128;
        private const int MaximumWarnings = 32;
        private const long MaximumIndexBytes = 64L * 1024L * 1024L;
        private const string XlsStorageNotice = "XLS只读取存储值，不计算公式；公式身份由标准BIFF5/8 FORMULA记录辅助识别，非标准扩展不保证识别。";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly char[] EdgeWhitespace = { ' ', '\t', '\r', '\n', '\u00A0', '\u3000' };
        private static readonly ConditionalWeakTable<SimpleFillPlan, FrozenPlan> Plans = new ConditionalWeakTable<SimpleFillPlan, FrozenPlan>();

        public SimpleFillPlan Preview(SimpleFillRequest request, IProgress<WorkProgress> progress, CancellationToken token)
        {
            // Copy synchronously, before any source I/O or progress callback can change UI selections.
            SimpleFillRequest copy = CopyRequest(request);
            token.ThrowIfCancellationRequested();
            Validate(copy);
            return new PreviewContext(copy, progress, token).Execute();
        }

        public SimpleFillOutcome Export(SimpleFillPlan plan, string outputPath, IProgress<WorkProgress> progress, CancellationToken token)
        {
            if (plan == null) throw new ArgumentNullException("plan");
            FrozenPlan frozen;
            if (!Plans.TryGetValue(plan, out frozen)) throw new InvalidOperationException("请重新预览匹配回填后再导出；此计划不存在或已经释放。");
            lock (frozen.Gate)
            {
                if (frozen.Disposed || frozen.DisposeRequested) throw new InvalidOperationException("预览计划已经释放，请重新预览。");
                if (frozen.Exporting) throw new InvalidOperationException("此预览计划正在导出，请等待本次导出完成。");
                frozen.Exporting = true;
            }
            List<FileStream> inputs = null;
            bool succeeded = false;
            Stopwatch watch = Stopwatch.StartNew();
            ThrottledProgress sink = new ThrottledProgress(progress);
            try
            {
                token.ThrowIfCancellationRequested();
                string destination = ValidateDestination(outputPath, frozen.WorkDirectory);
                if (!File.Exists(frozen.RowsPath)) throw new IOException("预览缓存已不存在，请重新预览后再导出。");
                List<string> protectedPaths = ProtectedPaths(frozen, destination, token);
                sink.Report(new WorkProgress { Stage = "核对源文件", Total = frozen.InputPaths.Count, Message = "正在核对预览时的源文件SHA-256；源文件变化后必须重新预览。" });
                // Keep read locks until commit: hashes cannot be invalidated while the result is written.
                inputs = LockInputs(frozen.InputPaths, frozen.InputHashes, frozen.InputIdentities, token);
                token.ThrowIfCancellationRequested();
                SimpleFillOutcome outcome = new SimpleFillOutcome
                {
                    OutputPath = destination, Rows = frozen.Rows, FilledRows = frozen.FilledRows,
                    ReviewRows = frozen.ReviewRows, Summary = frozen.Summary.Replace("匹配回填预览完成：", "匹配回填导出完成：")
                };
                new WorkbookIO().ExportSimple(destination, new List<string>(frozen.Headers), frozen.RowsPath, protectedPaths, sink, token);
                // ExportSimple owns the final cancellation check and atomic commit. Never throw on cancellation here.
                succeeded = true;
                outcome.ElapsedSeconds = watch.Elapsed.TotalSeconds;
                sink.Report(new WorkProgress { Stage = "完成", Processed = frozen.Rows, Total = frozen.Rows, Message = outcome.Summary });
                return outcome;
            }
            finally
            {
                CloseInputs(inputs);
                bool dispose;
                lock (frozen.Gate)
                {
                    frozen.Exporting = false;
                    dispose = !succeeded || frozen.DisposeRequested;
                    if (dispose) frozen.Disposed = true;
                }
                if (dispose) ReleasePlan(plan, frozen);
            }
        }

        internal static void DisposePlan(SimpleFillPlan plan)
        {
            if (plan == null) return;
            plan.Disposed = true;
            FrozenPlan frozen;
            if (!Plans.TryGetValue(plan, out frozen)) return;
            lock (frozen.Gate)
            {
                if (frozen.Disposed) return;
                frozen.DisposeRequested = true;
                // Disposal during an export is deferred. No lock spans file I/O or a progress callback.
                if (frozen.Exporting) return;
                frozen.Disposed = true;
            }
            ReleasePlan(plan, frozen);
        }

        private static void ReleasePlan(SimpleFillPlan plan, FrozenPlan frozen)
        {
            plan.Disposed = true;
            string warning = CleanupDirectory(frozen.WorkDirectory);
            if (warning != null) AddCleanupWarning(plan, warning);
            Plans.Remove(plan);
        }

        private sealed class FrozenPlan
        {
            internal readonly string WorkDirectory, RowsPath, Summary;
            internal readonly List<string> Headers, InputPaths;
            internal readonly Dictionary<string, string> InputHashes, InputIdentities;
            internal readonly long Rows, FilledRows, ReviewRows;
            internal readonly object Gate = new object();
            internal bool Disposed, Exporting, DisposeRequested;

            internal FrozenPlan(SimpleFillPlan plan, Dictionary<string, string> identities)
            {
                WorkDirectory = plan.WorkDirectory; RowsPath = plan.RowsPath; Summary = plan.Summary;
                Headers = new List<string>(plan.ExportHeaders); InputPaths = new List<string>(plan.InputPaths);
                InputHashes = new Dictionary<string, string>(plan.InputHashes, StringComparer.OrdinalIgnoreCase);
                InputIdentities = new Dictionary<string, string>(identities, StringComparer.OrdinalIgnoreCase);
                Rows = plan.Rows; FilledRows = plan.FilledRows; ReviewRows = plan.ReviewRows;
            }
        }

        private static SimpleFillRequest CopyRequest(SimpleFillRequest source)
        {
            if (source == null) throw new ArgumentNullException("request");
            if (source.Sources == null || source.Sources.Count < 1 || source.Sources.Count > MaximumSources)
                throw new ArgumentException("请配置1至128张来源工作表。");
            SimpleFillRequest copy = new SimpleFillRequest
            {
                Target = CopySheet(source.Target), TargetKeyColumn = source.TargetKeyColumn,
                OutputColumn = source.OutputColumn, OutputHeader = source.OutputHeader,
                Conflict = source.Conflict, Write = source.Write, TrimEdges = source.TrimEdges,
                IgnoreCase = source.IgnoreCase, RemoveInvisible = source.RemoveInvisible,
                IgnoreInnerWhitespace = source.IgnoreInnerWhitespace, MaxRows = source.MaxRows,
                MaximumIndexBytes = source.MaximumIndexBytes, TempDirectory = source.TempDirectory
            };
            foreach (SimpleFillSource item in source.Sources)
            {
                if (item == null) throw new ArgumentException("来源配置不能包含空项。");
                SimpleFillFilter filter = item.Filter;
                copy.Sources.Add(new SimpleFillSource
                {
                    Sheet = CopySheet(item.Sheet), KeyColumn = item.KeyColumn, ValueColumn = item.ValueColumn,
                    Filter = filter == null ? new SimpleFillFilter() : new SimpleFillFilter
                    {
                        Enabled = filter.Enabled, Column = filter.Column, Operator = filter.Operator,
                        Value = filter.Value, Value2 = filter.Value2
                    }
                });
            }
            return copy;
        }

        private static SimpleSheet CopySheet(SimpleSheet source)
        {
            if (source == null || source.Headers == null) throw new ArgumentException("请先选择文件、工作表和表头。");
            return new SimpleSheet { FilePath = source.FilePath, SheetName = source.SheetName,
                HeaderRow = source.HeaderRow, Headers = new List<string>(source.Headers) };
        }

        private static void Validate(SimpleFillRequest request)
        {
            if (request.MaxRows < 1 || request.MaxRows > MaximumRows)
                throw new ArgumentException("目标和全部来源各自最多100000个物理数据行（含表内空白行），行数限制必须在1至100000之间。");
            if (request.MaximumIndexBytes < 1 || request.MaximumIndexBytes > MaximumIndexBytes)
                throw new ArgumentException("匹配索引的估算内存上限必须大于0且不超过64MiB。");
            if (!Enum.IsDefined(typeof(SimpleFillConflict), request.Conflict) || !Enum.IsDefined(typeof(SimpleFillWrite), request.Write))
                throw new ArgumentException("回填冲突或写入策略无效，请重新选择。");
            ValidateSheet(request.Target);
            ValidateColumn(request.Target, request.TargetKeyColumn, "目标匹配列");
            if (request.OutputColumn < 0 || request.OutputColumn >= MaximumColumns)
                throw new ArgumentException("目标写入列必须在第1至256列之间。");
            if (request.OutputColumn >= request.Target.Headers.Count)
                ValidateText(request.OutputHeader ?? "", "新增写入列表头");
            if (!String.IsNullOrWhiteSpace(request.TempDirectory)) request.TempDirectory = Path.GetFullPath(request.TempDirectory);
            foreach (SimpleFillSource source in request.Sources)
            {
                ValidateSheet(source.Sheet);
                ValidateColumn(source.Sheet, source.KeyColumn, "来源匹配列");
                ValidateColumn(source.Sheet, source.ValueColumn, "来源取值列");
                if (source.Filter.Enabled)
                {
                    ValidateColumn(source.Sheet, source.Filter.Column, "筛选列");
                    if (!Enum.IsDefined(typeof(FilterOperator), source.Filter.Operator)) throw new ArgumentException("筛选操作符无效。");
                    PrepareFilter(source.Filter, request);
                }
            }
        }

        private static void ValidateSheet(SimpleSheet sheet)
        {
            if (String.IsNullOrWhiteSpace(sheet.FilePath)) throw new ArgumentException("所选工作表缺少文件路径。");
            sheet.FilePath = Path.GetFullPath(sheet.FilePath);
            if (!File.Exists(sheet.FilePath)) throw new FileNotFoundException("找不到源文件：" + sheet.FilePath, sheet.FilePath);
            if (String.IsNullOrEmpty(sheet.SheetName)) throw new ArgumentException("请为文件选择工作表：" + Path.GetFileName(sheet.FilePath));
            if (sheet.HeaderRow < 1 || sheet.HeaderRow > 1048576) throw new ArgumentException(Location(sheet) + "的表头行号超出Excel允许范围。");
            if (sheet.Headers.Count < 1 || sheet.Headers.Count > MaximumColumns)
                throw new InvalidDataException(Location(sheet) + "必须包含1至256列，不会自动删除超出的列。");
            for (int i = 0; i < sheet.Headers.Count; i++)
            {
                if (sheet.Headers[i] == null) throw new InvalidDataException(ColumnLocation(sheet, i) + "表头无效；空表头应为空字符串。");
                ValidateText(sheet.Headers[i], ColumnLocation(sheet, i) + "表头");
            }
        }

        private static void ValidateColumn(SimpleSheet sheet, int column, string name)
        {
            if (column < 0 || column >= sheet.Headers.Count) throw new ArgumentException(Location(sheet) + "的" + name + "不在所选物理列范围内。");
        }

        private static void ValidateText(string value, string location)
        {
            if (value.Length > 32767) throw new InvalidDataException(location + "超过Excel单元格32767字符上限，已停止以免截断。");
            for (int i = 0; i < value.Length; i++)
            {
                if (Char.IsHighSurrogate(value[i]))
                {
                    if (i + 1 >= value.Length || !Char.IsLowSurrogate(value[i + 1])) throw new InvalidDataException(location + "含有不完整的Unicode代理对。");
                    i++;
                }
                else if (Char.IsLowSurrogate(value[i])) throw new InvalidDataException(location + "含有不完整的Unicode代理对。");
            }
        }

        private sealed class PreparedFilter
        {
            internal FilterOperator Operator;
            internal string Value = "", Value2 = "";
            internal string[] Items;
        }

        private static PreparedFilter PrepareFilter(SimpleFillFilter filter, SimpleFillRequest request)
        {
            PreparedFilter result = new PreparedFilter { Operator = filter.Operator };
            if (!filter.Enabled || filter.Operator == FilterOperator.IsEmpty || filter.Operator == FilterOperator.IsNotEmpty) return result;
            result.Value = CleanLiteral(filter.Value ?? "", request);
            if (filter.Operator == FilterOperator.InList)
            {
                List<string> values = new List<string>();
                foreach (string item in (filter.Value ?? "").Split(new char[] { ';', '\r', '\n' }, StringSplitOptions.None))
                {
                    string cleaned = CleanLiteral(item, request);
                    if (cleaned.Length != 0) values.Add(cleaned);
                }
                if (values.Count == 0) throw new ArgumentException("列表筛选至少需要一个非空操作数；请用分号或换行分隔（不按逗号分隔）。");
                result.Items = values.ToArray(); return result;
            }
            if (result.Value.Length == 0) throw new ArgumentException("筛选操作数清洗后为空，请填写非空文字，或选择“为空/不为空”。");
            if (!IsNumericOperator(filter.Operator)) return result;
            string canonical, error;
            if (!Normalizer.TryCanonicalNumber(result.Value, out canonical, out error)) throw new ArgumentException("数值筛选操作数无效：" + error);
            result.Value = canonical;
            if (filter.Operator == FilterOperator.Between)
            {
                if (!Normalizer.TryCanonicalNumber(CleanLiteral(filter.Value2 ?? "", request), out canonical, out error))
                    throw new ArgumentException("数值区间上界无效：" + error);
                result.Value2 = canonical;
                if (Normalizer.CompareNumbers(result.Value, result.Value2) > 0) throw new ArgumentException("数值区间下界不能大于上界。");
            }
            return result;
        }

        private static bool IsNumericOperator(FilterOperator value)
        {
            return value == FilterOperator.Greater || value == FilterOperator.GreaterOrEqual || value == FilterOperator.Less ||
                value == FilterOperator.LessOrEqual || value == FilterOperator.Between;
        }

        private sealed class KeyValue
        {
            internal string Text = "";
            internal bool Empty, Risk;
        }

        private sealed class Candidate
        {
            internal CellData Cell;
            internal string Type, Value;
            internal SimpleSheet Sheet;
            internal int RowNumber;
            internal long Bytes;
        }

        private sealed class OriginRef
        {
            internal SimpleSheet Sheet;
            internal int RowNumber;
        }

        private sealed class MatchSet
        {
            internal Candidate Selected;
            internal OriginRef RiskSource;
            internal bool Risk, Conflict;
            internal long Matches;
        }

        private enum FilterResult { Pass, Excluded, Unknown }

        private sealed class Snapshot
        {
            internal string Path, Hash;
        }

        private sealed class PreviewContext
        {
            private readonly SimpleFillRequest request;
            private readonly CancellationToken token;
            private readonly WorkbookIO io = new WorkbookIO();
            private readonly SimpleFillPlan plan = new SimpleFillPlan();
            private readonly Stopwatch watch = Stopwatch.StartNew();
            private readonly ThrottledProgress progress;
            private readonly HashSet<string> warningSet = new HashSet<string>(StringComparer.Ordinal);
            private readonly Dictionary<SimpleSheet, SimpleSheet> snapshots = new Dictionary<SimpleSheet, SimpleSheet>();
            private readonly Dictionary<string, string> identities = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, MatchSet> index;
            private readonly Dictionary<SimpleFillSource, PreparedFilter> filters = new Dictionary<SimpleFillSource, PreparedFilter>();
            private long indexBytes = 1048576L;
            private long unknownSourceKeys;
            private bool warningOverflow;

            internal PreviewContext(SimpleFillRequest value, IProgress<WorkProgress> sink, CancellationToken cancellation)
            {
                request = value; token = cancellation; progress = new ThrottledProgress(sink);
                index = new Dictionary<string, MatchSet>(request.IgnoreCase ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
                foreach (SimpleFillSource source in request.Sources)
                {
                    filters.Add(source, PrepareFilter(source.Filter, request));
                    // Candidate origins share immutable request path/sheet strings, not one full path per key.
                    indexBytes += 128L + 2L * (source.Sheet.FilePath.Length + source.Sheet.SheetName.Length);
                }
            }

            internal SimpleFillPlan Execute()
            {
                try
                {
                    token.ThrowIfCancellationRequested();
                    Report("准备", 0, 0, "正在创建独立工作副本并冻结所选配置。");
                    plan.WorkDirectory = AppTemp.CreateDirectory(request.TempDirectory, "ExcelWorkbench-fill-");
                    plan.RowsPath = Path.Combine(plan.WorkDirectory, "result.rows");
                    plan.InputPaths = new List<string>();
                    plan.InputHashes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    SnapshotInputs();
                    ValidateSnapshots();
                    Charge(0);
                    BuildIndex();
                    plan.ExportHeaders = new List<string>(request.Target.Headers);
                    while (plan.ExportHeaders.Count <= request.OutputColumn) plan.ExportHeaders.Add("");
                    if (request.OutputColumn >= request.Target.Headers.Count) plan.ExportHeaders[request.OutputColumn] = request.OutputHeader ?? "";
                    plan.ExportHeaders.Add(StatusHeader(plan.ExportHeaders));
                    DiskRows.Writer writer;
                    try { writer = new DiskRows.Writer(plan.RowsPath); }
                    catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, plan.WorkDirectory); }
                    using (writer) FillTargets(writer);
                    token.ThrowIfCancellationRequested();
                    Report("核对源文件", 0, plan.InputPaths.Count, "正在确认源文件仍与独立工作副本一致。");
                    List<FileStream> inputs = LockInputs(plan.InputPaths, plan.InputHashes, identities, token);
                    CloseInputs(inputs);
                    token.ThrowIfCancellationRequested();
                    plan.ElapsedSeconds = watch.Elapsed.TotalSeconds;
                    plan.Summary = "匹配回填预览完成：目标" + Count(plan.Rows) + "行，回填" + Count(plan.FilledRows) +
                        "行，保留已有值" + Count(plan.KeptRows) + "行，未找到" + Count(plan.NotFoundRows) + "行，空键" + Count(plan.EmptyKeyRows) +
                        "行，冲突" + Count(plan.ConflictRows) + "行，需核对" + Count(plan.ReviewRows) + "行。来源共" + Count(plan.SourceRows) +
                        "个物理数据行（筛选前、含表内空白行），筛掉" + Count(plan.FilteredRows) + "行，风险" + Count(plan.SourceRiskRows) +
                        "行，空值跳过" + Count(plan.SourceEmptyValueRows) + "行，空键排除" + Count(plan.SourceEmptyKeyRows) + "行。导出保留全部目标行及原列顺序。";
                    Report("预览完成", plan.Rows, plan.Rows, plan.Summary);
                    token.ThrowIfCancellationRequested();
                    Plans.Add(plan, new FrozenPlan(plan, identities));
                    return plan;
                }
                catch
                {
                    plan.Disposed = true;
                    string warning = CleanupDirectory(plan.WorkDirectory);
                    if (warning != null) Warn(warning);
                    throw;
                }
            }

            private List<SimpleSheet> Selections()
            {
                List<SimpleSheet> result = new List<SimpleSheet> { request.Target };
                foreach (SimpleFillSource source in request.Sources) result.Add(source.Sheet);
                return result;
            }

            private void SnapshotInputs()
            {
                List<SimpleSheet> selectedSheets = Selections();
                // Capture every original name before copying; all aliases must still resolve to the captured identity.
                foreach (SimpleSheet selected in selectedSheets)
                {
                    token.ThrowIfCancellationRequested();
                    if (identities.ContainsKey(selected.FilePath)) continue;
                    identities.Add(selected.FilePath, SimplePathSafety.Key(selected.FilePath));
                    plan.InputPaths.Add(selected.FilePath);
                }
                Dictionary<string, Snapshot> copied = new Dictionary<string, Snapshot>(StringComparer.Ordinal);
                foreach (SimpleSheet selected in selectedSheets)
                {
                    token.ThrowIfCancellationRequested();
                    string identity = identities[selected.FilePath];
                    Snapshot snapshot;
                    if (!copied.TryGetValue(identity, out snapshot))
                    {
                        string folder = Path.Combine(plan.WorkDirectory, "input-" + (copied.Count + 1).ToString(Invariant));
                        try { Directory.CreateDirectory(folder); }
                        catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, folder); }
                        string path = Path.Combine(folder, Path.GetFileName(selected.FilePath));
                        CopyInput(selected.FilePath, path, identity);
                        using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, FileOptions.SequentialScan))
                            snapshot = new Snapshot { Path = path, Hash = Hash(stream, token) };
                        copied.Add(identity, snapshot);
                    }
                    if (!String.Equals(SimplePathSafety.Key(selected.FilePath), identity, StringComparison.Ordinal))
                        throw new IOException("源文件在创建预览副本时被替换，请重新选择：" + selected.FilePath);
                    plan.InputHashes[selected.FilePath] = snapshot.Hash;
                    SimpleSheet copy = CopySheet(selected); copy.FilePath = snapshot.Path;
                    snapshots.Add(selected, copy);
                }
            }

            private void CopyInput(string source, string destination, string identity)
            {
                SimpleWorkflow.CopySnapshot(destination,
                    delegate
                    {
                        FileStream stream = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, FileOptions.SequentialScan);
                        try
                        {
                            if (!String.Equals(SimplePathSafety.Key(source), identity, StringComparison.Ordinal))
                                throw new IOException("源文件在创建预览副本前被替换，请重新选择：" + source);
                            return stream;
                        }
                        catch { stream.Dispose(); throw; }
                    },
                    delegate { return new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.SequentialScan); },
                    delegate(long copied, long total) { Report("快照", copied, total, "正在复制源文件：" + Path.GetFileName(source)); }, token);
            }

            private void ValidateSnapshots()
            {
                Dictionary<string, Dictionary<int, List<SimpleSheet>>> groups = new Dictionary<string, Dictionary<int, List<SimpleSheet>>>(StringComparer.OrdinalIgnoreCase);
                foreach (SimpleSheet selected in Selections())
                {
                    SimpleSheet copy = snapshots[selected];
                    Dictionary<int, List<SimpleSheet>> byHeader;
                    if (!groups.TryGetValue(copy.FilePath, out byHeader)) { byHeader = new Dictionary<int, List<SimpleSheet>>(); groups.Add(copy.FilePath, byHeader); }
                    List<SimpleSheet> sheets;
                    if (!byHeader.TryGetValue(copy.HeaderRow, out sheets)) { sheets = new List<SimpleSheet>(); byHeader.Add(copy.HeaderRow, sheets); }
                    sheets.Add(selected);
                }
                foreach (KeyValuePair<string, Dictionary<int, List<SimpleSheet>>> book in groups)
                foreach (KeyValuePair<int, List<SimpleSheet>> group in book.Value)
                {
                    token.ThrowIfCancellationRequested();
                    Report("校验表头", 0, 0, "正在全扫描宽度并逐列核对" + Location(group.Value[0]) + "的原始表头。");
                    WorkbookMetadata metadata = io.InspectSimple(book.Key, group.Key, 0, plan.WorkDirectory, token);
                    foreach (string warning in metadata.Warnings) Warn(warning);
                    foreach (SimpleSheet selected in group.Value)
                    {
                        token.ThrowIfCancellationRequested(); SheetMetadata actual = null;
                        foreach (SheetMetadata sheet in metadata.Sheets)
                            if (String.Equals(sheet.Name, selected.SheetName, StringComparison.Ordinal)) { actual = sheet; break; }
                        if (actual == null) throw new InvalidDataException(Location(selected) + "已不存在，请重新选择源文件。");
                        AssertHeaders(selected, actual.Headers);
                        if (actual.HeaderCells != null) ValidateCells(actual.HeaderCells, selected, selected.HeaderRow);
                    }
                }
            }

            private void BuildIndex()
            {
                foreach (SimpleFillSource source in request.Sources)
                foreach (SourceRow row in ReadRows(source.Sheet))
                {
                    token.ThrowIfCancellationRequested();
                    if (++plan.SourceRows > request.MaxRows)
                        throw new InvalidDataException("所选来源工作表累计超过" + Count(request.MaxRows) + "个物理数据行（筛选前、含表内空白行），请减少来源或拆分任务。");
                    FilterResult filter = MatchFilter(source, row);
                    // A definitely excluded row cannot contaminate any key, even if its other cells are risky.
                    if (filter == FilterResult.Excluded) { plan.FilteredRows++; ReportSource(source); continue; }
                    CellData cell = row.Cells[source.ValueColumn];
                    KeyValue valueRisk = NormalizeKey(cell);
                    KeyValue key = NormalizeKey(row.Cells[source.KeyColumn]);
                    bool safeEmptyValue = !valueRisk.Risk && IsBlank(cell);
                    if (!key.Risk && key.Empty) plan.SourceEmptyKeyRows++;
                    if (safeEmptyValue) plan.SourceEmptyValueRows++;
                    // Risk propagation precedes empty-value skipping; unknown rows must not authorize a fill.
                    if (key.Risk)
                    {
                        plan.SourceRiskRows++; unknownSourceKeys++; ReportSource(source); continue;
                    }
                    if (key.Empty)
                    {
                        if (filter == FilterResult.Unknown || valueRisk.Risk) plan.SourceRiskRows++;
                        ReportSource(source); continue;
                    }
                    if (filter == FilterResult.Unknown || valueRisk.Risk)
                    {
                        plan.SourceRiskRows++;
                        MatchSet risk = FindOrAdd(key.Text);
                        risk.Risk = true;
                        if (filter == FilterResult.Pass) risk.Matches++;
                        if (risk.RiskSource == null)
                        {
                            Charge(48L);
                            risk.RiskSource = new OriginRef { Sheet = source.Sheet, RowNumber = row.RowNumber };
                        }
                        ReportSource(source); continue;
                    }
                    if (safeEmptyValue) { ReportSource(source); continue; }
                    MatchSet matches = FindOrAdd(key.Text); matches.Matches++;
                    Candidate candidate = MakeCandidate(cell, source.Sheet, row.RowNumber);
                    if (matches.Selected == null)
                    {
                        Charge(candidate.Bytes); matches.Selected = candidate;
                    }
                    else
                    {
                        if (!SameValue(matches.Selected, candidate)) matches.Conflict = true;
                        if (request.Conflict == SimpleFillConflict.Last)
                        {
                            Charge(candidate.Bytes - matches.Selected.Bytes); matches.Selected = candidate;
                        }
                    }
                    ReportSource(source);
                }
                if (unknownSourceKeys > 0)
                    Warn("来源含有无法可靠比较的匹配键，可能隐藏冲突或改变首末条选择；原本可回填的目标一律需核对，未命中也不会确定标为未找到。仅补空白模式的安全非空目标可保留原值；不会恢复numeric已丢失的位数。");
                if (plan.SourceRiskRows > 0)
                    Warn("来源中需核对的候选或无法确定是否通过筛选的记录已保留风险；可靠匹配键下的风险会使该键需核对，选择首条或末条也不会绕过。");
            }

            private MatchSet FindOrAdd(string key)
            {
                MatchSet result;
                if (!index.TryGetValue(key, out result))
                {
                    Charge(192L + key.Length * 2L);
                    result = new MatchSet(); index.Add(key, result);
                }
                return result;
            }

            private void Charge(long added)
            {
                if (added > request.MaximumIndexBytes - indexBytes)
                    throw new InvalidDataException("匹配索引达到估算内存上限（最多64MiB，包含键、候选值、来源信息及索引开销），已停止而未截断。请减少一次处理的来源或超长字段。");
                indexBytes += added;
            }

            private Candidate MakeCandidate(CellData cell, SimpleSheet sheet, int rowNumber)
            {
                string type = cell.Kind ?? "";
                string value = cell.Raw ?? "";
                if (IsCalendar(cell))
                {
                    type = "Date";
                    value = NormalizeKey(cell).Text;
                }
                else if (String.Equals(type, "Number", StringComparison.OrdinalIgnoreCase))
                {
                    string error;
                    if (!Normalizer.TryCanonicalNumber(cell.Raw, out value, out error)) throw new InvalidDataException("可靠候选含无效数值：" + error);
                    type = "Number";
                }
                else if (String.Equals(type, "Text", StringComparison.OrdinalIgnoreCase)) type = "Text";
                else if (String.Equals(type, "Boolean", StringComparison.OrdinalIgnoreCase)) type = "Boolean";
                CellData copy = CloneCell(cell);
                // Include candidate/CellData/string overhead, exact value payloads, and its physical origin reference.
                long bytes = 256L + 2L * (type.Length + value.Length + (copy.Kind ?? "").Length +
                    (copy.Raw ?? "").Length + (copy.Format ?? "").Length + (copy.Warning ?? "").Length);
                return new Candidate { Cell = copy, Type = type, Value = value, Sheet = sheet, RowNumber = rowNumber, Bytes = bytes };
            }

            private static bool SameValue(Candidate left, Candidate right)
            {
                return String.Equals(left.Type, right.Type, StringComparison.Ordinal) && String.Equals(left.Value, right.Value, StringComparison.Ordinal);
            }

            private FilterResult MatchFilter(SimpleFillSource source, SourceRow row)
            {
                if (!source.Filter.Enabled) return FilterResult.Pass;
                CellData cell = row.Cells[source.Filter.Column];
                if (NormalizeKey(cell).Risk) return FilterResult.Unknown;
                bool empty = IsBlank(cell);
                PreparedFilter filter = filters[source];
                if (filter.Operator == FilterOperator.IsEmpty) return empty ? FilterResult.Pass : FilterResult.Excluded;
                if (filter.Operator == FilterOperator.IsNotEmpty) return empty ? FilterResult.Excluded : FilterResult.Pass;
                if (empty) return FilterResult.Excluded;
                string actual = CleanLiteral(cell.Raw ?? "", request);
                StringComparison comparison = request.IgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
                bool matched;
                if (IsNumericOperator(filter.Operator))
                {
                    if (!String.Equals(cell.Kind, "Number", StringComparison.OrdinalIgnoreCase) && !String.Equals(cell.Kind, "Text", StringComparison.OrdinalIgnoreCase))
                        return FilterResult.Unknown;
                    string canonical, error;
                    if (!Normalizer.TryCanonicalNumber(actual, out canonical, out error)) return FilterResult.Unknown;
                    int order = Normalizer.CompareNumbers(canonical, filter.Value);
                    switch (filter.Operator)
                    {
                        case FilterOperator.Greater: matched = order > 0; break;
                        case FilterOperator.GreaterOrEqual: matched = order >= 0; break;
                        case FilterOperator.Less: matched = order < 0; break;
                        case FilterOperator.LessOrEqual: matched = order <= 0; break;
                        default: matched = order >= 0 && Normalizer.CompareNumbers(canonical, filter.Value2) <= 0; break;
                    }
                }
                else
                {
                    switch (filter.Operator)
                    {
                        case FilterOperator.Equal: matched = String.Equals(actual, filter.Value, comparison); break;
                        case FilterOperator.NotEqual: matched = !String.Equals(actual, filter.Value, comparison); break;
                        case FilterOperator.Contains: matched = actual.IndexOf(filter.Value, comparison) >= 0; break;
                        case FilterOperator.StartsWith: matched = actual.StartsWith(filter.Value, comparison); break;
                        case FilterOperator.EndsWith: matched = actual.EndsWith(filter.Value, comparison); break;
                        case FilterOperator.InList:
                            matched = false;
                            foreach (string item in filter.Items) if (String.Equals(actual, item, comparison)) { matched = true; break; }
                            break;
                        default: return FilterResult.Unknown;
                    }
                }
                return matched ? FilterResult.Pass : FilterResult.Excluded;
            }

            private void FillTargets(DiskRows.Writer writer)
            {
                foreach (SourceRow row in ReadRows(request.Target))
                {
                    token.ThrowIfCancellationRequested();
                    if (plan.Rows >= request.MaxRows) throw new InvalidDataException("目标表超过物理行数上限。");
                    CellData original = request.OutputColumn < row.Cells.Count ? row.Cells[request.OutputColumn] : new CellData();
                    CellData keyCell = row.Cells[request.TargetKeyColumn];
                    KeyValue key = NormalizeKey(keyCell);
                    MatchSet matches = null;
                    if (!key.Risk && !key.Empty) index.TryGetValue(key.Text, out matches);
                    string status;
                    bool filled = false;
                    if (NormalizeKey(original).Risk || key.Risk) { status = "需核对"; plan.ReviewRows++; }
                    else if (key.Empty) { status = "空键"; plan.EmptyKeyRows++; }
                    else if (matches != null && matches.Risk) { status = "需核对"; plan.ReviewRows++; }
                    else if (unknownSourceKeys > 0)
                    {
                        if (request.Write == SimpleFillWrite.OnlyEmpty && !IsBlank(original)) { status = "保留原值"; plan.KeptRows++; }
                        else { status = "需核对"; plan.ReviewRows++; }
                    }
                    else if (matches == null || matches.Selected == null) { status = "未找到"; plan.NotFoundRows++; }
                    else if (matches.Conflict && request.Conflict == SimpleFillConflict.RequireSameValue) { status = "冲突"; plan.ConflictRows++; }
                    else if (request.Write == SimpleFillWrite.OnlyEmpty && !IsBlank(original)) { status = "保留原值"; plan.KeptRows++; }
                    else { status = "已回填"; plan.FilledRows++; filled = true; }
                    List<CellData> cells = new List<CellData>(row.Cells);
                    while (cells.Count <= request.OutputColumn) cells.Add(new CellData());
                    if (filled) cells[request.OutputColumn] = CloneCell(matches.Selected.Cell);
                    cells.Add(new CellData { Kind = "Text", Raw = status });
                    try { writer.Add(SimpleData.Encode(cells)); }
                    catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, plan.WorkDirectory); }
                    plan.Rows++;
                    if (plan.Preview.Count < 200)
                    {
                        string proposed = matches != null && matches.Selected != null ? matches.Selected.Cell.Raw : "";
                        string origin = matches == null ? "" : matches.RiskSource != null ?
                            SourceLocation(matches.RiskSource.Sheet, matches.RiskSource.RowNumber) :
                            matches.Selected == null ? "" : SourceLocation(matches.Selected.Sheet, matches.Selected.RowNumber);
                        plan.Preview.Add(new SimpleFillPreviewRow { RowNumber = row.RowNumber, Key = AuditText(keyCell.Raw),
                            Original = AuditText(original.Raw), Proposed = AuditText(proposed), Status = status,
                            Source = AuditText(origin), Matches = matches == null ? 0 : matches.Matches });
                    }
                    Report("匹配回填", plan.Rows, 0, "正在按目标表的原始行序生成回填结果，不修改原件。");
                }
            }

            private string AuditText(string text)
            {
                if (text != null && text.Length > 512) Warn("界面审计预览中的超长文字已缩短显示；磁盘结果和导出仍保留完整原文。");
                return SimpleData.PreviewText(text);
            }

            private IEnumerable<SourceRow> ReadRows(SimpleSheet selected)
            {
                int previous = selected.HeaderRow;
                foreach (SourceRow row in io.ReadSimple(snapshots[selected], plan.WorkDirectory, request.MaxRows, token))
                {
                    token.ThrowIfCancellationRequested();
                    if (row == null || row.Cells == null || row.Cells.Count != selected.Headers.Count)
                        throw new InvalidDataException(Location(selected) + "的读取列数与所选表头不一致，已停止以免丢失数据。");
                    if (row.RowNumber <= previous) throw new InvalidDataException(Location(selected) + "的物理行号重复或乱序。");
                    if ((long)row.RowNumber - selected.HeaderRow > request.MaxRows)
                        throw new InvalidDataException(Location(selected) + "超过" + Count(request.MaxRows) + "个物理数据行（含表内空白行）。");
                    ValidateCells(row.Cells, selected, row.RowNumber);
                    while ((long)previous + 1 < row.RowNumber)
                    {
                        token.ThrowIfCancellationRequested(); previous++;
                        List<CellData> blank = new List<CellData>(selected.Headers.Count);
                        for (int i = 0; i < selected.Headers.Count; i++) blank.Add(new CellData());
                        yield return new SourceRow { File = selected.FilePath, Sheet = selected.SheetName, RowNumber = previous, Cells = blank };
                    }
                    previous = row.RowNumber;
                    yield return row;
                }
                // No trailing formatted/empty area is fabricated. Gaps before real data retain physical order.
            }

            private void ValidateCells(IList<CellData> cells, SimpleSheet selected, int rowNumber)
            {
                for (int i = 0; i < cells.Count; i++)
                {
                    token.ThrowIfCancellationRequested(); CellData cell = cells[i];
                    if (cell == null) throw new InvalidDataException(ColumnLocation(selected, i) + "/第" + Count(rowNumber) + "行缺少完整单元格信息。");
                    if (cell.Formula)
                    {
                        if (!cell.HasCachedValue) throw new InvalidDataException(ColumnLocation(selected, i) + "/第" + Count(rowNumber) +
                            "行的公式没有缓存值。请先用Excel重新计算并保存源文件，再重新预览；本次未改动结果文件。");
                        Warn("源表含公式：只使用已保存的缓存值，不计算公式；输出保留缓存值而不是公式，公式匹配键/候选值/目标写入格一律需核对。");
                    }
                    if (String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase)) Warn("源表含Excel错误值：既有错误值原样保留；错误匹配键、筛选格或候选值需核对，不会覆盖风险目标格。");
                    if (!String.IsNullOrEmpty(cell.Warning)) Warn(cell.Warning);
                }
            }

            // Deliberately mirrors SimpleWorkflow's private policy; candidates are never rewritten by cleaning.
            private KeyValue NormalizeKey(CellData cell)
            {
                KeyValue value = new KeyValue();
                if (cell == null) { value.Empty = true; return value; }
                bool warningRisk = !String.IsNullOrEmpty(cell.Warning) && !String.Equals(cell.Warning, XlsStorageNotice, StringComparison.Ordinal);
                value.Risk = cell.Formula || warningRisk || String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase);
                bool numeric = String.Equals(cell.Kind, "Number", StringComparison.OrdinalIgnoreCase);
                bool calendar = IsCalendar(cell);
                if (numeric)
                {
                    string canonical, error;
                    bool valid = Normalizer.TryCanonicalNumber(cell.Raw, out canonical, out error);
                    bool precisionRisk = !valid || TooManyNumericDigits(canonical);
                    value.Risk = value.Risk || precisionRisk;
                    value.Text = valid ? canonical : cell.Raw ?? "";
                    value.Empty = value.Text.Length == 0;
                    if (precisionRisk) Warn("比较列中存在超过15位的整数、超过15位有效数字的小数或无效数值，可能已有精度损失，已标记需核对；不会尝试恢复丢失的数字。");
                    if (!calendar || !valid) return value;
                }
                if (calendar)
                {
                    CellData comparable = CloneCell(cell); comparable.Warning = warningRisk ? cell.Warning : "";
                    ColumnSpec dateKey = new ColumnSpec { Kind = ColumnKind.Date, DateFormat = cell.Format ?? "yyyy-MM-dd",
                        Clean = new CleanOptions { TrimEdges = false } };
                    NormalizedCell normalized = Normalizer.Normalize(comparable, dateKey, true);
                    value.Risk = value.Risk || normalized.Risk || !normalized.Valid;
                    value.Text = normalized.Canonical ?? ""; value.Empty = normalized.Empty;
                    if (!normalized.Valid || (numeric && !cell.Date1904 && value.Text.StartsWith("1900-02-29", StringComparison.Ordinal)))
                        Warn("比较列中存在无法确认的日期，或Excel虚构的1900-02-29（序号60），已标记需核对；日期比较会统一1900/1904日期系统。");
                    return value;
                }
                if (!String.Equals(cell.Kind, "Empty", StringComparison.OrdinalIgnoreCase) && !String.Equals(cell.Kind, "Text", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Date", StringComparison.OrdinalIgnoreCase) && !String.Equals(cell.Kind, "Boolean", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase)) value.Risk = true;
                value.Text = CleanLiteral(cell.Raw ?? "", request);
                value.Empty = String.Equals(cell.Kind, "Empty", StringComparison.OrdinalIgnoreCase) || value.Text.Length == 0;
                if (value.Empty) value.Text = "";
                return value;
            }

            private bool IsBlank(CellData cell)
            {
                if (cell == null) return true;
                if (cell.Formula) return false;
                if (String.Equals(cell.Kind, "Empty", StringComparison.OrdinalIgnoreCase)) return true;
                return String.Equals(cell.Kind, "Text", StringComparison.OrdinalIgnoreCase) && CleanLiteral(cell.Raw ?? "", request).Length == 0;
            }

            private void Warn(string message)
            {
                if (String.IsNullOrEmpty(message) || warningSet.Contains(message)) return;
                if (plan.Warnings.Count < MaximumWarnings - 1) { warningSet.Add(message); plan.Warnings.Add(message); }
                else if (!warningOverflow) { warningOverflow = true; plan.Warnings.Add("其他提示已省略：提示列表最多保留32项；所有行的数据安全检查仍会执行。"); }
            }

            private void ReportSource(SimpleFillSource source)
            {
                Report("建立来源索引", plan.SourceRows, 0, "正在筛选并索引" + Location(source.Sheet) + "；累计行数包含筛选前的表内空白行。");
            }

            private void Report(string stage, long processed, long total, string message)
            {
                progress.Report(new WorkProgress { Stage = stage, Processed = processed, Total = total, Issues = plan.Warnings.Count, Message = message });
            }
        }

        private static bool IsCalendar(CellData cell)
        {
            return String.Equals(cell.Kind, "Date", StringComparison.OrdinalIgnoreCase) ||
                (String.Equals(cell.Kind, "Number", StringComparison.OrdinalIgnoreCase) && WorkbookIO.DateFormatHasCalendar(cell.Format));
        }

        private static bool TooManyNumericDigits(string canonical)
        {
            int start = canonical.Length > 0 && canonical[0] == '-' ? 1 : 0;
            int point = canonical.IndexOf('.');
            if (point < 0) return canonical.Length - start > 15;
            int significant = 0; bool started = false;
            for (int i = start; i < canonical.Length; i++)
            {
                char digit = canonical[i]; if (digit == '.') continue;
                if (!started && digit == '0') continue;
                started = true; if (++significant > 15) return true;
            }
            return false;
        }

        private static string CleanLiteral(string text, SimpleFillRequest request)
        {
            string value = text;
            if (request.RemoveInvisible) value = value.Replace("\u200B", "").Replace("\uFEFF", "");
            if (request.TrimEdges) value = value.Trim(EdgeWhitespace);
            if (!request.IgnoreInnerWhitespace || value.Length < 3) return value;

            // Ignoring interior whitespace never discards the leading/trailing runs.
            int first = 0, last = value.Length - 1;
            while (first <= last && Char.IsWhiteSpace(value[first])) first++;
            while (last > first && Char.IsWhiteSpace(value[last])) last--;
            for (int i = first + 1; i < last; i++)
            {
                if (!Char.IsWhiteSpace(value[i])) continue;
                StringBuilder compact = new StringBuilder(value.Length);
                compact.Append(value, 0, i);
                for (; i < last; i++) if (!Char.IsWhiteSpace(value[i])) compact.Append(value[i]);
                return compact.Append(value, last, value.Length - last).ToString();
            }
            return value;
        }

        private static CellData CloneCell(CellData cell)
        {
            return new CellData { Kind = cell.Kind, Raw = cell.Raw, Format = cell.Format, Formula = cell.Formula,
                HasCachedValue = cell.HasCachedValue, Date1904 = cell.Date1904, Warning = cell.Warning };
        }

        private static void AssertHeaders(SimpleSheet selected, IList<string> actual)
        {
            int shared = Math.Min(selected.Headers.Count, actual.Count);
            for (int i = 0; i < shared; i++)
                if (!String.Equals(selected.Headers[i], actual[i], StringComparison.Ordinal))
                    throw new InvalidDataException(ColumnLocation(selected, i) + "原始表头已改变：原为「" + HeaderLabel(selected.Headers[i]) +
                        "」，现为「" + HeaderLabel(actual[i]) + "」。请重新选择文件及列；不会自动清洗或改名。");
            if (selected.Headers.Count != actual.Count)
                throw new InvalidDataException(Location(selected) + "的全扫描列数已改变：原为" + Count(selected.Headers.Count) + "列，现为" + Count(actual.Count) + "列，请重新选择；不会删除原列。");
        }

        private static string HeaderLabel(string text)
        {
            if (text == null) return "<无效>";
            if (text.Length == 0) return "<空表头>";
            return Normalizer.Visible(text.Length <= 80 ? text : text.Substring(0, 80) + "…");
        }

        private static string StatusHeader(IList<string> headers)
        {
            HashSet<string> used = new HashSet<string>(headers, StringComparer.Ordinal);
            const string name = "回填状态";
            if (!used.Contains(name)) return name;
            for (int i = 2; ; i++)
            {
                string value = name + "(" + i.ToString(Invariant) + ")";
                if (!used.Contains(value)) return value;
            }
        }

        private static string Location(SimpleSheet sheet) { return "文件「" + Path.GetFileName(sheet.FilePath) + "」/工作表「" + sheet.SheetName + "」"; }
        private static string ColumnLocation(SimpleSheet sheet, int column) { return Location(sheet) + "/第" + (column + 1).ToString(Invariant) + "列"; }
        private static string SourceLocation(SimpleSheet sheet, int row) { return sheet.FilePath + " / " + sheet.SheetName + " / 第" + row.ToString(Invariant) + "行"; }
        private static string Count(long number) { return number.ToString("N0", CultureInfo.GetCultureInfo("zh-CN")); }

        private static string Hash(FileStream stream, CancellationToken token)
        {
            using (SHA256 sha = SHA256.Create())
            {
                byte[] buffer = new byte[65536]; int read;
                stream.Position = 0;
                while ((read = stream.Read(buffer, 0, buffer.Length)) != 0)
                {
                    token.ThrowIfCancellationRequested(); sha.TransformBlock(buffer, 0, read, buffer, 0);
                }
                token.ThrowIfCancellationRequested(); sha.TransformFinalBlock(new byte[0], 0, 0);
                return BitConverter.ToString(sha.Hash).Replace("-", "");
            }
        }

        private static List<FileStream> LockInputs(IList<string> paths, IDictionary<string, string> hashes,
            IDictionary<string, string> identities, CancellationToken token)
        {
            List<FileStream> streams = new List<FileStream>();
            try
            {
                foreach (string path in paths)
                {
                    token.ThrowIfCancellationRequested();
                    FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, FileOptions.SequentialScan);
                    streams.Add(stream);
                    if (!String.Equals(SimplePathSafety.Key(path), identities[path], StringComparison.Ordinal) ||
                        !String.Equals(Hash(stream, token), hashes[path], StringComparison.Ordinal))
                        throw new IOException("源文件自预览快照后发生变化或被替换，请重新预览：" + path);
                }
                return streams;
            }
            catch { CloseInputs(streams); throw; }
        }

        private static void CloseInputs(List<FileStream> streams)
        {
            if (streams == null) return;
            foreach (FileStream stream in streams) { try { stream.Dispose(); } catch { } }
        }

        private static string ValidateDestination(string outputPath, string workDirectory)
        {
            if (String.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("请选择结果文件保存位置。");
            string destination = Path.GetFullPath(outputPath);
            if (!String.Equals(Path.GetExtension(destination), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("结果文件必须为.xlsx。");
            string parent = Path.GetDirectoryName(destination);
            if (!Directory.Exists(parent)) throw new DirectoryNotFoundException("结果文件夹不存在，请重新选择保存位置。");
            if (Directory.Exists(destination)) throw new IOException("结果路径是文件夹，请选择.xlsx文件名。");
            if (destination.StartsWith(workDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                throw new IOException("结果不能保存在本次预览的临时工作目录中。");
            if (SameDirectory(parent, workDirectory)) throw new IOException("结果不能保存在预览缓存目录或其别名中。");
            foreach (string directory in Directory.GetDirectories(workDirectory, "*", SearchOption.AllDirectories))
                if (SameDirectory(parent, directory)) throw new IOException("结果不能保存在预览缓存子目录或其别名中。");
            return destination;
        }

        private static bool SameDirectory(string left, string right)
        {
            // SamePath accepts files only; a missing child resolves its existing parent through a native handle.
            // No probe is created. Using the same unused child name compares the parents' real final paths.
            string name, first, second;
            do
            {
                name = ".sf-" + Guid.NewGuid().ToString("N");
                first = Path.Combine(left, name); second = Path.Combine(right, name);
            }
            while (File.Exists(first) || Directory.Exists(first) || File.Exists(second) || Directory.Exists(second));
            return SimplePathSafety.SamePath(first, second);
        }

        private static List<string> ProtectedPaths(FrozenPlan frozen, string destination, CancellationToken token)
        {
            // Include ORIGINAL paths in ExportSimple's final native-identity check, plus every current cache file.
            List<string> paths = new List<string>(frozen.InputPaths);
            foreach (string path in Directory.GetFiles(frozen.WorkDirectory, "*", SearchOption.AllDirectories)) paths.Add(path);
            foreach (string path in paths)
            {
                token.ThrowIfCancellationRequested();
                if (SimplePathSafety.SamePath(path, destination)) throw new IOException("结果不能覆盖任一输入或预览中间文件（包括文件链接和路径别名）。");
            }
            return paths;
        }

        private static string CleanupDirectory(string directory)
        {
            if (String.IsNullOrEmpty(directory)) return null;
            try { if (Directory.Exists(directory)) Directory.Delete(directory, true); return null; }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
            catch (System.Security.SecurityException) { }
            return "预览缓存未能自动清理，可在关闭占用它的程序后手动删除：" + directory;
        }

        private static void AddCleanupWarning(SimpleFillPlan plan, string message)
        {
            if (plan.Warnings == null) plan.Warnings = new List<string>();
            if (plan.Warnings.Count < MaximumWarnings) plan.Warnings.Add(message);
        }

        private sealed class ThrottledProgress : IProgress<WorkProgress>
        {
            private readonly IProgress<WorkProgress> sink;
            private readonly Stopwatch watch = Stopwatch.StartNew();
            private long lastMilliseconds = -150;
            private string lastStage;
            internal ThrottledProgress(IProgress<WorkProgress> value) { sink = value; }
            public void Report(WorkProgress value)
            {
                if (sink == null || value == null) return;
                long now = watch.ElapsedMilliseconds;
                if (String.Equals(lastStage, value.Stage, StringComparison.Ordinal) && now - lastMilliseconds < 150) return;
                lastStage = value.Stage; lastMilliseconds = now;
                // Observers cannot turn an already committed output into an apparent failure.
                try { sink.Report(value); } catch (Exception) { }
            }
        }
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace ExcelWorkbench
{
    /// <summary>Two disk-backed operations. The request and all source workbooks are snapshotted before processing.</summary>
    public sealed class SimpleWorkflow
    {
        private const int MaximumRows = 100000;
        private const int MaximumInputColumns = 256;
        private const int MaximumWarnings = 32;
        private const long MaximumKeyBytes = 64L * 1024L * 1024L;
        private const string XlsStorageNotice = "XLS只读取存储值，不计算公式；公式身份由标准BIFF5/8 FORMULA记录辅助识别，非标准扩展不保证识别。";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly char[] EdgeWhitespace = { ' ', '\t', '\r', '\n', '\u00A0', '\u3000' };

        public SimpleOutcome Run(SimpleRequest request, IProgress<WorkProgress> progress, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            SimpleRequest copy = CopyRequest(request);
            Validate(copy);
            return new RunContext(copy, progress, token).Execute();
        }

        public Task<SimpleOutcome> RunAsync(SimpleRequest request, IProgress<WorkProgress> progress, CancellationToken token)
        {
            // Capture selections before the worker is scheduled, not after UI controls can change.
            SimpleRequest copy = CopyRequest(request);
            return Task.Run(() => Run(copy, progress, token), token);
        }

        private static SimpleRequest CopyRequest(SimpleRequest source)
        {
            if (source == null) throw new ArgumentNullException("request");
            SimpleRequest copy = new SimpleRequest
            {
                Mode = source.Mode,
                TargetColumn = source.TargetColumn,
                ReferenceColumn = source.ReferenceColumn,
                TrimEdges = source.TrimEdges,
                IgnoreCase = source.IgnoreCase,
                RemoveInvisible = source.RemoveInvisible,
                IgnoreInnerWhitespace = source.IgnoreInnerWhitespace,
                SortSameFileDuplicates = source.SortSameFileDuplicates,
                OutputPath = source.OutputPath,
                TempDirectory = source.TempDirectory,
                MaxRows = source.MaxRows
            };
            if (source.Mode == SimpleMode.Lookup)
            {
                copy.Target = CopySheet(source.Target);
                copy.Reference = CopySheet(source.Reference);
            }
            else if (source.Mode == SimpleMode.Append && source.Sheets != null)
            {
                foreach (SimpleSheet sheet in source.Sheets) copy.Sheets.Add(CopySheet(sheet));
            }
            return copy;
        }

        private static SimpleSheet CopySheet(SimpleSheet source)
        {
            if (source == null) throw new ArgumentException("请先选择文件和工作表。");
            if (source.Headers == null) throw new ArgumentException("所选工作表缺少表头信息，请重新选择文件。");
            return new SimpleSheet
            {
                FilePath = source.FilePath,
                SheetName = source.SheetName,
                HeaderRow = source.HeaderRow,
                Headers = new List<string>(source.Headers)
            };
        }

        private static void Validate(SimpleRequest request)
        {
            if (request.Mode != SimpleMode.Lookup && request.Mode != SimpleMode.Append)
                throw new ArgumentException("请选择查重或追加。");
            if (request.SortSameFileDuplicates && request.Mode != SimpleMode.Lookup)
                throw new ArgumentException("重复组优先并整行排序仅适用于查重，请在追加时关闭此选项。");
            if (request.MaxRows < 1 || request.MaxRows > MaximumRows)
                throw new ArgumentException("每侧查重或追加总量的物理行数上限必须在1至100000之间（含表内空白行）。");
            if (String.IsNullOrWhiteSpace(request.OutputPath)) throw new ArgumentException("请选择结果文件的保存位置。");
            request.OutputPath = Path.GetFullPath(request.OutputPath);
            if (!String.Equals(Path.GetExtension(request.OutputPath), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("结果文件必须使用.xlsx扩展名。");
            if (!Directory.Exists(Path.GetDirectoryName(request.OutputPath)))
                throw new DirectoryNotFoundException("结果文件的文件夹不存在，请重新选择保存位置。");
            if (Directory.Exists(request.OutputPath)) throw new IOException("结果路径是文件夹，请选择.xlsx文件名。");
            if (!String.IsNullOrWhiteSpace(request.TempDirectory)) request.TempDirectory = Path.GetFullPath(request.TempDirectory);

            List<SimpleSheet> selected = Selections(request);
            if (selected.Count == 0) throw new ArgumentException("请至少选择一张要追加的工作表。");
            Dictionary<string, HashSet<string>> uniqueSheets = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (SimpleSheet sheet in selected)
            {
                if (String.IsNullOrWhiteSpace(sheet.FilePath)) throw new ArgumentException("所选工作表缺少文件路径。");
                sheet.FilePath = Path.GetFullPath(sheet.FilePath);
                if (!File.Exists(sheet.FilePath)) throw new FileNotFoundException("找不到源文件：" + sheet.FilePath, sheet.FilePath);
                if (SimplePathSafety.SamePath(sheet.FilePath, request.OutputPath))
                    throw new IOException("结果文件不能覆盖源文件（包括文件链接或目录别名）：" + Path.GetFileName(sheet.FilePath) + "。请另选保存位置。");
                string sourceKey = SimplePathSafety.Key(sheet.FilePath);
                if (String.IsNullOrEmpty(sheet.SheetName)) throw new ArgumentException("请为文件选择工作表：" + Path.GetFileName(sheet.FilePath));
                if (sheet.HeaderRow < 1 || sheet.HeaderRow > 1048576)
                    throw new ArgumentException(Location(sheet) + "的表头行号超出Excel允许范围。");
                if (sheet.Headers.Count == 0 || sheet.Headers.Count > MaximumInputColumns)
                    throw new InvalidDataException(Location(sheet) + "的表头必须包含1至256列；不会自动删除超出的列。");
                for (int i = 0; i < sheet.Headers.Count; i++) ValidateHeader(sheet, i);
                if (request.Mode == SimpleMode.Append)
                {
                    HashSet<string> names;
                    if (!uniqueSheets.TryGetValue(sourceKey, out names))
                    {
                        names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        uniqueSheets.Add(sourceKey, names);
                    }
                    if (!names.Add(sheet.SheetName))
                        throw new InvalidDataException(Location(sheet) + "被重复选择（文件链接、短路径和目录别名也属于同一来源）。请删除重复项；同一文件的不同工作表可以追加。");
                    AssertHeaders(selected[0].Headers, sheet.Headers, sheet, "追加要求清洗不可见字符后每列名称、位置和列数一致", true);
                }
            }
            if (request.Mode == SimpleMode.Lookup)
            {
                if (request.TargetColumn < 0 || request.TargetColumn >= request.Target.Headers.Count)
                    throw new ArgumentException("请选择目标表B中用于查重的列。");
                if (request.ReferenceColumn < 0 || request.ReferenceColumn >= request.Reference.Headers.Count)
                    throw new ArgumentException("请选择参照表A中用于查重的列。");
                if (request.SortSameFileDuplicates && !SimplePathSafety.SamePath(request.Target.FilePath, request.Reference.FilePath))
                    throw new ArgumentException("重复组优先并整行排序要求A和B来自同一物理工作簿；当前选择的是不同文件，请关闭此选项或重新选择。");
            }
        }

        private static List<SimpleSheet> Selections(SimpleRequest request)
        {
            if (request.Mode == SimpleMode.Lookup) return new List<SimpleSheet> { request.Reference, request.Target };
            return request.Sheets;
        }

        private static void ValidateHeader(SimpleSheet sheet, int column)
        {
            string header = sheet.Headers[column];
            if (header == null)
                throw new InvalidDataException(ColumnLocation(sheet, column) + "的表头信息无效，请重新选择文件。空表头应为空字符串。");
            if (header.Length > 32767)
                throw new InvalidDataException(ColumnLocation(sheet, column) + "的表头超过Excel单元格32767字符上限，已停止以免截断。");
            // Excel control-character escapes are reversible; only malformed UTF-16 must be rejected.
            for (int i = 0; i < header.Length; i++)
            {
                if (Char.IsHighSurrogate(header[i]))
                {
                    if (i + 1 >= header.Length || !Char.IsLowSurrogate(header[i + 1]))
                        throw new InvalidDataException(ColumnLocation(sheet, column) + "的表头含有不完整的Unicode代理对，已停止，未修改表头。");
                    i++;
                }
                else if (Char.IsLowSurrogate(header[i]))
                    throw new InvalidDataException(ColumnLocation(sheet, column) + "的表头含有不完整的Unicode代理对，已停止，未修改表头。");
            }
        }

        private static void AssertHeaders(IList<string> expected, IList<string> actual, SimpleSheet sheet, string reason, bool normalize = false)
        {
            int shared = Math.Min(expected.Count, actual.Count);
            for (int i = 0; i < shared; i++)
            {
                if (!String.Equals(normalize ? HeaderNormalizer.Normalize(expected[i]) : expected[i],
                    normalize ? HeaderNormalizer.Normalize(actual[i]) : actual[i], StringComparison.Ordinal))
                    throw new InvalidDataException(ColumnLocation(sheet, i) + "表头不一致：原表头为「" + HeaderLabel(expected[i]) +
                        "」，当前为「" + HeaderLabel(actual[i]) + "」。" + reason + "；不会自动改名、裁剪空格或删除列。");
            }
            if (expected.Count != actual.Count)
                throw new InvalidDataException(ColumnLocation(sheet, shared) + "开始的列数不一致：应为" + expected.Count.ToString(Invariant) +
                    "列，实际为" + actual.Count.ToString(Invariant) + "列。" + reason + "；不会自动增加或删除原始列。");
        }

        private static string HeaderLabel(string value)
        {
            if (value == null) return "<无效>";
            if (value.Length == 0) return "<空表头>";
            string abbreviated = value.Length <= 80 ? value : value.Substring(0, 80) + "…";
            return Normalizer.Visible(abbreviated);
        }

        private static string Location(SimpleSheet sheet)
        {
            return "文件「" + Path.GetFileName(sheet.FilePath) + "」/工作表「" + sheet.SheetName + "」";
        }

        private static string ColumnLocation(SimpleSheet sheet, int column)
        {
            return Location(sheet) + "/第" + (column + 1).ToString(Invariant) + "列";
        }

        private sealed class KeyValue
        {
            public string Text = "";
            public bool Empty;
            public bool Risk;
        }

        private sealed class ReferenceMatch
        {
            public int Count; // Two is sufficient: excluding one physical row still leaves a reliable match.
            public int FirstRowNumber;
        }

        private sealed class TargetGroup
        {
            public int Count;
            public int FirstOrdinal;
        }

        private sealed class GroupedRow
        {
            public long Offset;
            public int Ordinal;
            public TargetGroup Group;
        }

        // Factories keep source and destination failure boundaries separate without global hooks.
        internal static void CopySnapshot(string destination, Func<Stream> openSource, Func<Stream> createSnapshot,
            Action<long, long> report, CancellationToken token)
        {
            Stream input = null, output = null;
            bool cacheOperation = false;
            try
            {
                token.ThrowIfCancellationRequested();
                input = openSource();
                cacheOperation = true; output = createSnapshot(); cacheOperation = false;
                byte[] buffer = new byte[65536];
                long copied = 0;
                if (report != null) report(0, input.Length);
                while (true)
                {
                    token.ThrowIfCancellationRequested();
                    int read = input.Read(buffer, 0, buffer.Length);
                    if (read == 0) break;
                    cacheOperation = true; output.Write(buffer, 0, read); cacheOperation = false;
                    copied += read;
                    if (report != null) report(copied, input.Length);
                }
                token.ThrowIfCancellationRequested();
                cacheOperation = true;
                output.Flush();
                Stream closing = output; output = null; closing.Dispose();
                cacheOperation = false;
                closing = input; input = null; closing.Dispose();
            }
            catch (Exception ex)
            {
                // Cleanup is secondary to the pending source/cache/cancellation/callback failure.
                if (output != null) { try { output.Dispose(); } catch { } }
                if (input != null) { try { input.Dispose(); } catch { } }
                if (cacheOperation) throw AppTemp.ExplainWriteFailure(ex, destination);
                throw;
            }
        }

        private sealed class RunContext
        {
            private readonly SimpleRequest request;
            private readonly CancellationToken token;
            private readonly WorkbookIO io = new WorkbookIO();
            private readonly Stopwatch watch = Stopwatch.StartNew();
            private readonly SimpleOutcome outcome = new SimpleOutcome();
            private readonly ThrottledProgress progress;
            private readonly HashSet<string> warningSet = new HashSet<string>(StringComparer.Ordinal);
            private readonly List<string> originalPaths = new List<string>();
            private readonly Dictionary<SimpleSheet, SimpleSheet> snapshots = new Dictionary<SimpleSheet, SimpleSheet>();
            private string workDirectory;
            private bool warningOverflow;
            private long referenceRows;
            private long referenceRiskRows;
            private long sortedGroupRows, sortedGroups;
            private bool excludeSelfMatch;

            public RunContext(SimpleRequest value, IProgress<WorkProgress> sink, CancellationToken cancellation)
            {
                request = value;
                token = cancellation;
                progress = new ThrottledProgress(sink);
            }

            public SimpleOutcome Execute()
            {
                outcome.OutputPath = request.OutputPath;
                try
                {
                    Report("准备", 0, 0, "正在检查文件并创建独立工作副本。");
                    token.ThrowIfCancellationRequested();
                    workDirectory = AppTemp.CreateDirectory(request.TempDirectory, "ExcelWorkbench-simple-");
                    SnapshotInputs();
                    ValidateSnapshots();
                    string rowsPath = Path.Combine(workDirectory, "result.rows");
                    using (DiskRows.Writer writer = new DiskRows.Writer(rowsPath))
                    {
                        if (request.Mode == SimpleMode.Lookup) Lookup(writer);
                        else Append(writer);
                    }
                    token.ThrowIfCancellationRequested();
                    Report("导出", 0, outcome.Rows, "正在写入一个结果工作表并完整回读校验；校验通过后才替换结果文件。");
                    token.ThrowIfCancellationRequested();
                    // These are ORIGINAL paths, not snapshot paths: never allow overwriting an input.
                    io.ExportSimple(request.OutputPath, outcome.Headers, rowsPath, originalPaths, progress, token);
                    // ExportSimple owns the last cancellation check before atomic commit. Do not throw after commit.
                }
                finally
                {
                    if (workDirectory != null)
                    {
                        try { if (Directory.Exists(workDirectory)) Directory.Delete(workDirectory, true); }
                        catch (IOException) { Warn("临时工作目录未能自动清理，可在关闭占用它的程序后手动删除：" + workDirectory); }
                        catch (UnauthorizedAccessException) { Warn("临时工作目录未能自动清理，可在关闭占用它的程序后手动删除：" + workDirectory); }
                    }
                }
                outcome.ElapsedSeconds = watch.Elapsed.TotalSeconds;
                if (request.Mode == SimpleMode.Lookup)
                    outcome.Summary = "查重完成：目标表B共" + Count(outcome.Rows) + "行；重复" + Count(outcome.DuplicateRows) +
                        "行，未重复" + Count(outcome.UniqueRows) + "行，空白" + Count(outcome.EmptyRows) + "行，需核对" +
                        Count(outcome.ReviewRows) + "行。参照表A共" + Count(referenceRows) + "行，其中需核对的比较值" +
                        Count(referenceRiskRows) + "行。" + LookupOrderSummary();
                else
                    outcome.Summary = "追加完成：按所选顺序追加" + Count(request.Sheets.Count) + "张工作表，共" + Count(outcome.Rows) +
                        "行（含表内空白行）。只保留一个表头，未查重、未聚合、未排序，已导出一个结果工作表。";
                Report("完成", outcome.Rows, outcome.Rows, outcome.Summary);
                return outcome;
            }

            private void SnapshotInputs()
            {
                Dictionary<string, string> copied = new Dictionary<string, string>(StringComparer.Ordinal);
                HashSet<string> originalNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (SimpleSheet selected in Selections(request))
                {
                    token.ThrowIfCancellationRequested();
                    string sourceKey = SimplePathSafety.Key(selected.FilePath);
                    if (originalNames.Add(selected.FilePath)) originalPaths.Add(selected.FilePath);
                    string snapshot;
                    if (!copied.TryGetValue(sourceKey, out snapshot))
                    {
                        string folder = Path.Combine(workDirectory, "input-" + (copied.Count + 1).ToString(Invariant));
                        try { Directory.CreateDirectory(folder); }
                        catch (Exception ex) { throw AppTemp.ExplainWriteFailure(ex, folder); }
                        snapshot = Path.Combine(folder, Path.GetFileName(selected.FilePath));
                        CopyInput(selected.FilePath, snapshot);
                        copied.Add(sourceKey, snapshot);
                    }
                    SimpleSheet copy = CopySheet(selected);
                    copy.FilePath = snapshot;
                    snapshots.Add(selected, copy);
                }
            }

            private void CopyInput(string source, string destination)
            {
                // FileShare.Read excludes writers for the entire copy, instead of mixing two workbook versions.
                CopySnapshot(destination,
                    delegate { return new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, FileOptions.SequentialScan); },
                    delegate { return new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536, FileOptions.SequentialScan); },
                    delegate(long copied, long total) { Report("快照", copied, total, "正在复制源文件：" + Path.GetFileName(source)); }, token);
            }

            private void ValidateSnapshots()
            {
                Dictionary<string, Dictionary<int, List<SimpleSheet>>> grouped = new Dictionary<string, Dictionary<int, List<SimpleSheet>>>(StringComparer.OrdinalIgnoreCase);
                foreach (SimpleSheet selected in Selections(request))
                {
                    token.ThrowIfCancellationRequested();
                    SimpleSheet copy = snapshots[selected];
                    Dictionary<int, List<SimpleSheet>> byHeader;
                    if (!grouped.TryGetValue(copy.FilePath, out byHeader))
                    {
                        byHeader = new Dictionary<int, List<SimpleSheet>>();
                        grouped.Add(copy.FilePath, byHeader);
                    }
                    List<SimpleSheet> group;
                    if (!byHeader.TryGetValue(copy.HeaderRow, out group))
                    {
                        group = new List<SimpleSheet>();
                        byHeader.Add(copy.HeaderRow, group);
                    }
                    group.Add(selected);
                }
                // Inspect once per workbook/header-row group, retaining no row previews or earlier workbooks.
                foreach (KeyValuePair<string, Dictionary<int, List<SimpleSheet>>> book in grouped)
                foreach (KeyValuePair<int, List<SimpleSheet>> group in book.Value)
                {
                    token.ThrowIfCancellationRequested();
                    Report("校验表头", 0, 0, "正在重新核对" + Location(group.Value[0]) + "的表头。");
                    WorkbookMetadata metadata = io.InspectSimple(book.Key, group.Key, 0, workDirectory, token);
                    foreach (string warning in metadata.Warnings) Warn(warning);
                    foreach (SimpleSheet selected in group.Value)
                    {
                        token.ThrowIfCancellationRequested();
                        SheetMetadata actual = null;
                        foreach (SheetMetadata sheet in metadata.Sheets)
                            if (String.Equals(sheet.Name, selected.SheetName, StringComparison.Ordinal)) { actual = sheet; break; }
                        if (actual == null) throw new InvalidDataException(Location(selected) + "已不存在，请重新选择源文件。");
                        AssertHeaders(selected.Headers, actual.Headers, selected, "文件内容自选取后发生变化，请重新选择文件和列");
                        if (actual.HeaderCells != null) ValidateCells(actual.HeaderCells, selected, selected.HeaderRow);
                    }
                }
            }

            private void Lookup(DiskRows.Writer writer)
            {
                outcome.Headers = new List<string>(request.Target.Headers);
                outcome.Headers.Add(StatusHeader(outcome.Headers));
                if (request.SortSameFileDuplicates) { LookupGrouped(writer); return; }
                // Membership lookup, not duplicate-count detection: a same-sheet/same-column value matches itself.
                if (String.Equals(snapshots[request.Reference].FilePath, snapshots[request.Target].FilePath, StringComparison.OrdinalIgnoreCase) &&
                    String.Equals(request.Reference.SheetName, request.Target.SheetName, StringComparison.Ordinal) &&
                    request.Reference.HeaderRow == request.Target.HeaderRow && request.ReferenceColumn == request.TargetColumn)
                    Warn("当前比较的是同一工作表的同一列：只判断是否出现在参照范围，可靠的非空值即使只出现一次也会标记“重复”，不是统计重复次数。");
                HashSet<string> reliableKeys = new HashSet<string>(request.IgnoreCase ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
                long keyBytes = 1048576; // Include hash table capacity/growth and object overhead, not just character payload.
                foreach (SourceRow row in ReadRows(request.Reference))
                {
                    referenceRows = (long)row.RowNumber - request.Reference.HeaderRow;
                    KeyValue key = NormalizeKey(row.Cells[request.ReferenceColumn]);
                    if (key.Risk) referenceRiskRows++;
                    else if (!key.Empty && !reliableKeys.Contains(key.Text))
                    {
                        long addedBytes = 128L + 2L * key.Text.Length;
                        if (addedBytes > MaximumKeyBytes - keyBytes)
                            throw new InvalidDataException(ColumnLocation(request.Reference, request.ReferenceColumn) +
                                "的查重键索引已达到约64MiB安全上限（已有" + Count(reliableKeys.Count) +
                                "个不同值）。请减少一次处理的参照数据量，或使用数据库处理超长字段；本次未改动结果文件。");
                        reliableKeys.Add(key.Text);
                        keyBytes += addedBytes;
                    }
                    Report("读取参照表", referenceRows, 0, "正在建立参照表A的可靠值索引；重复参照值只保留一次。");
                }
                if (referenceRiskRows > 0)
                    Warn("参照表A的比较列含有需核对的值。可靠值已命中仍标记“重复”；未命中的非空值只标记“需核对”，不会武断判为未重复。");
                foreach (SourceRow row in WithInternalBlankRows(request.Target))
                {
                    KeyValue key = NormalizeKey(row.Cells[request.TargetColumn]);
                    string status;
                    if (key.Risk) { status = "需核对"; outcome.ReviewRows++; }
                    else if (key.Empty) { status = "空白"; outcome.EmptyRows++; }
                    else if (reliableKeys.Contains(key.Text)) { status = "重复"; outcome.DuplicateRows++; }
                    else if (referenceRiskRows > 0) { status = "需核对"; outcome.ReviewRows++; }
                    else { status = "未重复"; outcome.UniqueRows++; }
                    List<CellData> values = new List<CellData>(row.Cells);
                    values.Add(new CellData { Kind = "Text", Raw = status });
                    WriteRow(writer, values);
                    Report("查重", outcome.Rows, 0, "正在保留目标表B的全部行，并追加查重状态。");
                }
            }

            private string LookupOrderSummary()
            {
                if (!request.SortSameFileDuplicates) return "保留原始列和行顺序，已导出一个结果工作表。";
                return "保留全部原始列和行；已将B中" + Count(sortedGroups) + "个可靠非空重复组（" + Count(sortedGroupRows) +
                    "行）移至最前，组按首次出现顺序、组内及其余行按原顺序排列。排序只依据B自身比较列的重复组；" +
                    (excludeSelfMatch ? "查重状态按A的实际物理数据范围判定，已排除同一物理行的自身命中。" :
                        "查重状态仍表示B值是否出现在A所选列中，状态为重复的行不一定属于B自身重复组。") +
                    "已导出一个结果工作表。";
            }

            private void LookupGrouped(DiskRows.Writer output)
            {
                // Validation used native file identity; the same physical input must also share its one snapshot.
                if (!String.Equals(snapshots[request.Reference].FilePath, snapshots[request.Target].FilePath, StringComparison.OrdinalIgnoreCase))
                    throw new IOException("创建工作副本时A和B不再是同一物理工作簿，请重新选择文件后再进行重复组排序；本次未改动结果文件。");
                excludeSelfMatch = String.Equals(request.Reference.SheetName, request.Target.SheetName, StringComparison.Ordinal) &&
                    request.ReferenceColumn == request.TargetColumn;
                StringComparer comparer = request.IgnoreCase ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;
                Dictionary<string, ReferenceMatch> references = new Dictionary<string, ReferenceMatch>(comparer);
                Dictionary<string, TargetGroup> groups = new Dictionary<string, TargetGroup>(comparer);
                // Reserve all bounded row-offset entries and dictionary growth before accepting key payloads.
                long keyBytes = 1048576L + request.MaxRows * 64L;
                foreach (SourceRow row in ReadRows(request.Reference))
                {
                    referenceRows = (long)row.RowNumber - request.Reference.HeaderRow;
                    KeyValue key = NormalizeKey(row.Cells[request.ReferenceColumn]);
                    if (key.Risk) referenceRiskRows++;
                    else if (!key.Empty)
                    {
                        ReferenceMatch match;
                        if (references.TryGetValue(key.Text, out match)) match.Count = 2;
                        else
                        {
                            ChargeGroupedKey(ref keyBytes, key.Text, request.Reference, request.ReferenceColumn, references.Count);
                            references.Add(key.Text, new ReferenceMatch { Count = 1, FirstRowNumber = row.RowNumber });
                        }
                    }
                    Report("读取参照表", referenceRows, 0, "正在建立参照表A的可靠值索引并记录原始物理行号。");
                }
                if (referenceRiskRows > 0)
                    Warn("参照表A的比较列含有需核对的值。可靠值已命中仍标记“重复”；未命中的非空值只标记“需核对”，不会武断判为未重复。");
                if (excludeSelfMatch)
                    Warn("已开启同工作簿重复组排序：同一工作表同一比较列按真实物理行号排除自身命中，仅A数据范围中的其他可靠相同值可标记“重复”。");
                else
                    Warn("已开启同工作簿重复组排序：查重状态仍按A所选列判断，整行排序仅按B自身比较列的可靠重复组，两者含义不同。");

                List<GroupedRow> rows = new List<GroupedRow>(Math.Min(request.MaxRows, 4096));
                string spoolPath = Path.Combine(workDirectory, "lookup-grouped.rows");
                using (FileStream spool = new FileStream(spoolPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536))
                using (BinaryWriter records = new BinaryWriter(spool, new UTF8Encoding(false)))
                {
                    foreach (SourceRow row in WithInternalBlankRows(request.Target))
                    {
                        token.ThrowIfCancellationRequested();
                        if (rows.Count >= request.MaxRows)
                            throw new InvalidDataException(Location(request.Target) + "的排序行索引超过物理行数上限；本次未改动结果文件。");
                        KeyValue key = NormalizeKey(row.Cells[request.TargetColumn]);
                        ReferenceMatch match;
                        string status;
                        if (key.Risk) { status = "需核对"; outcome.ReviewRows++; }
                        else if (key.Empty) { status = "空白"; outcome.EmptyRows++; }
                        else if (references.TryGetValue(key.Text, out match) &&
                            (!excludeSelfMatch || match.Count > 1 || match.FirstRowNumber != row.RowNumber))
                        { status = "重复"; outcome.DuplicateRows++; }
                        else if (referenceRiskRows > 0) { status = "需核对"; outcome.ReviewRows++; }
                        else { status = "未重复"; outcome.UniqueRows++; }

                        TargetGroup group = null;
                        if (!key.Risk && !key.Empty)
                        {
                            if (!groups.TryGetValue(key.Text, out group))
                            {
                                ChargeGroupedKey(ref keyBytes, key.Text, request.Target, request.TargetColumn, groups.Count);
                                group = new TargetGroup { FirstOrdinal = rows.Count };
                                groups.Add(key.Text, group);
                            }
                            group.Count++;
                            if (group.Count == 2) { sortedGroups++; sortedGroupRows += 2; }
                            else if (group.Count > 2) sortedGroupRows++;
                        }
                        GroupedRow entry = new GroupedRow { Offset = spool.Position, Ordinal = rows.Count, Group = group };
                        List<CellData> cells = new List<CellData>(row.Cells);
                        cells.Add(new CellData { Kind = "Text", Raw = status });
                        string[] record = SimpleData.Encode(cells);
                        records.Write(record.Length);
                        foreach (string field in record) { token.ThrowIfCancellationRequested(); records.Write(field ?? ""); }
                        rows.Add(entry);
                        Report("查重", rows.Count, 0, "正在记录目标表B的原始整行，空白和风险值不会作为可靠重复组。");
                    }
                }
                // Only the <=100000 small offsets are sorted; complete typed row payloads remain on disk.
                Report("重复组排序", 0, rows.Count, "正在按B重复组首次出现顺序排列整行，组内和其余行保留原顺序。");
                token.ThrowIfCancellationRequested();
                rows.Sort(CompareGroupedRows);
                token.ThrowIfCancellationRequested();
                using (BinaryReader records = new BinaryReader(new FileStream(spoolPath, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, FileOptions.RandomAccess), Encoding.UTF8))
                {
                    foreach (GroupedRow row in rows)
                    {
                        token.ThrowIfCancellationRequested();
                        records.BaseStream.Seek(row.Offset, SeekOrigin.Begin);
                        string[] record = DiskRows.Next(records);
                        if (record == null) throw new InvalidDataException("重复组排序的临时行记录缺失，已停止；本次未改动结果文件。");
                        WriteRow(output, SimpleData.Decode(record));
                        Report("重复组排序", outcome.Rows, rows.Count, "正在按新顺序写入完整行，单元格值、类型和格式随整行保留。");
                    }
                }
            }

            private void ChargeGroupedKey(ref long bytes, string key, SimpleSheet selected, int column, int currentCount)
            {
                long added = 192L + 2L * key.Length;
                if (added > MaximumKeyBytes - bytes)
                    throw new InvalidDataException(ColumnLocation(selected, column) + "的查重及重复组键索引已达到约64MiB安全上限（当前列已索引" +
                        Count(currentCount) + "个不同可靠值）。请减少本次数据量或超长字段，或关闭重复组排序；本次未改动结果文件。");
                bytes += added;
            }

            private static int CompareGroupedRows(GroupedRow left, GroupedRow right)
            {
                bool leftRepeated = left.Group != null && left.Group.Count >= 2;
                bool rightRepeated = right.Group != null && right.Group.Count >= 2;
                if (leftRepeated != rightRepeated) return leftRepeated ? -1 : 1;
                if (leftRepeated)
                {
                    int order = left.Group.FirstOrdinal.CompareTo(right.Group.FirstOrdinal);
                    if (order != 0) return order;
                }
                return left.Ordinal.CompareTo(right.Ordinal);
            }

            private void Append(DiskRows.Writer writer)
            {
                outcome.Headers = new List<string>();
                foreach (string header in request.Sheets[0].Headers) outcome.Headers.Add(HeaderNormalizer.Normalize(header));
                foreach (SimpleSheet selected in request.Sheets)
                {
                    token.ThrowIfCancellationRequested();
                    foreach (SourceRow row in WithInternalBlankRows(selected))
                    {
                        if (outcome.Rows >= request.MaxRows)
                            throw new InvalidDataException(Location(selected) + "使追加总行数超过" + Count(request.MaxRows) +
                                "行上限（含表内空白行）。请减少所选工作表或拆分任务；本次未改动结果文件。");
                        WriteRow(writer, row.Cells);
                        Report("追加", outcome.Rows, 0, "正在按原顺序追加" + Location(selected) + "。");
                    }
                }
            }

            private IEnumerable<SourceRow> ReadRows(SimpleSheet selected)
            {
                int previous = selected.HeaderRow;
                foreach (SourceRow row in io.ReadSimple(snapshots[selected], workDirectory, request.MaxRows, token))
                {
                    token.ThrowIfCancellationRequested();
                    if (row == null || row.Cells == null || row.Cells.Count != selected.Headers.Count)
                        throw new InvalidDataException(Location(selected) + "的读取列数与所选表头不一致，已停止以免丢失数据。");
                    if (row.RowNumber <= previous)
                        throw new InvalidDataException(Location(selected) + "的物理行号重复或乱序，已停止以免改变行顺序。");
                    if ((long)row.RowNumber - selected.HeaderRow > request.MaxRows)
                        throw new InvalidDataException(Location(selected) + "的数据区域超过" + Count(request.MaxRows) + "个物理行（含表内空白行）。");
                    ValidateCells(row.Cells, selected, row.RowNumber);
                    previous = row.RowNumber;
                    yield return row;
                }
            }

            private IEnumerable<SourceRow> WithInternalBlankRows(SimpleSheet selected)
            {
                int previous = selected.HeaderRow;
                foreach (SourceRow row in ReadRows(selected))
                {
                    while ((long)previous + 1 < row.RowNumber)
                    {
                        token.ThrowIfCancellationRequested();
                        previous++;
                        List<CellData> blanks = new List<CellData>(selected.Headers.Count);
                        for (int i = 0; i < selected.Headers.Count; i++) blanks.Add(new CellData());
                        yield return new SourceRow { File = selected.FilePath, Sheet = selected.SheetName, RowNumber = previous, Cells = blanks };
                    }
                    previous = row.RowNumber;
                    yield return row;
                }
                // The reader returns only real data rows: do not append the trailing formatted/empty area.
            }

            private void ValidateCells(IList<CellData> cells, SimpleSheet selected, int rowNumber)
            {
                for (int i = 0; i < cells.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    CellData cell = cells[i];
                    if (cell == null) throw new InvalidDataException(ColumnLocation(selected, i) + "/第" + Count(rowNumber) + "行缺少完整单元格信息。");
                    if (cell.Formula)
                    {
                        if (!cell.HasCachedValue)
                            throw new InvalidDataException(ColumnLocation(selected, i) + "/第" + Count(rowNumber) +
                                "行的公式没有缓存值。请先用Excel重新计算并保存源文件，再重试；本次未导出，原结果文件不变。");
                        Warn("源表含公式：只使用文件已保存的缓存值，不计算公式；导出保留缓存值而不是公式。缓存是否最新无法保证，公式比较值一律标记需核对。");
                    }
                    if (String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase))
                        Warn("源表含Excel错误值：输出中对应错误值将原样保留；若它在比较列中，将标记需核对。");
                    if (!String.IsNullOrEmpty(cell.Warning)) Warn(cell.Warning);
                }
            }

            private KeyValue NormalizeKey(CellData cell)
            {
                KeyValue value = new KeyValue();
                if (cell == null) { value.Empty = true; return value; }
                bool warningRisk = !String.IsNullOrEmpty(cell.Warning) && !String.Equals(cell.Warning, XlsStorageNotice, StringComparison.Ordinal);
                value.Risk = cell.Formula || warningRisk || String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase);
                bool numeric = String.Equals(cell.Kind, "Number", StringComparison.OrdinalIgnoreCase);
                bool calendar = String.Equals(cell.Kind, "Date", StringComparison.OrdinalIgnoreCase) ||
                    (numeric && WorkbookIO.DateFormatHasCalendar(cell.Format));
                if (numeric)
                {
                    string canonical, error;
                    bool valid = Normalizer.TryCanonicalNumber(cell.Raw, out canonical, out error);
                    bool precisionRisk = !valid || TooManyNumericDigits(canonical);
                    value.Risk = value.Risk || precisionRisk;
                    value.Text = valid ? canonical : cell.Raw ?? "";
                    value.Empty = value.Text.Length == 0;
                    if (precisionRisk)
                        Warn("比较列中存在超过15位的整数、超过15位有效数字的小数或无效数值，可能已有精度损失，已标记需核对；不会尝试恢复丢失的数字。");
                    if (!calendar || !valid) return value;
                }
                if (calendar)
                {
                    // Suppress only the known XLS storage notice, never formula or numeric precision risks.
                    CellData comparable = new CellData
                    {
                        Kind = cell.Kind, Raw = cell.Raw, Format = cell.Format,
                        Formula = cell.Formula, HasCachedValue = cell.HasCachedValue, Date1904 = cell.Date1904,
                        Warning = warningRisk ? cell.Warning : ""
                    };
                    ColumnSpec dateKey = new ColumnSpec
                    {
                        Kind = ColumnKind.Date,
                        DateFormat = cell.Format ?? "yyyy-MM-dd",
                        Clean = new CleanOptions { TrimEdges = false }
                    };
                    NormalizedCell normalized = Normalizer.Normalize(comparable, dateKey, true);
                    value.Risk = value.Risk || normalized.Risk || !normalized.Valid;
                    value.Text = normalized.Canonical ?? "";
                    value.Empty = normalized.Empty;
                    if (!normalized.Valid || (numeric && !cell.Date1904 && value.Text.StartsWith("1900-02-29", StringComparison.Ordinal)))
                        Warn("比较列中存在无法确认的日期，或Excel虚构的1900-02-29（序号60），已标记需核对；日期比较会统一1900/1904日期系统。");
                    return value;
                }
                if (!String.Equals(cell.Kind, "Empty", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Text", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Date", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Boolean", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(cell.Kind, "Error", StringComparison.OrdinalIgnoreCase)) value.Risk = true;
                // Do not call Normalizer.Clean for literals: it unconditionally rewrites interior CRLF/CR.
                value.Text = CleanLiteral(cell.Raw ?? "");
                value.Empty = String.Equals(cell.Kind, "Empty", StringComparison.OrdinalIgnoreCase) || value.Text.Length == 0;
                if (value.Empty) value.Text = "";
                return value;
            }

            private static bool TooManyNumericDigits(string canonical)
            {
                int start = canonical.Length > 0 && canonical[0] == '-' ? 1 : 0;
                int point = canonical.IndexOf('.');
                // A sixteen-place integer is risky even when its last fifteen digits are zero.
                if (point < 0) return canonical.Length - start > 15;
                int significant = 0;
                bool started = false;
                for (int i = start; i < canonical.Length; i++)
                {
                    char digit = canonical[i];
                    if (digit == '.') continue;
                    if (!started && digit == '0') continue;
                    started = true;
                    if (++significant > 15) return true;
                }
                return false;
            }

            private string CleanLiteral(string text)
            {
                string value = text;
                if (request.RemoveInvisible) value = value.Replace("\u200B", "").Replace("\uFEFF", "");
                if (request.IgnoreInnerWhitespace)
                {
                    StringBuilder compact = new StringBuilder(value.Length);
                    foreach (char character in value) if (!Char.IsWhiteSpace(character)) compact.Append(character);
                    value = compact.ToString();
                }
                if (request.TrimEdges) value = value.Trim(EdgeWhitespace);
                return value;
            }

            private static string StatusHeader(IList<string> headers)
            {
                HashSet<string> used = new HashSet<string>(headers, StringComparer.Ordinal);
                const string name = "查重结果";
                if (!used.Contains(name)) return name;
                for (int i = 2; ; i++)
                {
                    string candidate = name + "(" + i.ToString(Invariant) + ")";
                    if (!used.Contains(candidate)) return candidate;
                }
            }

            private void WriteRow(DiskRows.Writer writer, IList<CellData> cells)
            {
                token.ThrowIfCancellationRequested();
                writer.Add(SimpleData.Encode(cells));
                outcome.Rows++;
                if (outcome.Preview.Count < 100)
                {
                    outcome.Preview.Add(SimpleData.Preview(cells));
                    foreach (CellData cell in cells)
                        if (cell != null && cell.Raw != null && cell.Raw.Length > 512)
                        {
                            Warn("界面预览中的超长单元格已缩短显示；导出文件仍保留完整数据，不会截断。");
                            break;
                        }
                }
            }

            private void Warn(string message)
            {
                if (String.IsNullOrEmpty(message) || warningSet.Contains(message)) return;
                if (outcome.Warnings.Count < MaximumWarnings - 1)
                {
                    warningSet.Add(message);
                    outcome.Warnings.Add(message);
                }
                else if (!warningOverflow)
                {
                    warningOverflow = true;
                    outcome.Warnings.Add("其他提示已省略：提示列表最多保留32项；数据安全检查仍会对所有行执行。");
                }
            }

            private void Report(string stage, long processed, long total, string message)
            {
                progress.Report(new WorkProgress { Stage = stage, Processed = processed, Total = total, Issues = outcome.Warnings.Count, Message = message });
            }

            private static string Count(long number) { return number.ToString("N0", CultureInfo.GetCultureInfo("zh-CN")); }
        }

        private sealed class ThrottledProgress : IProgress<WorkProgress>
        {
            private readonly IProgress<WorkProgress> sink;
            private readonly Stopwatch watch = Stopwatch.StartNew();
            private long lastMilliseconds = -150;
            private string lastStage;

            public ThrottledProgress(IProgress<WorkProgress> value) { sink = value; }

            public void Report(WorkProgress value)
            {
                if (sink == null || value == null) return;
                long now = watch.ElapsedMilliseconds;
                if (String.Equals(lastStage, value.Stage, StringComparison.Ordinal) && now - lastMilliseconds < 150) return;
                lastStage = value.Stage;
                lastMilliseconds = now;
                // UI observers must not turn a successfully committed file into a reported export failure.
                try { sink.Report(value); }
                catch (Exception) { }
            }
        }
    }
}

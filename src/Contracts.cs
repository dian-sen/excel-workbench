using System;
using System.Collections.Generic;
using System.Threading;

namespace ExcelWorkbench
{
    public enum TaskMode { Append, Merge, Duplicates, Lookup }
    public enum ColumnKind { Text, Identifier, Number, Date }
    public enum AggregateKind { First, Last, PreferNonEmpty, Latest, Sum, Min, Max, Count, DistinctJoin }
    public enum FilterOperator { Equal, NotEqual, Contains, StartsWith, EndsWith, InList, Greater, GreaterOrEqual, Less, LessOrEqual, Between, IsEmpty, IsNotEmpty }
    public sealed class CleanOptions
    {
        public bool TrimEdges = true;
        public bool MapNbsp;
        public bool MapFullWidthSpace;
        public bool RemoveZeroWidthSpace;
        public bool RemoveBom;
        public bool CollapseSpaces;
        public bool RemoveInternalWhitespace;
        public bool NewlinesToSpace;
        public bool FoldCase;
        public bool FoldFullWidthDigits;
        public List<string> NullTokens = new List<string>();
    }
    public sealed class ColumnSpec
    {
        public string Name = "";
        public ColumnKind Kind = ColumnKind.Text;
        public CleanOptions Clean = new CleanOptions();
        public bool Key;
        public bool RequiredKey = true;
        public bool AllowNumericIdentifier;
        public int FixedWidth;
        public AggregateKind Aggregate = AggregateKind.First;
        public string DateFormat = "yyyy-MM-dd";
        public string LatestBy = "";
        public string JoinSeparator = "; ";
    }
    public sealed class FilterNode
    {
        public bool IsGroup;
        public bool Any;
        public List<FilterNode> Children = new List<FilterNode>();
        public string Column = "";
        public FilterOperator Operator;
        public string Value = "";
        public string Value2 = "";
    }
    public sealed class SheetInput
    {
        public string Name = "";
        public int HeaderRow = 1;
        public Dictionary<string, int> Columns = new Dictionary<string, int>(StringComparer.Ordinal);
    }
    public sealed class InputSource
    {
        public string Path = "";
        public string Role = "Input";
        public List<SheetInput> Sheets = new List<SheetInput>();
    }
    public sealed class JobConfig
    {
        public int SchemaVersion = 1;
        public TaskMode Mode;
        public List<InputSource> Inputs = new List<InputSource>();
        public List<ColumnSpec> Columns = new List<ColumnSpec>();
        public FilterNode Filter = new FilterNode { IsGroup = true };
        public bool IncludeEmptyKeys;
        public bool UseFormulaCache;
        public bool ExportCleanValues;
        public bool AllowPartial;
        public int MemoryBudgetMb = 128;
        public int MaxRowsPerRole = 100000;
        public int MaxColumns = 256;
        public long MaxExpandedBytes = 1073741824;
        public string OutputPath = "";
        public string TempDirectory = "";
    }
    public sealed class CellData
    {
        public string Kind = "Empty"; // Empty, Text, Number, Date, Boolean, Error
        public string Raw = ""; // original stored string, numeric XML literal, roundtrip BIFF number, ISO date
        public string Format = "";
        public bool Formula;
        public bool HasCachedValue;
        public bool Date1904;
        public string Warning = "";
    }
    public sealed class SourceRow
    {
        public string File = "";
        public string Sheet = "";
        public int RowNumber;
        public List<CellData> Cells = new List<CellData>(); // same order as JobConfig.Columns
    }
    public sealed class SheetMetadata
    {
        public string Name = "";
        public int RowHint;
        public List<string> Headers = new List<string>();
        public List<List<CellData>> Preview = new List<List<CellData>>();
        public List<CellData> HeaderCells = new List<CellData>(); // exact stored headers for simple workflows
    }
    public sealed class WorkbookMetadata
    {
        public string Path = "";
        public List<SheetMetadata> Sheets = new List<SheetMetadata>();
        public List<string> Warnings = new List<string>();
    }
    public sealed class NormalizedCell
    {
        public string Original = "";
        public string Cleaned = "";
        public string Canonical = "";
        public string TypeTag = "T";
        public bool Empty;
        public bool Valid = true;
        public bool Risk;
        public List<string> Notes = new List<string>();
    }
    public sealed class WorkProgress
    {
        public string Stage = "";
        public long Processed;
        public long Total;
        public int Issues;
        public string Message = "";
    }
    public sealed class ExportTable
    {
        public string Name = "";
        public List<string> Headers = new List<string>();
        public string RowsPath = ""; // DiskRows length-prefixed UTF8 records
    }
    public sealed class JobResult
    {
        public string WorkDirectory = "";
        public string OutputPath = "";
        public string ResultRowsPath = "";
        public List<string> ResultHeaders = new List<string>();
        public List<ExportTable> Tables = new List<ExportTable>();
        public long InputRows;
        public long OutputRows;
        public long FilteredRows;
        public long IssueCount;
        public long RiskRows;
        public long ReferenceRiskRows;
        public bool Partial;
        public double ElapsedSeconds;
        public string Summary = "";
    }
    public interface IWorkbookIO
    {
        WorkbookMetadata Inspect(string path, int headerRow, int previewRows, CancellationToken token);
        IEnumerable<SourceRow> Read(InputSource input, JobConfig config, string workDirectory, CancellationToken token);
        void Export(string outputPath, IList<ExportTable> tables, JobConfig config, IProgress<WorkProgress> progress, CancellationToken token);
    }
}

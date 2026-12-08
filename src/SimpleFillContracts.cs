using System;
using System.Collections.Generic;

namespace ExcelWorkbench
{
    // All physical columns in this API are zero based. This workflow exports a new values workbook.
    public enum SimpleFillConflict { RequireSameValue, First, Last }
    public enum SimpleFillWrite { OnlyEmpty, Overwrite }
    public sealed class SimpleFillFilter
    {
        public bool Enabled;
        public int Column = -1;
        public FilterOperator Operator = FilterOperator.IsNotEmpty;
        public string Value = "";
        public string Value2 = "";
    }
    public sealed class SimpleFillSource
    {
        public SimpleSheet Sheet;
        public int KeyColumn = -1;
        public int ValueColumn = -1;
        public SimpleFillFilter Filter = new SimpleFillFilter();
    }
    public sealed class SimpleFillRequest
    {
        public SimpleSheet Target;
        public int TargetKeyColumn = -1;
        public int OutputColumn = 16; // Q; may add empty intervening columns up to 256.
        public string OutputHeader = "回填值"; // used only when this is a newly added column.
        public List<SimpleFillSource> Sources = new List<SimpleFillSource>();
        public SimpleFillConflict Conflict = SimpleFillConflict.RequireSameValue;
        public SimpleFillWrite Write = SimpleFillWrite.OnlyEmpty;
        public bool TrimEdges = true;
        public bool IgnoreCase = true;
        public bool RemoveInvisible;
        public bool IgnoreInnerWhitespace;
        public int MaxRows = 100000; // target and all sources combined, independently.
        public long MaximumIndexBytes = 64L * 1024L * 1024L;
        public string TempDirectory = "";
    }
    public sealed class SimpleFillPreviewRow
    {
        public int RowNumber;
        public string Key = "";
        public string Original = "";
        public string Proposed = "";
        public string Status = "";
        public string Source = "";
        public long Matches;
    }
    public sealed class SimpleFillPlan : IDisposable
    {
        // Display data are separate from the engine-owned export spool and headers.
        public long Rows, SourceRows, FilteredRows, SourceRiskRows, SourceEmptyValueRows, SourceEmptyKeyRows;
        public long FilledRows, KeptRows, NotFoundRows, EmptyKeyRows, ReviewRows, ConflictRows;
        public double ElapsedSeconds;
        public string Summary = "";
        public List<string> Warnings = new List<string>();
        public List<SimpleFillPreviewRow> Preview = new List<SimpleFillPreviewRow>();
        internal string WorkDirectory, RowsPath;
        internal List<string> ExportHeaders;
        internal List<string> InputPaths;
        internal Dictionary<string, string> InputHashes;
        internal bool Disposed;
        internal SimpleFillPlan() { }
        public void Dispose() { SimpleFillWorkflow.DisposePlan(this); }
    }
    public sealed class SimpleFillOutcome
    {
        public string OutputPath = "";
        public string Summary = "";
        public long Rows, FilledRows, ReviewRows;
        public double ElapsedSeconds;
    }
}

using System;
using System.Collections.Generic;
using System.Threading;

namespace ExcelWorkbench
{
    public enum SimpleMode { Lookup, Append }
    public sealed class SimpleSheet
    {
        public string FilePath = "";
        public string SheetName = "";
        public int HeaderRow = 1;
        public List<string> Headers = new List<string>(); // exact, blank/duplicate headers allowed; physical order
    }
    // Comparison-only normalization; stored values and data-key policies are deliberately unchanged.
    public static class HeaderNormalizer
    {
        public static string Normalize(string header)
        {
            if (String.IsNullOrEmpty(header)) return "";
            System.Text.StringBuilder value = new System.Text.StringBuilder(header.Length);
            for (int i = 0; i < header.Length; i++)
            {
                char character = header[i];
                if (character == '\u200C' || character == '\u200D') { value.Append(character); continue; }
                bool pair = Char.IsHighSurrogate(character) && i + 1 < header.Length && Char.IsLowSurrogate(header[i + 1]);
                System.Globalization.UnicodeCategory category = pair ? Char.GetUnicodeCategory(header, i) : Char.GetUnicodeCategory(character);
                bool remove = Char.IsWhiteSpace(character) || category == System.Globalization.UnicodeCategory.Control ||
                    category == System.Globalization.UnicodeCategory.Format;
                if (!remove) { value.Append(character); if (pair) value.Append(header[i + 1]); }
                if (pair) i++;
            }
            return value.ToString();
        }
    }
    public class SimpleHeaderEditPlan
    {
        public string FilePath = "";
        public int HeaderRow;
        public List<string> Headers = new List<string>();
        public int FirstDeletedColumn; // 1-based; zero when no columns are deleted
        public int DeletedColumns;
        public long AffectedRows; // rows shifted, or rows with non-empty values in deleted columns
        public long SourceLength;
        public DateTime SourceLastWriteTimeUtc;
        public string SourceSha256 = "";
        internal SimpleSheet Selection;
        internal List<string> RequestedHeaders;
        internal bool InsertHeader;
        internal bool DeleteTrailingBlankColumns;
        internal string ConfirmedSha256 = "";
        internal string ConfirmedIdentity = "";
    }
    public sealed class SimpleHeaderEditOutcome : SimpleHeaderEditPlan
    {
        public string BackupPath = "";
    }
    public sealed class SimpleRequest
    {
        public SimpleMode Mode;
        public SimpleSheet Target; // table to mark (B)
        public SimpleSheet Reference; // reference list (A)
        public int TargetColumn = -1;
        public int ReferenceColumn = -1;
        public List<SimpleSheet> Sheets = new List<SimpleSheet>(); // append order
        public bool TrimEdges = true;
        public bool IgnoreCase = true;
        public bool RemoveInvisible; // U+200B/U+FEFF only, explicit opt-in
        public bool IgnoreInnerWhitespace; // explicit opt-in, not default
        public bool SortSameFileDuplicates = false; // lookup only; group reliable repeated B keys before other rows in the same physical workbook
        public string OutputPath = "";
        public string TempDirectory = "";
        public int MaxRows = 100000; // physical data area incl. internal blank rows, per lookup side or append total
    }
    public sealed class SimpleOutcome
    {
        public string OutputPath = "";
        public List<string> Headers = new List<string>();
        public List<string[]> Preview = new List<string[]>(); // first 100 rows only
        public List<string> Warnings = new List<string>();
        public long Rows, DuplicateRows, UniqueRows, EmptyRows, ReviewRows;
        public double ElapsedSeconds;
        public string Summary = "";
    }
}

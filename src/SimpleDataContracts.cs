using System;
using System.Collections.Generic;
using System.Globalization;

namespace ExcelWorkbench
{
    public enum SimpleDataEditMode { FillBlanks, ConvertDates }
    public enum SimpleSevenDigitDateLayout { Auto, YyyyMdd, YyyyMMd }

    public sealed class SimpleDateOptions
    {
        public int DefaultYear = DateTime.Today.Year;
        public int MinimumYear = 1900;
        public int MaximumYear = Math.Min(9999, DateTime.Today.Year + 5);
        public int TwoDigitYearBase = 2000;
        public SimpleSevenDigitDateLayout SevenDigitLayout = SimpleSevenDigitDateLayout.Auto;
    }

    public sealed class SimpleDateResult
    {
        public bool Success, IsBlank, RequiresConfirmation;
        public DateTime Value;
        public CellData Cell; // exact native value; Number uses the original workbook date system
        public string Error = "";
        public string Warning = "";
    }

    public sealed class SimpleDataEditRequest
    {
        public SimpleSheet Sheet;
        public SimpleDataEditMode Mode;
        public int ColumnA = -1; // 0-based; date mode uses this column
        public int ColumnB = -1; // 0-based; fill is bidirectional within each physical row
        public SimpleDateOptions Dates = new SimpleDateOptions();
        public bool AllowPartial; // false: any unsafe/nonempty unconvertible cell prevents commit
        public int MaxRows = 100000;
    }

    public sealed class SimpleDataEditPreviewRow
    {
        public int RowNumber; // original 1-based physical worksheet row
        public int ColumnIndex; // 0-based
        public string Before = "";
        public string After = "";
        public string Action = "";
        public string Problem = "";
    }

    public class SimpleDataEditPlan
    {
        public string FilePath = "";
        public string SheetName = "";
        public SimpleDataEditMode Mode;
        public long Rows, ChangedCells, FilledCells, FormattedCells, BlankRows, UnchangedRows, IssueCells;
        public bool CanApply;
        public string Summary = "";
        public string SourceSha256 = "";
        public List<SimpleDataEditPreviewRow> Preview = new List<SimpleDataEditPreviewRow>(); // at most 200 changes/issues
        public List<string> Warnings = new List<string>();
        internal SimpleDataEditRequest ConfirmedRequest;
        internal string ConfirmedSha256 = "";
        internal string ConfirmedIdentity = "";
    }

    public sealed class SimpleDataEditOutcome : SimpleDataEditPlan
    {
        public string BackupPath = "";
    }

    public static class SimpleBlank
    {
        // Only an actually empty cell or a wholly invisible text value is blank. Never erase formulas.
        // ZWJ/ZWNJ are retained because they can carry linguistic meaning. Zero and literal NULL are data.
        public static bool IsBlank(CellData cell)
        {
            if (cell == null) return true;
            if (cell.Formula) return false;
            if (cell.Kind == "Empty") return true;
            if (cell.Kind != "Text") return false;
            string text = cell.Raw ?? "";
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '\u200C' || c == '\u200D') return false;
                bool pair = Char.IsHighSurrogate(c) && i + 1 < text.Length && Char.IsLowSurrogate(text[i + 1]);
                UnicodeCategory category = pair ? Char.GetUnicodeCategory(text, i) : Char.GetUnicodeCategory(c);
                if (!Char.IsWhiteSpace(c) && category != UnicodeCategory.Control && category != UnicodeCategory.Format) return false;
                if (pair) i++;
            }
            return true;
        }
    }
}

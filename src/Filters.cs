using System;
using System.Collections.Generic;

namespace ExcelWorkbench
{
    /// <summary>Typed filters. InList items are separated by newlines or semicolons (never commas).
    /// Invalid values/operands fail closed, including inside OR. Empty values only match IsEmpty.
    /// Text operators compare normalized canonical strings using ordinal, case-sensitive semantics;
    /// configure FoldCase on the column for case-insensitive matching.</summary>
    public static class Filters
    {
        public static bool Match(FilterNode root, IList<ColumnSpec> columns, IList<NormalizedCell> values, out string error)
        {
            error = "";
            if (columns == null || values == null || columns.Count != values.Count)
            {
                error = "Filter columns and values must be non-null and have equal counts.";
                return false;
            }
            if (root == null) return true;
            try
            {
                return Evaluate(root, columns, values, new HashSet<FilterNode>(), 0, out error);
            }
            catch (ArgumentException ex) { error = "Filter error: " + ex.Message; return false; }
            catch (InvalidOperationException ex) { error = "Filter error: " + ex.Message; return false; }
            catch (FormatException ex) { error = "Filter error: " + ex.Message; return false; }
        }

        private static bool Evaluate(FilterNode node, IList<ColumnSpec> columns, IList<NormalizedCell> values, HashSet<FilterNode> path, int depth, out string error)
        {
            error = "";
            if (node == null) { error = "Filter contains a null node."; return false; }
            if (depth >= 64 || !path.Add(node)) { error = "Filter is cyclic or exceeds 64 nested levels."; return false; }
            try
            {
                if (!node.IsGroup) return EvaluateLeaf(node, columns, values, out error);
                if (node.Children == null) { error = "Filter group has no child list."; return false; }
                bool result = !node.Any;
                foreach (FilterNode child in node.Children)
                {
                    string childError;
                    bool matched = Evaluate(child, columns, values, path, depth + 1, out childError);
                    if (error.Length == 0 && childError.Length != 0) error = childError;
                    result = node.Any ? result || matched : result && matched;
                }
                return error.Length == 0 && result;
            }
            finally { path.Remove(node); }
        }

        private static bool EvaluateLeaf(FilterNode filter, IList<ColumnSpec> columns, IList<NormalizedCell> values, out string error)
        {
            error = "";
            int index = -1;
            for (int i = 0; i < columns.Count; i++)
            {
                if (columns[i] == null) { error = "Filter has a null column specification."; return false; }
                if (!String.Equals(columns[i].Name, filter.Column, StringComparison.Ordinal)) continue;
                if (index >= 0) { error = "Ambiguous filter column: " + filter.Column; return false; }
                index = i;
            }
            if (index < 0) { error = "Unknown filter column: " + filter.Column; return false; }
            ColumnSpec column = columns[index];
            NormalizedCell actual = values[index];
            if (actual == null) { error = "Missing normalized value for filter column " + filter.Column + "."; return false; }
            if (!actual.Valid)
            {
                error = "Invalid value for filter column " + filter.Column + ".";
                if (actual.Notes != null && actual.Notes.Count != 0) error += " " + actual.Notes[actual.Notes.Count - 1];
                return false;
            }
            string expectedType = column.Kind == ColumnKind.Number ? "N" : column.Kind == ColumnKind.Date ? "D" : column.Kind == ColumnKind.Identifier ? "I" : "T";
            if (!String.Equals(actual.TypeTag, expectedType, StringComparison.Ordinal) || (!actual.Empty && actual.Canonical == null))
            { error = "Normalized value type/canonical value does not match filter column " + filter.Column + "."; return false; }
            if (!Enum.IsDefined(typeof(FilterOperator), filter.Operator))
            { error = "Unknown filter operator for column " + filter.Column + "."; return false; }
            if (filter.Operator == FilterOperator.IsEmpty) return actual.Empty;
            if (filter.Operator == FilterOperator.IsNotEmpty) return !actual.Empty;
            if (filter.Operator == FilterOperator.InList) return MatchList(filter, column, actual, out error);
            NormalizedCell operand;
            if (!Operand(filter.Value, column, out operand, out error)) return false;
            NormalizedCell upper = null;
            if (filter.Operator == FilterOperator.Between)
            {
                if (!Operand(filter.Value2, column, out upper, out error)) return false;
                if (Normalizer.Compare(operand, upper) > 0)
                { error = "Between lower bound exceeds its upper bound for column " + filter.Column + "."; return false; }
            }
            // A blank value must not satisfy NotEqual or any other non-emptiness predicate.
            if (actual.Empty) return false;
            if (!String.Equals(actual.TypeTag, operand.TypeTag, StringComparison.Ordinal))
            { error = "Normalized value type does not match filter column " + filter.Column + "."; return false; }
            if (filter.Operator == FilterOperator.Contains)
                return actual.Canonical.IndexOf(operand.Canonical, StringComparison.Ordinal) >= 0;
            if (filter.Operator == FilterOperator.StartsWith)
                return actual.Canonical.StartsWith(operand.Canonical, StringComparison.Ordinal);
            if (filter.Operator == FilterOperator.EndsWith)
                return actual.Canonical.EndsWith(operand.Canonical, StringComparison.Ordinal);
            int comparison = Normalizer.Compare(actual, operand);
            switch (filter.Operator)
            {
                case FilterOperator.Equal: return comparison == 0;
                case FilterOperator.NotEqual: return comparison != 0;
                case FilterOperator.Greater: return comparison > 0;
                case FilterOperator.GreaterOrEqual: return comparison >= 0;
                case FilterOperator.Less: return comparison < 0;
                case FilterOperator.LessOrEqual: return comparison <= 0;
                case FilterOperator.Between: return comparison >= 0 && Normalizer.Compare(actual, upper) <= 0;
                default: error = "Unsupported filter operator for column " + filter.Column + "."; return false;
            }
        }

        private static bool MatchList(FilterNode filter, ColumnSpec column, NormalizedCell actual, out string error)
        {
            error = "";
            string[] items = (filter.Value ?? "").Split(new char[] { ';', '\r', '\n' }, StringSplitOptions.None);
            bool matched = false;
            bool hasOperand = false;
            foreach (string item in items)
            {
                NormalizedCell operand = Normalizer.Normalize(new CellData { Kind = "Text", Raw = item }, column, false);
                if (!operand.Valid)
                {
                    error = "Invalid InList operand for column " + filter.Column + ": " + Normalizer.Visible(item) + ". " + LastNote(operand);
                    return false;
                }
                // CRLF splitting, trailing separators, and configured null tokens can produce empty items.
                if (operand.Empty) continue;
                hasOperand = true;
                if (!actual.Empty && Normalizer.Compare(actual, operand) == 0) matched = true;
            }
            if (!hasOperand) { error = "InList has no nonempty operands for column " + filter.Column + "."; return false; }
            return !actual.Empty && matched;
        }

        private static bool Operand(string text, ColumnSpec column, out NormalizedCell operand, out string error)
        {
            operand = Normalizer.Normalize(new CellData { Kind = "Text", Raw = text ?? "" }, column, false);
            error = "";
            if (!operand.Valid || operand.Empty)
            {
                error = "Invalid or empty filter operand for column " + column.Name + ": " + Normalizer.Visible(text) + ". " + LastNote(operand);
                return false;
            }
            return true;
        }

        private static string LastNote(NormalizedCell cell)
        {
            return cell.Notes != null && cell.Notes.Count != 0 ? cell.Notes[cell.Notes.Count - 1] : "A nonempty typed operand is required.";
        }
    }
}

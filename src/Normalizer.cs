using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelWorkbench
{
    /// <summary>Invariant, auditable normalization. Numeric XML literals never pass through Double.</summary>
    public static class Normalizer
    {
        public const int MaximumExpandedDigits = 32767;
        public const int MaximumExponent = 32767;
        private const long TicksPerDay = 864000000000L;
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

        private sealed class ExactNumber
        {
            public bool Negative;
            public string Digits;
            public int Exponent;
            public int Point;
            public string Canonical;
        }

        public static NormalizedCell Normalize(CellData cell, ColumnSpec column, bool useFormulaCache)
        {
            if (column == null) throw new ArgumentNullException("column");
            NormalizedCell result = new NormalizedCell();
            result.TypeTag = Tag(column.Kind);
            if (cell == null)
            {
                result.Empty = true;
                result.Notes.Add("Missing cell treated as empty.");
                return result;
            }
            result.Original = cell.Raw ?? "";
            if (cell.Raw == null) result.Notes.Add("Null stored value treated as empty.");
            result.Cleaned = Clean(result.Original, column.Clean ?? new CleanOptions(), result.Notes, true);
            result.Canonical = result.Cleaned;
            if (!String.IsNullOrEmpty(cell.Warning))
            {
                result.Risk = true;
                result.Notes.Add("Source warning: " + cell.Warning);
            }
            if (cell.Formula)
            {
                result.Risk = true;
                if (!useFormulaCache) return Invalid(result, "Formula cache use is disabled; formula was not evaluated.");
                if (!cell.HasCachedValue) return Invalid(result, "Formula has no cached value; formula was not evaluated.");
                result.Notes.Add("Used cached formula result; its freshness cannot be verified.");
            }
            string kind = cell.Kind ?? "";
            if (String.Equals(kind, "Error", StringComparison.OrdinalIgnoreCase))
                return Invalid(result, "Excel error cell: " + Visible(result.Original));
            if (!IsSourceKind(kind)) return Invalid(result, "Unknown source cell kind: " + Visible(kind));
            if (String.Equals(kind, "Empty", StringComparison.OrdinalIgnoreCase) || result.Cleaned.Length == 0)
            {
                result.Empty = true;
                result.Canonical = "";
                if (result.Cleaned.Length != 0)
                {
                    result.Cleaned = "";
                    result.Notes.Add("Source cell is explicitly empty.");
                }
                return result;
            }
            switch (column.Kind)
            {
                case ColumnKind.Text:
                case ColumnKind.Identifier:
                    return NormalizeText(result, cell, column);
                case ColumnKind.Number:
                    if (!IsLiteralOrNumber(kind)) return Invalid(result, "A number requires a text or numeric source cell.");
                    string numeric;
                    string numberError;
                    if (!TryCanonicalNumber(result.Cleaned, out numeric, out numberError))
                        return Invalid(result, "Invalid number: " + numberError);
                    result.Canonical = numeric;
                    if (!String.Equals(numeric, result.Cleaned, StringComparison.Ordinal))
                        result.Notes.Add("Normalized number exactly to " + numeric + ".");
                    return result;
                case ColumnKind.Date:
                    return NormalizeDate(result, cell, column);
                default:
                    throw new ArgumentOutOfRangeException("column", "Unknown column kind.");
            }
        }

        private static NormalizedCell NormalizeText(NormalizedCell result, CellData source, ColumnSpec column)
        {
            bool numeric = String.Equals(source.Kind, "Number", StringComparison.OrdinalIgnoreCase);
            if (numeric)
            {
                ExactNumber parsed;
                string error;
                if (!TryParseNumber(result.Original, out parsed, out error))
                    return Invalid(result, "Malformed stored numeric identifier: " + error);
                bool integral = parsed.Digits == "0" || parsed.Exponent >= 0;
                bool longInteger = integral && parsed.Point > 15;
                if (longInteger)
                {
                    result.Risk = true;
                    result.Canonical = result.Original;
                    result.Notes.Add("Numeric identifier has more than 15 integer digits. Original digits may already be lost; only the stored literal is retained for risk review.");
                    if (column.FixedWidth > 0) result.Notes.Add("Fixed-width padding skipped for a risky numeric identifier; lost digits cannot be restored.");
                    return result;
                }
                if (column.AllowNumericIdentifier && integral)
                {
                    result.Canonical = parsed.Canonical;
                    if (result.Cleaned != result.Canonical)
                        result.Notes.Add("Explicitly converted a safe integral numeric source to identifier text.");
                    result.Cleaned = result.Canonical;
                }
                else
                {
                    result.Notes.Add("Numeric source retained as stored text; numeric identifier conversion was not performed.");
                    if (column.AllowNumericIdentifier && !integral)
                    {
                        result.Risk = true;
                        result.Notes.Add("Numeric identifier conversion requires a safe integer with at most 15 digits.");
                    }
                }
            }
            if (column.FixedWidth < 0 || column.FixedWidth > MaximumExpandedDigits)
                return Invalid(result, "FixedWidth must be between 0 and " + MaximumExpandedDigits.ToString(Invariant) + ".");
            if (column.FixedWidth > 0)
            {
                string value = result.Canonical;
                int firstDigit = value.Length > 0 && (value[0] == '-' || value[0] == '+') ? 1 : 0;
                bool integer = value.Length > firstDigit;
                for (int i = firstDigit; i < value.Length; i++) if (!IsDigit(value[i])) integer = false;
                if (!integer) return Invalid(result, "FixedWidth padding requires integer digit text; decimal or scientific text is not coerced.");
                int digits = value.Length - firstDigit;
                if (digits < column.FixedWidth)
                {
                    result.Canonical = value.Substring(0, firstDigit) + new string('0', column.FixedWidth - digits) + value.Substring(firstDigit);
                    result.Cleaned = result.Canonical;
                    result.Notes.Add("Explicitly padded integer text to " + column.FixedWidth.ToString(Invariant) + " digits; no digits were truncated.");
                }
            }
            return result;
        }

        /// <summary>Only Key columns participate. Required empty keys are excluded unless includeEmpty is true.
        /// Invalid keys are always excluded. Risk flags describe participating keys, including excluded ones.
        /// Type and empty/value tags and UTF-16 lengths make separators in data unambiguous.</summary>
        public static string BuildKey(IList<NormalizedCell> cells, IList<ColumnSpec> columns, bool includeEmpty, out bool eligible, out bool risk)
        {
            if (cells == null) throw new ArgumentNullException("cells");
            if (columns == null) throw new ArgumentNullException("columns");
            if (cells.Count != columns.Count) throw new ArgumentException("Cells and columns must have the same count.");
            eligible = true;
            risk = false;
            int keyCount = 0;
            StringBuilder encoded = new StringBuilder("K1;");
            for (int i = 0; i < columns.Count; i++)
            {
                ColumnSpec column = columns[i];
                if (column == null) throw new ArgumentException("Column specifications cannot be null.", "columns");
                if (!column.Key) continue;
                keyCount++;
                NormalizedCell cell = cells[i];
                string tag = Tag(column.Kind);
                string value = "";
                bool empty = cell == null || cell.Empty;
                if (cell != null)
                {
                    risk |= cell.Risk || !cell.Valid;
                    if (!cell.Valid) eligible = false;
                    if (!String.Equals(cell.TypeTag, tag, StringComparison.Ordinal))
                        throw new ArgumentException("Normalized key type does not match its column.", "cells");
                    if (!empty) value = cell.Canonical ?? "";
                }
                if (empty && column.RequiredKey && !includeEmpty) eligible = false;
                AppendPart(encoded, tag);
                AppendPart(encoded, empty ? "E" : "V");
                AppendPart(encoded, value);
            }
            if (keyCount == 0) eligible = false;
            return encoded.ToString();
        }

        private static void AppendPart(StringBuilder target, string text)
        {
            target.Append(text.Length.ToString(Invariant)).Append(':').Append(text);
        }

        /// <summary>Escapes whitespace, controls, format characters, and backslashes for an audit display.</summary>
        public static string Visible(string text)
        {
            if (text == null) return "<null>";
            StringBuilder output = new StringBuilder();
            foreach (char c in text)
            {
                if (c == '\\') output.Append("\\\\");
                else if (c == '\t') output.Append("\\t");
                else if (c == '\r') output.Append("\\r");
                else if (c == '\n') output.Append("\\n");
                else if (Char.IsWhiteSpace(c) || Char.IsControl(c) || Char.GetUnicodeCategory(c) == UnicodeCategory.Format)
                    output.Append("\\u").Append(((int)c).ToString("X4", Invariant));
                else output.Append(c);
            }
            return output.ToString();
        }

        /// <summary>Compares valid, nonempty cells of the same normalized type; numbers are exact.</summary>
        public static int Compare(NormalizedCell a, NormalizedCell b)
        {
            if (a == null) throw new ArgumentNullException("a");
            if (b == null) throw new ArgumentNullException("b");
            if (!a.Valid || !b.Valid) throw new InvalidOperationException("Invalid cells cannot be compared.");
            if (a.Empty || b.Empty) throw new InvalidOperationException("Empty cells cannot be compared.");
            if (a.TypeTag != b.TypeTag) throw new ArgumentException("Normalized cell types do not match.");
            if (a.Canonical == null || b.Canonical == null) throw new InvalidOperationException("A canonical value is missing.");
            if (a.TypeTag == "N") return CompareNumbers(a.Canonical, b.Canonical);
            if (a.TypeTag != "T" && a.TypeTag != "I" && a.TypeTag != "D") throw new ArgumentException("Unknown normalized cell type.");
            return Math.Sign(StringComparer.Ordinal.Compare(a.Canonical, b.Canonical));
        }

        /// <summary>Parses ASCII decimal/scientific text without culture or floating point.
        /// Exponents have absolute limit 32767; expanded digit count (including a leading zero) is at most 32767.</summary>
        public static bool TryCanonicalNumber(string text, out string canonical, out string error)
        {
            ExactNumber parsed;
            bool success = TryParseNumber(text, out parsed, out error);
            canonical = success ? parsed.Canonical : "";
            return success;
        }

        public static int CompareNumbers(string a, string b)
        {
            ExactNumber first;
            ExactNumber second;
            string error;
            if (!TryParseNumber(a, out first, out error)) throw new FormatException("Invalid first number: " + error);
            if (!TryParseNumber(b, out second, out error)) throw new FormatException("Invalid second number: " + error);
            if (first.Digits == "0" && second.Digits == "0") return 0;
            if (first.Negative != second.Negative) return first.Negative ? -1 : 1;
            int comparison;
            if (first.Digits == "0") comparison = -1;
            else if (second.Digits == "0") comparison = 1;
            else if (first.Point != second.Point) comparison = first.Point < second.Point ? -1 : 1;
            else
            {
                comparison = 0;
                int count = Math.Max(first.Digits.Length, second.Digits.Length);
                for (int i = 0; i < count; i++)
                {
                    char x = i < first.Digits.Length ? first.Digits[i] : '0';
                    char y = i < second.Digits.Length ? second.Digits[i] : '0';
                    if (x != y) { comparison = x < y ? -1 : 1; break; }
                }
            }
            return first.Negative ? -comparison : comparison;
        }

        /// <summary>Returns false on invalid/empty/non-number cells, overflow, OR decimal rounding.
        /// Callers using decimal sums must use checked addition as well.</summary>
        public static bool TryDecimal(NormalizedCell cell, out decimal value)
        {
            value = 0m;
            return cell != null && cell.Valid && !cell.Empty && cell.TypeTag == "N" && TryDecimal(cell.Canonical, out value);
        }

        /// <summary>Exact decimal conversion: values requiring rounding are rejected.</summary>
        public static bool TryDecimal(string text, out decimal value)
        {
            value = 0m;
            string canonical;
            string error;
            if (!TryCanonicalNumber(text, out canonical, out error)) return false;
            decimal parsed;
            if (!Decimal.TryParse(canonical, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, Invariant, out parsed)) return false;
            if (CompareNumbers(canonical, parsed.ToString("G29", Invariant)) != 0) return false;
            value = parsed;
            return true;
        }

        /// <summary>Adds numeric text exactly using digit arithmetic; rejects an expanded result over the same digit cap.</summary>
        public static bool TryAddNumbers(string a, string b, out string sum, out string error)
        {
            sum = "";
            ExactNumber first;
            ExactNumber second;
            if (!TryParseNumber(a, out first, out error)) { error = "Invalid first number: " + error; return false; }
            if (!TryParseNumber(b, out second, out error)) { error = "Invalid second number: " + error; return false; }
            if (first.Digits == "0") { sum = second.Canonical; return true; }
            if (second.Digits == "0") { sum = first.Canonical; return true; }
            int exponent = Math.Min(first.Exponent, second.Exponent);
            string x = first.Digits + new string('0', first.Exponent - exponent);
            string y = second.Digits + new string('0', second.Exponent - exponent);
            bool negative;
            string digits;
            if (first.Negative == second.Negative)
            {
                digits = AddUnsigned(x, y);
                negative = first.Negative;
            }
            else
            {
                int comparison = CompareUnsigned(x, y);
                if (comparison == 0) { sum = "0"; return true; }
                digits = comparison > 0 ? SubtractUnsigned(x, y) : SubtractUnsigned(y, x);
                negative = comparison > 0 ? first.Negative : second.Negative;
            }
            return TryCanonicalNumber((negative ? "-" : "") + digits + "e" + exponent.ToString(Invariant), out sum, out error);
        }

        private static bool TryParseNumber(string text, out ExactNumber number, out string error)
        {
            number = null;
            error = "";
            if (String.IsNullOrEmpty(text)) { error = "Number is empty."; return false; }
            int at = 0;
            bool negative = false;
            if (text[at] == '+' || text[at] == '-') { negative = text[at] == '-'; at++; }
            StringBuilder digits = new StringBuilder();
            int fractionalDigits = 0;
            bool dot = false;
            while (at < text.Length)
            {
                char c = text[at];
                if (IsDigit(c))
                {
                    digits.Append(c);
                    if (dot) fractionalDigits++;
                    at++;
                }
                else if (c == '.' && !dot) { dot = true; at++; }
                else break;
            }
            if (digits.Length == 0) { error = "Expected ASCII decimal digits."; return false; }
            int explicitExponent = 0;
            if (at < text.Length && (text[at] == 'e' || text[at] == 'E'))
            {
                at++;
                bool exponentNegative = false;
                if (at < text.Length && (text[at] == '+' || text[at] == '-')) { exponentNegative = text[at] == '-'; at++; }
                int start = at;
                while (at < text.Length && IsDigit(text[at]))
                {
                    int digit = text[at++] - '0';
                    if (explicitExponent > (MaximumExponent - digit) / 10)
                    { error = "Exponent exceeds the safe absolute limit of " + MaximumExponent.ToString(Invariant) + "."; return false; }
                    explicitExponent = explicitExponent * 10 + digit;
                }
                if (at == start) { error = "Exponent has no digits."; return false; }
                if (exponentNegative) explicitExponent = -explicitExponent;
            }
            if (at != text.Length) { error = "Only an invariant decimal literal and an optional scientific exponent are accepted."; return false; }
            string all = digits.ToString();
            int first = 0;
            while (first < all.Length && all[first] == '0') first++;
            if (first == all.Length)
            {
                number = new ExactNumber { Negative = false, Digits = "0", Exponent = 0, Point = 1, Canonical = "0" };
                return true;
            }
            int last = all.Length - 1;
            while (all[last] == '0') last--;
            string coefficient = all.Substring(first, last - first + 1);
            long exponent = (long)explicitExponent - fractionalDigits + (all.Length - 1 - last);
            long point = coefficient.Length + exponent;
            long expandedDigits = point <= 0 ? 1 - point + coefficient.Length : Math.Max(point, coefficient.Length);
            if (expandedDigits > MaximumExpandedDigits)
            { error = "Expanded number exceeds " + MaximumExpandedDigits.ToString(Invariant) + " digits."; return false; }
            string canonical;
            if (point <= 0) canonical = "0." + new string('0', (int)-point) + coefficient;
            else if (point >= coefficient.Length) canonical = coefficient + new string('0', (int)(point - coefficient.Length));
            else canonical = coefficient.Insert((int)point, ".");
            if (negative) canonical = "-" + canonical;
            number = new ExactNumber { Negative = negative, Digits = coefficient, Exponent = (int)exponent, Point = (int)point, Canonical = canonical };
            return true;
        }

        private static NormalizedCell NormalizeDate(NormalizedCell result, CellData source, ColumnSpec column)
        {
            if (String.Equals(source.Kind, "Number", StringComparison.OrdinalIgnoreCase))
            {
                string error;
                string canonical;
                bool rounded;
                bool fictitious;
                if (!TryExcelDate(result.Cleaned, source.Date1904, out canonical, out rounded, out fictitious, out error))
                    return Invalid(result, "Invalid Excel date serial: " + error);
                result.Canonical = canonical;
                result.Notes.Add("Converted Excel " + (source.Date1904 ? "1904" : "1900") + " date serial to ISO date/time.");
                if (rounded) result.Notes.Add("Rounded Excel serial fraction to the nearest 100-nanosecond DateTime tick.");
                if (fictitious)
                {
                    result.Risk = true;
                    result.Notes.Add("Excel serial day 60 is the fictitious date 1900-02-29; it is retained with a warning.");
                }
                return result;
            }
            if (!IsLiteralOrNumber(source.Kind) && !String.Equals(source.Kind, "Date", StringComparison.OrdinalIgnoreCase))
                return Invalid(result, "A date requires an ISO/date-format text, ISO date cell, or Excel numeric serial.");
            DateTime date;
            bool utc;
            if (!TryLiteralDate(result.Cleaned, column.DateFormat, out date, out utc))
                return Invalid(result, "Date does not match an ISO literal or the column's explicit invariant DateFormat.");
            result.Canonical = DateCanonical(date);
            if (utc) result.Notes.Add("Converted explicit ISO time-zone offset to UTC; unzoned dates are left unzoned.");
            if (result.Canonical != result.Cleaned) result.Notes.Add("Normalized date/time to invariant ISO form.");
            return result;
        }

        private static bool TryLiteralDate(string text, string format, out DateTime date, out bool utc)
        {
            date = default(DateTime);
            utc = false;
            string[] plain = { "yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF" };
            if (DateTime.TryParseExact(text, plain, Invariant, DateTimeStyles.None, out date)) return true;
            string[] zoned = { "yyyy-MM-dd'T'HH:mm'Z'", "yyyy-MM-dd'T'HH:mm:ss'Z'", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", "yyyy-MM-dd'T'HH:mmzzz", "yyyy-MM-dd'T'HH:mm:sszzz", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFzzz" };
            DateTimeOffset offset;
            if (DateTimeOffset.TryParseExact(text, zoned, Invariant, DateTimeStyles.AssumeUniversal, out offset))
            {
                date = offset.UtcDateTime;
                utc = true;
                return true;
            }
            if (!String.IsNullOrEmpty(format))
            {
                try
                {
                    if (format.IndexOf('z') >= 0 || format.IndexOf('K') >= 0)
                    {
                        if (DateTimeOffset.TryParseExact(text, format, Invariant, DateTimeStyles.AssumeUniversal, out offset))
                        { date = offset.UtcDateTime; utc = true; return true; }
                    }
                    else if (DateTime.TryParseExact(text, format, Invariant, DateTimeStyles.None, out date)) return true;
                }
                catch (FormatException) { return false; }
            }
            return false;
        }

        private static bool TryExcelDate(string text, bool date1904, out string canonical, out bool rounded, out bool fictitious, out string error)
        {
            canonical = "";
            rounded = false;
            fictitious = false;
            ExactNumber number;
            if (!TryParseNumber(text, out number, out error)) return false;
            if (number.Negative) { error = "Negative Excel serials are unsupported."; return false; }
            string[] parts = number.Canonical.Split('.');
            long days;
            if (!Int64.TryParse(parts[0], NumberStyles.None, Invariant, out days) || days > 3652059L)
            { error = "Date serial is outside the DateTime calendar range."; return false; }
            long ticks = 0L;
            if (parts.Length == 2)
            {
                string fraction = parts[1];
                string product = MultiplyUnsigned(fraction, TicksPerDay);
                int integerLength = product.Length - fraction.Length;
                if (integerLength > 0) ticks = Int64.Parse(product.Substring(0, integerLength), Invariant);
                string remainder = integerLength > 0 ? product.Substring(integerLength) : new string('0', -integerLength) + product;
                for (int i = 0; i < remainder.Length; i++) if (remainder[i] != '0') { rounded = true; break; }
                if (remainder.Length > 0 && remainder[0] >= '5') ticks++;
                if (ticks == TicksPerDay) { ticks = 0L; days++; }
            }
            fictitious = !date1904 && days == 60;
            if (fictitious)
            {
                canonical = "1900-02-29" + TimeSuffix(ticks);
                return true;
            }
            try
            {
                DateTime epoch = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31);
                long actualDays = !date1904 && days > 60 ? days - 1 : days;
                DateTime value = epoch.AddTicks(checked(actualDays * TicksPerDay + ticks));
                canonical = DateCanonical(value);
                return true;
            }
            catch (ArgumentOutOfRangeException) { error = "Date serial is outside the DateTime calendar range."; return false; }
            catch (OverflowException) { error = "Date serial is outside the DateTime calendar range."; return false; }
        }

        private static string DateCanonical(DateTime value)
        {
            return value.ToString("yyyy-MM-dd", Invariant) + TimeSuffix(value.TimeOfDay.Ticks);
        }

        private static string TimeSuffix(long ticks)
        {
            if (ticks == 0) return "";
            DateTime time = new DateTime(ticks);
            string result = "T" + time.ToString("HH:mm:ss", Invariant);
            long fraction = ticks % TimeSpan.TicksPerSecond;
            if (fraction != 0) result += "." + fraction.ToString("D7", Invariant).TrimEnd('0');
            return result;
        }

        private static string Clean(string text, CleanOptions options, List<string> notes, bool nullTokens)
        {
            string value = text;
            Change(ref value, value.Replace("\r\n", "\n").Replace('\r', '\n'), "Normalized CRLF/CR newlines to LF.", notes);
            if (options.MapNbsp) Change(ref value, value.Replace('\u00A0', ' '), "Mapped nonbreaking spaces to ASCII spaces.", notes);
            if (options.MapFullWidthSpace) Change(ref value, value.Replace('\u3000', ' '), "Mapped fullwidth spaces to ASCII spaces.", notes);
            if (options.RemoveZeroWidthSpace) Change(ref value, value.Replace("\u200B", ""), "Removed zero-width spaces (U+200B).", notes);
            if (options.RemoveBom) Change(ref value, value.Replace("\uFEFF", ""), "Removed BOM characters (U+FEFF).", notes);
            if (options.NewlinesToSpace) Change(ref value, value.Replace('\n', ' '), "Mapped newlines to ASCII spaces.", notes);
            if (options.RemoveInternalWhitespace)
            {
                StringBuilder compact = new StringBuilder();
                foreach (char c in value) if (!IsAsciiWhitespace(c)) compact.Append(c);
                Change(ref value, compact.ToString(), "Removed ASCII whitespace; unmapped Unicode spaces were retained.", notes);
            }
            if (options.CollapseSpaces)
            {
                StringBuilder compact = new StringBuilder();
                bool previous = false;
                foreach (char c in value)
                {
                    bool space = c == ' ' || c == '\t';
                    if (!space || !previous) compact.Append(space ? ' ' : c);
                    previous = space;
                }
                Change(ref value, compact.ToString(), "Collapsed ASCII space/tab runs to single spaces.", notes);
            }
            if (options.TrimEdges) Change(ref value, value.Trim(' ', '\t', '\r', '\n'), "Trimmed ASCII space/tab/newline edges.", notes);
            if (options.FoldFullWidthDigits)
            {
                char[] folded = value.ToCharArray();
                for (int i = 0; i < folded.Length; i++) if (folded[i] >= '\uFF10' && folded[i] <= '\uFF19') folded[i] = (char)('0' + folded[i] - '\uFF10');
                Change(ref value, new string(folded), "Folded fullwidth digits to ASCII digits.", notes);
            }
            if (options.FoldCase) Change(ref value, value.ToUpperInvariant(), "Folded case using invariant uppercase.", notes);
            if (notes != null)
            {
                bool joins = false;
                bool bidi = false;
                foreach (char c in value)
                {
                    if (c == '\u200C' || c == '\u200D' || c == '\u2060') joins = true;
                    if (c == '\u061C' || c == '\u200E' || c == '\u200F' || (c >= '\u202A' && c <= '\u202E') || (c >= '\u2066' && c <= '\u2069')) bidi = true;
                }
                if (joins) notes.Add("Zero-width joiner/non-joiner or word-joiner characters retained; they were not removed.");
                if (bidi) notes.Add("Bidirectional formatting characters retained; review their visible escapes if unexpected.");
            }
            if (nullTokens && options.NullTokens != null && value.Length != 0)
            {
                foreach (string token in options.NullTokens)
                {
                    if (token != null && String.Equals(value, Clean(token, options, null, false), StringComparison.Ordinal))
                    {
                        Change(ref value, "", "Mapped a configured null token to empty.", notes);
                        break;
                    }
                }
            }
            return value;
        }

        private static void Change(ref string current, string next, string note, List<string> notes)
        {
            if (current == next) return;
            current = next;
            if (notes != null) notes.Add(note);
        }

        private static bool IsAsciiWhitespace(char c) { return c == ' ' || c == '\t' || c == '\r' || c == '\n'; }
        private static bool IsDigit(char c) { return c >= '0' && c <= '9'; }
        private static bool IsLiteralOrNumber(string kind)
        {
            return String.Equals(kind, "Text", StringComparison.OrdinalIgnoreCase) || String.Equals(kind, "Number", StringComparison.OrdinalIgnoreCase);
        }
        private static bool IsSourceKind(string kind)
        {
            return IsLiteralOrNumber(kind) || String.Equals(kind, "Empty", StringComparison.OrdinalIgnoreCase) || String.Equals(kind, "Date", StringComparison.OrdinalIgnoreCase) || String.Equals(kind, "Boolean", StringComparison.OrdinalIgnoreCase) || String.Equals(kind, "Error", StringComparison.OrdinalIgnoreCase);
        }
        private static string Tag(ColumnKind kind)
        {
            switch (kind)
            {
                case ColumnKind.Text: return "T";
                case ColumnKind.Identifier: return "I";
                case ColumnKind.Number: return "N";
                case ColumnKind.Date: return "D";
                default: throw new ArgumentOutOfRangeException("kind");
            }
        }
        private static NormalizedCell Invalid(NormalizedCell cell, string message)
        {
            cell.Valid = false;
            cell.Risk = true;
            cell.Notes.Add(message);
            return cell;
        }
        private static int CompareUnsigned(string a, string b)
        {
            if (a.Length != b.Length) return a.Length < b.Length ? -1 : 1;
            return Math.Sign(StringComparer.Ordinal.Compare(a, b));
        }
        private static string AddUnsigned(string a, string b)
        {
            int length = Math.Max(a.Length, b.Length);
            char[] result = new char[length + 1];
            int carry = 0;
            for (int i = 0; i < length; i++)
            {
                int value = carry + (i < a.Length ? a[a.Length - 1 - i] - '0' : 0) + (i < b.Length ? b[b.Length - 1 - i] - '0' : 0);
                result[length - i] = (char)('0' + value % 10);
                carry = value / 10;
            }
            result[0] = (char)('0' + carry);
            return carry == 0 ? new string(result, 1, length) : new string(result);
        }
        private static string SubtractUnsigned(string a, string b)
        {
            char[] result = new char[a.Length];
            int borrow = 0;
            for (int i = 0; i < a.Length; i++)
            {
                int value = a[a.Length - 1 - i] - '0' - borrow - (i < b.Length ? b[b.Length - 1 - i] - '0' : 0);
                borrow = value < 0 ? 1 : 0;
                if (value < 0) value += 10;
                result[a.Length - 1 - i] = (char)('0' + value);
            }
            int first = 0;
            while (first < result.Length - 1 && result[first] == '0') first++;
            return new string(result, first, result.Length - first);
        }
        private static string MultiplyUnsigned(string digits, long multiplier)
        {
            StringBuilder reverse = new StringBuilder(digits.Length + 16);
            long carry = 0;
            for (int i = digits.Length - 1; i >= 0; i--)
            {
                long value = (digits[i] - '0') * multiplier + carry;
                reverse.Append((char)('0' + value % 10));
                carry = value / 10;
            }
            while (carry != 0) { reverse.Append((char)('0' + carry % 10)); carry /= 10; }
            char[] array = reverse.ToString().ToCharArray();
            Array.Reverse(array);
            int first = 0;
            while (first < array.Length - 1 && array[first] == '0') first++;
            return new string(array, first, array.Length - first);
        }
    }
}

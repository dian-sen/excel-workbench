using System;
using System.Collections.Generic;

namespace ExcelWorkbench
{
    /// <summary>Small dependency-free acceptance tests. Run() throws on the first failure.</summary>
    public static class NormalizationTests
    {
        public static void Run()
        {
            NumberSemantics();
            TextAndIdentifiers();
            CleaningAndVisibility();
            DatesAndFormulaRisk();
            KeyEncoding();
            FilterSemantics();
            EdgeCases();
        }

        private static void NumberSemantics()
        {
            ColumnSpec number = new ColumnSpec { Name = "amount", Kind = ColumnKind.Number };
            NormalizedCell a = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "123" }, number, false);
            NormalizedCell b = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "123.0" }, number, false);
            NormalizedCell c = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1.23e2" }, number, false);
            Check(a.Valid && b.Valid && c.Valid, "equivalent numeric literals should be valid");
            Check(a.Canonical == "123" && b.Canonical == "123" && c.Canonical == "123", "numeric canonical form must expand exactly");
            Check(Normalizer.Compare(a, b) == 0 && Normalizer.Compare(b, c) == 0, "equivalent numeric literals must compare equal");
            NormalizedCell large = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "0.00000000000000000000000000001" }, number, false);
            Check(large.Valid && large.Canonical == "0.00000000000000000000000000001", "small exact decimal must not pass through Double");
            string sum;
            string error;
            Check(Normalizer.TryAddNumbers("0.1", "0.2", out sum, out error) && sum == "0.3", "exact decimal addition");
            decimal decimalValue;
            Check(Normalizer.TryDecimal(a, out decimalValue) && decimalValue == 123m, "safe numeric decimal conversion");
            NormalizedCell tooPrecise = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "12345678901234567890123456789.1" }, number, false);
            Check(tooPrecise.Valid && !Normalizer.TryDecimal(tooPrecise, out decimalValue), "decimal helper must reject rounding/overflow");
            NormalizedCell expanded = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1e32767" }, number, false);
            Check(!expanded.Valid && expanded.Risk, "expanded digit limit must fail closed");
        }

        private static void TextAndIdentifiers()
        {
            ColumnSpec text = new ColumnSpec { Name = "text", Kind = ColumnKind.Text };
            NormalizedCell literal = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1.234E+17" }, text, false);
            Check(literal.Valid && literal.Canonical == "1.234E+17", "text must preserve a numeric-looking literal");
            ColumnSpec identifier = new ColumnSpec { Name = "id", Kind = ColumnKind.Identifier, AllowNumericIdentifier = true, FixedWidth = 5 };
            NormalizedCell safe = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "123" }, identifier, false);
            Check(safe.Valid && !safe.Risk && safe.Canonical == "00123" && safe.Cleaned == "00123", "safe numeric identifier conversion and explicit padding");
            NormalizedCell longId = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "12345678901234567" }, identifier, false);
            Check(longId.Valid && longId.Risk && longId.Canonical == "12345678901234567", "long numeric identifier must remain risk-only stored text");
            Check(HasNote(longId, "more than 15"), "long numeric identifier must explain its risk");
        }

        private static void CleaningAndVisibility()
        {
            ColumnSpec defaults = new ColumnSpec { Name = "x", Kind = ColumnKind.Text };
            NormalizedCell untouched = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "  A\u00A0B\u200DC\u202ED\r\n" }, defaults, false);
            Check(untouched.Cleaned == "A\u00A0B\u200DC\u202ED", "default cleaning only trims ASCII edge characters");
            Check(untouched.Cleaned.IndexOf('\u200D') >= 0 && untouched.Cleaned.IndexOf('\u202E') >= 0, "joiner and bidi characters must remain");
            Check(Normalizer.Visible("a\\b\t\r\n\u200D") == "a\\\\b\\t\\r\\n\\u200D", "Visible must expose controls, slash, and format characters");
            CleanOptions options = new CleanOptions { MapNbsp = true, RemoveZeroWidthSpace = true, NewlinesToSpace = true, CollapseSpaces = true, FoldCase = true, FoldFullWidthDigits = true };
            options.NullTokens.Add("N/A");
            ColumnSpec cleaned = new ColumnSpec { Name = "x", Kind = ColumnKind.Text, Clean = options };
            NormalizedCell value = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "  a\u00A0\uFF11\r\n  b  " }, cleaned, false);
            Check(value.Cleaned == "A 1 B", "configured cleaning should map and collapse in the documented order");
            NormalizedCell nullToken = Normalizer.Normalize(new CellData { Kind = "Text", Raw = " n/a " }, cleaned, false);
            Check(nullToken.Empty && nullToken.Canonical == "", "configured null tokens must become empty");
        }

        private static void DatesAndFormulaRisk()
        {
            ColumnSpec date = new ColumnSpec { Name = "when", Kind = ColumnKind.Date };
            NormalizedCell serial60 = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "60" }, date, false);
            Check(serial60.Valid && serial60.Risk && serial60.Canonical == "1900-02-29", "Excel 1900 serial 60 must be retained as a warned fictitious date");
            NormalizedCell serial61 = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "61.5" }, date, false);
            Check(serial61.Valid && serial61.Canonical == "1900-03-01T12:00:00", "Excel serial date conversion");
            NormalizedCell date1904 = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "0", Date1904 = true }, date, false);
            Check(date1904.Valid && date1904.Canonical == "1904-01-01", "Excel 1904 date conversion");
            NormalizedCell iso = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "2024-01-02" }, date, false);
            Check(iso.Valid && iso.Canonical == "2024-01-02", "ISO literal date parsing");
            NormalizedCell formulaNoCache = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "5", Formula = true, HasCachedValue = false }, new ColumnSpec { Kind = ColumnKind.Number }, false);
            Check(!formulaNoCache.Valid && formulaNoCache.Risk, "formula without an allowed cache must fail closed");
            NormalizedCell formulaCache = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "5", Formula = true, HasCachedValue = true }, new ColumnSpec { Kind = ColumnKind.Number }, true);
            Check(formulaCache.Valid && formulaCache.Risk, "cached formula remains a stale-value risk");
        }

        private static void KeyEncoding()
        {
            ColumnSpec first = new ColumnSpec { Name = "a", Kind = ColumnKind.Text, Key = true };
            ColumnSpec second = new ColumnSpec { Name = "b", Kind = ColumnKind.Text, Key = true };
            List<ColumnSpec> columns = new List<ColumnSpec> { first, second };
            List<NormalizedCell> leftCells = new List<NormalizedCell> {
                Normalizer.Normalize(new CellData { Kind = "Text", Raw = "a" }, first, false),
                Normalizer.Normalize(new CellData { Kind = "Text", Raw = "b-c" }, second, false) };
            List<NormalizedCell> rightCells = new List<NormalizedCell> {
                Normalizer.Normalize(new CellData { Kind = "Text", Raw = "a-b" }, first, false),
                Normalizer.Normalize(new CellData { Kind = "Text", Raw = "c" }, second, false) };
            bool eligibleLeft, riskLeft, eligibleRight, riskRight;
            string left = Normalizer.BuildKey(leftCells, columns, false, out eligibleLeft, out riskLeft);
            string right = Normalizer.BuildKey(rightCells, columns, false, out eligibleRight, out riskRight);
            Check(left != right && eligibleLeft && eligibleRight && !riskLeft && !riskRight, "length-prefixed compound keys must avoid delimiter collisions");
            List<NormalizedCell> empty = new List<NormalizedCell> { Normalizer.Normalize(new CellData { Kind = "Empty", Raw = "" }, first, false), leftCells[1] };
            string emptyKey = Normalizer.BuildKey(empty, columns, false, out eligibleLeft, out riskLeft);
            Check(!eligibleLeft && emptyKey.IndexOf("1:E") >= 0, "required empty key must be tagged and excluded by default");
            Normalizer.BuildKey(empty, columns, true, out eligibleLeft, out riskLeft);
            Check(eligibleLeft, "includeEmpty explicitly allows required empty keys");
            NormalizedCell risky = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "12345678901234567" }, new ColumnSpec { Kind = ColumnKind.Identifier, Key = true }, false);
            bool eligibleRisk, risk;
            Normalizer.BuildKey(new List<NormalizedCell> { risky }, new List<ColumnSpec> { new ColumnSpec { Kind = ColumnKind.Identifier, Key = true } }, false, out eligibleRisk, out risk);
            Check(eligibleRisk && risk, "risky identifier remains an eligible risk-only key candidate");
        }

        private static void FilterSemantics()
        {
            ColumnSpec amount = new ColumnSpec { Name = "amount", Kind = ColumnKind.Number };
            ColumnSpec name = new ColumnSpec { Name = "name", Kind = ColumnKind.Text };
            List<ColumnSpec> columns = new List<ColumnSpec> { amount, name };
            List<NormalizedCell> values = new List<NormalizedCell> {
                Normalizer.Normalize(new CellData { Kind = "Number", Raw = "123.0" }, amount, false),
                Normalizer.Normalize(new CellData { Kind = "Text", Raw = "AlphaBeta" }, name, false) };
            string error;
            Check(Filters.Match(new FilterNode { Column = "amount", Operator = FilterOperator.Equal, Value = "1.23e2" }, columns, values, out error), "numeric filter uses exact comparison");
            Check(Filters.Match(new FilterNode { Column = "amount", Operator = FilterOperator.Between, Value = "100", Value2 = "123" }, columns, values, out error), "numeric Between filter");
            Check(Filters.Match(new FilterNode { Column = "name", Operator = FilterOperator.Contains, Value = "Beta" }, columns, values, out error), "text Contains filter");
            Check(Filters.Match(new FilterNode { Column = "name", Operator = FilterOperator.InList, Value = "Zed; AlphaBeta\nOther" }, columns, values, out error), "semicolon/newline InList filter");
            FilterNode nested = new FilterNode { IsGroup = true, Any = false };
            nested.Children.Add(new FilterNode { Column = "amount", Operator = FilterOperator.Greater, Value = "100" });
            FilterNode any = new FilterNode { IsGroup = true, Any = true };
            any.Children.Add(new FilterNode { Column = "name", Operator = FilterOperator.Equal, Value = "Nope" });
            any.Children.Add(new FilterNode { Column = "name", Operator = FilterOperator.StartsWith, Value = "Alpha" });
            nested.Children.Add(any);
            Check(Filters.Match(nested, columns, values, out error), "nested AND/OR filter evaluation");
            List<NormalizedCell> empty = new List<NormalizedCell> { Normalizer.Normalize(new CellData { Kind = "Empty", Raw = "" }, amount, false), values[1] };
            Check(Filters.Match(new FilterNode { Column = "amount", Operator = FilterOperator.IsEmpty }, columns, empty, out error), "IsEmpty filter");
            Check(!Filters.Match(new FilterNode { Column = "amount", Operator = FilterOperator.Equal, Value = "" }, columns, empty, out error) && error.Length > 0, "empty operand must not become equality true");
            Check(!Filters.Match(new FilterNode { Column = "amount", Operator = FilterOperator.Equal, Value = "not-a-number" }, columns, values, out error) && error.Length > 0, "invalid typed filter operand must report an error");
            Check(!Filters.Match(new FilterNode { Column = "missing", Operator = FilterOperator.Equal, Value = "x" }, columns, values, out error) && error.IndexOf("Unknown filter column", StringComparison.Ordinal) >= 0, "unknown filter column must fail closed");
        }

        private static void EdgeCases()
        {
            ColumnSpec number = new ColumnSpec { Name = "n", Kind = ColumnKind.Number };
            ColumnSpec text = new ColumnSpec { Name = "t", Kind = ColumnKind.Text };
            ColumnSpec date = new ColumnSpec { Name = "d", Kind = ColumnKind.Date, DateFormat = "dd/MM/yyyy" };
            ColumnSpec identifier = new ColumnSpec { Name = "i", Kind = ColumnKind.Identifier };
            string canonical, error, sum;
            Check(Normalizer.TryCanonicalNumber("-000.5000e+1", out canonical, out error) && canonical == "-5", "signed coefficient/exponent canonicalization");
            Check(Normalizer.TryCanonicalNumber("1e32766", out canonical, out error) && canonical.Length == 32767, "positive expanded digit boundary");
            Check(Normalizer.TryCanonicalNumber("1e-32766", out canonical, out error) && canonical.Length == 32768, "negative expanded digit boundary counts digits not decimal point");
            Check(!Normalizer.TryCanonicalNumber("1e-32767", out canonical, out error), "negative expanded digit overflow");
            Check(!Normalizer.TryCanonicalNumber("1e2147483647", out canonical, out error), "exponent overflow must return a safe error");
            foreach (string bad in new string[] { "NaN", "Infinity", "1,234", "1e", "1.2.3", "--1", "1/2", "１２３" })
                Check(!Normalizer.TryCanonicalNumber(bad, out canonical, out error) && error.Length != 0, "reject non-invariant number " + bad);
            Check(Normalizer.CompareNumbers("123456789012345678901234567890.01", "123456789012345678901234567890.02") < 0, "long decimals compare exactly");
            Check(Normalizer.CompareNumbers("-100", "-2") < 0 && Normalizer.CompareNumbers("-0.00", "0e3") == 0, "negative exact numeric ordering and signed zero");
            Check(Normalizer.TryAddNumbers("999999999999999999999999999999", "1", out sum, out error) && sum == "1000000000000000000000000000000", "exact large integer carry");
            Check(Normalizer.TryAddNumbers("0.001", "-1", out sum, out error) && sum == "-0.999", "exact mixed-sign subtraction");
            Check(Normalizer.TryAddNumbers("1e30", "-1e30", out sum, out error) && sum == "0", "large exact cancellation");
            decimal precise;
            Check(!Normalizer.TryDecimal("0.123456789012345678901234567891", out precise), "reject implicit decimal rounding below one");
            Check(!Normalizer.TryDecimal("1e-29", out precise), "reject decimal underflow to zero");
            Check(Normalizer.TryDecimal("79228162514264337593543950335", out precise) && precise == Decimal.MaxValue, "decimal maximum is exact");
            Check(Normalizer.TryDecimal("1e-28", out precise) && precise == 0.0000000000000000000000000001m, "smallest decimal unit is exact");
            for (int i = -35; i <= 35; i++)
            {
                decimal left = i / 100m;
                decimal right = (i * 13) / 1000m;
                string x = left.ToString(System.Globalization.CultureInfo.InvariantCulture);
                string y = right.ToString(System.Globalization.CultureInfo.InvariantCulture);
                Check(Normalizer.TryAddNumbers(x, y, out sum, out error) && Normalizer.CompareNumbers(sum, (left + right).ToString(System.Globalization.CultureInfo.InvariantCulture)) == 0, "signed exact-sum matrix");
            }
            Check(Normalizer.Normalize(new CellData { Kind = "Text", Raw = "000123" }, identifier, false).Canonical == "000123", "identifier leading zeros stay literal");
            Check(Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1.234E+17" }, identifier, false).Canonical == "1.234E+17", "identifier scientific text stays literal");
            Check(Normalizer.Normalize(new CellData { Kind = "Number", Raw = "123.0" }, identifier, false).Canonical == "123.0", "disabled numeric identifier conversion retains literal");
            Check(Normalizer.Normalize(new CellData { Kind = "Number", Raw = "1.234E+17" }, identifier, false).Risk, "scientific numeric identifier above 15 digits is risky");
            Check(!Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1.2" }, new ColumnSpec { Kind = ColumnKind.Identifier, FixedWidth = 4 }, false).Valid, "fixed-width padding rejects fractional text");
            Check(Normalizer.Normalize(null, text, false).Empty && Normalizer.Normalize(new CellData { Kind = "Text", Raw = null }, text, false).Empty, "missing cell and null raw are empty");
            Check(!Normalizer.Normalize(new CellData { Kind = "Error", Raw = "#DIV/0!" }, text, false).Valid, "Excel errors never become trusted text");
            NormalizedCell unavailable = Normalizer.Normalize(new CellData { Kind = "Number", Raw = "1", Formula = true, HasCachedValue = false }, number, true);
            Check(!unavailable.Valid && unavailable.Risk, "requested but absent formula cache fails closed");
            Check(!Normalizer.Normalize(new CellData { Kind = "Number", Raw = "1", Formula = true, HasCachedValue = true }, number, false).Valid, "disabled formula cache fails even if cache exists");
            NormalizedCell unicode = Normalizer.Normalize(new CellData { Kind = "Text", Raw = "\u00A0ＡＢＣ\u3000\u200B\uFEFF\u200D\u202E" }, text, false);
            Check(unicode.Canonical == "\u00A0ＡＢＣ\u3000\u200B\uFEFF\u200D\u202E" && HasNote(unicode, "retained"), "default cleaning performs no NFKC or hidden Unicode removal");
            ColumnSpec removal = new ColumnSpec { Kind = ColumnKind.Text, Clean = new CleanOptions { MapNbsp = true, MapFullWidthSpace = true, RemoveZeroWidthSpace = true, RemoveBom = true, RemoveInternalWhitespace = true } };
            Check(Normalizer.Normalize(new CellData { Kind = "Text", Raw = " A\u00A0\u3000\u200B\uFEFF\tB\u200D\u202E " }, removal, false).Canonical == "AB\u200D\u202E", "explicit removals do not remove joiners/bidi");
            Check(Normalizer.Normalize(new CellData { Kind = "Text", Raw = "a\r\nb\rc" }, text, false).Cleaned == "a\nb\nc", "default internal newline canonicalization");
            Check(Normalizer.Normalize(new CellData { Kind = "Text", Raw = "02/01/2024" }, date, false).Canonical == "2024-01-02", "explicit invariant date format");
            Check(!Normalizer.Normalize(new CellData { Kind = "Text", Raw = "01/02/2024" }, new ColumnSpec { Kind = ColumnKind.Date }, false).Valid, "ambiguous dates are not guessed");
            Check(Normalizer.Normalize(new CellData { Kind = "Date", Raw = "2024-01-02T00:00:00Z" }, date, false).Canonical == "2024-01-02", "ISO typed date at midnight");
            Check(Normalizer.Normalize(new CellData { Kind = "Number", Raw = "59" }, date, false).Canonical == "1900-02-28", "serial 59 before fictitious leap day");
            Check(Normalizer.Normalize(new CellData { Kind = "Number", Raw = "60.5" }, date, false).Canonical == "1900-02-29T12:00:00", "serial 60 time fraction is warned but retained");
            Check(!Normalizer.Normalize(new CellData { Kind = "Number", Raw = "99999999" }, date, false).Valid, "Excel date overflow fails closed");
            bool threw = false;
            try { Normalizer.Compare(Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1" }, text, false), Normalizer.Normalize(new CellData { Kind = "Text", Raw = "1" }, number, false)); }
            catch (ArgumentException) { threw = true; }
            Check(threw, "Compare rejects type mismatch");
            threw = false;
            try { Normalizer.Compare(unavailable, unavailable); }
            catch (InvalidOperationException) { threw = true; }
            Check(threw, "Compare rejects invalid cells");
            List<ColumnSpec> columns = new List<ColumnSpec> { number, text };
            List<NormalizedCell> values = new List<NormalizedCell> { Normalizer.Normalize(new CellData { Kind = "Text", Raw = "123" }, number, false), Normalizer.Normalize(new CellData { Kind = "Text", Raw = "abc" }, text, false) };
            Check(Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.NotEqual, Value = "122" }, columns, values, out error), "nonempty NotEqual");
            Check(Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.GreaterOrEqual, Value = "123.0" }, columns, values, out error), "inclusive greater filter");
            Check(Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.Less, Value = "124" }, columns, values, out error), "less filter");
            Check(Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.LessOrEqual, Value = "1.23e2" }, columns, values, out error), "inclusive less filter");
            Check(Filters.Match(new FilterNode { Column = "t", Operator = FilterOperator.EndsWith, Value = "bc" }, columns, values, out error), "EndsWith filter");
            Check(Filters.Match(new FilterNode { Column = "t", Operator = FilterOperator.IsNotEmpty }, columns, values, out error), "IsNotEmpty filter");
            values[0] = Normalizer.Normalize(null, number, false);
            Check(!Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.NotEqual, Value = "123" }, columns, values, out error), "empty NotEqual never true");
            values[0] = unavailable;
            Check(!Filters.Match(new FilterNode { Column = "n", Operator = FilterOperator.NotEqual, Value = "123" }, columns, values, out error) && error.Length != 0, "invalid NotEqual excludes with reason");
            FilterNode any = new FilterNode { IsGroup = true, Any = true };
            any.Children.Add(new FilterNode { Column = "t", Operator = FilterOperator.Equal, Value = "abc" });
            any.Children.Add(new FilterNode { Column = "n", Operator = FilterOperator.IsNotEmpty });
            Check(!Filters.Match(any, columns, values, out error) && error.Length != 0, "OR must not hide an invalid branch");
            FilterNode cycle = new FilterNode { IsGroup = true };
            cycle.Children.Add(cycle);
            Check(!Filters.Match(cycle, columns, values, out error) && error.Length != 0, "cyclic filters fail closed");
            ColumnSpec padded = new ColumnSpec { Name = "p", Kind = ColumnKind.Identifier, FixedWidth = 4 };
            Check(Filters.Match(new FilterNode { Column = "p", Operator = FilterOperator.Equal, Value = "12" }, new List<ColumnSpec> { padded }, new List<NormalizedCell> { Normalizer.Normalize(new CellData { Kind = "Text", Raw = "0012" }, padded, false) }, out error), "filter operand uses column padding");
            ColumnSpec folded = new ColumnSpec { Name = "f", Kind = ColumnKind.Text, Clean = new CleanOptions { FoldCase = true, MapNbsp = true } };
            Check(Filters.Match(new FilterNode { Column = "f", Operator = FilterOperator.Equal, Value = "ab\u00A0cd" }, new List<ColumnSpec> { folded }, new List<NormalizedCell> { Normalizer.Normalize(new CellData { Kind = "Text", Raw = "AB CD" }, folded, false) }, out error), "filter operand uses column cleaning");
        }

        private static bool HasNote(NormalizedCell value, string text)
        {
            for (int i = 0; i < value.Notes.Count; i++) if (value.Notes[i].IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            return false;
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException("NormalizationTests: " + message);
        }
    }
}

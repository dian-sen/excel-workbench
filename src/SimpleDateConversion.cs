using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelWorkbench
{
    /// <summary>Exact, culture-independent conversion for the simple in-place date workflow.</summary>
    public static class SimpleDateConverter
    {
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly DateTime Epoch1900 = new DateTime(1899, 12, 31);
        private static readonly DateTime Epoch1904 = new DateTime(1904, 1, 1);

        public static SimpleDateResult Convert(CellData cell, SimpleDateOptions options)
        {
            SimpleDateResult result = new SimpleDateResult { Cell = Copy(cell) };
            // A cached formula or an import warning remains unsafe even when its displayed value looks blank.
            if (cell != null && cell.Formula) return Fail(result, "公式单元格不能直接转换日期；请先在源文件明确保存为值。", true);
            if (cell != null && cell.Kind == "Error") return Fail(result, "错误单元格不能转换日期，请先修正源文件。", false);
            if (cell != null && !String.IsNullOrEmpty(cell.Warning))
            {
                result.Warning = cell.Warning;
                return Fail(result, "源单元格带有风险警告，不能自动转换日期：" + cell.Warning, true);
            }
            if (SimpleBlank.IsBlank(cell))
            {
                result.Success = true; result.IsBlank = true; return result;
            }
            options = options ?? new SimpleDateOptions();
            string error;
            if (!ValidOptions(options, out error)) return Fail(result, error, false);
            string raw = cell.Raw ?? "";
            DateTime value;
            bool confirmation = false;
            if (cell.Kind == "Number")
            {
                decimal number;
                if (!ExactNumber(raw, out number, out error)) return Fail(result, error, true);
                bool calendar;
                if (!CalendarFormat(cell.Format, out calendar, out error)) return Fail(result, error, true);
                if (calendar)
                {
                    bool nativeValid = SerialDate(number, cell.Date1904, out value, out error);
                    if (nativeValid && InRange(value, options, out error))
                    {
                        // Preserve the complete stored fraction and lexical value; do not round-trip through Double or DateTime.
                        result.Value = value; result.Cell.Format = "yyyy-mm-dd"; result.Success = true; return result;
                    }
                    // A mistaken date style can display an encoded date such as 260120 as a far-future serial.
                    // Only an out-of-range serial and a valid whole encoded date permit this visible, warned fallback.
                    string serialError = error;
                    if (number < 100000m || Decimal.Truncate(number) != number) return Fail(result, serialError, false);
                    if (!EncodedDate(number.ToString("0", Invariant), options, out value, out error, out confirmation))
                        return Fail(result, confirmation ? error : serialError, confirmation);
                    if (!InRange(value, options, out error)) return Fail(result, error, false);
                    result.Warning = "原数字格式将日期编码误作Excel序号，序号超出允许日期范围；本次按明确日期编码转换，请在预览中确认。";
                    return NativeDate(result, cell, value);
                }
                if (Decimal.Truncate(number) != number)
                    return Fail(result, "普通数值的小数不能可靠还原月日（例如1.2可能来自1.20）；请先在源文件确认为文本日期。", true);
                raw = number.ToString("0", Invariant);
                if (!EncodedDate(raw, options, out value, out error, out confirmation)) return Fail(result, error, confirmation);
            }
            else if (cell.Kind == "Text")
            {
                if (!TextDate(raw, options, out value, out error, out confirmation)) return Fail(result, error, confirmation);
            }
            else if (cell.Kind == "Date")
            {
                if (!IsoDate(raw, out value))
                    return Fail(result, "日期单元格必须为不带时区的ISO日期；请明确转换带Z或时区偏移的原值。", true);
            }
            else return Fail(result, "该单元格类型不能转换日期。", false);
            if (!InRange(value, options, out error)) return Fail(result, error, false);
            return NativeDate(result, cell, value);
        }

        private static SimpleDateResult NativeDate(SimpleDateResult result, CellData cell, DateTime value)
        {
            if (cell.Date1904 && value < Epoch1904)
                return Fail(result, "该日期早于1904-01-01，在原书1904日期系统中会产生负序号；请保留为文本。", false);
            decimal serial = (value.Ticks - (cell.Date1904 ? Epoch1904 : Epoch1900).Ticks) / (decimal)TimeSpan.TicksPerDay;
            if (!cell.Date1904 && value >= new DateTime(1900, 3, 1)) serial += 1m;
            result.Cell = new CellData { Kind = "Number", Raw = serial.ToString("0.############################", Invariant), Format = "yyyy-mm-dd", Date1904 = cell.Date1904 };
            result.Value = value; result.Success = true; return result;
        }

        private static CellData Copy(CellData source)
        {
            if (source == null) return new CellData();
            return new CellData { Kind = source.Kind, Raw = source.Raw, Format = source.Format, Date1904 = source.Date1904,
                Formula = source.Formula, HasCachedValue = source.HasCachedValue, Warning = source.Warning };
        }

        private static SimpleDateResult Fail(SimpleDateResult result, string error, bool confirmation)
        {
            result.Error = error; result.RequiresConfirmation = confirmation; return result;
        }

        private static bool ValidOptions(SimpleDateOptions options, out string error)
        {
            error = "";
            if (options.MinimumYear < 1900 || options.MaximumYear > 9999 || options.MinimumYear > options.MaximumYear)
                error = "年份范围必须位于1900至9999之间，且下限不得大于上限。";
            else if (options.DefaultYear < 1900 || options.DefaultYear > 9999) error = "默认年份必须位于1900至9999之间。";
            else if (options.TwoDigitYearBase < 1900 || options.TwoDigitYearBase > 9900 || options.TwoDigitYearBase % 100 != 0)
                error = "两位年份的世纪起点必须为1900至9900之间的整百年。";
            else if (options.SevenDigitLayout != SimpleSevenDigitDateLayout.Auto && options.SevenDigitLayout != SimpleSevenDigitDateLayout.YyyyMdd && options.SevenDigitLayout != SimpleSevenDigitDateLayout.YyyyMMd)
                error = "七位日期布局无效。";
            return error.Length == 0;
        }

        private static bool InRange(DateTime value, SimpleDateOptions options, out string error)
        {
            error = "";
            if (value.Year < options.MinimumYear || value.Year > options.MaximumYear)
                error = "日期年份超出允许范围" + options.MinimumYear.ToString(Invariant) + "至" + options.MaximumYear.ToString(Invariant) + "。";
            return error.Length == 0;
        }

        private static bool TextDate(string raw, SimpleDateOptions options, out DateTime value, out string error, out bool confirmation)
        {
            value = default(DateTime); error = ""; confirmation = false;
            if (Digits(raw, 0, raw.Length)) return EncodedDate(raw, options, out value, out error, out confirmation);
            if (raw.IndexOf('T') >= 0 || raw.IndexOf('t') >= 0)
            {
                if (IsoDate(raw, out value)) return true;
                error = "仅接受不带时区的ISO日期时间，不能带Z、时区偏移或省略日期。"; return false;
            }
            char separator = '\0';
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c >= '0' && c <= '9') continue;
                if (c != '.' && c != '/' && c != '-') { error = "日期只接受精确数字与一致的.、/或-分隔符；不能自动清除空格或不可见字符。"; return false; }
                if (separator != '\0' && separator != c) { error = "日期分隔符混杂，请在源文件明确日期。"; return false; }
                separator = c;
            }
            string[] parts = raw.Split(separator);
            int year, month, day;
            if (parts.Length == 2 && Part(parts[0], 1, 2, out month) && Part(parts[1], 1, 2, out day)) year = options.DefaultYear;
            else if (parts.Length == 3 && (parts[0].Length == 2 || parts[0].Length == 4) && Part(parts[0], 2, 4, out year) &&
                Part(parts[1], 1, 2, out month) && Part(parts[2], 1, 2, out day))
            {
                if (parts[0].Length == 2) year += options.TwoDigitYearBase;
            }
            else { error = "日期应为YYMMDD、yyyyMMdd、明确的七位日期、年/月/日或月/日。"; return false; }
            if (!CalendarDate(year, month, day, out value)) { error = "日期中的年月日无效，请检查月份、天数或闰年。"; return false; }
            return true;
        }

        private static bool EncodedDate(string raw, SimpleDateOptions options, out DateTime value, out string error, out bool confirmation)
        {
            value = default(DateTime); error = ""; confirmation = false;
            if (!Digits(raw, 0, raw.Length) || (raw.Length != 6 && raw.Length != 7 && raw.Length != 8))
            { error = "普通整数仅支持6、7或8位日期编码；短整数不能自动当作Excel日期序号，长数字可能是标识符。"; return false; }
            int year = Integer(raw, 0, raw.Length == 6 ? 2 : 4);
            if (raw.Length == 6) year += options.TwoDigitYearBase;
            if (raw.Length == 7)
            {
                DateTime first, second;
                bool a = CalendarDate(year, Integer(raw, 4, 1), Integer(raw, 5, 2), out first);
                bool b = CalendarDate(year, Integer(raw, 4, 2), Integer(raw, 6, 1), out second);
                if (options.SevenDigitLayout == SimpleSevenDigitDateLayout.YyyyMdd && a) { value = first; return true; }
                if (options.SevenDigitLayout == SimpleSevenDigitDateLayout.YyyyMMd && b) { value = second; return true; }
                if (options.SevenDigitLayout == SimpleSevenDigitDateLayout.Auto)
                {
                    if (a && b && first != second)
                    { error = "七位日期有两个合法解释：" + first.ToString("yyyy-MM-dd", Invariant) + "或" + second.ToString("yyyy-MM-dd", Invariant) + "；请明确选择yyyyMdd或yyyyMMd布局。"; confirmation = true; return false; }
                    if (a || b) { value = a ? first : second; return true; }
                }
            }
            else if (CalendarDate(year, Integer(raw, raw.Length - 4, 2), Integer(raw, raw.Length - 2, 2), out value)) return true;
            error = "日期编码无效，或与选择的七位布局不符，请检查月份、天数或闰年。"; return false;
        }

        private static bool CalendarDate(int year, int month, int day, out DateTime value)
        {
            value = default(DateTime);
            if (year < 1 || year > 9999 || month < 1 || month > 12 || day < 1 || day > DateTime.DaysInMonth(year, month)) return false;
            value = new DateTime(year, month, day, 0, 0, 0, DateTimeKind.Unspecified); return true;
        }

        private static bool Part(string raw, int minimum, int maximum, out int value)
        {
            value = 0;
            if (raw.Length < minimum || raw.Length > maximum || !Digits(raw, 0, raw.Length)) return false;
            value = Integer(raw, 0, raw.Length); return true;
        }

        private static bool Digits(string raw, int start, int count)
        {
            if (count == 0 || start < 0 || start + count > raw.Length) return false;
            for (int i = start; i < start + count; i++) if (raw[i] < '0' || raw[i] > '9') return false;
            return true;
        }

        private static int Integer(string raw, int start, int count)
        {
            int value = 0;
            for (int i = start; i < start + count; i++) value = value * 10 + raw[i] - '0';
            return value;
        }

        private static bool IsoDate(string raw, out DateTime value)
        {
            value = default(DateTime);
            if (raw.Length < 10 || raw[4] != '-' || raw[7] != '-' || !Digits(raw, 0, 4) || !Digits(raw, 5, 2) || !Digits(raw, 8, 2) ||
                !CalendarDate(Integer(raw, 0, 4), Integer(raw, 5, 2), Integer(raw, 8, 2), out value)) return false;
            if (raw.Length == 10) return true;
            if (raw.Length < 16 || raw[10] != 'T' || raw[13] != ':' || !Digits(raw, 11, 2) || !Digits(raw, 14, 2)) return false;
            int hour = Integer(raw, 11, 2), minute = Integer(raw, 14, 2), second = 0;
            long ticks = 0;
            if (raw.Length > 16)
            {
                if (raw.Length < 19 || raw[16] != ':' || !Digits(raw, 17, 2)) return false;
                second = Integer(raw, 17, 2);
                if (raw.Length > 19)
                {
                    int count = raw.Length - 20;
                    if (raw[19] != '.' || count < 1 || count > 7 || !Digits(raw, 20, count)) return false;
                    ticks = Integer(raw, 20, count); for (int i = count; i < 7; i++) ticks *= 10;
                }
            }
            if (hour > 23 || minute > 59 || second > 59) return false;
            value = value.AddTicks(hour * TimeSpan.TicksPerHour + minute * TimeSpan.TicksPerMinute + second * TimeSpan.TicksPerSecond + ticks);
            return true;
        }

        private static bool ExactNumber(string raw, out decimal value, out string error)
        {
            value = 0m; error = "";
            if (raw.Length == 0 || raw.Length > 64) { error = "数值为空或过长，不能可靠转换日期。"; return false; }
            if (raw.IndexOf('e') >= 0 || raw.IndexOf('E') >= 0) { error = "科学计数法数值不能自动转换日期，请先在源文件核对原值并保存为明确文本。"; return false; }
            if (raw[0] == '-') { error = "负数不能转换为受支持的Excel日期。"; return false; }
            int start = raw[0] == '+' ? 1 : 0, digits = 0, first = -1, last = -1;
            bool point = false;
            for (int i = start; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c == '.' && !point) { point = true; continue; }
                if (c < '0' || c > '9') { error = "数值词法无效，不能自动清洗成日期。"; return false; }
                if (c != '0') { if (first < 0) first = digits; last = digits; }
                digits++;
            }
            if (digits == 0 || last - first + 1 > 15) { error = "数值为空或超过15位有效数字，可能已经损失精度，请核对原值。"; return false; }
            int pointAt = raw.IndexOf('.'), endAt = raw.Length - 1;
            while (pointAt >= 0 && endAt > pointAt && raw[endAt] == '0') endAt--;
            if (pointAt >= 0 && endAt - pointAt > 28) { error = "数值小数精度超出精确decimal范围，不能舍入为日期。"; return false; }
            if (!Decimal.TryParse(raw, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, Invariant, out value))
            { error = "数值超出精确decimal范围，不能转换日期。"; return false; }
            return true;
        }

        private static bool SerialDate(decimal serial, bool date1904, out DateTime value, out string error)
        {
            value = default(DateTime); error = "";
            if (serial < (date1904 ? 0m : 1m)) { error = "日期序号指向1900年以前或为负数，不能转换。"; return false; }
            if (!date1904 && serial >= 60m && serial < 61m) { error = "1900日期系统的序号60表示不存在的1900-02-29，不能转换。"; return false; }
            DateTime epoch = date1904 ? Epoch1904 : Epoch1900;
            decimal days = !date1904 && serial >= 61m ? serial - 1m : serial;
            decimal maximumDays = (DateTime.MaxValue.Ticks - epoch.Ticks) / (decimal)TimeSpan.TicksPerDay;
            if (days > maximumDays) { error = "日期序号超出可表示的日期范围。"; return false; }
            decimal ticks = Decimal.Round(days * TimeSpan.TicksPerDay, 0, MidpointRounding.AwayFromZero);
            if (ticks > DateTime.MaxValue.Ticks - epoch.Ticks) { error = "日期序号超出可表示的日期范围。"; return false; }
            value = new DateTime(epoch.Ticks + (long)ticks, DateTimeKind.Unspecified); return true;
        }

        private static bool CalendarFormat(string format, out bool calendar, out string error)
        {
            calendar = false; error = ""; string raw = format ?? "";
            if (raw.StartsWith("builtin:", StringComparison.Ordinal))
            {
                int id;
                if (!Int32.TryParse(raw.Substring(8), NumberStyles.None, Invariant, out id) || id < 0 || id >= 164)
                { error = "未知内置数字格式，不能据此判定日期。"; return false; }
                calendar = (id >= 14 && id <= 17) || id == 22 || (id >= 27 && id <= 31) || id == 36 ||
                    (id >= 50 && id <= 54) || id == 57 || id == 58;
                return true;
            }
            List<string> sections = new List<string>(); StringBuilder section = new StringBuilder();
            bool quoted = false, escaped = false, conditional = false;
            for (int i = 0; i < raw.Length; i++)
            {
                char c = Char.ToLowerInvariant(raw[i]);
                if (escaped) { escaped = false; section.Append(' '); continue; }
                if (c == '\\' || c == '_' || c == '*') { escaped = true; section.Append(' '); continue; }
                if (c == '"') { quoted = !quoted; section.Append(' '); continue; }
                if (quoted) { section.Append(' '); continue; }
                if (c == '[')
                {
                    int end = raw.IndexOf(']', i + 1);
                    if (end < 0) { error = "数字格式的方括号不完整，不能判定日期。"; return false; }
                    string bracket = raw.Substring(i + 1, end - i - 1).ToLowerInvariant();
                    if (bracket.IndexOf('<') >= 0 || bracket.IndexOf('>') >= 0 || bracket.IndexOf('=') >= 0) conditional = true;
                    bool elapsed = bracket.Length > 0;
                    foreach (char part in bracket) if (part != 'h' && part != 'm' && part != 's') elapsed = false;
                    section.Append(elapsed ? 'H' : ' '); i = end; continue;
                }
                if (c == ';') { sections.Add(section.ToString()); section.Length = 0; } else section.Append(c);
            }
            if (quoted || escaped || sections.Count > 3) { error = "数字格式的引号、转义或区段不完整，不能判定日期。"; return false; }
            sections.Add(section.ToString());
            bool other = false;
            for (int i = 0; i < Math.Min(3, sections.Count); i++)
            {
                bool hasCalendar, hasElapsed, placeholders;
                CalendarSection(sections[i], out hasCalendar, out hasElapsed, out placeholders);
                if (hasCalendar && (hasElapsed || placeholders)) { error = "数字格式混合日历日期、累计时间或普通数值，不能安全判定日期。"; return false; }
                if (hasCalendar) calendar = true; else other = true;
            }
            if (calendar && (other || conditional)) { error = "数字格式含日期与非日期区段或条件，请先使用单一明确的日历日期格式。"; return false; }
            return true;
        }

        private static void CalendarSection(string section, out bool calendar, out bool elapsed, out bool placeholders)
        {
            string raw = section.Replace("am/pm", " ").Replace("a/p", " ");
            List<char> tokens = new List<char>(); List<int> lengths = new List<int>();
            calendar = false; elapsed = false; placeholders = false;
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c == '0' || c == '#' || c == '?') placeholders = true;
                if (c == 'H') { elapsed = true; tokens.Add(c); lengths.Add(1); continue; }
                if (c != 'y' && c != 'd' && c != 'm' && c != 'h' && c != 's') continue;
                int end = i + 1; while (end < raw.Length && raw[end] == c) end++;
                int length = end - i;
                tokens.Add(c); lengths.Add(length);
                // Only a contiguous .0... suffix immediately after s or ss is a seconds fraction.
                if (c == 's' && length <= 2 && end + 1 < raw.Length && raw[end] == '.' && raw[end + 1] == '0')
                {
                    end += 2;
                    while (end < raw.Length && raw[end] == '0') end++;
                }
                i = end - 1;
            }
            for (int i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] == 'y' || tokens[i] == 'd') calendar = true;
                if (tokens[i] == 'm' && (lengths[i] >= 3 || !((i > 0 && (tokens[i - 1] == 'h' || tokens[i - 1] == 'H')) || (i + 1 < tokens.Count && tokens[i + 1] == 's')))) calendar = true;
            }
        }
    }
}

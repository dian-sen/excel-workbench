using System;
using System.Globalization;
using System.Threading;

namespace ExcelWorkbench
{
    /// <summary>Pure conversion tests with explicit expected dates and native serials, independent of WorkbookIO.</summary>
    public static class SimpleDateConversionTests
    {
        private static int checks;

        // Optional entry point for a minimal C# 5/net46 closure; the full suite calls Run().
        public static int Main()
        {
            try { Run(); Console.WriteLine("RuntimeVersion=" + Environment.Version.ToString()); return 0; }
            catch (Exception ex) { Console.Error.WriteLine(ex.ToString()); return 1; }
        }

        public static void Run()
        {
            checks = 0;
            DefaultsAndExamples();
            SevenDigitLayouts();
            CalendarValidationAndOptions();
            BlanksAndUnsafeCells();
            NumberAmbiguityAndPrecision();
            NativeDateSystems();
            CalendarFormats();
            FractionalSecondCalendarFormats();
            IsoDatesAndTime();
            CultureIndependence();
            Console.WriteLine("SimpleDateConversionTests: " + checks.ToString(CultureInfo.InvariantCulture) + " checks passed.");
        }

        private static SimpleDateOptions Options()
        {
            return new SimpleDateOptions { DefaultYear = 2026, MinimumYear = 1900, MaximumYear = 2031, TwoDigitYearBase = 2000 };
        }

        private static CellData Text(string raw) { return new CellData { Kind = "Text", Raw = raw }; }
        private static CellData Number(string raw, string format) { return new CellData { Kind = "Number", Raw = raw, Format = format }; }

        private static void DefaultsAndExamples()
        {
            int yearBefore = DateTime.Today.Year; SimpleDateOptions defaults = new SimpleDateOptions(); int yearAfter = DateTime.Today.Year;
            Check(defaults.DefaultYear >= yearBefore && defaults.DefaultYear <= yearAfter, "default year follows current year");
            Check(defaults.MinimumYear == 1900 && defaults.MaximumYear >= yearBefore + 5 && defaults.MaximumYear <= Math.Min(9999, yearAfter + 5), "default year limits");
            Check(defaults.TwoDigitYearBase == 2000 && defaults.SevenDigitLayout == SimpleSevenDigitDateLayout.Auto, "default century and seven-digit layout");
            string[] examples = { "260120", "2026120", "26.1.20", "1.20", "2026-1-20", "20260120", "26/01/20", "2026.01.20", "01/20", "1-20" };
            foreach (string raw in examples) Expect(Text(raw), Options(), new DateTime(2026, 1, 20), "46042");
            foreach (string raw in new[] { "260120", "2026120", "20260120", "260120.00", "+260120", "000260120" })
                Expect(Number(raw, "General"), Options(), new DateTime(2026, 1, 20), "46042");
            Expect(Text("2026-01-20"), null, new DateTime(2026, 1, 20), "46042");
        }

        private static void SevenDigitLayouts()
        {
            foreach (string kind in new[] { "Text", "Number" })
            {
                CellData source = new CellData { Kind = kind, Raw = "2026112", Format = "General" };
                SimpleDateResult ambiguous = Reject(source, Options());
                Check(ambiguous.RequiresConfirmation && ambiguous.Error.Contains("2026-01-12") && ambiguous.Error.Contains("2026-11-02"), "both legal candidates must be explained");
                SimpleDateOptions first = Options(); first.SevenDigitLayout = SimpleSevenDigitDateLayout.YyyyMdd;
                Expect(source, first, new DateTime(2026, 1, 12), "46034");
                SimpleDateOptions second = Options(); second.SevenDigitLayout = SimpleSevenDigitDateLayout.YyyyMMd;
                Expect(source, second, new DateTime(2026, 11, 2), "46328");
                source.Raw = "2026120"; Reject(source, second);
                source.Raw = "2026029"; Expect(source, Options(), new DateTime(2026, 2, 9), "46062"); Reject(source, first);
                source.Raw = "2026132"; Reject(source, Options());
            }
        }

        private static void CalendarValidationAndOptions()
        {
            Expect(Text("20240229"), Options(), new DateTime(2024, 2, 29), "45351");
            Expect(Text("24.2.29"), Options(), new DateTime(2024, 2, 29), "45351");
            SimpleDateOptions leap = Options(); leap.DefaultYear = 2024;
            Expect(Text("2.29"), leap, new DateTime(2024, 2, 29), "45351");
            foreach (string raw in new[] { "20260229", "260229", "2026-4-31", "2026-0-20", "2026-13-1", "2026-1-0", "2026000", "2026132", "20269999", "1900-2-29", "2100-2-29", "2.29", "2234-1-20", "22340120", "1899-12-31" }) Reject(Text(raw), Options());
            SimpleDateOptions narrow = Options(); narrow.MinimumYear = 2026; narrow.MaximumYear = 2026;
            Expect(Text("2026-01-20"), narrow, new DateTime(2026, 1, 20), "46042");
            Reject(Text("2025-12-31"), narrow); Reject(Text("2027-1-1"), narrow);
            narrow.DefaultYear = 2025; Reject(Text("1.20"), narrow);
            SimpleDateOptions century = Options(); century.TwoDigitYearBase = 1900;
            Expect(Text("260120"), century, new DateTime(1926, 1, 20), "9517");
            Expect(Text("26-1-20"), century, new DateTime(1926, 1, 20), "9517");
            foreach (SimpleDateOptions invalid in new[] {
                new SimpleDateOptions { MinimumYear = 1899 }, new SimpleDateOptions { MaximumYear = 10000 },
                new SimpleDateOptions { MinimumYear = 2027, MaximumYear = 2026 }, new SimpleDateOptions { DefaultYear = 0 },
                new SimpleDateOptions { TwoDigitYearBase = 1950 }, new SimpleDateOptions { TwoDigitYearBase = 10000 },
                new SimpleDateOptions { SevenDigitLayout = (SimpleSevenDigitDateLayout)999 } }) Reject(Text("260120"), invalid);
        }

        private static void BlanksAndUnsafeCells()
        {
            foreach (CellData blank in new[] { null, new CellData(), Text(""), Text(null), Text(" \t\r\n\u00a0\u200b\ufeff") })
            {
                SimpleDateResult result = SimpleDateConverter.Convert(blank, Options());
                Check(result.Success && result.IsBlank && !result.RequiresConfirmation && result.Error.Length == 0, "SimpleBlank values stay blank");
                if (blank != null) Check(result.Cell.Kind == blank.Kind && result.Cell.Raw == blank.Raw && !Object.ReferenceEquals(result.Cell, blank), "blank native value is copied unchanged");
            }
            foreach (string raw in new[] { "\u200d", "\u200c", "NULL", "0", "260\u200b120", "26.1.\ufeff20", "26\u200d0120", " 260120", "260120 ", "2026-1-2\r0", "２０２６０１２０", "2026/1-20", "26.1/20", "2026--1-20", "20/1/2026", "Jan 20 2026", "2026年1月20日", "=DATE(2026,1,20)" }) Reject(Text(raw), Options());
            foreach (bool cache in new[] { false, true })
            {
                CellData formula = Number("46042", "yyyy-mm-dd"); formula.Formula = true; formula.HasCachedValue = cache;
                SimpleDateResult result = Reject(formula, Options()); Check(result.Cell.Formula && result.Cell.HasCachedValue == cache, "formula flags never disappear");
                formula.Kind = "Empty"; formula.Raw = ""; Reject(formula, Options());
            }
            Reject(new CellData { Kind = "Error", Raw = "#VALUE!" }, Options());
            Reject(new CellData { Kind = "Boolean", Raw = "1" }, Options());
            CellData warning = Text("260120"); warning.Warning = "more than 15 digits / import risk";
            SimpleDateResult warned = Reject(warning, Options()); Check(warned.Warning == warning.Warning && warned.Cell.Warning == warning.Warning, "source warning preserved");
            warning.Kind = "Empty"; warning.Raw = ""; Reject(warning, Options());
        }

        private static void NumberAmbiguityAndPrecision()
        {
            foreach (string format in new[] { "", "General", "0.00", "0.00E+00", "0.00\" month/day\"" })
            {
                SimpleDateResult result = Reject(Number("1.2", format), Options());
                Check(result.RequiresConfirmation && result.Error.Contains("文本"), "lost 1.20 month/day requires source text confirmation");
                Reject(Number("1.20", format), Options());
            }
            Expect(Text("1.2"), Options(), new DateTime(2026, 1, 2), "46024");
            Expect(Text("1.20"), Options(), new DateTime(2026, 1, 20), "46042");
            foreach (string raw in new[] { "1", "20", "60", "46042", "0", "-1", "-0", "-260120", "1,20", "260120  ", "26\u200b0120", "1e2", "2.6012E5", "4.6042E4", "1E32767", "NaN", "Infinity", "12345678901234567", "202601201234567890123456789012345", "12345678901234567890123456789.1", ".", "+" })
                Reject(Number(raw, "General"), Options());
            foreach (string raw in new[] { "1E2", "2.60120E5", "12345678901234567890" }) Reject(Text(raw), Options());
            Reject(Number("46042.123456789012345", "yyyy-mm-dd"), Options());
            Reject(new CellData { Kind = "Number", Raw = "0.000000000000000000000000000000001", Date1904 = true, Format = "yyyy-mm-dd" }, Options());
            Reject(Number("260120.000000000000000000000000000000001", "General"), Options());
        }

        private static void NativeDateSystems()
        {
            Expect(Number("1", "yyyy-mm-dd"), Options(), new DateTime(1900, 1, 1), "1");
            Expect(Number("59", "yyyy-mm-dd"), Options(), new DateTime(1900, 2, 28), "59");
            Expect(Number("61.5000", "yyyy-mm-dd hh:mm:ss"), Options(), new DateTime(1900, 3, 1, 12, 0, 0), "61.5000");
            Expect(Number("46042.123456789", "yyyy-mm-dd hh:mm:ss.000"), Options(), new DateTime(2026, 1, 20).AddTicks(106666665696L), "46042.123456789");
            foreach (string raw in new[] { "60", "60.5", "0", "0.5", "-1", "-0.1", "2958466", "999999999999999" }) Reject(Number(raw, "yyyy-mm-dd"), Options());
            foreach (string raw in new[] { "1900-1-1", "1900-2-28", "1900-3-1" })
            {
                string serial = raw == "1900-1-1" ? "1" : raw == "1900-2-28" ? "59" : "61";
                DateTime date = raw == "1900-1-1" ? new DateTime(1900, 1, 1) : raw == "1900-2-28" ? new DateTime(1900, 2, 28) : new DateTime(1900, 3, 1);
                Expect(Text(raw), Options(), date, serial);
            }
            foreach (string raw in new[] { "260120", "2026120", "26.1.20", "1.20", "2026-1-20" })
            {
                CellData cell = Text(raw); cell.Date1904 = true; Expect(cell, Options(), new DateTime(2026, 1, 20), "44580");
            }
            CellData native1904 = Number("0.5000", "yyyy-mm-dd"); native1904.Date1904 = true;
            Expect(native1904, Options(), new DateTime(1904, 1, 1, 12, 0, 0), "0.5000");
            native1904.Raw = "60"; Expect(native1904, Options(), new DateTime(1904, 3, 1), "60");
            native1904.Raw = "44580.5"; Expect(native1904, Options(), new DateTime(2026, 1, 20, 12, 0, 0), "44580.5");
            native1904.Raw = "-1"; Reject(native1904, Options());
            CellData beforeEpoch = Text("1900-1-1"); beforeEpoch.Date1904 = true; Reject(beforeEpoch, Options());
            CellData first1904 = Text("1904-1-1"); first1904.Date1904 = true; Expect(first1904, Options(), new DateTime(1904, 1, 1), "0");
            // A plausible native serial wins even when its integer could also resemble a six-digit code.
            SimpleDateOptions wide = Options(); wide.MaximumYear = 9999;
            Expect(Number("100101", "yyyy-mm-dd"), wide, new DateTime(2174, 1, 23), "100101");
            foreach (string raw in new[] { "260120", "2026120", "20260120" })
            {
                SimpleDateResult recovered = Expect(Number(raw, "yyyy-mm-dd"), Options(), new DateTime(2026, 1, 20), "46042");
                Check(recovered.Warning.Length > 0 && !recovered.RequiresConfirmation, "misstyled code recovery is visibly warned for preview");
            }
            CellData recovered1904 = Number("260120", "yyyy-mm-dd"); recovered1904.Date1904 = true;
            Check(Expect(recovered1904, Options(), new DateTime(2026, 1, 20), "44580").Warning.Length > 0, "misstyled code uses original 1904 epoch");
            Reject(Number("2026112", "yyyy-mm-dd"), Options());
            Reject(Number("122008", "yyyy-mm-dd"), Options()); // native 2234-01-16, not a valid date code
            Reject(new CellData { Kind = "Date", Raw = "2234-01-20" }, Options());
        }

        private static void CalendarFormats()
        {
            foreach (string format in new[] { "yyyy-mm-dd", "mm/dd/yy", "d-mmm-yy", "mmm-yy", "yyyy年m月d日", "[$-409]m/d/yy h:mm", "[Red]yyyy-mm-dd", "builtin:14", "builtin:22", "builtin:27", "builtin:58", "yyyy-mm-dd;yyyy-mm-dd;yyyy-mm-dd;@" })
                Expect(Number("46042", format), Options(), new DateTime(2026, 1, 20), "46042");
            foreach (string format in new[] { "", "General", "0.00", "0.00E+00", "@", "h:mm", "hh:mm:ss", "mm:ss", "mmss.0", "[h]:mm", "[m]", "0\"yyyy-mm-dd\"", "0\\d", "builtin:18", "builtin:46", "builtin:49" }) Reject(Number("46042", format), Options());
            foreach (string format in new[] { "yyyy-mm-dd;0", "[>=1]yyyy-mm-dd", "yyyy-mm-dd [h]", "yyyy-mm-dd 0.00", "0.00m", "[broken", "\"yyyy-mm-dd", "yyyy-mm-dd\\", "builtin:999" }) Reject(Number("46042", format), Options());
        }

        private static void FractionalSecondCalendarFormats()
        {
            foreach (bool date1904 in new[] { false, true })
            {
                string serial = date1904 ? "44580.123456789" : "46042.123456789";
                DateTime expected = new DateTime(2026, 1, 20).AddTicks(106666665696L);
                foreach (string format in new[] { "yyyy-mm-dd hh:mm:s.0", "yyyy-mm-dd hh:mm:ss.000", "yyyy-mm-dd hh:mm:ss.0000000", "yyyy-mm-dd hh:mm:ss.000 AM/PM" })
                {
                    CellData cell = Number(serial, format); cell.Date1904 = date1904;
                    Expect(cell, Options(), expected, serial);
                }
                foreach (string format in new[] {
                    "yyyy-mm-dd hh:mm:ss 0.00", "yyyy-mm-dd hh:mm:ss .000", "yyyy-mm-dd hh:mm:ss0.00",
                    "yyyy-mm-dd hh:mm:ss.000 0.00", "yyyy-mm-dd hh:mm:ss.000.00", "yyyy-mm-dd hh:mm:ss,000",
                    "yyyy-mm-dd hh:mm:ss\".\"000", "yyyy-mm-dd hh:mm:ss.000#", "yyyy-mm-dd hh:mm:ss.000?", "yyyy-mm-dd hh:mm:sss.000",
                    "yyyy-mm-dd hh:mm:ss. 000", "yyyy-mm-dd hh:mm:ssAM/PM.000", "yyyy-mm-dd hh:mm:ssA/P.000" })
                {
                    CellData cell = Number(serial, format); cell.Date1904 = date1904;
                    Reject(cell, Options());
                }
            }
            Reject(Number("60.5", "yyyy-mm-dd hh:mm:ss.000"), Options());
            CellData valid1904 = Number("60.5", "yyyy-mm-dd hh:mm:ss.000"); valid1904.Date1904 = true;
            Expect(valid1904, Options(), new DateTime(1904, 3, 1, 12, 0, 0), "60.5");
        }

        private static void IsoDatesAndTime()
        {
            foreach (string kind in new[] { "Date", "Text" })
            {
                Expect(new CellData { Kind = kind, Raw = "2026-01-20" }, Options(), new DateTime(2026, 1, 20), "46042");
                Expect(new CellData { Kind = kind, Raw = "2026-01-20T12:00" }, Options(), new DateTime(2026, 1, 20, 12, 0, 0), "46042.5");
                Expect(new CellData { Kind = kind, Raw = "2026-01-20T12:00:00", Date1904 = true }, Options(), new DateTime(2026, 1, 20, 12, 0, 0), "44580.5");
                SimpleDateResult fraction = Expect(new CellData { Kind = kind, Raw = "2026-01-20T00:00:00.0000001" }, Options(), new DateTime(2026, 1, 20).AddTicks(1), null);
                Check(Decimal.Parse(fraction.Cell.Raw, CultureInfo.InvariantCulture) > 46042m, "ISO tick fraction is not removed");
                SimpleDateResult epochFraction = Expect(new CellData { Kind = kind, Raw = "1904-01-01T00:00:00.0000001", Date1904 = true }, Options(), new DateTime(1904, 1, 1).AddTicks(1), "0.0000000000011574074074074074");
                Check(epochFraction.Cell.Raw.IndexOf('E') < 0 && epochFraction.Cell.Raw.IndexOf('e') < 0, "native 1904 epoch fraction uses a plain exact decimal lexical value");
                foreach (string raw in new[] { "2026-01-20T12:00:00Z", "2026-01-20T12:00:00+08:00", "2026-01-20T12:00:00-05:00", "2026-01-20Z", "2026-01-20T24:00", "2026-01-20T12:60", "2026-01-20T12:00:60", "2026-01-20T00:00:00.", "2026-01-20T00:00:00.12345678", "2026-01-20 12:00", "2026-01-20t12:00" }) Reject(new CellData { Kind = kind, Raw = raw }, Options());
            }
            Reject(new CellData { Kind = "Date", Raw = "26.1.20" }, Options());
        }

        private static void CultureIndependence()
        {
            CultureInfo original = Thread.CurrentThread.CurrentCulture, originalUI = Thread.CurrentThread.CurrentUICulture;
            try
            {
                foreach (string name in new[] { "en-US", "zh-CN", "fr-FR", "de-DE", "ar-SA", "th-TH" })
                {
                    Thread.CurrentThread.CurrentCulture = new CultureInfo(name); Thread.CurrentThread.CurrentUICulture = new CultureInfo(name);
                    Expect(Text("26.1.20"), Options(), new DateTime(2026, 1, 20), "46042");
                    Expect(Text("1.20"), Options(), new DateTime(2026, 1, 20), "46042");
                    Expect(Number("46042.5", "yyyy-mm-dd"), Options(), new DateTime(2026, 1, 20, 12, 0, 0), "46042.5");
                    Reject(Text("20/01/2026"), Options()); Reject(Number("1,20", "General"), Options());
                }
            }
            finally { Thread.CurrentThread.CurrentCulture = original; Thread.CurrentThread.CurrentUICulture = originalUI; }
        }

        private static SimpleDateResult Expect(CellData source, SimpleDateOptions options, DateTime date, string raw)
        {
            CellData before = Clone(source); SimpleDateResult result = SimpleDateConverter.Convert(source, options);
            Check(result.Success && !result.IsBlank && !result.RequiresConfirmation && result.Error.Length == 0, "conversion must succeed: " + source.Raw + " / " + result.Error);
            Check(result.Value == date && result.Value.Kind == DateTimeKind.Unspecified, "explicit calendar date/time: " + source.Raw);
            Check(result.Cell.Kind == "Number" && result.Cell.Format == "yyyy-mm-dd" && result.Cell.Date1904 == source.Date1904, "native output and original epoch: " + source.Raw);
            Check(!result.Cell.Formula && !result.Cell.HasCachedValue, "date output is an explicit value");
            if (raw != null) Check(result.Cell.Raw == raw, "independent native serial expected " + raw + ", got " + result.Cell.Raw);
            Check(Same(source, before) && !Object.ReferenceEquals(source, result.Cell), "conversion never mutates input");
            return result;
        }

        private static SimpleDateResult Reject(CellData source, SimpleDateOptions options)
        {
            CellData before = Clone(source); SimpleDateResult result = SimpleDateConverter.Convert(source, options);
            Check(!result.Success && !result.IsBlank && result.Error.Length > 0, "unsafe/invalid input must fail: " + source.Kind + " / " + source.Raw + " / " + source.Format);
            Check(result.Value == default(DateTime), "a rejected value must not expose a converted date");
            Check(Same(source, before) && Same(result.Cell, before), "rejected native value and risk flags preserved");
            return result;
        }

        private static CellData Clone(CellData c)
        {
            return new CellData { Kind = c.Kind, Raw = c.Raw, Format = c.Format, Formula = c.Formula, HasCachedValue = c.HasCachedValue, Date1904 = c.Date1904, Warning = c.Warning };
        }

        private static bool Same(CellData a, CellData b)
        {
            return a.Kind == b.Kind && a.Raw == b.Raw && a.Format == b.Format && a.Formula == b.Formula && a.HasCachedValue == b.HasCachedValue && a.Date1904 == b.Date1904 && a.Warning == b.Warning;
        }

        private static void Check(bool condition, string message)
        {
            checks++; if (!condition) throw new InvalidOperationException("SimpleDateConversionTests: " + message);
        }
    }
}

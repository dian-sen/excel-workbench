using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    public sealed partial class WorkbookIO
    {
        private sealed class DataCellChange
        {
            internal CellData Value;
            internal bool ReplaceValue, Filled;
        }
        private sealed class DataRowChanges
        {
            internal readonly SortedDictionary<int, DataCellChange> Cells = new SortedDictionary<int, DataCellChange>();
            internal bool Blank;
        }
        public SimpleDataEditPlan PreviewSimpleDataEdit(SimpleDataEditRequest request, IProgress<WorkProgress> progress, CancellationToken token)
        {
            SimpleDataEditRequest copy = CopyDataRequest(request); token.ThrowIfCancellationRequested();
            BookKind kind = CheckSource(copy.Sheet.FilePath, DefaultExpandedBytes, token);
            SimpleDataEditPlan plan;
            if (kind == BookKind.Biff) plan = PreviewDataXls(copy, progress, token);
            else using (OoxmlHeaderSession session = OpenOoxmlHeaderSession(copy.Sheet, token))
            {
                AssertDataOoxmlSafety(session, copy, token);
                using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
                    plan = ScanDataRows(book.Rows(book.Find(copy.Sheet.SheetName), Int32.MaxValue, token), copy, session.Sha256, progress, token);
                plan.ConfirmedIdentity = session.Identity;
            }
            plan.ConfirmedRequest = CopyDataRequest(copy); plan.ConfirmedSha256 = plan.SourceSha256;
            return plan;
        }
        public SimpleDataEditOutcome EditSimpleData(SimpleDataEditPlan confirmedPlan, IProgress<WorkProgress> progress, CancellationToken token)
        {
            if (confirmedPlan == null || confirmedPlan.ConfirmedRequest == null || String.IsNullOrEmpty(confirmedPlan.ConfirmedSha256) || String.IsNullOrEmpty(confirmedPlan.ConfirmedIdentity))
                throw new ArgumentException("请先预览并确认数据整理，不能直接构造执行计划。");
            SimpleDataEditRequest request = CopyDataRequest(confirmedPlan.ConfirmedRequest); token.ThrowIfCancellationRequested();
            if (!String.Equals(confirmedPlan.ConfirmedIdentity, SimplePathSafety.Key(request.Sheet.FilePath), StringComparison.Ordinal))
                throw new IOException("源文件在预览后被替换，请重新预览。");
            BookKind kind = CheckSource(request.Sheet.FilePath, DefaultExpandedBytes, token);
            return kind == BookKind.Biff ? EditDataXls(request, confirmedPlan.ConfirmedSha256, confirmedPlan.ConfirmedIdentity, progress, token) :
                EditDataOoxml(request, confirmedPlan.ConfirmedSha256, confirmedPlan.ConfirmedIdentity, progress, token);
        }
        private static SimpleDataEditRequest CopyDataRequest(SimpleDataEditRequest source)
        {
            if (source == null) throw new ArgumentNullException("request");
            SimpleSheet sheet = CopyHeaderSelection(source.Sheet);
            if (source.Mode != SimpleDataEditMode.FillBlanks && source.Mode != SimpleDataEditMode.ConvertDates) throw new ArgumentException("数据整理模式无效。");
            if (source.ColumnA < 0 || source.ColumnA >= sheet.Headers.Count || (source.Mode == SimpleDataEditMode.FillBlanks && (source.ColumnB < 0 || source.ColumnB >= sheet.Headers.Count || source.ColumnA == source.ColumnB)))
                throw new ArgumentException("请选择表头范围内的有效列；补齐需要两个不同的列。");
            if (source.MaxRows < 1 || source.MaxRows > 100000) throw new ArgumentException("MaxRows必须在1至100000之间。");
            SimpleDateOptions dates = source.Dates ?? new SimpleDateOptions();
            return new SimpleDataEditRequest { Sheet = sheet, Mode = source.Mode, ColumnA = source.ColumnA, ColumnB = source.ColumnB,
                AllowPartial = source.AllowPartial, MaxRows = source.MaxRows, Dates = new SimpleDateOptions { DefaultYear = dates.DefaultYear,
                    MinimumYear = dates.MinimumYear, MaximumYear = dates.MaximumYear, TwoDigitYearBase = dates.TwoDigitYearBase, SevenDigitLayout = dates.SevenDigitLayout } };
        }
        private static SimpleDataEditPlan ScanDataRows(IEnumerable<RawRow> rows, SimpleDataEditRequest request, string sha, IProgress<WorkProgress> progress, CancellationToken token)
        {
            SimpleDataEditPlan plan = new SimpleDataEditPlan { FilePath = request.Sheet.FilePath, SheetName = request.Sheet.SheetName, Mode = request.Mode, SourceSha256 = sha };
            bool headerSeen = false;
            foreach (RawRow row in rows)
            {
                token.ThrowIfCancellationRequested();
                if (row.Number == request.Sheet.HeaderRow) { DataCheckHeader(row, request.Sheet); headerSeen = true; }
                if (row.Number <= request.Sheet.HeaderRow) continue;
                if (row.Number - request.Sheet.HeaderRow > request.MaxRows) throw new InvalidDataException("物理数据行范围超过本次MaxRows限制；未写回源文件。");
                plan.Rows++;
                DataRowChanges edits = GetDataRowChanges(row, request, plan);
                if (edits.Blank) plan.BlankRows++;
                if (edits.Cells.Count == 0) plan.UnchangedRows++;
                if (progress != null && (plan.Rows % 1000 == 0)) progress.Report(new WorkProgress { Stage = "预览数据整理", Processed = plan.Rows, Total = 0, Issues = (int)Math.Min(Int32.MaxValue, plan.IssueCells) });
            }
            if (!headerSeen) DataCheckHeader(new RawRow(), request.Sheet);
            plan.CanApply = plan.IssueCells == 0 || request.AllowPartial;
            plan.Summary = "检查 " + plan.Rows.ToString(CultureInfo.InvariantCulture) + " 行；修改 " + plan.ChangedCells.ToString(CultureInfo.InvariantCulture) + " 个单元格（补齐 " + plan.FilledCells.ToString(CultureInfo.InvariantCulture) + "，格式 " + plan.FormattedCells.ToString(CultureInfo.InvariantCulture) + "）；未处理问题 " + plan.IssueCells.ToString(CultureInfo.InvariantCulture) + " 个。";
            if (plan.IssueCells != 0) DataWarning(plan, request.AllowPartial ? "仅处理确定项：所列问题单元格保持原样，请核对未处理数量。" : "存在不安全或不能确定的非空单元格，严格模式不允许写回；请修正或明确选择仅处理确定项。");
            DataWarning(plan, "只调整选中列的显示格式和有限列宽；字体、缩放、查看器差异仍可能影响完整显示。已有公式缓存不会重新计算。");
            return plan;
        }
        private static void DataCheckHeader(RawRow row, SimpleSheet sheet)
        {
            int width = 0;
            foreach (KeyValuePair<int, CellData> item in row.Cells) if (item.Value.Formula || !String.IsNullOrEmpty(item.Value.Raw)) width = Math.Max(width, item.Key + 1);
            // Inspection may append physically empty headers for later data columns. Verify every
            // physical header cell by position, rather than comparing the old raw-text width.
            if (width > sheet.Headers.Count) throw new IOException("源表头自导入后发生变化，请重新导入。");
            for (int column = 0; column < sheet.Headers.Count; column++) { CellData cell; row.Cells.TryGetValue(column, out cell);
                if (!String.Equals(cell == null ? "" : cell.Raw ?? "", sheet.Headers[column] ?? "", StringComparison.Ordinal)) throw new IOException("源表头自导入后发生变化，请重新导入。"); }
        }
        private static DataRowChanges GetDataRowChanges(RawRow row, SimpleDataEditRequest request, SimpleDataEditPlan plan)
        {
            DataRowChanges result = new DataRowChanges();
            if (row.Number <= request.Sheet.HeaderRow) return result;
            CellData a, b; row.Cells.TryGetValue(request.ColumnA, out a); row.Cells.TryGetValue(request.ColumnB, out b);
            if (request.Mode == SimpleDataEditMode.ConvertDates)
            {
                if (SimpleBlank.IsBlank(a)) { result.Blank = true; return result; }
                string issue = DataUnsafeCell(a, true);
                if (issue.Length != 0) { DataIssue(plan, row.Number, request.ColumnA, a, issue); return result; }
                SimpleDateResult converted = SimpleDateConverter.Convert(a, request.Dates);
                if (!converted.Success || converted.RequiresConfirmation || converted.Cell == null)
                { DataIssue(plan, row.Number, request.ColumnA, a, String.IsNullOrEmpty(converted.Error) ? "日期存在歧义，需要先明确解释规则。" : converted.Error); return result; }
                CellData output = DataNativeValue(converted.Cell, a.Date1904); output.Format = "yyyy-mm-dd";
                DataAddChange(result, plan, row.Number, request.ColumnA, a, output, false, "日期转换");
                if (!String.IsNullOrEmpty(converted.Warning)) DataWarning(plan, converted.Warning);
                return result;
            }
            bool blankA = SimpleBlank.IsBlank(a), blankB = SimpleBlank.IsBlank(b);
            result.Blank = blankA && blankB; if (result.Blank) return result;
            string issueA = blankA ? "" : DataUnsafeCell(a, false), issueB = blankB ? "" : DataUnsafeCell(b, false);
            if (issueA.Length != 0) DataIssue(plan, row.Number, request.ColumnA, a, issueA);
            if (issueB.Length != 0) DataIssue(plan, row.Number, request.ColumnB, b, issueB);
            if (blankA != blankB)
            {
                CellData donor = blankA ? b : a; string issue = blankA ? issueB : issueA;
                if (issue.Length == 0)
                {
                    CellData output = DataDisplayValue(donor);
                    DataAddChange(result, plan, row.Number, blankA ? request.ColumnA : request.ColumnB, blankA ? a : b, output, true, "补齐空白");
                }
            }
            if (!blankA && issueA.Length == 0) DataAddChange(result, plan, row.Number, request.ColumnA, a, DataDisplayValue(a), false, "显示格式");
            if (!blankB && issueB.Length == 0) DataAddChange(result, plan, row.Number, request.ColumnB, b, DataDisplayValue(b), false, "显示格式");
            return result;
        }
        private static string DataUnsafeCell(CellData cell, bool dates)
        {
            if (cell == null) return "";
            if (cell.Formula) return "公式不能自动复制、改写或转换；请先明确处理公式。";
            if (cell.Kind == "Error") return "错误单元格保持原样。";
            if (!String.IsNullOrEmpty(cell.Warning)) return cell.Warning;
            if (cell.Kind == "Number")
            {
                decimal number;
                if (!Normalizer.TryDecimal(cell.Raw, out number)) return "数值超出可安全整理范围，不能恢复已经丢失的数字。";
                if (number <= -1000000000000000m || number >= 1000000000000000m) return "数值达到16位整数精度风险；不能根据显示格式恢复原始编号。";
                decimal abs = Math.Abs(number);
                if (abs >= 1000000000000000m) return "数值达到16位整数精度风险；不能根据显示格式恢复原始编号。";
                string digits = abs.ToString("0.############################", CultureInfo.InvariantCulture).Replace(".", "").TrimStart('0').TrimEnd('0');
                if (digits.Length > 15) return "数值超过15位有效数字，不能安全自动复制或改格式。";
                if (number != 0 && abs < 0.0000000000000000000000000001m) return "数值过小，无法用普通非科学格式完整呈现。";
                if (!dates && DateFormatHasCalendar(cell.Format))
                {
                    decimal day = Decimal.Floor(number);
                    if (number < (cell.Date1904 ? 0m : 1m) || (!cell.Date1904 && day == 60m)) return "原生日期序号为负值、零或虚构的1900-02-29，保持原样。";
                    DateTime native;
                    try { native = (cell.Date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31)).AddDays((double)(!cell.Date1904 && number >= 61m ? number - 1m : number)); }
                    catch (ArgumentOutOfRangeException) { return "日期格式数值超出原生日期范围，不能隐式当编码日期复制。"; }
                    if (!DataFillDateYearAllowed(native)) return "日期格式数值对应年份超出1900至当前年份后五年的安全范围，请先用日期转换工具预览。";
                }
            }
            if (!dates && cell.Kind == "Date")
            {
                DateTime native;
                if (!DataPlainIsoDate(cell.Raw, out native)) return "原生ISO日期词法或时区不能可靠显示；不自动改日或复制，请先明确转换。";
                if (native < (cell.Date1904 ? new DateTime(1904, 1, 1) : new DateTime(1900, 1, 1))) return "原生ISO日期早于本书可可靠显示的日期范围，保持原样。";
                if (!DataFillDateYearAllowed(native)) return "原生ISO日期年份超出1900至当前年份后五年的安全范围，请先用日期转换工具预览。";
            }
            if (cell.Kind != "Text" && cell.Kind != "Number" && cell.Kind != "Date" && cell.Kind != "Boolean") return "不支持的非空单元格类型。";
            return "";
        }
        private static CellData DataDisplayValue(CellData cell)
        {
            // Filling keeps native ISO dates exactly as stored; only explicit date conversion creates serial numbers.
            CellData output = new CellData { Kind = cell.Kind, Raw = cell.Raw, Format = cell.Format, Date1904 = cell.Date1904 };
            if (output.Kind == "Date") output.Format = "yyyy-mm-dd";
            else if (output.Kind == "Text") output.Format = "@";
            else if (output.Kind == "Number" && !DateFormatHasCalendar(output.Format)) output.Format = "0.############################";
            else if (output.Kind == "Boolean") output.Format = "General";
            return output;
        }
        private static bool DataPlainIsoDate(string text, out DateTime value)
        {
            return DateTime.TryParseExact(text, new string[] { "yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out value);
        }
        private static bool DataFillDateYearAllowed(DateTime value)
        {
            int maximumYear = Math.Min(9999, DateTime.Today.Year + 5);
            return value.Year >= 1900 && value.Year <= maximumYear;
        }
        private static CellData DataNativeValue(CellData cell, bool date1904)
        {
            CellData output = new CellData { Kind = cell.Kind, Raw = cell.Raw, Format = cell.Format, Date1904 = date1904 };
            if (cell.Kind == "Date")
            {
                DateTime value;
                if (!DataPlainIsoDate(cell.Raw, out value)) throw new InvalidDataException("转换结果的ISO日期不明确，不能生成原生序号。");
                decimal serial = (value.Ticks - (date1904 ? new DateTime(1904, 1, 1).Ticks : new DateTime(1899, 12, 31).Ticks)) / (decimal)TimeSpan.TicksPerDay;
                if (!date1904 && value >= new DateTime(1900, 3, 1)) serial++;
                output.Kind = "Number"; output.Raw = serial.ToString("G29", CultureInfo.InvariantCulture); output.Format = "yyyy-mm-dd";
            }
            CheckText(output.Raw); return output;
        }
        private static void DataAddChange(DataRowChanges result, SimpleDataEditPlan plan, int row, int column, CellData before, CellData output, bool filled, string action)
        {
            bool valueChanged = before == null || !String.Equals(before.Kind, output.Kind, StringComparison.Ordinal) || !String.Equals(before.Raw, output.Raw, StringComparison.Ordinal);
            bool formatChanged = before == null || !String.Equals(before.Format, output.Format, StringComparison.Ordinal);
            if (!valueChanged && !formatChanged) return;
            result.Cells[column] = new DataCellChange { Value = output, ReplaceValue = valueChanged, Filled = filled };
            if (plan == null) return;
            plan.ChangedCells++; if (filled) plan.FilledCells++; if (formatChanged) plan.FormattedCells++;
            if (plan.Preview.Count < 200) plan.Preview.Add(new SimpleDataEditPreviewRow { RowNumber = row, ColumnIndex = column, Before = before == null ? "" : before.Raw ?? "", After = output.Raw ?? "", Action = action });
        }
        private static void DataIssue(SimpleDataEditPlan plan, int row, int column, CellData before, string issue)
        {
            if (plan == null) return; plan.IssueCells++;
            if (plan.Preview.Count < 200) plan.Preview.Add(new SimpleDataEditPreviewRow { RowNumber = row, ColumnIndex = column, Before = before == null ? "" : before.Raw ?? "", After = before == null ? "" : before.Raw ?? "", Action = "保持原样", Problem = issue });
        }
        private static void DataWarning(SimpleDataEditPlan plan, string warning)
        { if (plan != null && plan.Warnings.Count < 20 && !plan.Warnings.Contains(warning)) plan.Warnings.Add(warning); }
        private static SimpleDataEditOutcome DataOutcome(SimpleDataEditPlan plan, string backup)
        {
            return new SimpleDataEditOutcome { FilePath = plan.FilePath, SheetName = plan.SheetName, Mode = plan.Mode, Rows = plan.Rows, ChangedCells = plan.ChangedCells,
                FilledCells = plan.FilledCells, FormattedCells = plan.FormattedCells, BlankRows = plan.BlankRows, UnchangedRows = plan.UnchangedRows, IssueCells = plan.IssueCells,
                CanApply = plan.CanApply, Summary = plan.Summary, SourceSha256 = plan.SourceSha256, Preview = new List<SimpleDataEditPreviewRow>(plan.Preview), Warnings = new List<string>(plan.Warnings), BackupPath = backup };
        }
        private sealed class DataOoxmlStyles
        {
            internal XmlDocument Document;
            internal string Path;
            internal bool Added;
            internal XmlElement Xfs, Formats;
            internal readonly List<XmlElement> OriginalStyles = new List<XmlElement>();
            internal readonly Dictionary<string, int> FormatsByCode = new Dictionary<string, int>(StringComparer.Ordinal);
            internal readonly Dictionary<string, int> Map = new Dictionary<string, int>(StringComparer.Ordinal);
            internal int NextFormat = 164;
            internal int Style(int original, string format)
            {
                if (original < 0 || original >= OriginalStyles.Count) throw new InvalidDataException("原单元格样式索引不存在。");
                string key = original.ToString(CultureInfo.InvariantCulture) + "|" + format; int existing;
                if (Map.TryGetValue(key, out existing)) return existing;
                int id;
                if (format == "@") id = 49; else if (format == "General") id = 0;
                else if (!FormatsByCode.TryGetValue(format, out id))
                {
                    if (NextFormat > 65535) throw new InvalidDataException("数字格式编号已达安全上限。"); id = NextFormat++;
                    XmlElement item = Document.CreateElement("numFmt", Xfs.NamespaceURI); item.SetAttribute("numFmtId", id.ToString(CultureInfo.InvariantCulture)); item.SetAttribute("formatCode", format);
                    Formats.AppendChild(item); Formats.SetAttribute("count", Formats.SelectNodes("*[local-name()='numFmt']").Count.ToString(CultureInfo.InvariantCulture)); FormatsByCode.Add(format, id);
                }
                if (Xfs.SelectNodes("*[local-name()='xf']").Count >= 65536) throw new InvalidDataException("单元格样式数已达65536上限。");
                XmlElement clone = (XmlElement)OriginalStyles[original].CloneNode(true); clone.SetAttribute("numFmtId", id.ToString(CultureInfo.InvariantCulture)); clone.SetAttribute("applyNumberFormat", "1");
                int index = Xfs.SelectNodes("*[local-name()='xf']").Count; Xfs.AppendChild(clone); Xfs.SetAttribute("count", (index + 1).ToString(CultureInfo.InvariantCulture)); Map.Add(key, index); return index;
            }
        }
        private static DataOoxmlStyles DataLoadStyles(OoxmlHeaderSession session, CancellationToken token)
        {
            DataOoxmlStyles styles = new DataOoxmlStyles();
            foreach (HeaderRelation relation in HeaderRelations(session, PartRelationships(session.WorkbookPath), session.WorkbookPath, token))
                if (relation.Type.EndsWith("/styles", StringComparison.Ordinal) && !relation.External) { if (styles.Path != null) throw new InvalidDataException("存在多个样式关系。"); styles.Path = relation.Target; }
            styles.Document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            if (styles.Path != null)
            {
                ZipArchiveEntry entry; if (!session.Entries.TryGetValue(styles.Path, out entry)) throw new InvalidDataException("样式部件关系缺失。");
                if (entry.Length > 16777216) throw new NotSupportedException("样式定义超过16 MiB，不能在有限内存内安全追加样式。");
                using (XmlReader reader = HeaderReader(entry, token)) styles.Document.Load(reader);
            }
            else
            {
                styles.Added = true; string folder = session.WorkbookPath.Substring(0, session.WorkbookPath.LastIndexOf('/') + 1);
                styles.Path = folder + "data-edit-styles.xml"; if (session.Entries.ContainsKey(styles.Path)) throw new NotSupportedException("备用样式部件路径已被占用。");
                styles.Document.LoadXml("<styleSheet xmlns='" + MainNs + "'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts><fills count='2'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill></fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/></cellXfs></styleSheet>");
            }
            XmlElement root = styles.Document.DocumentElement;
            if (root == null || root.LocalName != "styleSheet" || !SpreadsheetNamespace(root.NamespaceURI)) throw new InvalidDataException("样式表根元素无效。");
            styles.Formats = root.SelectSingleNode("*[local-name()='numFmts']") as XmlElement;
            if (styles.Formats == null) { styles.Formats = styles.Document.CreateElement("numFmts", root.NamespaceURI); styles.Formats.SetAttribute("count", "0"); root.PrependChild(styles.Formats); }
            foreach (XmlElement item in styles.Formats.SelectNodes("*[local-name()='numFmt']"))
            {
                int id = ParseInt(item.GetAttribute("numFmtId"), 0, 65535, "数字格式编号"); styles.NextFormat = Math.Max(styles.NextFormat, id + 1);
                string code = item.GetAttribute("formatCode"); if (!styles.FormatsByCode.ContainsKey(code)) styles.FormatsByCode.Add(code, id);
            }
            styles.Xfs = root.SelectSingleNode("*[local-name()='cellXfs']") as XmlElement;
            if (styles.Xfs == null) throw new NotSupportedException("样式表没有cellXfs，不能安全追加格式。");
            foreach (XmlElement item in styles.Xfs.SelectNodes("*[local-name()='xf']")) styles.OriginalStyles.Add(item);
            if (styles.OriginalStyles.Count == 0 || styles.OriginalStyles.Count >= 65536) throw new NotSupportedException("没有可追加的有效单元格样式。");
            return styles;
        }
        private static void AssertDataOoxmlSafety(OoxmlHeaderSession session, SimpleDataEditRequest request, CancellationToken token)
        {
            foreach (string part in new[] { session.WorkbookPath, session.SheetPath })
            using (XmlReader reader = HeaderReader(session.Entries[part], token))
            {
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested(); if (reader.NodeType != XmlNodeType.Element) continue;
                    string local = reader.LocalName;
                    if (local == "workbookProtection" || local == "fileSharing" || local == "sheetProtection" || local == "tableParts")
                        throw new NotSupportedException("工作簿受保护或所选工作表包含Excel表格，请先在Excel中整理后再写回。");
                    if (part == session.SheetPath && local == "mergeCell")
                    {
                        int c1, r1, c2, r2; HeaderRange(reader.GetAttribute("ref"), out c1, out r1, out c2, out r2);
                        if (r2 > request.Sheet.HeaderRow && ((request.ColumnA >= c1 && request.ColumnA <= c2) || (request.Mode == SimpleDataEditMode.FillBlanks && request.ColumnB >= c1 && request.ColumnB <= c2)))
                            throw new NotSupportedException("选中数据列包含合并单元格，无法安全逐行整理，请先取消相关合并。");
                    }
                }
            }
        }
        private SimpleDataEditOutcome EditDataOoxml(SimpleDataEditRequest request, string sha, string identity, IProgress<WorkProgress> progress, CancellationToken token)
        {
            string temporary = null;
            try
            {
                using (OoxmlHeaderSession session = OpenOoxmlHeaderSession(request.Sheet, token))
                {
                    if (!String.Equals(sha, session.Sha256, StringComparison.Ordinal) || !String.Equals(identity, session.Identity, StringComparison.Ordinal)) throw new IOException("源文件在确认后发生变化，请重新预览。");
                    AssertDataOoxmlSafety(session, request, token);
                    SimpleDataEditPlan plan;
                    using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
                        plan = ScanDataRows(book.Rows(book.Find(request.Sheet.SheetName), Int32.MaxValue, token), request, sha, progress, token);
                    if (!plan.CanApply) throw new InvalidDataException(plan.Summary + " 严格模式不允许写回。");
                    if (plan.ChangedCells == 0) return DataOutcome(plan, String.Empty);
                    DataOoxmlStyles styles = DataLoadStyles(session, token);
                    temporary = Path.Combine(Path.GetDirectoryName(session.Path), "." + Path.GetFileName(session.Path) + ".data-" + Guid.NewGuid().ToString("N") + Path.GetExtension(session.Path));
                    using (FileStream output = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 65536))
                    {
                        using (ZipArchive archive = new ZipArchive(output, ZipArchiveMode.Create, true))
                        {
                            // Write the sheet first because its selected cells determine the appended style set.
                            DataWriteZipPart(archive, session.SheetPath, delegate(Stream target) { DataRewriteSheet(session, target, request, styles, progress, token); });
                            foreach (ZipArchiveEntry entry in session.Archive.Entries)
                            {
                                token.ThrowIfCancellationRequested(); if (entry.FullName == session.SheetPath || entry.FullName == styles.Path) continue;
                                if (styles.Added && (entry.FullName == "[Content_Types].xml" || entry.FullName == PartRelationships(session.WorkbookPath)))
                                    DataWriteZipPart(archive, entry.FullName, delegate(Stream target) { DataWriteStyleRelationship(entry, target, styles, entry.FullName == "[Content_Types].xml", token); });
                                else { ZipArchiveEntry copied = archive.CreateEntry(entry.FullName, CompressionLevel.Fastest); copied.LastWriteTime = entry.LastWriteTime;
                                    using (Stream target = copied.Open()) using (Stream source = new CheckedStream(entry.Open(), entry.Length, token)) HeaderCopyStream(source, target, token); }
                            }
                            DataWriteZipPart(archive, styles.Path, delegate(Stream target) { using (XmlWriter writer = DataXmlWriter(target)) styles.Document.Save(writer); });
                        }
                        output.Flush(true);
                    }
                    DataValidateOoxml(temporary, session, request, styles, token);
                    token.ThrowIfCancellationRequested();
                    if (!String.Equals(identity, SimplePathSafety.Key(session.Path), StringComparison.Ordinal)) throw new IOException("源文件真实位置在处理期间变化。");
                    session.Source.Position = 0; if (!String.Equals(sha, HeaderStreamDigest(session.Source, token), StringComparison.Ordinal)) throw new IOException("源文件在处理期间发生变化。");
                    string backup = session.Path + ".data-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".bak";
                    File.Replace(temporary, session.Path, backup, false); temporary = null;
                    return DataOutcome(plan, backup);
                }
            }
            catch (Exception ex) { throw Explain(ex, request.Sheet.FilePath, true); }
            finally { if (temporary != null) TryDelete(temporary); }
        }
        private static XmlWriter DataXmlWriter(Stream output)
        { return XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, CheckCharacters = true, NewLineHandling = NewLineHandling.Entitize }); }
        private static void DataWriteZipPart(ZipArchive archive, string name, Action<Stream> write)
        { ZipArchiveEntry entry = archive.CreateEntry(name, CompressionLevel.Fastest); using (Stream output = entry.Open()) write(output); }
        private static void DataWriteStyleRelationship(ZipArchiveEntry original, Stream output, DataOoxmlStyles styles, bool contentTypes, CancellationToken token)
        {
            if (original.Length > 16777216) throw new NotSupportedException("包关系或内容类型部件超过安全大小。");
            XmlDocument doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (XmlReader reader = HeaderReader(original, token)) doc.Load(reader);
            XmlElement root = doc.DocumentElement;
            if (contentTypes)
            { XmlElement item = doc.CreateElement("Override", root.NamespaceURI); item.SetAttribute("PartName", "/" + styles.Path); item.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"); root.AppendChild(item); }
            else
            {
                HashSet<string> ids = new HashSet<string>(StringComparer.Ordinal); foreach (XmlNode node in root.ChildNodes) { XmlElement child = node as XmlElement; if (child != null) ids.Add(child.GetAttribute("Id")); }
                string id = "rDataStyles"; while (ids.Contains(id)) id += "X";
                XmlElement item = doc.CreateElement("Relationship", root.NamespaceURI); item.SetAttribute("Id", id); item.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"); item.SetAttribute("Target", Path.GetFileName(styles.Path)); root.AppendChild(item);
            }
            using (XmlWriter writer = DataXmlWriter(output)) doc.Save(writer);
        }
        private static Dictionary<int, double> DataColumnWidths(OoxmlHeaderSession session, SimpleDataEditRequest request, CancellationToken token)
        {
            Dictionary<int, double> widths = new Dictionary<int, double>(); widths.Add(request.ColumnA, request.Mode == SimpleDataEditMode.ConvertDates ? 16 : 20);
            if (request.Mode == SimpleDataEditMode.FillBlanks) widths.Add(request.ColumnB, 20);
            using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            foreach (RawRow row in book.Rows(book.Find(request.Sheet.SheetName), Int32.MaxValue, token))
            {
                if (row.Number <= request.Sheet.HeaderRow) continue;
                foreach (int column in new List<int>(widths.Keys))
                { CellData cell; if (!row.Cells.TryGetValue(column, out cell) || SimpleBlank.IsBlank(cell)) continue;
                    int length = 0, line = 0; foreach (char ch in cell.Raw ?? "") { if (ch == '\n' || ch == '\r') { length = Math.Max(length, line); line = 0; } else line += ch >= 0x3000 ? 2 : 1; }
                    widths[column] = Math.Min(60, Math.Max(widths[column], Math.Max(length, line) + 2)); }
            }
            return widths;
        }
        private static void DataRewriteSheet(OoxmlHeaderSession session, Stream output, SimpleDataEditRequest request, DataOoxmlStyles styles, IProgress<WorkProgress> progress, CancellationToken token)
        {
            Dictionary<int, double> widths = DataColumnWidths(session, request, token);
            using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            using (IEnumerator<RawRow> rows = book.Rows(book.Find(request.Sheet.SheetName), Int32.MaxValue, token).GetEnumerator())
            using (XmlReader reader = HeaderReader(session.Entries[session.SheetPath], token))
            using (XmlWriter writer = DataXmlWriter(output))
            {
                bool columns = false; long processed = 0; reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        if (reader.LocalName == "cols") { DataRewriteColumns(reader, writer, widths); columns = true; continue; }
                        if (reader.LocalName == "sheetData" && !columns) { DataWriteColumns(writer, reader.NamespaceURI, widths); columns = true; }
                        if (reader.LocalName == "row")
                        {
                            if (!rows.MoveNext()) throw new InvalidDataException("工作表XML与源数据行数不一致。");
                            RawRow row = rows.Current; DataRowChanges changes = GetDataRowChanges(row, request, null);
                            if (changes.Cells.Count == 0) writer.WriteNode(reader, true); else DataRewriteRow(reader, writer, row, changes, styles, token);
                            if (progress != null && ++processed % 1000 == 0) progress.Report(new WorkProgress { Stage = "写入临时副本", Processed = processed });
                            continue;
                        }
                    }
                    HeaderWriteToken(reader, writer); reader.Read();
                }
                if (rows.MoveNext()) throw new InvalidDataException("源文件存在未写入的数据行。");
            }
        }
        private static void DataWriteColumns(XmlWriter writer, string ns, Dictionary<int, double> widths)
        {
            writer.WriteStartElement("cols", ns);
            foreach (int index in DataSortedColumns(widths)) { writer.WriteStartElement("col", ns); writer.WriteAttributeString("min", (index + 1).ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("max", (index + 1).ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("width", widths[index].ToString("0.##", CultureInfo.InvariantCulture)); writer.WriteAttributeString("customWidth", "1"); writer.WriteEndElement(); }
            writer.WriteEndElement();
        }
        private static List<int> DataSortedColumns(Dictionary<int, double> widths)
        { List<int> columns = new List<int>(widths.Keys); columns.Sort(); return columns; }
        private static void DataRewriteColumns(XmlReader reader, XmlWriter writer, Dictionary<int, double> widths)
        {
            int depth = reader.Depth; string ns = reader.NamespaceURI; bool empty = reader.IsEmptyElement; HashSet<int> found = new HashSet<int>();
            HeaderWriteStart(reader, writer, null, null); reader.Read();
            if (!empty)
            {
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "col" && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        int min = ParseInt(reader.GetAttribute("min"), 1, ExcelColumns, "列范围"), max = ParseInt(reader.GetAttribute("max"), 1, ExcelColumns, "列范围");
                        if (max < min) throw new InvalidDataException("列范围无效。");
                        int cursor = min;
                        foreach (int column in DataSortedColumns(widths))
                        {
                            int number = column + 1; if (number < min || number > max) continue;
                            if (!found.Add(column)) throw new NotSupportedException("选中列存在重叠的列元数据，无法安全修改列宽。");
                            if (cursor < number) DataWriteColumnSegment(reader, writer, cursor, number - 1, null);
                            DataWriteColumnSegment(reader, writer, number, number, widths[column]); cursor = number + 1;
                        }
                        if (cursor <= max) DataWriteColumnSegment(reader, writer, cursor, max, null);
                        reader.Skip(); continue;
                    }
                    HeaderWriteToken(reader, writer); reader.Read();
                }
                if (!reader.EOF) reader.Read();
            }
            foreach (int column in DataSortedColumns(widths)) if (!found.Contains(column))
            { writer.WriteStartElement("col", ns); writer.WriteAttributeString("min", (column + 1).ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("max", (column + 1).ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("width", widths[column].ToString("0.##", CultureInfo.InvariantCulture)); writer.WriteAttributeString("customWidth", "1"); writer.WriteEndElement(); }
            writer.WriteEndElement();
        }
        private static void DataWriteColumnSegment(XmlReader reader, XmlWriter writer, int min, int max, double? width)
        {
            Dictionary<string, string> changes = new Dictionary<string, string>(StringComparer.Ordinal) { { "min", min.ToString(CultureInfo.InvariantCulture) }, { "max", max.ToString(CultureInfo.InvariantCulture) } };
            if (width.HasValue)
            {
                double oldWidth; if (!Double.TryParse(reader.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out oldWidth)) oldWidth = 8.43;
                changes.Add("width", Math.Max(width.Value, oldWidth).ToString("0.########", CultureInfo.InvariantCulture)); changes.Add("customWidth", "1");
            }
            DataWriteStart(reader, writer, changes); writer.WriteEndElement();
        }
        private static void DataWriteStart(XmlReader reader, XmlWriter writer, Dictionary<string, string> changes)
        {
            writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI); HashSet<string> done = new HashSet<string>(StringComparer.Ordinal);
            if (reader.MoveToFirstAttribute())
            {
                do { string value; if (reader.NamespaceURI.Length == 0 && changes.TryGetValue(reader.LocalName, out value)) { writer.WriteAttributeString(reader.LocalName, value); done.Add(reader.LocalName); }
                    else writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value); } while (reader.MoveToNextAttribute()); reader.MoveToElement();
            }
            foreach (KeyValuePair<string, string> item in changes) if (!done.Contains(item.Key)) writer.WriteAttributeString(item.Key, item.Value);
        }
        private static void DataRewriteRow(XmlReader reader, XmlWriter writer, RawRow row, DataRowChanges changes, DataOoxmlStyles styles, CancellationToken token)
        {
            int depth = reader.Depth, next = 0; string ns = reader.NamespaceURI; bool empty = reader.IsEmptyElement;
            HeaderWriteStart(reader, writer, null, null); reader.Read(); HashSet<int> written = new HashSet<int>();
            if (!empty)
            {
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c" && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        int column = next, cellRow; string reference = reader.GetAttribute("r"); if (reference != null) ParseReference(reference, out column, out cellRow); next = column + 1;
                        foreach (KeyValuePair<int, DataCellChange> pending in changes.Cells) if (pending.Key < column && !written.Contains(pending.Key))
                        { DataWriteNewCell(writer, ns, row.Number, pending.Key, pending.Value, styles); written.Add(pending.Key); }
                        DataCellChange change;
                        if (changes.Cells.TryGetValue(column, out change)) { DataRewriteCell(reader, writer, change, styles, token); written.Add(column); }
                        else writer.WriteNode(reader, true);
                        continue;
                    }
                    HeaderWriteToken(reader, writer); reader.Read();
                }
                if (!reader.EOF) reader.Read();
            }
            foreach (KeyValuePair<int, DataCellChange> pending in changes.Cells) if (!written.Contains(pending.Key)) DataWriteNewCell(writer, ns, row.Number, pending.Key, pending.Value, styles);
            writer.WriteEndElement();
        }
        private static void DataWriteNewCell(XmlWriter writer, string ns, int row, int column, DataCellChange change, DataOoxmlStyles styles)
        {
            writer.WriteStartElement("c", ns); writer.WriteAttributeString("r", ColumnName(column) + row.ToString(CultureInfo.InvariantCulture));
            writer.WriteAttributeString("s", styles.Style(0, change.Value.Format).ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("t", DataCellType(change.Value));
            DataWriteValue(writer, ns, change.Value); writer.WriteEndElement();
        }
        private static string DataCellType(CellData cell) { return cell.Kind == "Text" ? "inlineStr" : cell.Kind == "Boolean" ? "b" : cell.Kind == "Date" ? "d" : "n"; }
        private static void DataWriteValue(XmlWriter writer, string ns, CellData cell)
        {
            if (cell.Kind == "Text") { writer.WriteStartElement("is", ns); writer.WriteStartElement("t", ns); writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve"); writer.WriteString(EncodeExcelText(cell.Raw ?? "")); writer.WriteEndElement(); writer.WriteEndElement(); }
            else { writer.WriteStartElement("v", ns); writer.WriteString(cell.Kind == "Boolean" ? (cell.Raw == "TRUE" ? "1" : "0") : cell.Raw); writer.WriteEndElement(); }
        }
        private static void DataRewriteCell(XmlReader reader, XmlWriter writer, DataCellChange change, DataOoxmlStyles styles, CancellationToken token)
        {
            int originalStyle = ParseInt(reader.GetAttribute("s") ?? "0", 0, 65535, "样式索引"), depth = reader.Depth; bool empty = reader.IsEmptyElement; string ns = reader.NamespaceURI;
            Dictionary<string, string> attributes = new Dictionary<string, string>(StringComparer.Ordinal) { { "s", styles.Style(originalStyle, change.Value.Format).ToString(CultureInfo.InvariantCulture) } };
            if (change.ReplaceValue) attributes.Add("t", DataCellType(change.Value)); DataWriteStart(reader, writer, attributes); reader.Read();
            if (change.ReplaceValue) DataWriteValue(writer, ns, change.Value);
            if (!empty)
            {
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    token.ThrowIfCancellationRequested();
                    if (change.ReplaceValue && reader.NodeType == XmlNodeType.Element && SpreadsheetNamespace(reader.NamespaceURI) && (reader.LocalName == "v" || reader.LocalName == "is" || reader.LocalName == "f")) { reader.Skip(); continue; }
                    writer.WriteNode(reader, true);
                }
                if (!reader.EOF) reader.Read();
            }
            writer.WriteEndElement();
        }
        private static void DataValidateOoxml(string path, OoxmlHeaderSession session, SimpleDataEditRequest request, DataOoxmlStyles styles, CancellationToken token)
        {
            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (ZipArchive archive = new ZipArchive(stream, ZipArchiveMode.Read, false))
            {
                if (archive.Entries.Count != session.Entries.Count + (styles.Added ? 1 : 0)) throw new InvalidDataException("数据写回校验失败：部件数量变化。");
                HashSet<string> found = new HashSet<string>(StringComparer.Ordinal);
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    token.ThrowIfCancellationRequested(); if (!found.Add(entry.FullName)) throw new InvalidDataException("数据写回校验失败：重复部件。");
                    if (entry.FullName == session.SheetPath || entry.FullName == styles.Path) continue;
                    ZipArchiveEntry original; if (!session.Entries.TryGetValue(entry.FullName, out original)) throw new InvalidDataException("数据写回校验失败：出现未知部件。");
                    if (styles.Added && (entry.FullName == "[Content_Types].xml" || entry.FullName == PartRelationships(session.WorkbookPath))) { DataVerifyAppendedMetadata(original, entry, token); continue; }
                    using (Stream a = new CheckedStream(original.Open(), original.Length, token))
                    using (Stream b = new CheckedStream(entry.Open(), entry.Length, token))
                        if (!String.Equals(HeaderStreamDigest(a, token), HeaderStreamDigest(b, token), StringComparison.Ordinal)) throw new InvalidDataException("数据写回校验失败：无关部件被修改。");
                }
                DataVerifyStyles(session, archive.GetEntry(styles.Path), styles, token);
                string before = DataPreservedXmlSignature(session.Entries[session.SheetPath], session, request, false, token);
                string after = DataPreservedXmlSignature(archive.GetEntry(session.SheetPath), session, request, true, token);
                if (!String.Equals(before, after, StringComparison.Ordinal)) throw new InvalidDataException("数据写回校验失败：未修改区域的原始XML、公式或样式发生变化。");
            }
            using (XlsxBook source = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            using (XlsxBook edited = new XlsxBook(path, DefaultExpandedBytes + 33554432L, ExcelColumns, null, token))
            using (IEnumerator<RawRow> oldRows = source.Rows(source.Find(request.Sheet.SheetName), Int32.MaxValue, token).GetEnumerator())
            using (IEnumerator<RawRow> newRows = edited.Rows(edited.Find(request.Sheet.SheetName), Int32.MaxValue, token).GetEnumerator())
            {
                while (oldRows.MoveNext())
                {
                    token.ThrowIfCancellationRequested();
                    if (!newRows.MoveNext() || oldRows.Current.Number != newRows.Current.Number) throw new InvalidDataException("数据写回校验失败：物理行或空隙发生变化。");
                    RawRow before = oldRows.Current, after = newRows.Current; DataRowChanges changes = GetDataRowChanges(before, request, null);
                    int count = before.Cells.Count;
                    foreach (KeyValuePair<int, CellData> item in before.Cells)
                    {
                        DataCellChange change; CellData expected = changes.Cells.TryGetValue(item.Key, out change) ? change.Value : item.Value, actual;
                        if (!after.Cells.TryGetValue(item.Key, out actual) || !HeaderSameCell(expected, actual)) throw new InvalidDataException("数据写回校验失败：单元格原始值、类型、显示格式或公式缓存不符合确定计划。");
                    }
                    foreach (KeyValuePair<int, DataCellChange> item in changes.Cells) if (!before.Cells.ContainsKey(item.Key))
                    { count++; CellData actual; if (!after.Cells.TryGetValue(item.Key, out actual) || !HeaderSameCell(item.Value.Value, actual)) throw new InvalidDataException("数据写回校验失败：补齐的新单元格不符合计划。"); }
                    if (after.Cells.Count != count) throw new InvalidDataException("数据写回校验失败：出现额外单元格。");
                }
                if (newRows.MoveNext()) throw new InvalidDataException("数据写回校验失败：出现额外数据行。");
            }
        }
        private static XmlDocument DataReadSmallXml(ZipArchiveEntry entry, CancellationToken token)
        {
            if (entry == null || entry.Length > 33554432) throw new NotSupportedException("辅助XML部件缺失或超过32 MiB校验上限。");
            XmlDocument doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null }; using (XmlReader reader = HeaderReader(entry, token)) doc.Load(reader); return doc;
        }
        private static string DataNodeSignature(XmlNode node)
        {
            using (XmlNodeReader reader = new XmlNodeReader(node))
            using (HeaderDigestStream digest = new HeaderDigestStream(Stream.Null))
            using (BinaryWriter writer = new BinaryWriter(digest, Encoding.UTF8, true))
            { reader.Read(); HeaderCanonicalElement(reader, writer, null, CancellationToken.None); writer.Flush(); return digest.Finish(); }
        }
        private static void DataVerifyAppendedMetadata(ZipArchiveEntry before, ZipArchiveEntry after, CancellationToken token)
        {
            XmlDocument a = DataReadSmallXml(before, token), b = DataReadSmallXml(after, token);
            XmlNodeList oldElements = a.DocumentElement.SelectNodes("*"), newElements = b.DocumentElement.SelectNodes("*");
            if (newElements.Count != oldElements.Count + 1) throw new InvalidDataException("数据写回校验失败：辅助关系并非仅追加一项。");
            for (int i = 0; i < oldElements.Count; i++) if (DataNodeSignature(oldElements[i]) != DataNodeSignature(newElements[i])) throw new InvalidDataException("数据写回校验失败：原有关系或内容类型变化。");
        }
        private static void DataVerifyStyles(OoxmlHeaderSession session, ZipArchiveEntry actualPart, DataOoxmlStyles styles, CancellationToken token)
        {
            XmlDocument actual = DataReadSmallXml(actualPart, token);
            XmlDocument original = styles.Added ? null : DataReadSmallXml(session.Entries[styles.Path], token);
            if (original == null) return;
            foreach (XmlElement oldChild in original.DocumentElement.SelectNodes("*"))
            {
                XmlElement newChild = actual.DocumentElement.SelectSingleNode("*[local-name()='" + oldChild.LocalName + "']") as XmlElement;
                if (newChild == null) throw new InvalidDataException("数据写回校验失败：原有样式节点丢失。");
                if (oldChild.LocalName == "cellXfs" || oldChild.LocalName == "numFmts")
                {
                    XmlNodeList oldItems = oldChild.SelectNodes("*"), newItems = newChild.SelectNodes("*");
                    if (newItems.Count < oldItems.Count) throw new InvalidDataException("数据写回校验失败：原有样式数量减少。");
                    for (int i = 0; i < oldItems.Count; i++) if (DataNodeSignature(oldItems[i]) != DataNodeSignature(newItems[i])) throw new InvalidDataException("数据写回校验失败：原有样式被覆盖。");
                }
                else if (DataNodeSignature(oldChild) != DataNodeSignature(newChild)) throw new InvalidDataException("数据写回校验失败：原有字体、填充或边框发生变化。");
            }
            foreach (KeyValuePair<string, int> mapping in styles.Map)
            {
                int divider = mapping.Key.IndexOf('|'); int sourceIndex = Int32.Parse(mapping.Key.Substring(0, divider), CultureInfo.InvariantCulture);
                XmlElement newXf = actual.DocumentElement.SelectSingleNode("*[local-name()='cellXfs']/*[local-name()='xf'][" + (mapping.Value + 1).ToString(CultureInfo.InvariantCulture) + "]") as XmlElement;
                if (newXf == null) throw new InvalidDataException("数据写回校验失败：追加样式缺失。");
                XmlElement clone = (XmlElement)newXf.CloneNode(true); clone.SetAttribute("numFmtId", styles.OriginalStyles[sourceIndex].GetAttribute("numFmtId"));
                if (styles.OriginalStyles[sourceIndex].HasAttribute("applyNumberFormat")) clone.SetAttribute("applyNumberFormat", styles.OriginalStyles[sourceIndex].GetAttribute("applyNumberFormat")); else clone.RemoveAttribute("applyNumberFormat");
                if (DataNodeSignature(clone) != DataNodeSignature(styles.OriginalStyles[sourceIndex])) throw new InvalidDataException("数据写回校验失败：追加格式损坏原字体或其它样式。");
            }
        }
        private static List<string> DataXmlAttributes(XmlReader reader, bool omitFormat, bool omitTypeAndReference)
        {
            List<string> attributes = new List<string>();
            if (reader.MoveToFirstAttribute())
            {
                do
                {
                    if (reader.Prefix == "xmlns" || reader.Name == "xmlns") continue;
                    if (reader.NamespaceURI.Length == 0 && ((omitFormat && reader.LocalName == "s") || (omitTypeAndReference && (reader.LocalName == "r" || reader.LocalName == "t")))) continue;
                    attributes.Add(reader.NamespaceURI + "\0" + reader.LocalName + "\0" + reader.Value);
                } while (reader.MoveToNextAttribute()); reader.MoveToElement();
            }
            attributes.Sort(StringComparer.Ordinal); return attributes;
        }
        private static string DataPreservedXmlSignature(ZipArchiveEntry entry, OoxmlHeaderSession session, SimpleDataEditRequest request, bool edited, CancellationToken token)
        {
            using (XlsxBook source = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            using (IEnumerator<RawRow> rows = source.Rows(source.Find(request.Sheet.SheetName), Int32.MaxValue, token).GetEnumerator())
            using (XmlReader reader = HeaderReader(entry, token))
            using (HeaderDigestStream digest = new HeaderDigestStream(Stream.Null))
            using (BufferedStream buffer = new BufferedStream(digest, 65536))
            using (BinaryWriter signature = new BinaryWriter(buffer, Encoding.UTF8, true))
            {
                RawRow row = null; DataRowChanges changes = null; int nextColumn = 0; reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        if (reader.LocalName == "cols") { reader.Skip(); continue; }
                        if (reader.LocalName == "row")
                        {
                            if (!rows.MoveNext()) throw new InvalidDataException("XML校验出现额外行。"); row = rows.Current; changes = GetDataRowChanges(row, request, null); nextColumn = 0;
                        }
                        if (reader.LocalName == "c" && row != null)
                        {
                            int column = nextColumn, cellRow; string reference = reader.GetAttribute("r"); if (reference != null) ParseReference(reference, out column, out cellRow); nextColumn = column + 1;
                            DataCellChange change;
                            if (changes.Cells.TryGetValue(column, out change))
                            {
                                if (!row.Cells.ContainsKey(column)) { reader.Skip(); continue; }
                                signature.Write((byte)20); signature.Write(column); HeaderWriteSignatureAttributes(signature, DataXmlAttributes(reader, true, change.ReplaceValue));
                                if (change.ReplaceValue) { reader.Skip(); continue; }
                                using (XmlReader subtree = reader.ReadSubtree())
                                {
                                    subtree.Read(); while (subtree.Read())
                                    {
                                        if (subtree.NodeType == XmlNodeType.Element) { HeaderCanonicalElement(subtree, signature, null, token); }
                                        else if (subtree.NodeType == XmlNodeType.Text || subtree.NodeType == XmlNodeType.CDATA) { signature.Write((byte)22); signature.Write(subtree.Value); }
                                    }
                                }
                                reader.Read(); continue;
                            }
                            signature.Write((byte)21); HeaderCanonicalElement(reader, signature, null, token); reader.Read(); continue;
                        }
                    }
                    if (reader.NodeType == XmlNodeType.Element)
                    { signature.Write((byte)30); signature.Write(reader.NamespaceURI); signature.Write(reader.LocalName); HeaderWriteSignatureAttributes(signature, DataXmlAttributes(reader, false, false)); if (reader.IsEmptyElement) signature.Write((byte)31); }
                    else if (reader.NodeType == XmlNodeType.EndElement) signature.Write((byte)31);
                    else if (reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.CDATA) { signature.Write((byte)32); signature.Write(reader.Value); }
                    else if (reader.NodeType == XmlNodeType.Comment) { signature.Write((byte)33); signature.Write(reader.Value); }
                    reader.Read();
                }
                if (rows.MoveNext()) throw new InvalidDataException("XML校验数据行缺失。"); signature.Flush(); buffer.Flush(); return digest.Finish();
            }
        }
    }
}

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
        private sealed class OoxmlHeaderSession : IDisposable
        {
            internal FileStream Source;
            internal ZipArchive Archive;
            internal readonly Dictionary<string, ZipArchiveEntry> Entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.Ordinal);
            internal readonly HashSet<string> SheetPaths = new HashSet<string>(StringComparer.Ordinal);
            internal string Path, SheetPath, WorkbookPath, CalcChainPath, Identity, Sha256;
            internal bool TailWorkbookChanged, TailCalcChainChanged;
            internal TailHeaderState Tail;
            internal long Length;
            internal DateTime Modified;
            internal int LastRow, LastStoredColumn, Width;
            internal long DeletedValueRows, ShiftedRows;
            internal bool HeaderRowStored;
            public void Dispose() { try { if (Archive != null) Archive.Dispose(); } finally { if (Source != null) Source.Dispose(); } }
        }

        private SimpleHeaderEditPlan PreviewSimpleOoxmlHeaderEdit(SimpleSheet selected, IList<string> headers, bool insert, bool delete, CancellationToken token)
        {
            using (OoxmlHeaderSession session = OpenOoxmlHeaderSession(selected, token))
                return MakeOoxmlHeaderPlan(session, selected, headers, insert, delete, token);
        }

        private SimpleHeaderEditOutcome EditSimpleOoxmlHeaders(SimpleSheet selected, IList<string> headers, bool insert, bool delete, string expectedSha256, string expectedIdentity, CancellationToken token)
        {
            string temporary = null;
            try
            {
                using (OoxmlHeaderSession session = OpenOoxmlHeaderSession(selected, token))
                {
                    if (!String.Equals(expectedSha256, session.Sha256, StringComparison.Ordinal) || !String.Equals(expectedIdentity, session.Identity, StringComparison.Ordinal))
                        throw new IOException("源文件在确认操作后发生了变化，请重新检查表头和删除范围。");
                    SimpleHeaderEditPlan plan = MakeOoxmlHeaderPlan(session, selected, headers, insert, delete, token);
                    if (!insert && plan.DeletedColumns == 0 && HeaderNamesEqual(plan.Headers, selected.Headers) &&
                        !session.TailWorkbookChanged && !session.TailCalcChainChanged && (session.Tail == null || !session.Tail.SheetChanged))
                        return HeaderEditOutcome(plan, String.Empty);
                    temporary = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(session.Path), "." + System.IO.Path.GetFileName(session.Path) + ".header-" + Guid.NewGuid().ToString("N") + System.IO.Path.GetExtension(session.Path));
                    Dictionary<string, string> expectedParts = new Dictionary<string, string>(StringComparer.Ordinal);
                    using (FileStream output = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 65536))
                    {
                        using (ZipArchive archive = new ZipArchive(output, ZipArchiveMode.Create, true))
                        {
                            foreach (ZipArchiveEntry original in session.Archive.Entries)
                            {
                                token.ThrowIfCancellationRequested();
                                ZipArchiveEntry entry = archive.CreateEntry(original.FullName, CompressionLevel.Fastest);
                                entry.LastWriteTime = original.LastWriteTime;
                                using (Stream destination = entry.Open())
                                using (HeaderDigestStream digest = new HeaderDigestStream(destination))
                                {
                                    if (original.FullName == session.SheetPath)
                                        RewriteHeaderSheet(original, digest, selected, plan, insert, session, token);
                                    else if (session.TailWorkbookChanged && original.FullName == session.WorkbookPath)
                                        RewriteTailWorkbook(original, digest, selected, plan, insert, session, token);
                                    else if (session.TailCalcChainChanged && original.FullName == session.CalcChainPath)
                                        RewriteTailCalculationChain(original, digest, selected, plan, session, token);
                                    else using (Stream input = new CheckedStream(original.Open(), original.Length, token)) HeaderCopyStream(input, digest, token);
                                    expectedParts.Add(original.FullName, digest.Finish());
                                }
                            }
                        }
                        output.Flush(true);
                    }
                    ValidateEditedOoxml(temporary, session, selected, plan, insert, expectedParts, token);
                    token.ThrowIfCancellationRequested();
                    if (!String.Equals(session.Identity, SimplePathSafety.Key(session.Path), StringComparison.Ordinal))
                        throw new IOException("源文件的真实位置已发生变化，请重新选择文件。");
                    session.Source.Position = 0;
                    if (!String.Equals(session.Sha256, HeaderStreamDigest(session.Source, token), StringComparison.Ordinal))
                        throw new IOException("源文件在处理期间发生变化，请重新检查。");
                    // File.Replace is the only publication path. There is deliberately no delete/copy fallback.
                    string backup = session.Path + ".header-backup-" + DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".bak";
                    File.Replace(temporary, session.Path, backup, false); temporary = null;
                    // Cancellation after this atomic commit must not be reported as an unsaved cancellation.
                    return HeaderEditOutcome(plan, backup);
                }
            }
            catch (Exception ex) { throw Explain(ex, selected == null ? "" : selected.FilePath, true); }
            finally { if (temporary != null) TryDelete(temporary); }
        }

        private OoxmlHeaderSession OpenOoxmlHeaderSession(SimpleSheet selected, CancellationToken token)
        {
            OoxmlHeaderSession session = new OoxmlHeaderSession();
            try
            {
                token.ThrowIfCancellationRequested(); session.Path = System.IO.Path.GetFullPath(selected.FilePath);
                session.Source = new FileStream(session.Path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete, 65536);
                session.Length = session.Source.Length;
                if (session.Length > DefaultExpandedBytes) throw new InvalidDataException("输入文件超过1 GiB安全限制。");
                if ((File.GetAttributes(session.Path) & FileAttributes.ReadOnly) != 0) throw new UnauthorizedAccessException("源文件为只读，请先取消只读属性。");
                session.Modified = File.GetLastWriteTimeUtc(session.Path); session.Identity = SimplePathSafety.Key(session.Path);
                session.Sha256 = HeaderStreamDigest(session.Source, token); session.Source.Position = 0;
                session.Archive = new ZipArchive(session.Source, ZipArchiveMode.Read, true);
                long total = 0;
                if (session.Archive.Entries.Count > 100000) throw new InvalidDataException("ZIP部件数超过100000安全限制。");
                foreach (ZipArchiveEntry entry in session.Archive.Entries)
                {
                    token.ThrowIfCancellationRequested(); string name = SafePartName(entry.FullName);
                    if (session.Entries.ContainsKey(name)) throw new InvalidDataException("ZIP包含重复部件名称。");
                    if (entry.Length < 0 || total > DefaultExpandedBytes - entry.Length) throw new InvalidDataException("工作簿展开大小超过1 GiB安全限制。");
                    total += entry.Length; session.Entries.Add(name, entry);
                    if (name.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)) throw new NotSupportedException("工作簿包含数字签名，修改会破坏签名，请先在Excel中处理。");
                }
                using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
                {
                    SheetPart sheet = book.Find(selected.SheetName);
                    if (sheet == null) throw new InvalidDataException("找不到所选工作表：" + selected.SheetName);
                    session.SheetPath = sheet.Path; foreach (SheetPart part in book.Sheets) session.SheetPaths.Add(part.Path);
                }
                foreach (HeaderRelation relation in HeaderRelations(session, "_rels/.rels", "", token))
                    if (relation.Type.EndsWith("/officeDocument", StringComparison.Ordinal) && !relation.External) session.WorkbookPath = relation.Target;
                if (String.IsNullOrEmpty(session.WorkbookPath)) throw new InvalidDataException("工作簿主部件关系缺失。");
                string workbookRelationships = HeaderRelationshipsPath(session.WorkbookPath);
                foreach (HeaderRelation relation in HeaderRelations(session, workbookRelationships, session.WorkbookPath, token))
                    if (!relation.External && relation.Type.EndsWith("/calcChain", StringComparison.Ordinal)) session.CalcChainPath = relation.Target;
                return session;
            }
            catch { session.Dispose(); throw; }
        }

        private SimpleHeaderEditPlan MakeOoxmlHeaderPlan(OoxmlHeaderSession session, SimpleSheet selected, IList<string> requested, bool insert, bool delete, CancellationToken token)
        {
            List<string> names = CopyHeaderNames(requested); List<string> actual = new List<string>();
            int keep = names.Count;
            if (delete)
            {
                while (keep > 0 && HeaderNormalizer.Normalize(names[keep - 1]).Length == 0) keep--;
                if (keep == 0) throw new ArgumentException("所有表头均为空，无法确定保留范围，请先填写需要保留的列名。");
            }
            session.Width = names.Count; session.LastRow = 0; session.LastStoredColumn = names.Count; session.DeletedValueRows = 0; session.ShiftedRows = 0; session.HeaderRowStored = false;
            using (XlsxBook book = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            {
                SheetPart sheet = book.Find(selected.SheetName);
                foreach (RawRow row in book.Rows(sheet, Int32.MaxValue, token))
                {
                    token.ThrowIfCancellationRequested(); session.LastRow = row.Number;
                    if (row.Number >= selected.HeaderRow) session.ShiftedRows++;
                    session.LastStoredColumn = Math.Max(session.LastStoredColumn, row.Width);
                    bool deletedValue = false;
                    foreach (KeyValuePair<int, CellData> item in row.Cells)
                    {
                        if (!HeaderCellHasValue(item.Value)) continue;
                        session.Width = Math.Max(session.Width, item.Key + 1);
                        if (delete && item.Key >= keep) deletedValue = true;
                    }
                    if (deletedValue) session.DeletedValueRows++;
                    if (row.Number != selected.HeaderRow) continue;
                    session.HeaderRowStored = true;
                    int headerWidth = 0;
                    foreach (KeyValuePair<int, CellData> item in row.Cells)
                        if (item.Value.Formula || !String.IsNullOrEmpty(item.Value.Raw)) headerWidth = Math.Max(headerWidth, item.Key + 1);
                    if (headerWidth > 256) throw new InvalidDataException("简版表头最多256列。");
                    for (int column = 0; column < headerWidth; column++)
                    {
                        CellData cell; row.Cells.TryGetValue(column, out cell); actual.Add(cell == null ? "" : cell.Raw ?? "");
                        if (cell != null && cell.Formula && !insert) throw new NotSupportedException("所选表头含公式，不能将公式直接覆盖为列名，请先在Excel中处理。");
                    }
                }
            }
            // Inspection may pad the imported header to late data columns. Only exact empty suffix placeholders are equivalent.
            int selectedWidth = selected.Headers.Count;
            while (selectedWidth > 0 && String.IsNullOrEmpty(selected.Headers[selectedWidth - 1])) selectedWidth--;
            int actualWidth = actual.Count;
            while (actualWidth > 0 && String.IsNullOrEmpty(actual[actualWidth - 1])) actualWidth--;
            if (selectedWidth != actualWidth) throw new IOException("源表头自导入后发生了变化，请重新导入文件。");
            for (int i = 0; i < actualWidth; i++)
                if (!String.Equals(selected.Headers[i] ?? "", actual[i], StringComparison.Ordinal)) throw new IOException("源表头自导入后发生了变化，请重新导入文件。");
            if (!delete) keep = session.Width;
            if (keep > 256) throw new InvalidDataException("数据超过简版256列限制，请补齐表头或明确删除后续无表头列。");
            while (names.Count < keep) names.Add("");
            if (names.Count > keep) names.RemoveRange(keep, names.Count - keep);
            if (insert && session.LastRow >= ExcelRows) throw new InvalidDataException("最后一行已被占用，插入表头会超过1048576行上限。");
            bool structural = insert || keep < session.Width;
            if (!String.Equals(session.Identity, SimplePathSafety.Key(session.Path), StringComparison.Ordinal)) throw new IOException("源文件在预览期间被替换，请重新选择。");
            SimpleHeaderEditPlan plan = delete && !insert ? (SimpleHeaderEditPlan)new TailHeaderEditPlan() : new SimpleHeaderEditPlan();
            plan.FilePath = session.Path; plan.HeaderRow = selected.HeaderRow; plan.Headers = names;
            plan.FirstDeletedColumn = keep < session.Width ? keep + 1 : 0; plan.DeletedColumns = session.Width - keep;
            plan.AffectedRows = insert ? session.ShiftedRows : keep < session.Width ? session.DeletedValueRows : 0;
            plan.SourceLength = session.Length; plan.SourceLastWriteTimeUtc = session.Modified; plan.SourceSha256 = session.Sha256; plan.ConfirmedIdentity = session.Identity;
            AssertOoxmlHeaderSafety(session, selected, plan, insert, structural, token);
            return plan;
        }

        private static bool HeaderNamesEqual(IList<string> left, IList<string> right)
        {
            if (left.Count != right.Count) return false;
            for (int i = 0; i < left.Count; i++) if (!String.Equals(left[i] ?? "", right[i] ?? "", StringComparison.Ordinal)) return false;
            return true;
        }
        private static SimpleHeaderEditOutcome HeaderEditOutcome(SimpleHeaderEditPlan plan, string backup)
        {
            return new SimpleHeaderEditOutcome { FilePath = plan.FilePath, HeaderRow = plan.HeaderRow,
                Headers = new List<string>(plan.Headers), FirstDeletedColumn = plan.FirstDeletedColumn, DeletedColumns = plan.DeletedColumns,
                AffectedRows = plan.AffectedRows, SourceLength = plan.SourceLength, SourceLastWriteTimeUtc = plan.SourceLastWriteTimeUtc,
                SourceSha256 = plan.SourceSha256, BackupPath = backup };
        }
        // View references are display coordinates; pane boundaries have separate frozen/split units.
        private static Dictionary<string, string> HeaderViewChanges(XmlReader reader, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, HeaderViewState view)
        {
            Dictionary<string, string> changes = new Dictionary<string, string>(StringComparer.Ordinal);
            bool pane = reader.LocalName == "pane";
            if (pane) HeaderMapPane(reader, selected, plan, insert, view, changes);
            string reference = reader.GetAttribute("topLeftCell");
            if (reference != null)
            {
                string mapped = HeaderMapViewRange(reference, selected.HeaderRow, plan, insert, false);
                if (pane && view.Frozen)
                {
                    int column, row; ParseReference(mapped, out column, out row);
                    column = Math.Max(column, view.Columns); row = Math.Max(row, view.Rows + 1);
                    if (column >= ExcelColumns || row > ExcelRows) throw new NotSupportedException("冻结窗格滚动区域超出Excel坐标上限，请先在Excel中取消冻结。");
                    mapped = ColumnName(column) + row.ToString(CultureInfo.InvariantCulture);
                }
                changes["topLeftCell"] = mapped;
            }
            else if (pane && view.Frozen && !view.RemovePane)
                changes["topLeftCell"] = ColumnName(view.Columns) + (view.Rows + 1).ToString(CultureInfo.InvariantCulture);
            reference = reader.GetAttribute("activeCell");
            if (reference != null) changes.Add("activeCell", HeaderMapViewRange(reference, selected.HeaderRow, plan, insert, false));
            reference = reader.GetAttribute("sqref");
            if (reference != null)
            {
                string[] ranges = reference.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                if (ranges.Length == 0) throw new InvalidDataException("视图选区坐标为空。");
                for (int i = 0; i < ranges.Length; i++) ranges[i] = HeaderMapViewRange(ranges[i], selected.HeaderRow, plan, insert, true);
                changes.Add("sqref", String.Join(" ", ranges));
            }
            string paneAttribute = pane ? "activePane" : reader.LocalName == "selection" ? "pane" : null;
            if (paneAttribute != null && reader.GetAttribute(paneAttribute) != null)
                changes[paneAttribute] = view.RemovePane ? null : HeaderMapPaneName(reader.GetAttribute(paneAttribute), view);
            return changes;
        }
        private static string HeaderMapViewRange(string value, int headerRow, SimpleHeaderEditPlan plan, bool insert, bool allowRange)
        {
            if (!allowRange && value.IndexOf(':') >= 0) throw new InvalidDataException("视图单元格坐标无效。");
            int c1, r1, c2, r2; HeaderRange(value, out c1, out r1, out c2, out r2);
            if (insert) { if (r1 >= headerRow) r1++; if (r2 >= headerRow) r2++; }
            if (r2 > ExcelRows) throw new NotSupportedException("视图选区已到达最后一行，插入表头将超出Excel坐标上限。");
            if (HeaderDeletesColumns(plan)) { c1 = Math.Min(c1, plan.Headers.Count - 1); c2 = Math.Min(c2, plan.Headers.Count - 1); }
            string first = ColumnName(c1) + r1.ToString(CultureInfo.InvariantCulture);
            return value.IndexOf(':') < 0 ? first : first + ":" + ColumnName(c2) + r2.ToString(CultureInfo.InvariantCulture);
        }
        private static void HeaderWriteView(XmlReader reader, XmlWriter writer, Dictionary<string, string> changes)
        {
            writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
            if (reader.MoveToFirstAttribute())
            {
                do
                {
                    string value;
                    if (reader.NamespaceURI.Length == 0 && changes.TryGetValue(reader.LocalName, out value))
                    { if (value != null) writer.WriteAttributeString(reader.LocalName, value); changes.Remove(reader.LocalName); }
                    else writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
                } while (reader.MoveToNextAttribute());
                reader.MoveToElement();
            }
            foreach (KeyValuePair<string, string> change in changes) if (change.Value != null) writer.WriteAttributeString(change.Key, change.Value);
            if (reader.IsEmptyElement) writer.WriteEndElement();
        }

        private static bool HeaderCellHasValue(CellData cell) { return cell != null && (cell.Formula || cell.Kind == "Error" || !String.IsNullOrEmpty(cell.Raw)); }
        private sealed class HeaderRelation { internal string Target, Type; internal bool External; }
        private static IEnumerable<HeaderRelation> HeaderRelations(OoxmlHeaderSession session, string path, string owner, CancellationToken token)
        {
            ZipArchiveEntry entry; if (!session.Entries.TryGetValue(path, out entry)) yield break;
            using (XmlReader reader = HeaderReader(entry, token))
            {
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "Relationship") continue;
                    string target = reader.GetAttribute("Target"), type = reader.GetAttribute("Type");
                    bool external = String.Equals(reader.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                    if (String.IsNullOrEmpty(target) || String.IsNullOrEmpty(type)) throw new InvalidDataException("OOXML关系内容无效。");
                    yield return new HeaderRelation { Type = type, External = external, Target = external ? target : ResolvePart(owner, target) };
                }
            }
        }

        private static void AssertOoxmlHeaderSafety(OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, bool structural, CancellationToken token)
        {
            TailHeaderEditPlan tail = plan as TailHeaderEditPlan;
            if (tail != null) { AssertTailHeaderSafety(session, selected, tail, token); return; }
            foreach (ZipArchiveEntry entry in session.Archive.Entries)
            {
                string name = entry.FullName;
                if (structural && !(name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || name.EndsWith("/", StringComparison.Ordinal)))
                    throw new NotSupportedException("工作簿包含宏、嵌入对象或二进制附加部件，不能安全移动行列，请先在Excel中整理。");
                bool isSheet = session.SheetPaths.Contains(name), target = name == session.SheetPath, workbook = name == session.WorkbookPath;
                if (structural && name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                {
                    string owner = HeaderRelationshipOwner(name);
                    foreach (HeaderRelation relation in HeaderRelations(session, name, owner, token))
                    {
                        if (relation.External || !HeaderSafeRelation(relation.Type))
                            throw new NotSupportedException("工作簿含外部链接、图形、表格或未知关系，不能安全移动行列，请先在Excel中整理。");
                    }
                }
                if (!isSheet && !workbook) continue;
                using (XmlReader reader = HeaderReader(entry, token))
                {
                    HeaderViewState view = new HeaderViewState();
                    while (reader.Read())
                    {
                        token.ThrowIfCancellationRequested(); if (reader.NodeType != XmlNodeType.Element) continue;
                        string local = reader.LocalName;
                        if ((workbook && (local == "workbookProtection" || local == "fileSharing")) || (target && local == "sheetProtection"))
                            throw new NotSupportedException("工作簿或所选工作表受保护，不能安全写回，请先在Excel中取消保护。");
                        if (target && local == "tableParts") throw new NotSupportedException("所选工作表含Excel表格，列名还被表格定义引用，请先在Excel中整理。");
                        if (target && !structural && local == "mergeCell")
                        {
                            int c1, r1, c2, r2; HeaderRange(reader.GetAttribute("ref"), out c1, out r1, out c2, out r2);
                            if (r1 <= selected.HeaderRow && r2 >= selected.HeaderRow) throw new NotSupportedException("所选表头包含合并单元格，请先在Excel中取消合并。");
                        }
                        if (!structural) continue;
                        if (target && local == "sheetView") view = new HeaderViewState();
                        if (target && (local == "sheetView" || local == "pane" || local == "selection")) HeaderViewChanges(reader, selected, plan, insert, view);
                        HeaderCheckMetadataAttributes(reader, target || workbook);
                        if (SpreadsheetNamespace(reader.NamespaceURI) && local == "extLst")
                        {
                            if (target || workbook) HeaderCheckEmptyExtensionList(reader);
                            continue;
                        }
                        if (!SpreadsheetNamespace(reader.NamespaceURI) && (target || workbook || HeaderCoordinateMetadataName(local)))
                            throw new NotSupportedException("扩展节点「" + reader.Name + "」不是已确认的无坐标元数据，不能安全移动行列；请先在Excel中移除对应扩展或另存为普通工作簿。");
                        if (local == "definedName" || local == "f" || local == "mergeCells" || local == "hyperlinks" || local == "dataValidations" || local == "conditionalFormatting" ||
                            local == "drawing" || local == "legacyDrawing" || local == "legacyDrawingHF" || local == "tableParts" || local == "sortState" ||
                            local == "rowBreaks" || local == "colBreaks" || local == "ignoredErrors" || local == "protectedRanges" || local == "scenarios" || local == "customSheetViews" ||
                            local == "pivotTableParts" || local == "oleObjects" || local == "controls" || local == "webPublishItems" || local == "cellWatches" || local == "smartTags")
                            throw new NotSupportedException("工作簿包含关联结构「" + reader.Name + "」，不能安全移动行列；请先在Excel中移除公式、定义名称、合并区域、链接或对应功能。");
                        if (target && reader.Depth == 1 && !HeaderSafeSheetChild(local))
                            throw new NotSupportedException("所选工作表含未知结构「" + local + "」，不能安全移动行列。");
                    }
                }
            }
        }

        private static bool HeaderSafeRelation(string type)
        {
            const string transitional = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
            const string strict = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
            if (type == "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" || type == "http://purl.oclc.org/ooxml/package/relationships/metadata/core-properties") return true;
            string[] allowed = { "officeDocument", "worksheet", "styles", "sharedStrings", "theme", "extended-properties", "custom-properties" };
            foreach (string name in allowed) if (type == transitional + name || type == strict + name) return true;
            return false;
        }
        private static bool HeaderSafeSheetChild(string local)
        {
            return local == "sheetPr" || local == "dimension" || local == "sheetViews" || local == "sheetFormatPr" || local == "cols" || local == "sheetData" ||
                local == "autoFilter" || local == "printOptions" || local == "pageMargins" || local == "pageSetup" || local == "headerFooter";
        }
        private static string HeaderRelationshipOwner(string name)
        {
            if (name == "_rels/.rels") return "";
            int index = name.LastIndexOf("/_rels/", StringComparison.Ordinal);
            if (index < 0 || !name.EndsWith(".rels", StringComparison.Ordinal)) throw new InvalidDataException("关系部件路径无效。");
            return name.Substring(0, index + 1) + name.Substring(index + 7, name.Length - index - 12);
        }
        private static XmlReader HeaderReader(ZipArchiveEntry entry, CancellationToken token)
        {
            Stream stream = new CheckedStream(entry.Open(), Math.Min(entry.Length, DefaultExpandedBytes), token);
            try { return XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CloseInput = true, MaxCharactersInDocument = DefaultExpandedBytes, MaxCharactersFromEntities = 0 }); }
            catch { stream.Dispose(); throw; }
        }

        private static void HeaderRange(string value, out int firstColumn, out int firstRow, out int lastColumn, out int lastRow)
        {
            if (String.IsNullOrEmpty(value)) throw new InvalidDataException("范围坐标缺失。");
            string[] split = value.Split(':'); if (split.Length < 1 || split.Length > 2) throw new InvalidDataException("范围坐标无效。");
            ParseReference(split[0], out firstColumn, out firstRow); ParseReference(split[split.Length - 1], out lastColumn, out lastRow);
            if (firstColumn > lastColumn || firstRow > lastRow) throw new InvalidDataException("范围坐标顺序无效。");
        }

        private static void RewriteHeaderSheet(ZipArchiveEntry original, Stream destination, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, OoxmlHeaderSession session, CancellationToken token)
        {
            if (plan is TailHeaderEditPlan) { RewriteTailSheet(original, destination, selected, plan, session, token); return; }
            using (XmlReader reader = HeaderReader(original, token))
            using (XmlWriter writer = XmlWriter.Create(destination, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, CheckCharacters = true, NewLineHandling = NewLineHandling.Entitize }))
            {
                bool written = false; int previousRow = 0, sheetDataDepth = -1, filterStart = 0, filterWidth = Int32.MaxValue;
                bool structural = insert || plan.FirstDeletedColumn > 0;
                HeaderViewState view = new HeaderViewState();
                reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        string local = reader.LocalName;
                        if (local == "sheetData")
                        {
                            sheetDataDepth = reader.Depth; HeaderWriteStart(reader, writer, null, null);
                            if (reader.IsEmptyElement) { HeaderWriteNewRow(writer, reader.NamespaceURI, selected.HeaderRow, plan.Headers); written = true; writer.WriteEndElement(); sheetDataDepth = -1; }
                            reader.Read(); continue;
                        }
                        if (local == "row" && sheetDataDepth >= 0 && reader.Depth == sheetDataDepth + 1)
                        {
                            int number = reader.GetAttribute("r") == null ? previousRow + 1 : ParseInt(reader.GetAttribute("r"), 1, ExcelRows, "行坐标"); previousRow = number;
                            if (!written && number >= selected.HeaderRow && (insert || number > selected.HeaderRow)) { HeaderWriteNewRow(writer, reader.NamespaceURI, selected.HeaderRow, plan.Headers); written = true; }
                            if (!insert && number == selected.HeaderRow) { HeaderRewriteRow(reader, writer, number, number, plan, true, token); written = true; }
                            else if (structural) HeaderRewriteRow(reader, writer, number, insert && number >= selected.HeaderRow ? number + 1 : number, plan, false, token);
                            else writer.WriteNode(reader, true);
                            continue;
                        }
                        if (structural && (local == "sheetView" || local == "pane" || local == "selection"))
                        {
                            if (local == "sheetView") view = new HeaderViewState();
                            Dictionary<string, string> viewChanges = HeaderViewChanges(reader, selected, plan, insert, view);
                            if (local == "pane" && view.RemovePane) { reader.Skip(); continue; }
                            HeaderWriteView(reader, writer, viewChanges); reader.Read(); continue;
                        }
                        if (local == "dimension")
                        {
                            int columns = plan.FirstDeletedColumn > 0 ? plan.Headers.Count : Math.Max(session.LastStoredColumn, plan.Headers.Count);
                            int rows = Math.Max(selected.HeaderRow, session.LastRow + (insert && session.LastRow >= selected.HeaderRow ? 1 : 0));
                            HeaderWriteStart(reader, writer, "ref", "A1:" + ColumnName(Math.Max(1, columns) - 1) + rows.ToString(CultureInfo.InvariantCulture));
                            writer.WriteEndElement(); reader.Skip(); continue;
                        }
                        if (structural && local == "col")
                        {
                            int min = ParseInt(reader.GetAttribute("min"), 1, ExcelColumns, "列范围"), max = ParseInt(reader.GetAttribute("max"), 1, ExcelColumns, "列范围");
                            if (plan.FirstDeletedColumn > 0 && min >= plan.FirstDeletedColumn) { reader.Skip(); continue; }
                            HeaderWriteStart(reader, writer, "max", (plan.FirstDeletedColumn > 0 ? Math.Min(max, plan.FirstDeletedColumn - 1) : max).ToString(CultureInfo.InvariantCulture));
                            writer.WriteEndElement(); reader.Skip(); continue;
                        }
                        if (structural && local == "autoFilter")
                        {
                            int c1, r1, c2, r2; HeaderRange(reader.GetAttribute("ref"), out c1, out r1, out c2, out r2);
                            if (plan.FirstDeletedColumn > 0 && c1 >= plan.FirstDeletedColumn - 1) { reader.Skip(); continue; }
                            if (plan.FirstDeletedColumn > 0) c2 = Math.Min(c2, plan.FirstDeletedColumn - 2);
                            if (insert) { if (r1 >= selected.HeaderRow) r1++; if (r2 >= selected.HeaderRow) r2++; }
                            filterStart = c1; filterWidth = c2 - c1 + 1;
                            HeaderWriteStart(reader, writer, "ref", ColumnName(c1) + r1.ToString(CultureInfo.InvariantCulture) + ":" + ColumnName(c2) + r2.ToString(CultureInfo.InvariantCulture));
                            if (reader.IsEmptyElement) writer.WriteEndElement(); reader.Read(); continue;
                        }
                        if (structural && local == "filterColumn" && ParseInt(reader.GetAttribute("colId"), 0, ExcelColumns - 1, "筛选列") >= filterWidth) { reader.Skip(); continue; }
                    }
                    if (reader.NodeType == XmlNodeType.EndElement && sheetDataDepth >= 0 && reader.Depth == sheetDataDepth)
                    {
                        if (!written) { HeaderWriteNewRow(writer, reader.NamespaceURI, selected.HeaderRow, plan.Headers); written = true; }
                        writer.WriteFullEndElement(); sheetDataDepth = -1; reader.Read(); continue;
                    }
                    HeaderWriteToken(reader, writer); reader.Read();
                }
                if (!written) throw new InvalidDataException("工作表缺少sheetData，未能写入表头。");
            }
        }

        private static void HeaderRewriteRow(XmlReader reader, XmlWriter writer, int oldRow, int newRow, SimpleHeaderEditPlan plan, bool header, CancellationToken token)
        {
            int depth = reader.Depth; string ns = reader.NamespaceURI; bool empty = reader.IsEmptyElement;
            HeaderWriteStart(reader, writer, "r", newRow.ToString(CultureInfo.InvariantCulture), HeaderDeletesColumns(plan) ? "spans" : null);
            int next = 0, nextHeader = 0; reader.Read();
            if (!empty)
            {
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c" && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        int column = next, cellRow; string reference = reader.GetAttribute("r");
                        if (reference != null) { ParseReference(reference, out column, out cellRow); if (cellRow != oldRow) throw new InvalidDataException("单元格坐标与行不一致。"); }
                        if (column < next) throw new InvalidDataException("单元格坐标重复或未升序。"); next = column + 1;
                        if (HeaderDeletesColumns(plan) && column >= plan.Headers.Count) { reader.Skip(); continue; }
                        if (header)
                        {
                            while (nextHeader < Math.Min(column, plan.Headers.Count)) { HeaderWriteHeaderCell(writer, ns, nextHeader, newRow, plan.Headers[nextHeader], null); nextHeader++; }
                            if (column < plan.Headers.Count)
                            {
                                HeaderWriteHeaderCell(writer, ns, column, newRow, plan.Headers[column], reader); nextHeader = column + 1; reader.Skip(); continue;
                            }
                        }
                        bool cellEmpty = reader.IsEmptyElement; int cellDepth = reader.Depth;
                        HeaderWriteStart(reader, writer, "r", ColumnName(column) + newRow.ToString(CultureInfo.InvariantCulture)); reader.Read();
                        if (!cellEmpty)
                        {
                            while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == cellDepth)) { token.ThrowIfCancellationRequested(); writer.WriteNode(reader, true); }
                            if (!reader.EOF) reader.Read();
                        }
                        writer.WriteEndElement(); continue;
                    }
                    writer.WriteNode(reader, true);
                }
                if (!reader.EOF) reader.Read();
            }
            if (header) while (nextHeader < plan.Headers.Count) { HeaderWriteHeaderCell(writer, ns, nextHeader, newRow, plan.Headers[nextHeader], null); nextHeader++; }
            writer.WriteEndElement();
        }
        private static void HeaderWriteNewRow(XmlWriter writer, string ns, int row, IList<string> headers)
        {
            writer.WriteStartElement("row", ns); writer.WriteAttributeString("r", row.ToString(CultureInfo.InvariantCulture));
            for (int i = 0; i < headers.Count; i++) HeaderWriteHeaderCell(writer, ns, i, row, headers[i], null);
            writer.WriteEndElement();
        }
        private static void HeaderWriteHeaderCell(XmlWriter writer, string ns, int column, int row, string value, XmlReader original)
        {
            writer.WriteStartElement("c", ns);
            if (original != null && original.MoveToFirstAttribute())
            {
                do { if (original.LocalName != "r" && original.LocalName != "t" && original.Prefix != "xmlns" && original.Name != "xmlns") writer.WriteAttributeString(original.Prefix, original.LocalName, original.NamespaceURI, original.Value); } while (original.MoveToNextAttribute());
                original.MoveToElement();
            }
            writer.WriteAttributeString("r", ColumnName(column) + row.ToString(CultureInfo.InvariantCulture)); writer.WriteAttributeString("t", "inlineStr");
            writer.WriteStartElement("is", ns); writer.WriteStartElement("t", ns); writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
            writer.WriteString(EncodeExcelText(value ?? "")); writer.WriteEndElement(); writer.WriteEndElement(); writer.WriteEndElement();
        }
        private static void HeaderWriteStart(XmlReader reader, XmlWriter writer, string replaceName, string replacement, string omitName = null)
        {
            writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI); bool replaced = false;
            if (reader.MoveToFirstAttribute())
            {
                do
                {
                    if (reader.NamespaceURI.Length == 0 && reader.LocalName == omitName) continue;
                    if (reader.NamespaceURI.Length == 0 && reader.LocalName == replaceName) { writer.WriteAttributeString(reader.LocalName, replacement); replaced = true; }
                    else writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
                } while (reader.MoveToNextAttribute()); reader.MoveToElement();
            }
            if (replaceName != null && !replaced) writer.WriteAttributeString(replaceName, replacement);
        }
        private static void HeaderWriteToken(XmlReader reader, XmlWriter writer)
        {
            switch (reader.NodeType)
            {
                case XmlNodeType.XmlDeclaration: writer.WriteStartDocument(); break;
                case XmlNodeType.Element: HeaderWriteStart(reader, writer, null, null); if (reader.IsEmptyElement) writer.WriteEndElement(); break;
                case XmlNodeType.EndElement: writer.WriteFullEndElement(); break;
                case XmlNodeType.Text: writer.WriteString(reader.Value); break;
                case XmlNodeType.CDATA: writer.WriteCData(reader.Value); break;
                case XmlNodeType.Whitespace: case XmlNodeType.SignificantWhitespace: writer.WriteWhitespace(reader.Value); break;
                case XmlNodeType.Comment: writer.WriteComment(reader.Value); break;
                case XmlNodeType.ProcessingInstruction: writer.WriteProcessingInstruction(reader.Name, reader.Value); break;
                case XmlNodeType.None: break;
                default: throw new InvalidDataException("不支持的工作表XML节点。");
            }
        }

        private static void ValidateEditedOoxml(string path, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, IDictionary<string, string> expected, CancellationToken token)
        {
            using (FileStream input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (ZipArchive archive = new ZipArchive(input, ZipArchiveMode.Read, false))
            {
                if (archive.Entries.Count != expected.Count) throw new InvalidDataException("写回校验失败：部件数量变化。");
                HashSet<string> found = new HashSet<string>(StringComparer.Ordinal);
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    token.ThrowIfCancellationRequested(); string hash;
                    if (!found.Add(entry.FullName) || !expected.TryGetValue(entry.FullName, out hash)) throw new InvalidDataException("写回校验失败：部件路径变化。");
                    string actualHash;
                    using (Stream source = new CheckedStream(entry.Open(), entry.Length, token)) actualHash = HeaderStreamDigest(source, token);
                    if (!String.Equals(hash, actualHash, StringComparison.Ordinal)) throw new InvalidDataException("写回校验失败：部件内容不一致。");
                    if (entry.FullName != session.SheetPath && !(session.TailWorkbookChanged && entry.FullName == session.WorkbookPath) && !(session.TailCalcChainChanged && entry.FullName == session.CalcChainPath))
                    {
                        using (Stream original = new CheckedStream(session.Entries[entry.FullName].Open(), session.Entries[entry.FullName].Length, token))
                            if (!String.Equals(actualHash, HeaderStreamDigest(original, token), StringComparison.Ordinal)) throw new InvalidDataException("写回校验失败：未编辑部件与源文件不一致。");
                    }
                }
            }
            // Independent readers compare source and staged rows; no writer-produced digest is trusted as the data oracle.
            using (XlsxBook original = new XlsxBook(session.Path, DefaultExpandedBytes, ExcelColumns, null, token))
            using (XlsxBook edited = new XlsxBook(path, DefaultExpandedBytes + 16777216L, ExcelColumns, null, token))
            {
                SheetPart oldSheet = original.Find(selected.SheetName), newSheet = edited.Find(selected.SheetName);
                if (oldSheet == null || newSheet == null) throw new InvalidDataException("写回校验失败：工作表丢失。");
                using (IEnumerator<RawRow> before = original.Rows(oldSheet, Int32.MaxValue, token).GetEnumerator())
                using (IEnumerator<RawRow> after = edited.Rows(newSheet, Int32.MaxValue, token).GetEnumerator())
                {
                    bool hasNext = after.MoveNext(), headerSeen = false;
                    while (before.MoveNext())
                    {
                        token.ThrowIfCancellationRequested(); RawRow oldRow = before.Current;
                        int mappedRow = oldRow.Number + (insert && oldRow.Number >= selected.HeaderRow ? 1 : 0);
                        if (!headerSeen && mappedRow > selected.HeaderRow)
                        {
                            HeaderCompareEditedRow(null, hasNext ? after.Current : null, selected.HeaderRow, plan, true);
                            headerSeen = true; hasNext = after.MoveNext();
                        }
                        bool header = !insert && oldRow.Number == selected.HeaderRow;
                        HeaderCompareEditedRow(oldRow, hasNext ? after.Current : null, mappedRow, plan, header);
                        if (header) headerSeen = true;
                        hasNext = after.MoveNext();
                    }
                    if (!headerSeen)
                    {
                        HeaderCompareEditedRow(null, hasNext ? after.Current : null, selected.HeaderRow, plan, true);
                        hasNext = after.MoveNext();
                    }
                    if (hasNext) throw new InvalidDataException("写回校验失败：出现非预期额外数据行。");
                }
            }
            // Raw XML signatures additionally cover formula expressions, exact style IDs, cell metadata and row attributes.
            using (FileStream input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (ZipArchive archive = new ZipArchive(input, ZipArchiveMode.Read, false))
            {
                if (plan is TailHeaderEditPlan) ValidateTailMetadata(archive, session, selected, plan, token);
                string sourceSignature = HeaderPreservedXmlSignature(session.Entries[session.SheetPath], session, selected, plan, insert, false, token);
                string editedSignature = HeaderPreservedXmlSignature(archive.GetEntry(session.SheetPath), session, selected, plan, insert, true, token);
                if (!String.Equals(sourceSignature, editedSignature, StringComparison.Ordinal))
                    throw new InvalidDataException("写回校验失败：保留区域的原始公式、样式或XML内容发生变化。");
            }
        }
        private static void HeaderCompareEditedRow(RawRow before, RawRow after, int number, SimpleHeaderEditPlan plan, bool header)
        {
            if (after == null || after.Number != number) throw new InvalidDataException("写回校验失败：行顺序、物理空隙或插入映射不一致。");
            int expected = header ? plan.Headers.Count : 0;
            if (header)
            {
                for (int column = 0; column < plan.Headers.Count; column++)
                {
                    CellData cell;
                    if (!after.Cells.TryGetValue(column, out cell) || cell.Formula || cell.Kind != "Text" || !String.Equals(cell.Raw, plan.Headers[column], StringComparison.Ordinal))
                        throw new InvalidDataException("写回校验失败：列名或列顺序不一致。");
                }
            }
            if (before != null)
            {
                foreach (KeyValuePair<int, CellData> item in before.Cells)
                {
                    if (HeaderDeletesColumns(plan) && item.Key >= plan.Headers.Count) continue;
                    if (header && item.Key < plan.Headers.Count) continue;
                    expected++; CellData cell;
                    if (!after.Cells.TryGetValue(item.Key, out cell) || !HeaderSameCell(item.Value, cell))
                        throw new InvalidDataException("写回校验失败：原始数据、数值类型、格式或公式缓存发生变化。");
                }
            }
            if (expected != after.Cells.Count) throw new InvalidDataException("写回校验失败：出现非预期额外单元格。");
        }
        private static bool HeaderSameCell(CellData left, CellData right)
        {
            return left.Formula == right.Formula && left.HasCachedValue == right.HasCachedValue && left.Date1904 == right.Date1904 &&
                String.Equals(left.Kind, right.Kind, StringComparison.Ordinal) && String.Equals(left.Raw, right.Raw, StringComparison.Ordinal) &&
                String.Equals(left.Format, right.Format, StringComparison.Ordinal) && String.Equals(left.Warning, right.Warning, StringComparison.Ordinal);
        }

        private static string HeaderPreservedXmlSignature(ZipArchiveEntry entry, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, bool edited, CancellationToken token)
        {
            if (entry == null) throw new InvalidDataException("写回校验失败：原始工作表部件丢失。");
            using (XmlReader reader = HeaderReader(entry, token))
            using (HeaderDigestStream digest = new HeaderDigestStream(Stream.Null))
            using (BufferedStream buffer = new BufferedStream(digest, 65536))
            using (BinaryWriter signature = new BinaryWriter(buffer, new UTF8Encoding(false), true))
            {
                int previous = 0; reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row" || !SpreadsheetNamespace(reader.NamespaceURI)) { reader.Read(); continue; }
                    int number = reader.GetAttribute("r") == null ? previous + 1 : ParseInt(reader.GetAttribute("r"), 1, ExcelRows, "行坐标"); previous = number;
                    if (edited && number == selected.HeaderRow && (insert || !session.HeaderRowStored)) { reader.Skip(); continue; }
                    int mapped = number + (!edited && insert && number >= selected.HeaderRow ? 1 : 0);
                    signature.Write((byte)1); HeaderWriteSignatureAttributes(signature, HeaderXmlAttributes(reader, mapped.ToString(CultureInfo.InvariantCulture), HeaderDeletesColumns(plan), false));
                    bool header = !insert && number == selected.HeaderRow, empty = reader.IsEmptyElement; int depth = reader.Depth, nextColumn = 0; reader.Read();
                    if (!empty)
                    {
                        while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                        {
                            token.ThrowIfCancellationRequested();
                            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c" && SpreadsheetNamespace(reader.NamespaceURI))
                            {
                                int column = nextColumn, cellRow; string reference = reader.GetAttribute("r");
                                if (reference != null) { ParseReference(reference, out column, out cellRow); if (cellRow != number) throw new InvalidDataException("单元格坐标与行不一致。"); }
                                nextColumn = column + 1;
                                if (HeaderDeletesColumns(plan) && column >= plan.Headers.Count) { reader.Skip(); continue; }
                                if (header && column < plan.Headers.Count)
                                {
                                    List<string> attributes = HeaderXmlAttributes(reader, null, false, true);
                                    if (attributes.Count > 0) { signature.Write((byte)2); signature.Write(column); HeaderWriteSignatureAttributes(signature, attributes); }
                                    reader.Skip(); continue;
                                }
                                signature.Write((byte)3); signature.Write(column);
                                HeaderCanonicalElement(reader, signature, ColumnName(column) + mapped.ToString(CultureInfo.InvariantCulture), token); reader.Read(); continue;
                            }
                            if (reader.NodeType == XmlNodeType.Element) { signature.Write((byte)4); HeaderCanonicalElement(reader, signature, null, token); reader.Read(); continue; }
                            // Indentation between cells is not business data; text inside each cell is included above.
                            reader.Read();
                        }
                        if (!reader.EOF) reader.Read();
                    }
                    signature.Write((byte)5);
                }
                signature.Flush(); buffer.Flush(); return digest.Finish();
            }
        }
        private static List<string> HeaderXmlAttributes(XmlReader reader, string mappedR, bool omitSpans, bool editedHeaderCell)
        {
            List<string> attributes = new List<string>();
            if (reader.MoveToFirstAttribute())
            {
                do
                {
                    if (reader.Prefix == "xmlns" || reader.Name == "xmlns") continue;
                    if (reader.NamespaceURI.Length == 0 && ((mappedR != null && reader.LocalName == "r") || (omitSpans && reader.LocalName == "spans") || (editedHeaderCell && (reader.LocalName == "r" || reader.LocalName == "t")))) continue;
                    attributes.Add(reader.NamespaceURI + "\0" + reader.LocalName + "\0" + reader.Value);
                } while (reader.MoveToNextAttribute()); reader.MoveToElement();
            }
            if (mappedR != null) attributes.Add("\0r\0" + mappedR);
            attributes.Sort(StringComparer.Ordinal); return attributes;
        }
        private static void HeaderWriteSignatureAttributes(BinaryWriter writer, IList<string> attributes)
        { writer.Write(attributes.Count); foreach (string attribute in attributes) writer.Write(attribute); }
        private static void HeaderCanonicalElement(XmlReader parent, BinaryWriter writer, string mappedR, CancellationToken token)
        {
            using (XmlReader reader = parent.ReadSubtree())
            {
                bool root = true;
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested();
                    switch (reader.NodeType)
                    {
                        case XmlNodeType.Element:
                            writer.Write((byte)10); writer.Write(reader.NamespaceURI); writer.Write(reader.LocalName);
                            HeaderWriteSignatureAttributes(writer, HeaderXmlAttributes(reader, root ? mappedR : null, false, false)); root = false;
                            if (reader.IsEmptyElement) writer.Write((byte)11); break;
                        case XmlNodeType.EndElement: writer.Write((byte)11); break;
                        case XmlNodeType.Text: case XmlNodeType.CDATA: case XmlNodeType.Whitespace: case XmlNodeType.SignificantWhitespace:
                            writer.Write((byte)12); writer.Write(reader.Value); break;
                        case XmlNodeType.Comment: writer.Write((byte)13); writer.Write(reader.Value); break;
                        case XmlNodeType.ProcessingInstruction: writer.Write((byte)14); writer.Write(reader.Name); writer.Write(reader.Value); break;
                        case XmlNodeType.None: break;
                        default: throw new InvalidDataException("写回校验遇到不支持的XML节点。");
                    }
                }
            }
        }

        private static void HeaderCopyStream(Stream source, Stream destination, CancellationToken token)
        {
            byte[] buffer = new byte[65536]; int read;
            while ((read = source.Read(buffer, 0, buffer.Length)) != 0) { token.ThrowIfCancellationRequested(); destination.Write(buffer, 0, read); }
        }
        private static string HeaderStreamDigest(Stream source, CancellationToken token)
        {
            using (SHA256 hash = SHA256.Create())
            {
                byte[] buffer = new byte[65536]; int read;
                while ((read = source.Read(buffer, 0, buffer.Length)) != 0) { token.ThrowIfCancellationRequested(); hash.TransformBlock(buffer, 0, read, buffer, 0); }
                hash.TransformFinalBlock(new byte[0], 0, 0); return BitConverter.ToString(hash.Hash).Replace("-", "");
            }
        }
        private sealed class HeaderDigestStream : Stream
        {
            private readonly Stream inner; private readonly SHA256 hash = SHA256.Create(); private string result;
            internal HeaderDigestStream(Stream stream) { inner = stream; }
            internal string Finish() { if (result == null) { hash.TransformFinalBlock(new byte[0], 0, 0); result = BitConverter.ToString(hash.Hash).Replace("-", ""); } return result; }
            public override void Write(byte[] buffer, int offset, int count) { if (result != null) throw new InvalidOperationException(); inner.Write(buffer, offset, count); hash.TransformBlock(buffer, offset, count, buffer, offset); }
            public override void Flush() { inner.Flush(); }
            public override bool CanRead { get { return false; } } public override bool CanSeek { get { return false; } } public override bool CanWrite { get { return true; } }
            public override long Length { get { throw new NotSupportedException(); } } public override long Position { get { throw new NotSupportedException(); } set { throw new NotSupportedException(); } }
            public override int Read(byte[] buffer, int offset, int count) { throw new NotSupportedException(); } public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); } public override void SetLength(long value) { throw new NotSupportedException(); }
            protected override void Dispose(bool disposing) { if (disposing) hash.Dispose(); base.Dispose(disposing); }
        }
    }
}

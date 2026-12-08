using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Threading;
using System.Xml;

namespace ExcelWorkbench
{
    public sealed partial class WorkbookIO
    {
        // Deliberately separate from insertion: every admitted formula is reference-free.
        private const string TailX15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        private const string TailAbs = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac";
        private const string TailX14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string TailXm = "http://schemas.microsoft.com/office/excel/2006/main";
        private const string TailCalc = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
        private const string TailCalcUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}";
        private const string TailValidationUri = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
        private const string TailRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string TailDocRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const int TailMetadataLimit = 16777216;
        private sealed class TailHeaderEditPlan : SimpleHeaderEditPlan
        { internal readonly List<string> Warnings = new List<string>(); }
        private sealed class TailSheetBinding
        { internal string Name, Path; internal int Id; }
        private sealed class TailHeaderState
        {
            internal readonly List<TailSheetBinding> Sheets = new List<TailSheetBinding>();
            internal readonly HashSet<string> Formulas = new HashSet<string>(StringComparer.Ordinal);
            internal readonly HashSet<string> RemovedFormulas = new HashSet<string>(StringComparer.Ordinal);
            internal int SelectedId;
            internal bool SheetChanged;
        }
        public static List<string> GetSimpleHeaderEditWarnings(SimpleHeaderEditPlan plan)
        {
            TailHeaderEditPlan tail = plan as TailHeaderEditPlan;
            return tail == null ? new List<string>() : new List<string>(tail.Warnings);
        }
        private static bool HeaderDeletesColumns(SimpleHeaderEditPlan plan)
        { return plan.FirstDeletedColumn > 0 || plan is TailHeaderEditPlan; }
        private static string HeaderRelationshipsPath(string owner)
        { int slash = owner.LastIndexOf('/'); return (slash < 0 ? "" : owner.Substring(0, slash + 1)) + "_rels/" + owner.Substring(slash + 1) + ".rels"; }
        private static NotSupportedException TailUnsupported(string detail)
        { return new NotSupportedException("尾列删除无法安全处理" + detail + "；请先在Excel中移除对应功能或另存为普通工作簿。"); }
        private static List<XmlElement> TailChildren(XmlElement element)
        {
            List<XmlElement> result = new List<XmlElement>();
            foreach (XmlNode node in element.ChildNodes)
            {
                XmlElement child = node as XmlElement;
                if (child != null) result.Add(child);
                else if ((node.NodeType == XmlNodeType.Text || node.NodeType == XmlNodeType.CDATA || node.NodeType == XmlNodeType.SignificantWhitespace) && !String.IsNullOrWhiteSpace(node.Value))
                    throw TailUnsupported("结构「" + element.LocalName + "」中的混合文本");
            }
            return result;
        }
        private static bool TailIs(XmlElement element, string ns, string local)
        { return element != null && element.NamespaceURI == ns && element.LocalName == local; }
        private static bool TailMain(XmlElement element, string local)
        { return element != null && SpreadsheetNamespace(element.NamespaceURI) && element.LocalName == local; }
        private static void TailAttributes(XmlElement element, string allowed, bool uid)
        {
            string list = "|" + allowed + "|";
            foreach (XmlAttribute attr in element.Attributes)
            {
                if (attr.Prefix == "xmlns" || attr.Name == "xmlns") continue;
                if (attr.NamespaceURI.Length == 0 && list.IndexOf("|" + attr.LocalName + "|", StringComparison.Ordinal) >= 0) continue;
                if (uid && attr.NamespaceURI == HeaderRevisionNamespace && attr.LocalName == "uid")
                { Guid parsed; if (!Guid.TryParse(attr.Value, out parsed)) throw new InvalidDataException("xr:uid元数据无效。"); continue; }
                throw TailUnsupported("属性「" + element.LocalName + "/@" + attr.Name + "」");
            }
        }
        private static void TailEmpty(XmlElement element)
        { if (TailChildren(element).Count != 0) throw TailUnsupported("节点「" + element.LocalName + "」的子内容"); }
        private static string TailText(XmlElement element)
        {
            StringBuilder value = new StringBuilder();
            foreach (XmlNode child in element.ChildNodes)
            {
                if (child.NodeType != XmlNodeType.Text && child.NodeType != XmlNodeType.CDATA && child.NodeType != XmlNodeType.Whitespace && child.NodeType != XmlNodeType.SignificantWhitespace)
                    throw TailUnsupported("文本节点「" + element.LocalName + "」内的嵌套XML");
                value.Append(child.Value);
            }
            return value.ToString();
        }
        private static void TailBoolean(XmlElement element, string attribute)
        {
            if (!element.HasAttribute(attribute)) return; string value = element.GetAttribute(attribute);
            if (value != "0" && value != "1" && value != "true" && value != "false") throw new InvalidDataException("布尔属性无效：" + attribute);
        }
        private sealed class TailBoundedWriter : StringWriter
        {
            private readonly CancellationToken token; private int count;
            internal TailBoundedWriter(CancellationToken cancellation) : base(CultureInfo.InvariantCulture) { token = cancellation; }
            private void Add(int length) { token.ThrowIfCancellationRequested(); if (length > TailMetadataLimit - count) throw TailUnsupported("超过16 Mi字符安全上限的单个元数据节点"); count += length; }
            public override void Write(char value) { Add(1); base.Write(value); }
            public override void Write(char[] value, int index, int length) { Add(length); base.Write(value, index, length); }
            public override void Write(string value) { if (value != null) { Add(value.Length); base.Write(value); } }
        }
        // Consumes exactly this element. Namespace bindings used by mc:Requires are retained.
        private static XmlElement TailReadElement(XmlReader reader, CancellationToken token)
        {
            IDictionary<string, string> namespaces = ((IXmlNamespaceResolver)reader).GetNamespacesInScope(XmlNamespaceScope.All);
            string xml;
            using (TailBoundedWriter text = new TailBoundedWriter(token))
            {
                using (XmlWriter writer = XmlWriter.Create(text, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize, CloseOutput = false })) writer.WriteNode(reader, true);
                xml = text.ToString();
            }
            XmlDocument document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null }; document.LoadXml(xml);
            XmlElement root = document.DocumentElement;
            foreach (KeyValuePair<string, string> ns in namespaces)
            {
                if (ns.Key == "xml" || ns.Key == "xmlns") continue;
                string name = ns.Key.Length == 0 ? "xmlns" : "xmlns:" + ns.Key;
                if (!root.HasAttribute(name)) root.SetAttribute(name, ns.Value);
            }
            return root;
        }
        private static XmlElement TailReadPart(ZipArchiveEntry entry, CancellationToken token)
        {
            if (entry == null) throw new InvalidDataException("缺少OOXML部件。");
            using (XmlReader reader = HeaderReader(entry, token)) { reader.MoveToContent(); return TailReadElement(reader, token); }
        }
        private static Dictionary<string, HeaderRelation> TailRelations(OoxmlHeaderSession session, string path, string owner, CancellationToken token)
        {
            Dictionary<string, HeaderRelation> result = new Dictionary<string, HeaderRelation>(StringComparer.Ordinal); ZipArchiveEntry entry;
            if (!session.Entries.TryGetValue(path, out entry)) return result;
            XmlElement root = TailReadPart(entry, token); if (!TailIs(root, TailRel, "Relationships")) throw TailUnsupported("关系根命名空间"); TailAttributes(root, "", false);
            foreach (XmlElement child in TailChildren(root))
            {
                if (!TailIs(child, TailRel, "Relationship")) throw TailUnsupported("未知关系节点");
                TailAttributes(child, "Id|Type|Target|TargetMode", false); TailEmpty(child);
                string id = child.GetAttribute("Id"), type = child.GetAttribute("Type"), target = child.GetAttribute("Target"), mode = child.GetAttribute("TargetMode");
                if (String.IsNullOrEmpty(id) || String.IsNullOrEmpty(type) || String.IsNullOrEmpty(target) || result.ContainsKey(id)) throw new InvalidDataException("OOXML关系缺失或重复。");
                if (mode.Length != 0 && mode != "Internal" && mode != "External") throw TailUnsupported("未知关系模式");
                bool external = mode == "External";
                result.Add(id, new HeaderRelation { Type = type, Target = external ? target : ResolvePart(owner, target), External = external });
            }
            return result;
        }
        private static bool TailRelationshipType(string type, string suffix)
        { return type == TailDocRel + "/" + suffix || type == "http://purl.oclc.org/ooxml/officeDocument/relationships/" + suffix; }
        // Revision records may be orphaned from relationships. Never drop revisionPtr over such history.
        private static void TailAssertNoRevisionParts(OoxmlHeaderSession session, CancellationToken token)
        {
            int slash = session.WorkbookPath.LastIndexOf('/'); string folder = slash < 0 ? "" : session.WorkbookPath.Substring(0, slash + 1);
            foreach (ZipArchiveEntry entry in session.Archive.Entries)
            {
                token.ThrowIfCancellationRequested();
                if (TailRevisionPartPath(entry.FullName, "xl/") || TailRevisionPartPath(entry.FullName, folder))
                    throw TailUnsupported("实际修订历史部件「" + entry.FullName + "」（即使关系缺失也必须保留）");
            }
            ZipArchiveEntry types;
            if (!session.Entries.TryGetValue("[Content_Types].xml", out types)) throw new InvalidDataException("OOXML包缺少内容类型声明。");
            XmlElement root = TailReadPart(types, token); const string ns = "http://schemas.openxmlformats.org/package/2006/content-types";
            if (!TailIs(root, ns, "Types")) throw TailUnsupported("内容类型根节点");
            foreach (XmlElement declaration in TailChildren(root))
            {
                token.ThrowIfCancellationRequested();
                if (declaration.NamespaceURI != ns || (declaration.LocalName != "Default" && declaration.LocalName != "Override")) throw TailUnsupported("未知内容类型声明");
                string type = declaration.GetAttribute("ContentType").Trim();
                const string prefix = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
                if (String.Equals(type, prefix + "revisionHeaders+xml", StringComparison.OrdinalIgnoreCase) ||
                    String.Equals(type, prefix + "revisionLog+xml", StringComparison.OrdinalIgnoreCase) ||
                    String.Equals(type, prefix + "userNames+xml", StringComparison.OrdinalIgnoreCase))
                    throw TailUnsupported("修订历史内容类型「" + type + "」（即使关系缺失也必须保留）");
                string part = declaration.GetAttribute("PartName").TrimStart('/');
                if (declaration.LocalName == "Override" && (TailRevisionPartPath(part, "xl/") || TailRevisionPartPath(part, folder)))
                    throw TailUnsupported("修订历史部件声明「" + part + "」");
            }
        }
        private static bool TailRevisionPartPath(string path, string folder)
        {
            if (!path.StartsWith(folder, StringComparison.OrdinalIgnoreCase)) return false;
            string local = path.Substring(folder.Length);
            if (local.StartsWith("revisions/", StringComparison.OrdinalIgnoreCase)) return true;
            if (local.IndexOf('/') >= 0) return false;
            return String.Equals(local, "revisionHeaders.xml", StringComparison.OrdinalIgnoreCase) ||
                String.Equals(local, "userNames.xml", StringComparison.OrdinalIgnoreCase) ||
                (local.StartsWith("revisionLog", StringComparison.OrdinalIgnoreCase) && local.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
        }
        private static void AssertTailHeaderSafety(OoxmlHeaderSession session, SimpleSheet selected, TailHeaderEditPlan plan, CancellationToken token)
        {
            session.Tail = new TailHeaderState();
            TailAssertNoRevisionParts(session, token);
            Dictionary<string, HeaderRelation> bookRelations = TailRelations(session, HeaderRelationshipsPath(session.WorkbookPath), session.WorkbookPath, token);
            int chains = 0; string actualChain = null;
            foreach (ZipArchiveEntry entry in session.Archive.Entries)
            {
                token.ThrowIfCancellationRequested(); string name = entry.FullName;
                if (!(name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || name.EndsWith("/", StringComparison.Ordinal))) throw TailUnsupported("宏、VML、图像或二进制附加部件「" + name + "」");
                if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string owner = HeaderRelationshipOwner(name);
                foreach (HeaderRelation relation in TailRelations(session, name, owner, token).Values)
                {
                    if (relation.External) throw TailUnsupported("外部关系");
                    if (TailRelationshipType(relation.Type, "calcChain"))
                    {
                        if (owner != session.WorkbookPath || ++chains > 1) throw TailUnsupported("不唯一或不属于工作簿的计算链关系"); actualChain = relation.Target;
                    }
                    else if (!HeaderSafeRelation(relation.Type)) throw TailUnsupported("图形、批注、表格、修订记录或未知关系「" + relation.Type + "」");
                    if (!session.Entries.ContainsKey(relation.Target)) throw new InvalidDataException("OOXML关系指向缺失的部件。");
                }
            }
            if (!String.Equals(actualChain, session.CalcChainPath, StringComparison.Ordinal)) throw new InvalidDataException("计算链关系不一致。");
            XmlElement workbook = TailReadPart(session.Entries[session.WorkbookPath], token);
            if (!TailMain(workbook, "workbook")) throw TailUnsupported("工作簿根节点");
            TailCheckGenericAttributes(workbook);
            XmlElement sheets = null;
            foreach (XmlElement child in TailChildren(workbook)) if (TailMain(child, "sheets")) { if (sheets != null) throw new InvalidDataException("重复sheets。"); sheets = child; }
            if (sheets == null) throw new InvalidDataException("工作簿缺少sheets。");
            HashSet<int> ids = new HashSet<int>(); HashSet<string> names = new HashSet<string>(StringComparer.Ordinal); HashSet<string> paths = new HashSet<string>(StringComparer.Ordinal);
            foreach (XmlElement sheet in TailChildren(sheets))
            {
                if (!TailMain(sheet, "sheet")) throw TailUnsupported("工作表绑定节点"); TailEmpty(sheet);
                TailCheckGenericAttributes(sheet);
                int id = ParseInt(sheet.GetAttribute("sheetId"), 1, Int32.MaxValue, "sheetId"); string name = sheet.GetAttribute("name");
                string relId = sheet.GetAttribute("id", TailDocRel); if (relId.Length == 0) relId = sheet.GetAttribute("id", "http://purl.oclc.org/ooxml/officeDocument/relationships");
                HeaderRelation relation;
                if (!ids.Add(id) || !names.Add(name) || !bookRelations.TryGetValue(relId, out relation) || relation.External || !TailRelationshipType(relation.Type, "worksheet") || !paths.Add(relation.Target) || !session.SheetPaths.Contains(relation.Target)) throw new InvalidDataException("工作表sheetId/名称/关系不唯一或不匹配。");
                session.Tail.Sheets.Add(new TailSheetBinding { Id = id, Name = name, Path = relation.Target });
                if (relation.Target == session.SheetPath) { if (name != selected.SheetName) throw new InvalidDataException("所选工作表绑定不一致。"); session.Tail.SelectedId = id; }
            }
            if (session.Tail.SelectedId == 0 || paths.Count != session.SheetPaths.Count) throw new InvalidDataException("工作表绑定不完整。");
            string beforeBook = TailCanonical(workbook, token);
            TailMapWorkbook(workbook, session, plan, token);
            session.TailWorkbookChanged = beforeBook != TailCanonical(workbook, token);
            foreach (TailSheetBinding sheet in session.Tail.Sheets) TailScanSheet(session, sheet, selected, plan, token);
            if (session.CalcChainPath != null)
            {
                XmlElement chain = TailReadPart(session.Entries[session.CalcChainPath], token);
                TailCheckChain(chain, session.Tail, token);
                session.TailCalcChainChanged = session.Tail.RemovedFormulas.Count > 0;
            }
            if (session.LastStoredColumn > plan.Headers.Count) session.Tail.SheetChanged = true;
        }
        private static void TailCheckGenericAttributes(XmlElement element)
        { using (XmlNodeReader reader = new XmlNodeReader(element)) { reader.Read(); HeaderCheckMetadataAttributes(reader, true); } }
        private static void TailScanSheet(OoxmlHeaderSession session, TailSheetBinding binding, SimpleSheet selected, TailHeaderEditPlan plan, CancellationToken token)
        {
            bool target = binding.Path == session.SheetPath, data = false;
            using (XmlReader reader = HeaderReader(session.Entries[binding.Path], token))
            {
                reader.MoveToContent(); if (reader.LocalName != "worksheet" || !SpreadsheetNamespace(reader.NamespaceURI)) throw TailUnsupported("工作表根节点");
                HeaderCheckMetadataAttributes(reader, target); int depth = reader.Depth; reader.Read();
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType != XmlNodeType.Element) { reader.Read(); continue; }
                    if (reader.Depth != depth + 1) throw new InvalidDataException("工作表元数据层级错误。");
                    if (reader.LocalName == "sheetData" && SpreadsheetNamespace(reader.NamespaceURI))
                    { if (data) throw new InvalidDataException("重复sheetData。"); data = true; TailScanData(reader, binding, target, selected.HeaderRow, plan, session.Tail, token); reader.Read(); continue; }
                    XmlElement element = TailReadElement(reader, token); string before = target ? TailCanonical(element, token) : null;
                    bool retain;
                    if (!target && (!SpreadsheetNamespace(element.NamespaceURI) || element.LocalName == "extLst" ||
                        ("|conditionalFormatting|dataValidations|sortState|autoFilter|dimension|cols|sheetViews|sheetPr|sheetFormatPr|printOptions|pageMargins|pageSetup|headerFooter|phoneticPr|").IndexOf("|" + element.LocalName + "|", StringComparison.Ordinal) < 0))
                    { TailCheckUnselectedMetadata(element, token); retain = true; }
                    else retain = TailMapSheetChild(element, session, selected, plan, target, token);
                    if (target && (!retain || before != TailCanonical(element, token))) session.Tail.SheetChanged = true;
                }
            }
            if (!data) throw new InvalidDataException("工作表缺少sheetData。");
        }
        private static void TailCheckUnselectedMetadata(XmlElement element, CancellationToken token)
        {
            // Unselected parts are copied byte-for-byte; inspect every descendant rather than admitting extension URIs.
            using (XmlNodeReader reader = new XmlNodeReader(element))
            {
                while (reader.Read())
                {
                    token.ThrowIfCancellationRequested(); if (reader.NodeType != XmlNodeType.Element) continue;
                    string local = reader.LocalName;
                    HeaderCheckMetadataAttributes(reader, false);
                    if (HeaderCoordinateMetadataName(local) ||
                        ("|mergeCells|drawing|legacyDrawing|legacyDrawingHF|tableParts|sortState|rowBreaks|colBreaks|ignoredErrors|protectedRanges|scenarios|customSheetViews|pivotTableParts|oleObjects|controls|webPublishItems|cellWatches|smartTags|").IndexOf("|" + local + "|", StringComparison.Ordinal) >= 0)
                        throw TailUnsupported("未选工作表扩展关联节点「" + reader.Name + "」");
                    if (!reader.MoveToFirstAttribute()) continue;
                    try
                    {
                        do
                        {
                            if (reader.Prefix == "xmlns" || reader.Name == "xmlns") continue;
                            if (HeaderCoordinateMetadataName(reader.LocalName)) throw TailUnsupported("未选工作表扩展引用属性「" + reader.Name + "」");
                        } while (reader.MoveToNextAttribute());
                    }
                    finally { reader.MoveToElement(); }
                }
            }
        }
        private static void TailScanData(XmlReader parent, TailSheetBinding binding, bool target, int headerRow, TailHeaderEditPlan plan, TailHeaderState state, CancellationToken token)
        {
            using (XmlReader reader = parent.ReadSubtree())
            {
                int row = 0, previous = 0, column = -1, next = 0, cellDepth = -1; bool formula = false; reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType != XmlNodeType.Element) { reader.Read(); continue; }
                    string local = reader.LocalName;
                    if (!SpreadsheetNamespace(reader.NamespaceURI)) throw TailUnsupported("数据区域中的扩展「" + reader.Name + "」");
                    HeaderCheckMetadataAttributes(reader, true);
                    if (local == "row")
                    { row = reader.GetAttribute("r") == null ? previous + 1 : ParseInt(reader.GetAttribute("r"), 1, ExcelRows, "行坐标"); previous = row; next = 0; cellDepth = -1; }
                    else if (local == "c")
                    {
                        column = next; int parsedRow; string reference = reader.GetAttribute("r");
                        if (reference != null) { ParseReference(reference, out column, out parsedRow); if (parsedRow != row) throw new InvalidDataException("单元格行坐标不一致。"); }
                        if (row < 1 || column < next || column >= ExcelColumns) throw new InvalidDataException("单元格顺序无效。"); next = column + 1; cellDepth = reader.Depth; formula = false; if (target && column >= plan.Headers.Count) state.SheetChanged = true;
                    }
                    else if (local == "f")
                    {
                        if (cellDepth < 0 || reader.Depth != cellDepth + 1 || formula) throw TailUnsupported("嵌套或重复公式"); formula = true;
                        if (target && row == headerRow && column < plan.Headers.Count) throw TailUnsupported("待重写表头中的公式");
                        XmlElement element = TailReadElement(reader, token); TailAttributes(element, "t", false);
                        if (element.HasAttribute("t") && element.GetAttribute("t") != "normal") throw TailUnsupported("共享、数组或数据表公式");
                        string expression = TailText(element); if (!new TailArithmetic(expression).Valid()) throw TailUnsupported("非纯数字四则运算公式");
                        string key = TailFormulaKey(binding.Id, column, row); if (!state.Formulas.Add(key)) throw new InvalidDataException("公式坐标重复。");
                        if (target && column >= plan.Headers.Count) state.RemovedFormulas.Add(key); continue;
                    }
                    else if (("|sheetData|v|is|t|r|rPr|rFont|charset|family|b|i|strike|outline|shadow|condense|extend|color|sz|u|vertAlign|scheme|rPh|phoneticPr|").IndexOf("|" + local + "|", StringComparison.Ordinal) < 0) throw TailUnsupported("数据区域节点「" + local + "」");
                    reader.Read();
                }
            }
        }
        private static string TailFormulaKey(int sheetId, int column, int row)
        { return sheetId.ToString(CultureInfo.InvariantCulture) + ":" + ColumnName(column) + row.ToString(CultureInfo.InvariantCulture); }
        private sealed class TailArithmetic
        {
            private readonly string text; private int position, depth;
            internal TailArithmetic(string value) { text = value ?? ""; }
            internal bool Valid() { if (text.Length == 0 || text.Length > 8192) return false; bool result = Expression(); White(); return result && position == text.Length; }
            private void White() { while (position < text.Length && Char.IsWhiteSpace(text[position])) position++; }
            private bool Take(char value) { White(); if (position < text.Length && text[position] == value) { position++; return true; } return false; }
            private bool Expression() { if (!Product()) return false; while (true) { White(); if (position >= text.Length || (text[position] != '+' && text[position] != '-')) return true; position++; if (!Product()) return false; } }
            private bool Product() { if (!Factor()) return false; while (true) { White(); if (position >= text.Length || (text[position] != '*' && text[position] != '/')) return true; position++; if (!Factor()) return false; } }
            private bool Factor()
            {
                White(); if (position < text.Length && (text[position] == '+' || text[position] == '-')) { position++; White(); }
                if (Take('(')) { if (++depth > 128) return false; bool value = Expression() && Take(')'); depth--; return value; }
                int digits = 0; while (position < text.Length && text[position] >= '0' && text[position] <= '9') { position++; digits++; }
                if (position < text.Length && text[position] == '.') { position++; while (position < text.Length && text[position] >= '0' && text[position] <= '9') { position++; digits++; } }
                return digits > 0;
            }
        }
        private static void TailMapWorkbook(XmlElement workbook, OoxmlHeaderSession session, TailHeaderEditPlan plan, CancellationToken token)
        {
            bool pointer = false, names = false, extension = false, alternate = false;
            foreach (XmlElement child in TailChildren(workbook))
            {
                token.ThrowIfCancellationRequested();
                if (TailIs(child, HeaderMcNamespace, "AlternateContent"))
                { if (alternate) throw TailUnsupported("重复AlternateContent"); alternate = true; TailCheckAbsolutePath(child); continue; }
                if (TailIs(child, HeaderRevisionNamespace, "revisionPtr"))
                {
                    if (pointer) throw TailUnsupported("重复revisionPtr"); pointer = true; TailCheckRevision(child); workbook.RemoveChild(child);
                    const string warning = "写回将重置工作簿的修订/共同编辑保存标记（revisionPtr）；原文件的完整备份将保留。若需保留共同编辑会话，请取消并在Excel中处理。";
                    if (!plan.Warnings.Contains(warning)) plan.Warnings.Add(warning); continue;
                }
                if (!SpreadsheetNamespace(child.NamespaceURI)) throw TailUnsupported("工作簿扩展「" + child.Name + "」");
                if (child.LocalName == "definedNames")
                {
                    if (names) throw new InvalidDataException("重复definedNames。"); names = true; TailAttributes(child, "", false); HashSet<int> bindings = new HashSet<int>();
                    foreach (XmlElement name in TailChildren(child))
                    {
                        if (!TailMain(name, "definedName")) throw TailUnsupported("未知名称节点"); TailAttributes(name, "name|localSheetId|hidden", false); TailBoolean(name, "hidden");
                        if (name.GetAttribute("name") != "_xlnm._FilterDatabase" || !name.HasAttribute("localSheetId")) throw TailUnsupported("非局部筛选数据库的定义名称");
                        int index = ParseInt(name.GetAttribute("localSheetId"), 0, session.Tail.Sheets.Count - 1, "名称所属工作表");
                        if (!bindings.Add(index)) throw new InvalidDataException("同一工作表的筛选数据库名称重复。");
                        string prefix, range; TailNameRange(TailText(name), session.Tail.Sheets[index].Name, out prefix, out range);
                        if (session.Tail.Sheets[index].Path != session.SheetPath) continue;
                        string mapped = TailIntersect(range, plan.Headers.Count);
                        if (mapped.Length == 0) child.RemoveChild(name); else name.InnerText = prefix + TailAbsoluteRange(mapped);
                    }
                    if (TailChildren(child).Count == 0) workbook.RemoveChild(child);
                    continue;
                }
                if (child.LocalName == "extLst")
                { if (extension) throw new InvalidDataException("重复extLst。"); extension = true; TailCheckCalcFeatures(child); continue; }
                if (("|fileVersion|workbookPr|bookViews|sheets|calcPr|").IndexOf("|" + child.LocalName + "|", StringComparison.Ordinal) < 0) throw TailUnsupported("工作簿结构「" + child.LocalName + "」");
                TailGenericTree(child, child.LocalName == "bookViews" ? "bookViews|workbookView" : child.LocalName == "sheets" ? "sheets|sheet" : child.LocalName, token);
            }
        }
        private static void TailCheckAbsolutePath(XmlElement root)
        {
            TailAttributes(root, "", false); List<XmlElement> branches = TailChildren(root);
            if (branches.Count < 1 || branches.Count > 2 || !TailIs(branches[0], HeaderMcNamespace, "Choice")) throw TailUnsupported("absPath兼容分支");
            XmlElement choice = branches[0]; TailAttributes(choice, "Requires", false);
            if (choice.GetAttribute("Requires") != "x15" || choice.GetNamespaceOfPrefix("x15") != TailX15) throw TailUnsupported("absPath的Requires命名空间");
            List<XmlElement> content = TailChildren(choice);
            if (content.Count != 1 || !TailIs(content[0], TailAbs, "absPath")) throw TailUnsupported("absPath内容");
            TailAttributes(content[0], "url", false); TailEmpty(content[0]);
            if (!content[0].HasAttribute("url")) throw new InvalidDataException("absPath缺少url。");
            if (branches.Count == 2) { if (!TailIs(branches[1], HeaderMcNamespace, "Fallback")) throw TailUnsupported("absPath的Fallback"); TailAttributes(branches[1], "", false); TailEmpty(branches[1]); }
        }
        private static void TailCheckRevision(XmlElement pointer)
        {
            TailEmpty(pointer);
            foreach (XmlAttribute attr in pointer.Attributes)
            {
                if (attr.Name == "xmlns" || attr.Prefix == "xmlns") continue;
                if (attr.NamespaceURI.Length == 0 && (attr.LocalName == "revIDLastSave" || attr.LocalName == "documentId")) continue;
                if (attr.NamespaceURI == "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6" && (attr.LocalName == "coauthVersionLast" || attr.LocalName == "coauthVersionMax")) continue;
                if (attr.NamespaceURI == "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10" && attr.LocalName == "uidLastSave") continue;
                throw TailUnsupported("revisionPtr属性「" + attr.Name + "」");
            }
            long revision;
            if (!pointer.HasAttribute("documentId") || pointer.GetAttribute("documentId").Length == 0 || !Int64.TryParse(pointer.GetAttribute("revIDLastSave"), NumberStyles.None, CultureInfo.InvariantCulture, out revision) || revision < 0) throw new InvalidDataException("revisionPtr保存标记无效。");
        }
        private static void TailCheckCalcFeatures(XmlElement root)
        {
            TailAttributes(root, "", false);
            foreach (XmlElement ext in TailChildren(root))
            {
                if (!TailMain(ext, "ext")) throw TailUnsupported("工作簿扩展节点"); TailAttributes(ext, "uri", false);
                if (!String.Equals(ext.GetAttribute("uri"), TailCalcUri, StringComparison.OrdinalIgnoreCase)) throw TailUnsupported("工作簿扩展URI「" + ext.GetAttribute("uri") + "」");
                List<XmlElement> content = TailChildren(ext); if (content.Count != 1 || !TailIs(content[0], TailCalc, "calcFeatures")) throw TailUnsupported("calcFeatures结构");
                TailAttributes(content[0], "", false); HashSet<string> features = new HashSet<string>(StringComparer.Ordinal);
                foreach (XmlElement feature in TailChildren(content[0]))
                {
                    if (!TailIs(feature, TailCalc, "feature")) throw TailUnsupported("calcFeatures子节点"); TailAttributes(feature, "name", false); TailEmpty(feature);
                    string name = feature.GetAttribute("name");
                    if (("|microsoft.com:RD|microsoft.com:Single|microsoft.com:FV|microsoft.com:CNMTM|microsoft.com:LET_WF|microsoft.com:LAMBDA_WF|microsoft.com:ARRAYTEXT_WF|").IndexOf("|" + name + "|", StringComparison.Ordinal) < 0 || !features.Add(name)) throw TailUnsupported("未确认的计算功能标记「" + name + "」");
                }
            }
        }
        private static void TailGenericTree(XmlElement element, string allowed, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!SpreadsheetNamespace(element.NamespaceURI) || ("|" + allowed + "|").IndexOf("|" + element.LocalName + "|", StringComparison.Ordinal) < 0) throw TailUnsupported("元数据子节点「" + element.Name + "」");
            TailCheckGenericAttributes(element);
            foreach (XmlElement child in TailChildren(element)) TailGenericTree(child, allowed, token);
        }
        private static void TailNameRange(string value, string sheetName, out string prefix, out string range)
        {
            int bang = -1; string actualName;
            if (value.Length > 0 && value[0] == (char)39)
            {
                StringBuilder name = new StringBuilder(); int index = 1; bool closed = false;
                while (index < value.Length)
                {
                    char current = value[index++]; if (current != (char)39) { name.Append(current); continue; }
                    if (index < value.Length && value[index] == (char)39) { name.Append((char)39); index++; continue; }
                    if (index >= value.Length || value[index] != '!') break; bang = index; closed = true; break;
                }
                if (!closed) throw TailUnsupported("非简单绝对筛选区域"); actualName = name.ToString();
            }
            else
            {
                bang = value.IndexOf('!'); if (bang < 1) throw TailUnsupported("缺少工作表的筛选区域"); actualName = value.Substring(0, bang);
                foreach (char character in actualName) if (!(Char.IsLetterOrDigit(character) || character == '_' || character == '.')) throw TailUnsupported("未引号包围的工作表名称");
            }
            if (actualName != sheetName) throw TailUnsupported("定义名称与localSheetId不匹配");
            prefix = value.Substring(0, bang + 1); string absolute = value.Substring(bang + 1); string[] endpoints = absolute.Split(':');
            if (endpoints.Length != 1 && endpoints.Length != 2) throw TailUnsupported("多区域筛选数据库");
            List<string> relative = new List<string>();
            foreach (string endpoint in endpoints)
            {
                int index = 1; if (endpoint.Length < 4 || endpoint[0] != '$') throw TailUnsupported("非绝对筛选数据库");
                while (index < endpoint.Length && endpoint[index] >= 'A' && endpoint[index] <= 'Z') index++;
                if (index == 1 || index >= endpoint.Length || endpoint[index] != '$') throw TailUnsupported("筛选数据库坐标");
                string plain = endpoint.Substring(1, index - 1) + endpoint.Substring(index + 1); int column, row; ParseReference(plain, out column, out row); relative.Add(plain);
            }
            range = String.Join(":", relative.ToArray()); int c1, r1, c2, r2; HeaderRange(range, out c1, out r1, out c2, out r2);
        }
        private static string TailAbsoluteRange(string value)
        {
            string[] endpoints = value.Split(':');
            for (int i = 0; i < endpoints.Length; i++) { int column, row; ParseReference(endpoints[i], out column, out row); endpoints[i] = "$" + ColumnName(column) + "$" + row.ToString(CultureInfo.InvariantCulture); }
            return String.Join(":", endpoints);
        }
        private static string TailIntersect(string value, int keep)
        {
            string[] ranges = value.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries); if (ranges.Length == 0) throw new InvalidDataException("规则范围为空。");
            List<string> retained = new List<string>();
            foreach (string range in ranges)
            {
                int c1, r1, c2, r2; HeaderRange(range, out c1, out r1, out c2, out r2);
                if (c1 >= keep) continue; c2 = Math.Min(c2, keep - 1);
                string first = ColumnName(c1) + r1.ToString(CultureInfo.InvariantCulture);
                retained.Add(range.IndexOf(':') < 0 ? first : first + ":" + ColumnName(c2) + r2.ToString(CultureInfo.InvariantCulture));
            }
            return String.Join(" ", retained.ToArray());
        }
        private static bool TailMapSheetChild(XmlElement element, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, bool target, CancellationToken token)
        {
            if (!SpreadsheetNamespace(element.NamespaceURI)) throw TailUnsupported("工作表扩展节点「" + element.Name + "」");
            int keep = target ? plan.Headers.Count : ExcelColumns; string local = element.LocalName;
            if (local == "conditionalFormatting") return TailMapFormatting(element, keep);
            if (local == "dataValidations") { TailMapValidations(element, keep, false); return TailChildren(element).Count > 0; }
            if (local == "extLst") { bool originallyEmpty = TailChildren(element).Count == 0; TailMapValidationExtensions(element, keep); return originallyEmpty || TailChildren(element).Count > 0; }
            if (local == "sortState") { TailMapSort(element, keep); return true; }
            if (local == "autoFilter") return TailMapFilter(element, keep, token);
            if (local == "dimension")
            {
                TailAttributes(element, "ref", false); TailEmpty(element); int c1, r1, c2, r2; HeaderRange(element.GetAttribute("ref"), out c1, out r1, out c2, out r2);
                if (target && (c1 != 0 || r1 != 1 || c2 + 1 != keep || r2 < selected.HeaderRow || r2 < session.LastRow)) element.SetAttribute("ref", "A1:" + ColumnName(keep - 1) + Math.Max(r2, Math.Max(selected.HeaderRow, session.LastRow)).ToString(CultureInfo.InvariantCulture)); return true;
            }
            if (local == "cols")
            {
                TailAttributes(element, "", false); int previous = 0;
                foreach (XmlElement col in TailChildren(element))
                {
                    if (!TailMain(col, "col")) throw TailUnsupported("cols子节点");
                    TailAttributes(col, "min|max|width|style|hidden|bestFit|customWidth|phonetic|outlineLevel|collapsed", false); TailEmpty(col);
                    int min = ParseInt(col.GetAttribute("min"), 1, ExcelColumns, "列范围"), max = ParseInt(col.GetAttribute("max"), min, ExcelColumns, "列范围");
                    if (min <= previous) throw new InvalidDataException("列范围重复或乱序。"); previous = max;
                    if (target) { if (min > keep) element.RemoveChild(col); else col.SetAttribute("max", Math.Min(max, keep).ToString(CultureInfo.InvariantCulture)); }
                }
                return TailChildren(element).Count > 0;
            }
            if (local == "sheetViews")
            {
                TailGenericTree(element, "sheetViews|sheetView|pane|selection", token);
                foreach (XmlElement sheetView in TailChildren(element))
                {
                    if (!TailMain(sheetView, "sheetView")) throw TailUnsupported("sheetViews结构"); HeaderViewState view = new HeaderViewState();
                    using (XmlNodeReader reader = new XmlNodeReader(sheetView)) { reader.Read(); HeaderViewChanges(reader, selected, plan, false, view); }
                    foreach (XmlElement child in TailChildren(sheetView))
                    {
                        if (child.LocalName != "pane" && child.LocalName != "selection") throw TailUnsupported("视图结构");
                        Dictionary<string, string> changes; using (XmlNodeReader reader = new XmlNodeReader(child)) { reader.Read(); changes = HeaderViewChanges(reader, selected, plan, false, view); }
                        if (!target) continue;
                        if (child.LocalName == "pane" && view.RemovePane) { sheetView.RemoveChild(child); continue; }
                        foreach (KeyValuePair<string, string> change in changes) { if (change.Value == null) child.RemoveAttribute(change.Key); else child.SetAttribute(change.Key, change.Value); }
                    }
                    if (target && sheetView.HasAttribute("topLeftCell")) sheetView.SetAttribute("topLeftCell", TailViewRange(sheetView.GetAttribute("topLeftCell"), keep));
                }
                return true;
            }
            string allowed = local == "sheetPr" ? "sheetPr|tabColor|outlinePr|pageSetUpPr" : local == "headerFooter" ? "headerFooter|oddHeader|oddFooter|evenHeader|evenFooter|firstHeader|firstFooter" : local;
            if (("|sheetPr|sheetFormatPr|printOptions|pageMargins|pageSetup|headerFooter|phoneticPr|").IndexOf("|" + local + "|", StringComparison.Ordinal) < 0) throw TailUnsupported("工作表关联结构「" + local + "」");
            if (local == "headerFooter") TailCheckHeaderFooter(element, token); else TailGenericTree(element, allowed, token);
            if (local == "phoneticPr") { TailAttributes(element, "fontId|type|alignment", false); TailEmpty(element); }
            return true;
        }
        private static string TailViewRange(string value, int keep)
        {
            string[] ranges = value.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < ranges.Length; i++)
            {
                int c1, r1, c2, r2; HeaderRange(ranges[i], out c1, out r1, out c2, out r2);
                ranges[i] = ColumnName(Math.Min(c1, keep - 1)) + r1.ToString(CultureInfo.InvariantCulture) + (ranges[i].IndexOf(':') < 0 ? "" : ":" + ColumnName(Math.Min(c2, keep - 1)) + r2.ToString(CultureInfo.InvariantCulture));
            }
            return String.Join(" ", ranges);
        }
        private static void TailCheckHeaderFooter(XmlElement element, CancellationToken token)
        {
            TailCheckGenericAttributes(element);
            foreach (XmlElement child in TailChildren(element))
            {
                token.ThrowIfCancellationRequested(); if (!SpreadsheetNamespace(child.NamespaceURI) || ("|oddHeader|oddFooter|evenHeader|evenFooter|firstHeader|firstFooter|").IndexOf("|" + child.LocalName + "|", StringComparison.Ordinal) < 0) throw TailUnsupported("页眉页脚子节点"); TailAttributes(child, "", false); TailText(child);
            }
        }
        private static bool TailMapFormatting(XmlElement element, int keep)
        {
            TailAttributes(element, "sqref|pivot", false); TailBoolean(element, "pivot");
            List<XmlElement> rules = TailChildren(element); if (rules.Count == 0) throw TailUnsupported("空条件格式");
            foreach (XmlElement rule in rules)
            {
                if (!TailMain(rule, "cfRule")) throw TailUnsupported("条件格式子节点");
                TailAttributes(rule, "type|dxfId|priority|stopIfTrue", false); TailEmpty(rule); TailBoolean(rule, "stopIfTrue");
                string type = rule.GetAttribute("type"); if (type != "duplicateValues" && type != "uniqueValues") throw TailUnsupported("非重复/唯一值条件格式");
                ParseInt(rule.GetAttribute("priority"), 1, Int32.MaxValue, "条件格式优先级");
                if (rule.HasAttribute("dxfId")) ParseInt(rule.GetAttribute("dxfId"), 0, Int32.MaxValue, "条件格式样式");
            }
            string mapped = TailIntersect(element.GetAttribute("sqref"), keep); if (mapped.Length == 0) return false;
            element.SetAttribute("sqref", mapped); return true;
        }
        private static void TailCheckListLiteral(string text)
        {
            if (text.Length < 2 || text.Length > 32767 || text[0] != '"' || text[text.Length - 1] != '"') throw TailUnsupported("不是引号包围的常量列表");
            for (int i = 1; i < text.Length - 1; i++) if (text[i] == '"')
            { if (i + 1 >= text.Length - 1 || text[i + 1] != '"') throw TailUnsupported("常量列表中的未转义引号"); i++; }
        }
        private static void TailMapValidations(XmlElement element, int keep, bool extended)
        {
            TailAttributes(element, "count|disablePrompts|xWindow|yWindow", false); TailBoolean(element, "disablePrompts");
            List<XmlElement> nodes = TailChildren(element); if (element.HasAttribute("count") && ParseInt(element.GetAttribute("count"), 0, Int32.MaxValue, "数据验证数量") != nodes.Count) throw new InvalidDataException("数据验证count与节点数不一致。");
            int retained = 0;
            foreach (XmlElement validation in nodes)
            {
                if (extended ? !TailIs(validation, TailX14, "dataValidation") : !TailMain(validation, "dataValidation")) throw TailUnsupported("数据验证子节点");
                TailAttributes(validation, "type|errorStyle|imeMode|operator|allowBlank|showDropDown|showInputMessage|showErrorMessage|errorTitle|error|promptTitle|prompt" + (extended ? "" : "|sqref"), true);
                if (validation.GetAttribute("type") != "list") throw TailUnsupported("非常量列表数据验证");
                foreach (string flag in new string[] { "allowBlank", "showDropDown", "showInputMessage", "showErrorMessage" }) TailBoolean(validation, flag);
                XmlElement formula = null, ranges = null;
                foreach (XmlElement child in TailChildren(validation))
                {
                    if (extended && TailIs(child, TailXm, "sqref") && ranges == null) { TailAttributes(child, "", false); ranges = child; continue; }
                    if ((extended ? TailIs(child, TailX14, "formula1") : TailMain(child, "formula1")) && formula == null) { formula = child; continue; }
                    throw TailUnsupported("数据验证未知或重复公式/范围");
                }
                if (formula == null || (extended && ranges == null)) throw new InvalidDataException("常量列表数据验证缺少公式或范围。");
                TailAttributes(formula, "", false); string literal;
                if (extended)
                {
                    List<XmlElement> values = TailChildren(formula); if (values.Count != 1 || !TailIs(values[0], TailXm, "f")) throw TailUnsupported("x14公式结构");
                    TailAttributes(values[0], "", false); literal = TailText(values[0]);
                }
                else literal = TailText(formula);
                TailCheckListLiteral(literal);
                string mapped = TailIntersect(extended ? TailText(ranges) : validation.GetAttribute("sqref"), keep);
                if (mapped.Length == 0) { element.RemoveChild(validation); continue; }
                if (extended) ranges.InnerText = mapped; else validation.SetAttribute("sqref", mapped); retained++;
            }
            element.SetAttribute("count", retained.ToString(CultureInfo.InvariantCulture));
        }
        private static void TailMapValidationExtensions(XmlElement element, int keep)
        {
            TailAttributes(element, "", false); bool seen = false;
            foreach (XmlElement ext in TailChildren(element))
            {
                if (!TailMain(ext, "ext")) throw TailUnsupported("工作表扩展节点"); TailAttributes(ext, "uri", false);
                if (seen || !String.Equals(ext.GetAttribute("uri"), TailValidationUri, StringComparison.OrdinalIgnoreCase)) throw TailUnsupported("工作表扩展节点「ext」（URI：" + ext.GetAttribute("uri") + "）"); seen = true;
                List<XmlElement> nodes = TailChildren(ext); if (nodes.Count != 1 || !TailIs(nodes[0], TailX14, "dataValidations")) throw TailUnsupported("x14数据验证扩展结构");
                TailMapValidations(nodes[0], keep, true);
                if (TailChildren(nodes[0]).Count == 0) element.RemoveChild(ext);
            }
        }
        private static void TailMapSort(XmlElement element, int keep)
        {
            TailAttributes(element, "ref|columnSort|caseSensitive|sortMethod", false); TailBoolean(element, "columnSort"); TailBoolean(element, "caseSensitive");
            if (element.GetAttribute("columnSort") == "1" || element.GetAttribute("columnSort") == "true") throw TailUnsupported("按列排序");
            if (element.HasAttribute("sortMethod") && element.GetAttribute("sortMethod") != "pinYin" && element.GetAttribute("sortMethod") != "stroke") throw TailUnsupported("未知排序方式");
            int c1, r1, c2, r2; HeaderRange(element.GetAttribute("ref"), out c1, out r1, out c2, out r2);
            if (c1 >= keep) throw TailUnsupported("全部位于删除区域的排序范围");
            if (TailChildren(element).Count == 0) throw TailUnsupported("没有排序键的排序状态");
            foreach (XmlElement key in TailChildren(element))
            {
                if (!TailMain(key, "sortCondition")) throw TailUnsupported("排序子节点"); TailAttributes(key, "ref|descending|sortBy", false); TailEmpty(key); TailBoolean(key, "descending");
                if (key.HasAttribute("sortBy") && key.GetAttribute("sortBy") != "value") throw TailUnsupported("非按值排序");
                int a, b, c, d; HeaderRange(key.GetAttribute("ref"), out a, out b, out c, out d);
                if (a != c || a >= keep || a < c1 || a > c2 || b < r1 || d > r2) throw TailUnsupported("被删除、跨列或超出排序区域的排序键");
            }
            element.SetAttribute("ref", TailIntersect(element.GetAttribute("ref"), keep));
        }
        private static bool TailMapFilter(XmlElement element, int keep, CancellationToken token)
        {
            TailAttributes(element, "ref", true); int c1, r1, c2, r2; HeaderRange(element.GetAttribute("ref"), out c1, out r1, out c2, out r2);
            string mapped = TailIntersect(element.GetAttribute("ref"), keep);
            foreach (XmlElement child in TailChildren(element))
            {
                token.ThrowIfCancellationRequested();
                if (TailMain(child, "sortState")) { TailMapSort(child, keep); continue; }
                // Filter criteria carry their own value semantics; unknown variants are not guessed.
                throw TailUnsupported("筛选条件子结构「" + child.Name + "」");
            }
            if (mapped.Length == 0) return false; element.SetAttribute("ref", mapped); return true;
        }
        private static void TailCheckChain(XmlElement chain, TailHeaderState state, CancellationToken token)
        {
            if (!TailMain(chain, "calcChain")) throw TailUnsupported("计算链根节点"); TailAttributes(chain, "", false);
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal); int sheet = 0;
            foreach (XmlElement cell in TailChildren(chain))
            {
                token.ThrowIfCancellationRequested(); if (!TailMain(cell, "c")) throw TailUnsupported("计算链子节点");
                TailAttributes(cell, "r|i|s|l|t|a", false); TailEmpty(cell);
                if (cell.HasAttribute("i")) sheet = ParseInt(cell.GetAttribute("i"), 1, Int32.MaxValue, "计算链sheetId");
                if (sheet == 0) throw TailUnsupported("首项没有sheetId的计算链");
                foreach (string flag in new string[] { "s", "l", "t", "a" }) TailBoolean(cell, flag);
                int column, row; ParseReference(cell.GetAttribute("r"), out column, out row); string key = TailFormulaKey(sheet, column, row);
                if (!state.Formulas.Contains(key) || !seen.Add(key)) throw new InvalidDataException("计算链与真实公式坐标不一致或重复。");
            }
            if (!seen.SetEquals(state.Formulas)) throw new InvalidDataException("计算链未完整覆盖真实公式坐标。");
            if (seen.Count == 0 || seen.Count == state.RemovedFormulas.Count) throw TailUnsupported("删除后没有保留公式的计算链（需同步移除包关系）");
        }
        private static void TailMapChain(XmlElement chain, TailHeaderState state, CancellationToken token)
        {
            int sourceSheet = 0, outputSheet = 0;
            foreach (XmlElement cell in TailChildren(chain))
            {
                token.ThrowIfCancellationRequested(); if (cell.HasAttribute("i")) sourceSheet = ParseInt(cell.GetAttribute("i"), 1, Int32.MaxValue, "计算链sheetId");
                int column, row; ParseReference(cell.GetAttribute("r"), out column, out row);
                if (state.RemovedFormulas.Contains(TailFormulaKey(sourceSheet, column, row))) { chain.RemoveChild(cell); continue; }
                if (!cell.HasAttribute("i") && sourceSheet != outputSheet) cell.SetAttribute("i", sourceSheet.ToString(CultureInfo.InvariantCulture));
                outputSheet = sourceSheet;
            }
        }
        private static string TailCanonical(XmlElement element, CancellationToken token)
        {
            using (HeaderDigestStream digest = new HeaderDigestStream(Stream.Null))
            using (BufferedStream buffer = new BufferedStream(digest, 65536))
            using (BinaryWriter signature = new BinaryWriter(buffer, new UTF8Encoding(false), true))
            using (XmlNodeReader reader = new XmlNodeReader(element))
            { reader.Read(); HeaderCanonicalElement(reader, signature, null, token); signature.Flush(); buffer.Flush(); return digest.Finish(); }
        }
        private static void TailWritePart(XmlElement root, Stream output)
        {
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, NewLineHandling = NewLineHandling.Entitize })) root.WriteTo(writer);
        }
        private static void RewriteTailWorkbook(ZipArchiveEntry original, Stream output, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, OoxmlHeaderSession session, CancellationToken token)
        { XmlElement root = TailReadPart(original, token); TailMapWorkbook(root, session, (TailHeaderEditPlan)plan, token); TailWritePart(root, output); }
        private static void RewriteTailCalculationChain(ZipArchiveEntry original, Stream output, SimpleSheet selected, SimpleHeaderEditPlan plan, OoxmlHeaderSession session, CancellationToken token)
        { XmlElement root = TailReadPart(original, token); TailMapChain(root, session.Tail, token); TailWritePart(root, output); }
        private static void RewriteTailSheet(ZipArchiveEntry original, Stream output, SimpleSheet selected, SimpleHeaderEditPlan plan, OoxmlHeaderSession session, CancellationToken token)
        {
            using (XmlReader reader = HeaderReader(original, token))
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false, NewLineHandling = NewLineHandling.Entitize }))
            {
                bool header = false; int previous = 0, dataDepth = -1; reader.Read();
                while (!reader.EOF)
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType == XmlNodeType.Element && SpreadsheetNamespace(reader.NamespaceURI))
                    {
                        if (reader.Depth == 1 && reader.LocalName != "sheetData")
                        { XmlElement node = TailReadElement(reader, token); if (TailMapSheetChild(node, session, selected, plan, true, token)) node.WriteTo(writer); continue; }
                        if (reader.LocalName == "sheetData" && reader.Depth == 1)
                        {
                            dataDepth = reader.Depth; bool empty = reader.IsEmptyElement; string dataNamespace = reader.NamespaceURI; HeaderWriteStart(reader, writer, null, null); reader.Read();
                            if (empty) { HeaderWriteNewRow(writer, dataNamespace, selected.HeaderRow, plan.Headers); header = true; writer.WriteEndElement(); dataDepth = -1; }
                            continue;
                        }
                        if (reader.LocalName == "row" && dataDepth >= 0 && reader.Depth == dataDepth + 1)
                        {
                            int number = reader.GetAttribute("r") == null ? previous + 1 : ParseInt(reader.GetAttribute("r"), 1, ExcelRows, "行坐标"); previous = number;
                            if (!header && number > selected.HeaderRow) { HeaderWriteNewRow(writer, reader.NamespaceURI, selected.HeaderRow, plan.Headers); header = true; }
                            HeaderRewriteRow(reader, writer, number, number, plan, number == selected.HeaderRow, token); if (number == selected.HeaderRow) header = true; continue;
                        }
                    }
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == dataDepth)
                    { if (!header) { HeaderWriteNewRow(writer, reader.NamespaceURI, selected.HeaderRow, plan.Headers); header = true; } writer.WriteFullEndElement(); dataDepth = -1; reader.Read(); continue; }
                    HeaderWriteToken(reader, writer); reader.Read();
                }
                if (!header) throw new InvalidDataException("工作表缺少sheetData。");
            }
        }

        // This validator derives expected mutations from source XML, not from writer digests or mapped writer trees.
        private static void ValidateTailMetadata(ZipArchive staged, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, CancellationToken token)
        {
            XmlElement expectedBook = TailReadPart(session.Entries[session.WorkbookPath], token);
            foreach (XmlElement child in TailChildren(expectedBook))
            {
                if (TailIs(child, HeaderRevisionNamespace, "revisionPtr")) { expectedBook.RemoveChild(child); continue; }
                if (!TailMain(child, "definedNames")) continue;
                foreach (XmlElement name in TailChildren(child))
                {
                    int index = Int32.Parse(name.GetAttribute("localSheetId"), CultureInfo.InvariantCulture);
                    if (session.Tail.Sheets[index].Path != session.SheetPath) continue;
                    string text = TailText(name); int bang = text.LastIndexOf('!'); string range = text.Substring(bang + 1).Replace("$", "");
                    string clipped = TailOracleIntersection(range, plan.Headers.Count);
                    if (clipped.Length == 0) child.RemoveChild(name); else name.InnerText = text.Substring(0, bang + 1) + TailAbsoluteRange(clipped);
                }
                if (TailChildren(child).Count == 0) expectedBook.RemoveChild(child);
            }
            TailRequireEqual(expectedBook, TailReadPart(staged.GetEntry(session.WorkbookPath), token), token, "工作簿元数据/筛选名称");
            string beforeSheet = TailMetadataSignature(session.Entries[session.SheetPath], session, selected, plan, true, token);
            string afterSheet = TailMetadataSignature(staged.GetEntry(session.SheetPath), session, selected, plan, false, token);
            if (beforeSheet != afterSheet) throw new InvalidDataException("写回校验失败：工作表规则、视图或元数据超出已确认映射。");
            if (session.CalcChainPath != null)
            {
                XmlElement expectedChain = TailReadPart(session.Entries[session.CalcChainPath], token); int sourceId = 0, keptId = 0;
                foreach (XmlElement cell in TailChildren(expectedChain))
                {
                    token.ThrowIfCancellationRequested();
                    if (cell.HasAttribute("i")) sourceId = Int32.Parse(cell.GetAttribute("i"), CultureInfo.InvariantCulture);
                    int column, row; ParseReference(cell.GetAttribute("r"), out column, out row);
                    if (sourceId == session.Tail.SelectedId && column >= plan.Headers.Count) { expectedChain.RemoveChild(cell); continue; }
                    if (!cell.HasAttribute("i") && keptId != sourceId) cell.SetAttribute("i", sourceId.ToString(CultureInfo.InvariantCulture)); keptId = sourceId;
                }
                TailRequireEqual(expectedChain, TailReadPart(staged.GetEntry(session.CalcChainPath), token), token, "计算链位置/顺序/属性");
            }
        }
        private static void TailRequireEqual(XmlElement expected, XmlElement actual, CancellationToken token, string label)
        { if (TailCanonical(expected, token) != TailCanonical(actual, token)) throw new InvalidDataException("写回校验失败：" + label + "发生非预期变化。"); }
        private static string TailOracleIntersection(string value, int keep)
        {
            StringBuilder result = new StringBuilder(); string[] members = value.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string member in members)
            {
                int left, top, right, bottom; HeaderRange(member, out left, out top, out right, out bottom);
                if (left > keep - 1) continue; if (right > keep - 1) right = keep - 1;
                if (result.Length != 0) result.Append(' ');
                result.Append(ColumnName(left)).Append(top.ToString(CultureInfo.InvariantCulture));
                if (member.IndexOf(':') >= 0) result.Append(':').Append(ColumnName(right)).Append(bottom.ToString(CultureInfo.InvariantCulture));
            }
            return result.ToString();
        }
        private static string TailMetadataSignature(ZipArchiveEntry entry, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, bool source, CancellationToken token)
        {
            using (XmlReader reader = HeaderReader(entry, token))
            using (HeaderDigestStream digest = new HeaderDigestStream(Stream.Null))
            using (BufferedStream buffer = new BufferedStream(digest, 65536))
            using (BinaryWriter signature = new BinaryWriter(buffer, new UTF8Encoding(false), true))
            {
                reader.MoveToContent(); signature.Write(reader.NamespaceURI); signature.Write(reader.LocalName); HeaderWriteSignatureAttributes(signature, HeaderXmlAttributes(reader, null, false, false));
                int depth = reader.Depth; reader.Read();
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth))
                {
                    token.ThrowIfCancellationRequested();
                    if (reader.NodeType != XmlNodeType.Element) { reader.Read(); continue; }
                    if (reader.Depth != depth + 1) throw new InvalidDataException("元数据校验层级错误。");
                    if (SpreadsheetNamespace(reader.NamespaceURI) && reader.LocalName == "sheetData") { reader.Skip(); continue; }
                    XmlElement node = TailReadElement(reader, token);
                    if (!source || TailOracleSheetChild(node, session, selected, plan, token)) signature.Write(TailCanonical(node, token));
                }
                signature.Flush(); buffer.Flush(); return digest.Finish();
            }
        }
        private static bool TailOracleSheetChild(XmlElement node, OoxmlHeaderSession session, SimpleSheet selected, SimpleHeaderEditPlan plan, CancellationToken token)
        {
            int keep = plan.Headers.Count; string local = node.LocalName;
            if (local == "conditionalFormatting" || local == "autoFilter" || local == "sortState")
            {
                string attr = local == "conditionalFormatting" ? "sqref" : "ref";
                string expected = TailOracleIntersection(node.GetAttribute(attr), keep); if (expected.Length == 0) return false; node.SetAttribute(attr, expected);
                if (local == "autoFilter") foreach (XmlElement child in TailChildren(node)) if (TailMain(child, "sortState")) child.SetAttribute("ref", TailOracleIntersection(child.GetAttribute("ref"), keep));
            }
            else if (local == "dataValidations") { TailOracleValidations(node, keep, false); if (TailChildren(node).Count == 0) return false; }
            else if (local == "extLst")
            {
                bool originallyEmpty = TailChildren(node).Count == 0;
                foreach (XmlElement ext in TailChildren(node)) foreach (XmlElement list in TailChildren(ext)) if (TailIs(list, TailX14, "dataValidations"))
                { TailOracleValidations(list, keep, true); if (TailChildren(list).Count == 0) node.RemoveChild(ext); }
                if (!originallyEmpty && TailChildren(node).Count == 0) return false;
            }
            else if (local == "cols")
            {
                foreach (XmlElement col in TailChildren(node))
                { int first = Int32.Parse(col.GetAttribute("min"), CultureInfo.InvariantCulture), last = Int32.Parse(col.GetAttribute("max"), CultureInfo.InvariantCulture); if (first > keep) node.RemoveChild(col); else col.SetAttribute("max", Math.Min(last, keep).ToString(CultureInfo.InvariantCulture)); }
                if (TailChildren(node).Count == 0) return false;
            }
            else if (local == "dimension")
            {
                int a, b, c, d; HeaderRange(node.GetAttribute("ref"), out a, out b, out c, out d);
                if (a != 0 || b != 1 || c + 1 != keep || d < selected.HeaderRow || d < session.LastRow) node.SetAttribute("ref", "A1:" + ColumnName(keep - 1) + Math.Max(d, Math.Max(selected.HeaderRow, session.LastRow)).ToString(CultureInfo.InvariantCulture));
            }
            else if (local == "sheetViews")
            {
                // Existing, separately exercised pane mapper is reused only for pre-existing view semantics.
                foreach (XmlElement sheetView in TailChildren(node))
                {
                    HeaderViewState view = new HeaderViewState();
                    foreach (XmlElement child in TailChildren(sheetView))
                    {
                        Dictionary<string, string> changes; using (XmlNodeReader reader = new XmlNodeReader(child)) { reader.Read(); changes = HeaderViewChanges(reader, selected, plan, false, view); }
                        if (child.LocalName == "pane" && view.RemovePane) { sheetView.RemoveChild(child); continue; }
                        foreach (KeyValuePair<string, string> change in changes) { if (change.Value == null) child.RemoveAttribute(change.Key); else child.SetAttribute(change.Key, change.Value); }
                    }
                    if (sheetView.HasAttribute("topLeftCell")) sheetView.SetAttribute("topLeftCell", TailViewRange(sheetView.GetAttribute("topLeftCell"), keep));
                }
            }
            return true;
        }
        private static void TailOracleValidations(XmlElement list, int keep, bool extended)
        {
            int count = 0;
            foreach (XmlElement rule in TailChildren(list))
            {
                XmlElement sqref = null; if (extended) foreach (XmlElement child in TailChildren(rule)) if (TailIs(child, TailXm, "sqref")) sqref = child;
                string mapped = TailOracleIntersection(extended ? TailText(sqref) : rule.GetAttribute("sqref"), keep);
                if (mapped.Length == 0) { list.RemoveChild(rule); continue; }
                if (extended) sqref.InnerText = mapped; else rule.SetAttribute("sqref", mapped); count++;
            }
            list.SetAttribute("count", count.ToString(CultureInfo.InvariantCulture));
        }
    }
}


using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;

namespace ExcelWorkbench
{
    public sealed partial class WorkbookIO
    {
        // Explicit attribute allowlist only. Namespace declarations do not authorize extension content.
        private const string HeaderAcNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
        private const string HeaderRevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string HeaderMcNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private sealed class HeaderViewState
        {
            internal bool Frozen, HasPane, RemovePane = true;
            internal int Columns, Rows;
            internal bool HasColumns, HasRows;
        }
        private static void HeaderMapPane(XmlReader reader, SimpleSheet selected, SimpleHeaderEditPlan plan, bool insert, HeaderViewState view, IDictionary<string, string> changes)
        {
            if (view.HasPane) throw new InvalidDataException("同一视图包含多个窗格定义，请先在Excel中重新保存视图。");
            view.HasPane = true;
            string state = reader.GetAttribute("state") ?? "split";
            if (state != "frozen" && state != "frozenSplit" && state != "split") throw new InvalidDataException("未知窗格状态「" + state + "」，请先在Excel中取消冻结/拆分。");
            view.Frozen = state != "split";
            double x = HeaderPaneNumber(reader.GetAttribute("xSplit")), y = HeaderPaneNumber(reader.GetAttribute("ySplit"));
            if (view.Frozen)
            {
                if (x != Math.Truncate(x) || y != Math.Truncate(y) || x >= ExcelColumns || y >= ExcelRows)
                    throw new InvalidDataException("冻结窗格边界必须是Excel范围内的非负整数，请先在Excel中取消冻结。");
                view.Columns = (int)x; view.Rows = (int)y;
                if (insert && view.Rows > 0 && selected.HeaderRow <= view.Rows) view.Rows++;
                if (view.Rows >= ExcelRows) throw new NotSupportedException("插入表头后冻结边界超出Excel行上限，请先取消冻结。");
                if (HeaderDeletesColumns(plan)) view.Columns = Math.Min(view.Columns, plan.Headers.Count);
                if (reader.GetAttribute("xSplit") != null) changes["xSplit"] = view.Columns.ToString(CultureInfo.InvariantCulture);
                if (reader.GetAttribute("ySplit") != null) changes["ySplit"] = view.Rows.ToString(CultureInfo.InvariantCulture);
                view.HasColumns = view.Columns > 0; view.HasRows = view.Rows > 0;
            }
            else { view.HasColumns = x > 0; view.HasRows = y > 0; } // Split distances are twips: preserve their original strings.
            view.RemovePane = !view.HasColumns && !view.HasRows;
        }
        private static double HeaderPaneNumber(string value)
        {
            if (value == null) return 0;
            double result;
            if (!Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result) || Double.IsInfinity(result) || Double.IsNaN(result) || result < 0)
                throw new InvalidDataException("窗格边界必须是有限非负数，请先在Excel中取消冻结/拆分。");
            return result;
        }
        private static string HeaderMapPaneName(string value, HeaderViewState view)
        {
            if (value != "topLeft" && value != "topRight" && value != "bottomLeft" && value != "bottomRight")
                throw new InvalidDataException("窗格选择名称无效，请先在Excel中重新保存视图。");
            bool right = view.HasColumns && (value == "topRight" || value == "bottomRight");
            bool bottom = view.HasRows && (value == "bottomLeft" || value == "bottomRight");
            return bottom ? (right ? "bottomRight" : "bottomLeft") : (right ? "topRight" : "topLeft");
        }
        private static void HeaderCheckMetadataAttributes(XmlReader reader, bool strict)
        {
            string element = reader.LocalName; bool foreignElement = !SpreadsheetNamespace(reader.NamespaceURI);
            if (!reader.MoveToFirstAttribute()) return;
            try
            {
                do
                {
                    if (reader.Prefix == "xmlns" || reader.Name == "xmlns" || reader.NamespaceURI == "http://www.w3.org/XML/1998/namespace") continue;
                    if (reader.NamespaceURI.Length == 0)
                    {
                        if (foreignElement && HeaderCoordinateMetadataName(reader.LocalName)) throw new NotSupportedException("扩展属性「" + element + "/@" + reader.LocalName + "」引用坐标或公式，不能安全移动行列；请先在Excel中移除对应扩展。");
                        continue;
                    }
                    string ns = reader.NamespaceURI, local = reader.LocalName;
                    if (ns == HeaderMcNamespace && local == "Ignorable") continue;
                    if (element == "sheet" && local == "id" && (ns == "http://schemas.openxmlformats.org/officeDocument/2006/relationships" || ns == "http://purl.oclc.org/ooxml/officeDocument/relationships")) continue;
                    if (ns == HeaderAcNamespace && local == "dyDescent" && (element == "row" || element == "sheetFormatPr"))
                    {
                        double height; if (!Double.TryParse(reader.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out height) || Double.IsNaN(height) || Double.IsInfinity(height) || height < 0)
                            throw new InvalidDataException("x14ac:dyDescent元数据无效，请先在Excel中重新保存。");
                        continue;
                    }
                    if (ns == HeaderRevisionNamespace && local == "uid" && !foreignElement && element == "worksheet")
                    {
                        Guid uid; if (!Guid.TryParse(reader.Value, out uid)) throw new InvalidDataException("xr:uid元数据无效，请先在Excel中重新保存。");
                        continue;
                    }
                    if (!foreignElement && element == "workbookView" && ns == "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" && local == "uid")
                    {
                        Guid uid; if (!Guid.TryParse(reader.Value, out uid)) throw new InvalidDataException("xr2:uid元数据无效，请先在Excel中重新保存。");
                        continue;
                    }
                    if (HeaderCoordinateMetadataName(local) || strict)
                        throw new NotSupportedException("XML属性「" + reader.Name + "」不是已确认的无坐标元数据，不能安全移动行列；请在Excel中移除关联功能或另存为普通工作簿。");
                } while (reader.MoveToNextAttribute());
            }
            finally { reader.MoveToElement(); }
        }
        private static bool HeaderCoordinateMetadataName(string local)
        {
            string name = local.ToLowerInvariant();
            return name == "ref" || name == "sqref" || name == "r" || name == "range" || name == "address" || name == "formula" || name == "f" || name == "formula1" || name == "formula2" ||
                name == "topleftcell" || name == "activecell" || name == "xsplit" || name == "ysplit" || name == "min" || name == "max" || name == "colid" ||
                name == "conditionalformatting" || name == "conditionalformattings" || name == "datavalidation" || name == "datavalidations" || name == "definedname" || name == "table" || name == "hyperlink";
        }
        private static void HeaderCheckEmptyExtensionList(XmlReader parent)
        {
            // No extension URI is inferred from a namespace. Until registered, nonempty lists fail closed.
            using (XmlReader reader = parent.ReadSubtree())
            {
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element && reader.Depth > 0)
                        throw new NotSupportedException("扩展列表包含未支持的节点「" + reader.Name + "」（URI：" + (reader.GetAttribute("uri") ?? reader.NamespaceURI) + "），可能引用行列；请先在Excel中移除对应扩展或另存为普通工作簿。");
                    if ((reader.NodeType == XmlNodeType.Text || reader.NodeType == XmlNodeType.CDATA) && !String.IsNullOrWhiteSpace(reader.Value))
                        throw new NotSupportedException("扩展列表包含未支持的文本内容，请先在Excel中整理扩展。");
                }
            }
        }
    }
}

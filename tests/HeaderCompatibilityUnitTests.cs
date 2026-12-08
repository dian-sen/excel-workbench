using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Xml;
using System.Threading;

namespace ExcelWorkbench
{
    // Small contract tests complement the independent package acceptance suite.
    public static class HeaderCompatibilityUnitTests
    {
        private static int checks;
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string Ac = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
        private const string Xr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private static object Call(string method, params object[] args)
        {
            MethodInfo info = typeof(WorkbookIO).GetMethod(method, BindingFlags.NonPublic | BindingFlags.Static);
            if (info == null) throw new InvalidOperationException("Missing helper " + method);
            try { return info.Invoke(null, args); } catch (TargetInvocationException ex) { throw ex.InnerException; }
        }
        private static void Check(bool value, string why) { checks++; if (!value) throw new InvalidOperationException("HeaderCompatibilityUnitTests: " + why); }
        private static void Reject(Action action, string why)
        {
            bool rejected = false; try { action(); } catch (InvalidDataException) { rejected = true; } catch (NotSupportedException) { rejected = true; }
            Check(rejected, why);
        }
        private static XmlReader Reader(string xml) { XmlReader reader = XmlReader.Create(new StringReader(xml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }); reader.MoveToContent(); return reader; }
        private static void Attributes(string xml, bool strict) { using (XmlReader reader = Reader(xml)) { Call("HeaderCheckMetadataAttributes", reader, strict); Check(reader.NodeType == XmlNodeType.Element, "attribute scan returns to its element"); } }
        private static Dictionary<string, string> Pane(string state, string x, string y, string top, bool insert, int keep)
        {
            Type type = typeof(WorkbookIO).GetNestedType("HeaderViewState", BindingFlags.NonPublic);
            object view = Activator.CreateInstance(type, true);
            SimpleSheet selected = new SimpleSheet { HeaderRow = 3 };
            SimpleHeaderEditPlan plan = new SimpleHeaderEditPlan { Headers = new List<string> { "A", "B", "C" }, FirstDeletedColumn = keep == 0 ? 0 : keep + 1 };
            using (XmlReader reader = Reader("<pane xmlns='" + Main + "' state='" + state + "' xSplit='" + x + "' ySplit='" + y + "' topLeftCell='" + top + "' activePane='bottomRight'/>"))
                return (Dictionary<string, string>)Call("HeaderViewChanges", reader, selected, plan, insert, view);
        }
        public static void Run()
        {
            checks = 0;
            Attributes("<row xmlns='" + Main + "' xmlns:a='" + Ac + "' a:dyDescent='0.25'/>", true);
            Attributes("<sheetFormatPr xmlns='" + Main + "' xmlns:a='" + Ac + "' a:dyDescent='0.25'/>", true);
            Attributes("<worksheet xmlns='" + Main + "' xmlns:r='" + Xr + "' r:uid='{11111111-2222-3333-4444-555555555555}'/>", true);
            Reject(delegate { Attributes("<c xmlns='" + Main + "' xmlns:a='" + Ac + "' a:dyDescent='0.25'/>", true); }, "dyDescent is not valid on arbitrary elements");
            Reject(delegate { Attributes("<row xmlns='" + Main + "' xmlns:r='" + Xr + "' r:uid='{11111111-2222-3333-4444-555555555555}'/>", true); }, "uid is not allowed on arbitrary elements");
            Reject(delegate { Attributes("<opaque xmlns='urn:other' ref='A1:B2'/>", false); }, "unselected extensions cannot hide unqualified coordinate attributes");
            Attributes("<opaque xmlns='urn:other' value='metadata'/>", false);
            Check((bool)Call("HeaderSafeRelation", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"), "standard worksheet relationship");
            Check((bool)Call("HeaderSafeRelation", "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet"), "strict worksheet relationship");
            Check(!(bool)Call("HeaderSafeRelation", "urn:unsafe/worksheet"), "relationship suffix alone never authorizes a relationship");
            Dictionary<string, string> change = Pane("frozen", "5", "2", "E5", false, 3);
            Check(change["xSplit"] == "3" && change["topLeftCell"] == "D5", "frozen scroll anchor remains beyond the frozen columns");
            change = Pane("frozenSplit", "0", "4", "A5", true, 0);
            Check(change["ySplit"] == "5" && change["topLeftCell"] == "A6", "insert extends only an affected frozen count");
            change = Pane("frozen", "0", "0", "A2", true, 0);
            Check(change["xSplit"] == "0" && change["ySplit"] == "0" && change["activePane"] == null, "zero axes do not create a phantom frozen row");
            change = Pane("split", "2400.50", "900.250", "E5", false, 3);
            Check(!change.ContainsKey("xSplit") && !change.ContainsKey("ySplit") && change["topLeftCell"] == "C5", "split distances are left byte-for-byte to the writer");
            Reject(delegate { Pane("frozen", "1.5", "2", "C5", true, 0); }, "fractional frozen count rejected");
            Reject(delegate { Pane("frozen", "1", "1048575", "C5", true, 0); }, "insertion cannot freeze beyond the final scrollable row");
            using (XmlReader reader = Reader("<extLst xmlns='" + Main + "'/>") ) Call("HeaderCheckEmptyExtensionList", reader);
            Reject(delegate { using (XmlReader reader = Reader("<extLst xmlns='" + Main + "'><ext uri='urn:unknown'/></extLst>")) Call("HeaderCheckEmptyExtensionList", reader); }, "unknown extension URI rejected");
            Console.WriteLine("HeaderCompatibilityUnitTests PASS checks=" + checks);
        }
    }
}

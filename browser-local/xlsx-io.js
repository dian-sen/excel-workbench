/* Browser-local XLSX I/O. Requires local JSZip 3.10.1; no network or calculation. */
(function (root, factory) {
    "use strict";
    var api = factory(root, typeof module === "object" && module.exports ? require("./policy.js") : root.ExcelWorkbenchPolicy);
    if (typeof module === "object" && module.exports) {
        module.exports = api;
    } else {
        root.ExcelWorkbenchIO = api;
    }
}(typeof self !== "undefined" ? self : (typeof global !== "undefined" ? global : this), function (root, Policy) {
    "use strict";

    var MIB = 1024 * 1024;
    var MAX_INPUT = Policy.limits.inputMiB * MIB;
    var MAX_TOTAL = Policy.limits.totalMiB * MIB;
    var MAX_XML = Policy.limits.xmlMiB * MIB;
    var MAX_OUTPUT_TOTAL = Policy.limits.totalMiB * MIB;
    var MAX_OUTPUT_XML = Policy.limits.xmlMiB * MIB;
    var MAX_OUTPUT_COMPRESSED = Policy.limits.outputMiB * MIB;
    var MAX_ENTRIES = 10000;
    var MAX_ROWS = Policy.limits.inputRows;
    var MAX_COLS = 256;
    var MAX_CELLS = Policy.limits.inputCells;
    var MAX_OUTPUT_CELLS = Policy.limits.outputCells;
    var MAX_STYLES = 65536;
    var MAX_OUTPUT_ROWS = Policy.limits.outputRows;
    var MAX_AUDIT_ROWS = Policy.limits.auditSheetRows;
    var MAX_OUTPUT_COLS = 263;
    var MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    var STRICT_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    var OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    var STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    var PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
    var CONTENT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
    var WORKBOOK_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    var WORKSHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    var STYLES_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
    var STRINGS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
    var MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    var hasOwn = Object.prototype.hasOwnProperty;
    var arrayTag = Object.prototype.toString;
    var crcTable = null;
    var NUMBER_RE = /^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$/;
    var ERROR_CODES = {"#NULL!": 1, "#DIV/0!": 1, "#VALUE!": 1, "#REF!": 1, "#NAME?": 1, "#NUM!": 1, "#N/A": 1, "#GETTING_DATA": 1, "#SPILL!": 1, "#CALC!": 1, "#FIELD!": 1, "#BLOCKED!": 1, "#UNKNOWN!": 1, "#CONNECT!": 1, "#BUSY!": 1, "#DATA!": 1, "#PYTHON!": 1};
    var CP437 = "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■ ";

    function fail(message) { throw new Error(message); }
    function own(object, key) { return hasOwn.call(object, "$" + key); }
    function get(object, key) { return object["$" + key]; }
    function put(object, key, value) { object["$" + key] = value; }
    function isArray(value) { return arrayTag.call(value) === "[object Array]"; }
    function check(options) {
        if (options && typeof options.cancelled === "function" && options.cancelled()) {
            fail("操作已取消");
        }
    }
    function progress(options, text) {
        check(options);
        if (options && typeof options.progress === "function") { options.progress(text); }
        check(options);
    }
    function runtime() {
        var Zip = root && root.JSZip;
        if (!Zip || Zip.version !== "3.10.1" || !Zip.external || !Zip.external.Promise) {
            fail("请先加载本地 JSZip 3.10.1（含 JSZip.external.Promise）");
        }
        if (!root.DOMParser || !root.Uint8Array || !root.ArrayBuffer || !root.setTimeout) {
            fail("浏览器缺少 DOMParser、ArrayBuffer、Uint8Array 或定时器，无法本地处理 XLSX");
        }
        return {Zip: Zip, Promise: Zip.external.Promise};
    }
    function warnings() { return {precision: 0, formulas: 0, errors: 0, dates: 0}; }
    function addWarnings(target, source) {
        target.precision += source.precision;
        target.formulas += source.formulas;
        target.errors += source.errors;
        target.dates += source.dates;
    }
    function boundedInteger(text, maximum, label, allowZero) {
        var clean;
        if (typeof text !== "string" || !/^[0-9]+$/.test(text)) { fail(label + "不是有效整数"); }
        clean = text.replace(/^0+/, "") || "0";
        if (clean.length > String(maximum).length || (clean.length === String(maximum).length && clean > String(maximum))) {
            fail(label + "超过上限 " + maximum);
        }
        if (!allowZero && clean === "0") { fail(label + "必须大于 0"); }
        return parseInt(clean, 10);
    }
    function booleanAttribute(node, name, fallback) {
        var value = node.getAttribute(name);
        if (value === null || value === "") { return fallback; }
        if (value === "1" || value === "true") { return true; }
        if (value === "0" || value === "false") { return false; }
        fail("无效布尔属性 " + name + "=" + value);
    }
    function crcUpdate(crc, bytes, start, end) {
        var i, n, j;
        if (!crcTable) {
            crcTable = [];
            for (i = 0; i < 256; i += 1) {
                n = i;
                for (j = 0; j < 8; j += 1) { n = (n & 1) ? (0xEDB88320 ^ (n >>> 1)) : (n >>> 1); }
                crcTable[i] = n >>> 0;
            }
        }
        for (i = start || 0; i < end; i += 1) { crc = (crc >>> 8) ^ crcTable[(crc ^ bytes[i]) & 255]; }
        return crc;
    }
    function crc32(bytes, start, end) { return (crcUpdate(-1, bytes, start || 0, end === undefined ? bytes.length : end) ^ -1) >>> 0; }
    function u16(bytes, offset) {
        if (offset < 0 || offset + 2 > bytes.length) { fail("ZIP 元数据越界"); }
        return bytes[offset] + bytes[offset + 1] * 256;
    }
    function u32(bytes, offset) {
        if (offset < 0 || offset + 4 > bytes.length) { fail("ZIP 元数据越界"); }
        return bytes[offset] + bytes[offset + 1] * 256 + bytes[offset + 2] * 65536 + bytes[offset + 3] * 16777216;
    }
    function sameBytes(bytes, a, b, length) {
        var i;
        for (i = 0; i < length; i += 1) { if (bytes[a + i] !== bytes[b + i]) { return false; } }
        return true;
    }
    function utf8(bytes, start, end) {
        var codes = [], pieces = [], i = start || 0, a, b, c, d, cp;
        end = end === undefined ? bytes.length : end;
        function emit(code) {
            codes.push(code);
            if (codes.length >= 4096) { pieces.push(String.fromCharCode.apply(null, codes)); codes = []; }
        }
        while (i < end) {
            a = bytes[i]; i += 1;
            if (a < 128) { emit(a); } else if (a >= 194 && a <= 223) {
                if (i >= end || (bytes[i] & 192) !== 128) { fail("ZIP/XML 含无效 UTF-8"); }
                emit(((a & 31) << 6) | (bytes[i] & 63)); i += 1;
            } else if (a >= 224 && a <= 239) {
                if (i + 1 >= end) { fail("ZIP/XML UTF-8 被截断"); }
                b = bytes[i]; c = bytes[i + 1]; i += 2;
                if ((b & 192) !== 128 || (c & 192) !== 128 || (a === 224 && b < 160) || (a === 237 && b >= 160)) { fail("ZIP/XML 含无效 UTF-8"); }
                emit(((a & 15) << 12) | ((b & 63) << 6) | (c & 63));
            } else if (a >= 240 && a <= 244) {
                if (i + 2 >= end) { fail("ZIP/XML UTF-8 被截断"); }
                b = bytes[i]; c = bytes[i + 1]; d = bytes[i + 2]; i += 3;
                if ((b & 192) !== 128 || (c & 192) !== 128 || (d & 192) !== 128 || (a === 240 && b < 144) || (a === 244 && b >= 144)) { fail("ZIP/XML 含无效 UTF-8"); }
                cp = (((a & 7) << 18) | ((b & 63) << 12) | ((c & 63) << 6) | (d & 63)) - 65536;
                emit(55296 + (cp >>> 10)); emit(56320 + (cp & 1023));
            } else { fail("ZIP/XML 含无效 UTF-8"); }
        }
        if (codes.length) { pieces.push(String.fromCharCode.apply(null, codes)); }
        return pieces.join("");
    }
    function legacyName(bytes) {
        var result = "", i, value;
        for (i = 0; i < bytes.length; i += 1) { value = bytes[i]; result += value < 128 ? String.fromCharCode(value) : CP437.charAt(value - 128); }
        return result;
    }
    function safeName(name) {
        var parts, i, directory = name.charAt(name.length - 1) === "/";
        if (!name || /[\\:\x00-\x20\x7f?#]/.test(name) || name.charAt(0) === "/" || /[\uD800-\uDFFF]/.test(name.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, ""))) {
            fail("ZIP 含不安全部件名：" + name);
        }
        parts = name.split("/");
        for (i = 0; i < parts.length; i += 1) {
            if ((!parts[i] && !(directory && i === parts.length - 1)) || parts[i] === "." || parts[i] === "..") { fail("ZIP 含不安全路径：" + name); }
            if (/%(?:2e|2f|5c|00)/i.test(parts[i])) { fail("ZIP 部件名含歧义转义路径：" + name); }
        }
        return name;
    }
    function extraFields(bytes, start, length, nameStart, nameLength) {
        var end = start + length, offset = start, id, size, unicode = null;
        if (end > bytes.length) { fail("ZIP 扩展字段越界"); }
        while (offset < end) {
            if (offset + 4 > end) { fail("ZIP 扩展字段不完整"); }
            id = u16(bytes, offset); size = u16(bytes, offset + 2); offset += 4;
            if (offset + size > end) { fail("ZIP 扩展字段被截断"); }
            if (id === 1) { fail("不支持 ZIP64 工作簿"); }
            if (id === 0x9901) { fail("不支持加密 ZIP 工作簿"); }
            if (id === 0x7075) {
                if (unicode !== null || size < 5 || bytes[offset] !== 1) { fail("ZIP Unicode 路径扩展字段无效"); }
                if (u32(bytes, offset + 1) === crc32(bytes, nameStart, nameStart + nameLength)) { unicode = utf8(bytes, offset + 5, offset + size); }
            }
            offset += size;
        }
        return unicode;
    }
    function preflight(bytes, options) {
        var end = -1, offset, lowest, count, centralSize, centralStart, entries = [], byName = {}, folded = {}, total = 0;
        var i, flags, method, packed, unpacked, nameLength, extraLength, commentLength, nameStart, unicode, name, local, dataStart, dataEnd, recordEnd, descriptor, mode, external, entry, sorted, keys, parent, slash;
        check(options);
        if (bytes.length > MAX_INPUT) { fail("输入 XLSX 超过 64 MiB 压缩文件上限"); }
        if (bytes.length < 22) { fail("文件不是完整 XLSX ZIP"); }
        lowest = Math.max(0, bytes.length - 22 - 65535);
        for (offset = bytes.length - 22; offset >= lowest; offset -= 1) {
            if (u32(bytes, offset) === 0x06054B50 && offset + 22 + u16(bytes, offset + 20) === bytes.length) { end = offset; break; }
        }
        if (end < 0) { fail("未找到有效 ZIP 中央目录尾部（不支持分卷或附加数据）"); }
        if (u16(bytes, end + 4) || u16(bytes, end + 6) || u16(bytes, end + 8) !== u16(bytes, end + 10)) { fail("不支持分卷 ZIP"); }
        count = u16(bytes, end + 10); centralSize = u32(bytes, end + 12); centralStart = u32(bytes, end + 16);
        if (count === 65535 || centralSize === 4294967295 || centralStart === 4294967295 || (end >= 20 && u32(bytes, end - 20) === 0x07064B50)) { fail("不支持 ZIP64 工作簿"); }
        if (!count || count > MAX_ENTRIES) { fail("ZIP 部件数量必须为 1 至 " + MAX_ENTRIES); }
        if (centralStart + centralSize !== end || centralStart < 0 || centralSize < count * 46) { fail("ZIP 中央目录边界无效"); }
        offset = centralStart;
        for (i = 0; i < count; i += 1) {
            if (i % 128 === 0) { check(options); }
            if (offset + 46 > end || u32(bytes, offset) !== 0x02014B50) { fail("ZIP 中央目录记录无效"); }
            if (u16(bytes, offset + 6) > 20 || u16(bytes, offset + 34) !== 0) { fail("不支持此 ZIP 版本或分卷记录"); }
            flags = u16(bytes, offset + 8); method = u16(bytes, offset + 10);
            if (flags & 0x2041) { fail("不支持加密 ZIP 工作簿"); }
            if ((flags & ~(0x080E)) !== 0 || (method !== 0 && method !== 8) || (method === 0 && (flags & 6))) { fail("不支持此 ZIP 压缩方法或标志"); }
            packed = u32(bytes, offset + 20); unpacked = u32(bytes, offset + 24); local = u32(bytes, offset + 42);
            if (packed === 4294967295 || unpacked === 4294967295 || local === 4294967295) { fail("不支持 ZIP64 工作簿"); }
            nameLength = u16(bytes, offset + 28); extraLength = u16(bytes, offset + 30); commentLength = u16(bytes, offset + 32); nameStart = offset + 46;
            if (!nameLength || nameStart + nameLength + extraLength + commentLength > end) { fail("ZIP 中央目录长度无效"); }
            unicode = extraFields(bytes, nameStart + nameLength, extraLength, nameStart, nameLength);
            name = (flags & 2048) ? utf8(bytes, nameStart, nameStart + nameLength) : (unicode !== null ? unicode : legacyName(bytes.subarray(nameStart, nameStart + nameLength)));
            safeName(name);
            if (own(byName, name) || own(folded, name.toLowerCase())) { fail("ZIP 含重复或大小写冲突部件名：" + name); }
            if (unpacked > MAX_TOTAL || total + unpacked > MAX_TOTAL) { fail("输入 XLSX 总解压大小超过 384 MiB"); }
            if (/\.(?:xml|rels)$/i.test(name) && unpacked > MAX_XML) { fail("输入 XML 部件超过 192 MiB：" + name); }
            if (packed > bytes.length || (method === 0 && packed !== unpacked)) { fail("ZIP 压缩长度无效：" + name); }
            external = u32(bytes, offset + 38); mode = (external >>> 16) & 61440;
            if ((((u16(bytes, offset + 4) >>> 8) === 3) || ((u16(bytes, offset + 4) >>> 8) === 19)) && mode && mode !== 32768 && mode !== 16384) { fail("ZIP 含不支持的符号链接或设备：" + name); }
            if ((mode === 16384 || (external & 16)) && name.charAt(name.length - 1) !== "/") { fail("ZIP 目录属性与名称不一致：" + name); }
            if (name.charAt(name.length - 1) === "/" && unpacked !== 0) { fail("ZIP 目录不应含数据：" + name); }
            if (local + 30 > centralStart || u32(bytes, local) !== 0x04034B50) { fail("ZIP 本地文件头越界或损坏：" + name); }
            if (u16(bytes, local + 4) > 20 || u16(bytes, local + 6) !== flags || u16(bytes, local + 8) !== method || u16(bytes, local + 26) !== nameLength) { fail("ZIP 本地头与中央目录不一致：" + name); }
            if (!sameBytes(bytes, nameStart, local + 30, nameLength)) { fail("ZIP 本地文件名不一致：" + name); }
            extraLength = u16(bytes, local + 28); dataStart = local + 30 + nameLength + extraLength;
            if (dataStart > centralStart) { fail("ZIP 本地扩展字段越界：" + name); }
            extraFields(bytes, local + 30 + nameLength, extraLength, local + 30, nameLength);
            dataEnd = dataStart + packed; recordEnd = dataEnd;
            if (dataEnd > centralStart) { fail("ZIP 压缩数据越界：" + name); }
            if (!(flags & 8)) {
                if (u32(bytes, local + 14) !== u32(bytes, offset + 16) || u32(bytes, local + 18) !== packed || u32(bytes, local + 22) !== unpacked) { fail("ZIP 本地数据长度/CRC 不一致：" + name); }
            } else {
                if ((u32(bytes, local + 14) && u32(bytes, local + 14) !== u32(bytes, offset + 16)) || (u32(bytes, local + 18) && u32(bytes, local + 18) !== packed) || (u32(bytes, local + 22) && u32(bytes, local + 22) !== unpacked)) { fail("ZIP 描述符本地元数据不一致：" + name); }
                descriptor = dataEnd;
                if (descriptor + 4 <= centralStart && u32(bytes, descriptor) === 0x08074B50) { descriptor += 4; }
                if (descriptor + 12 > centralStart || u32(bytes, descriptor) !== u32(bytes, offset + 16) || u32(bytes, descriptor + 4) !== packed || u32(bytes, descriptor + 8) !== unpacked) { fail("ZIP 数据描述符无效：" + name); }
                recordEnd = descriptor + 12;
            }
            entry = {name: name, size: unpacked, compressedSize: packed, crc: u32(bytes, offset + 16), offset: local, end: recordEnd, directory: name.charAt(name.length - 1) === "/"};
            entries.push(entry); put(byName, name, entry); put(folded, name.toLowerCase(), true); total += unpacked;
            offset = nameStart + nameLength + u16(bytes, offset + 30) + commentLength;
        }
        if (offset !== end) { fail("ZIP 中央目录包含未知记录或长度不一致"); }
        sorted = entries.slice(0).sort(function (a, b) { return a.offset - b.offset; });
        if (sorted[0].offset !== 0) { fail("ZIP 含不支持的前置数据"); }
        for (i = 1; i < sorted.length; i += 1) { if (sorted[i].offset < sorted[i - 1].end) { fail("ZIP 本地记录相互重叠"); } }
        keys = entries;
        for (i = 0; i < keys.length; i += 1) {
            name = keys[i].name; slash = name.indexOf("/");
            while (slash >= 0 && slash < name.length - 1) {
                parent = name.substring(0, slash);
                if (own(byName, parent)) { fail("ZIP 文件与目录路径冲突：" + parent); }
                slash = name.indexOf("/", slash + 1);
            }
        }
        check(options);
        return {entries: entries, byName: byName, total: total};
    }

    function decodeXml(bytes, part, options) {
        var start = 0, encoding = "utf-8", text, codes, pieces, i, value, next, declaration, declared;
        check(options);
        if (bytes.length >= 3 && bytes[0] === 239 && bytes[1] === 187 && bytes[2] === 191) { start = 3; }
        else if (bytes.length >= 2 && bytes[0] === 255 && bytes[1] === 254) { start = 2; encoding = "utf-16le"; }
        else if (bytes.length >= 2 && bytes[0] === 254 && bytes[1] === 255) { start = 2; encoding = "utf-16be"; }
        else if (bytes.length >= 4 && bytes[0] === 60 && bytes[1] === 0 && bytes[2] === 63 && bytes[3] === 0) { encoding = "utf-16le"; }
        else if (bytes.length >= 4 && bytes[0] === 0 && bytes[1] === 60 && bytes[2] === 0 && bytes[3] === 63) { encoding = "utf-16be"; }
        if (encoding === "utf-8") { text = utf8(bytes, start, bytes.length); } else {
            if ((bytes.length - start) % 2) { fail("UTF-16 XML 长度无效：" + part); }
            codes = []; pieces = [];
            for (i = start; i < bytes.length; i += 2) {
                value = encoding === "utf-16le" ? bytes[i] + bytes[i + 1] * 256 : bytes[i] * 256 + bytes[i + 1];
                codes.push(value);
                if (codes.length >= 4096) { pieces.push(String.fromCharCode.apply(null, codes)); codes = []; check(options); }
            }
            if (codes.length) { pieces.push(String.fromCharCode.apply(null, codes)); }
            text = pieces.join("");
        }
        declaration = /^<\?xml\s+[^?]*\?>/.exec(text);
        if (declaration) {
            declared = /\bencoding\s*=\s*["']([^"']+)["']/i.exec(declaration[0]);
            if (declared) {
                declared = declared[1].toLowerCase();
                if ((encoding === "utf-8" && declared !== "utf-8") || (encoding !== "utf-8" && declared !== "utf-16" && declared !== encoding)) { fail("不支持或不一致的 XML 编码：" + part); }
            }
        }
        for (i = 0; i < text.length; i += 1) {
            value = text.charCodeAt(i);
            if ((value < 32 && value !== 9 && value !== 10 && value !== 13) || value === 65534 || value === 65535 || (value >= 56320 && value <= 57343)) { fail("XML 含非法字符：" + part); }
            if (value >= 55296 && value <= 56319) {
                next = text.charCodeAt(i + 1);
                if (!(next >= 56320 && next <= 57343)) { fail("XML Unicode 代理项无效：" + part); }
                i += 1;
            }
            if (i % 16384 === 0) { check(options); }
        }
        if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(text)) { fail("禁止 DTD 或实体声明：" + part); }
        check(options);
        return text;
    }
    function parseXml(bytes, part, options) {
        var text = decodeXml(bytes, part, options), doc;
        try { doc = new root.DOMParser().parseFromString(text, "application/xml"); } catch (error) { fail("XML 解析失败：" + part); }
        check(options);
        if (!doc || !doc.documentElement || doc.doctype || doc.getElementsByTagName("parsererror").length || doc.getElementsByTagNameNS("*", "parsererror").length) { fail("XML 损坏或不合法：" + part); }
        return doc;
    }
    function elementChildren(node, callback) {
        var child = node.firstChild;
        while (child) {
            if (child.nodeType === 1) { callback(child); }
            else if ((child.nodeType === 3 || child.nodeType === 4) && /[^\x20\t\r\n]/.test(child.nodeValue || "")) { fail("XML 结构含意外文本：" + (node.localName || node.nodeName)); }
            child = child.nextSibling;
        }
    }
    function expectRoot(doc, local, namespace, part) {
        var node = doc.documentElement;
        if (node.localName !== local || (isArray(namespace) ? namespace.indexOf(node.namespaceURI) < 0 : node.namespaceURI !== namespace)) { fail("不支持的 XML 根类型/命名空间：" + part); }
        return node;
    }
    function singleton(node, local, namespace, required) {
        var found = null;
        elementChildren(node, function (child) {
            if (child.localName === local && child.namespaceURI === namespace) {
                if (found) { fail("XML 重复元素：" + local); }
                found = child;
            }
        });
        if (!found && required) { fail("缺少 XML 元素：" + local); }
        return found;
    }
    function scalar(node, label) {
        var text = "", child = node.firstChild;
        while (child) {
            if (child.nodeType === 3 || child.nodeType === 4) { text += child.nodeValue; }
            else if (child.nodeType === 1) { fail(label + "不应含嵌套元素"); }
            child = child.nextSibling;
        }
        return text;
    }
    function xstring(text) { return text.replace(/_x([0-9a-fA-F]{4})_/g, function (match, hex) { return String.fromCharCode(parseInt(hex, 16)); }); }
    function richText(node, namespace) {
        var result = "", plain = false, rich = false;
        elementChildren(node, function (child) {
            if (child.namespaceURI !== namespace) { fail("字符串包含不支持的命名空间"); }
            if (child.localName === "t") {
                if (plain || rich) { fail("字符串含混合或重复文本结构"); }
                plain = true; result += xstring(scalar(child, "文本 t"));
            } else if (child.localName === "r") {
                if (plain) { fail("字符串含混合文本结构"); }
                rich = true;
                elementChildren(child, function (runChild) {
                    if (runChild.namespaceURI !== namespace || (runChild.localName !== "t" && runChild.localName !== "rPr")) { fail("不支持的富文本结构"); }
                });
                result += xstring(scalar(singleton(child, "t", namespace, true), "富文本 t"));
            } else if (child.localName !== "rPh" && child.localName !== "phoneticPr") { fail("不支持的字符串结构：" + child.localName); }
        });
        return result;
    }
    function readPart(state, part) {
        var metadata = get(state.meta.byName, part), entry = state.zip.files[part], P = state.P;
        if (!metadata || metadata.directory || !entry || entry.dir) { return P.reject(new Error("缺少 ZIP 部件：" + part)); }
        if (metadata.size > MAX_XML) { return P.reject(new Error("输入 XML 部件超过 192 MiB：" + part)); }
        return new P(function (resolve, reject) {
            var chunks = [], length = 0, crc = -1, stream, settled = false;
            function stop(error) {
                if (settled) { return; }
                settled = true; chunks = [];
                if (stream) { stream.pause(); }
                reject(error);
            }
            try {
                check(state.options);
                stream = entry.internalStream("uint8array");
                stream.on("data", function (chunk) {
                    if (settled) { return; }
                    try {
                        check(state.options);
                        if (length + chunk.length > metadata.size || length + chunk.length > MAX_XML) { fail("输入 XML 部件实际解压大小超过声明/192 MiB：" + part); }
                        length += chunk.length; crc = crcUpdate(crc, chunk, 0, chunk.length); chunks.push(chunk);
                    } catch (error) { stop(error); }
                });
                stream.on("error", function (error) { stop(new Error("ZIP 部件解压失败：" + part + "；" + (error && error.message ? error.message : String(error)))); });
                stream.on("end", function () {
                    var bytes, offset = 0, i;
                    if (settled) { return; }
                    try {
                        check(state.options);
                        if (length !== metadata.size || ((crc ^ -1) >>> 0) !== metadata.crc) { fail("ZIP 部件长度或 CRC 校验失败：" + part); }
                        bytes = new root.Uint8Array(length);
                        for (i = 0; i < chunks.length; i += 1) { bytes.set(chunks[i], offset); offset += chunks[i].length; }
                        chunks = []; settled = true; resolve(bytes);
                    } catch (error) { stop(error); }
                });
                stream.resume();
            } catch (error) { stop(error); }
        });
    }
    function xmlPart(state, part) { return readPart(state, part).then(function (bytes) { return parseXml(bytes, part, state.options); }); }
    function normalizedTarget(state, owner, target) {
        var base = owner ? owner.substring(0, owner.lastIndexOf("/") + 1) : "", raw, decoded;
        function normalize(value) {
            var parts = (value.charAt(0) === "/" ? value.substring(1) : base + value).split("/"), result = [], i;
            for (i = 0; i < parts.length; i += 1) {
                if (!parts[i] || parts[i] === ".") { continue; }
                if (parts[i] === "..") { if (!result.length) { fail("关系目标越过 ZIP 根目录"); } result.pop(); } else { result.push(parts[i]); }
            }
            return safeName(result.join("/"));
        }
        if (!target || /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(target) || target.substring(0, 2) === "//" || /[\\?#\x00-\x20\x7f]/.test(target)) { fail("关系目标必须是本地 ZIP 部件：" + target); }
        raw = normalize(target);
        if (/%/.test(target)) {
            try { decoded = decodeURIComponent(target); } catch (error) { fail("关系目标 URI 转义无效：" + target); }
            if (/[\\?#\x00-\x20\x7f]/.test(decoded) || /%(?:2e|2f|5c|00)/i.test(target) || /%2f|%5c/i.test(target)) { fail("关系目标含不安全转义：" + target); }
            decoded = normalize(decoded);
            if (raw !== decoded && own(state.meta.byName, raw) && own(state.meta.byName, decoded)) { fail("关系目标存在转义歧义：" + target); }
            if (!own(state.meta.byName, raw)) { raw = decoded; }
        }
        if (!own(state.meta.byName, raw) || get(state.meta.byName, raw).directory) { fail("关系引用的部件缺失：" + raw); }
        return raw;
    }
    function relOwner(name) {
        var marker, tail;
        if (name === "_rels/.rels") { return ""; }
        marker = name.lastIndexOf("/_rels/");
        if (marker < 0 || name.substring(name.length - 5) !== ".rels") { fail("关系部件路径无效：" + name); }
        tail = name.substring(marker + 7, name.length - 5);
        if (!tail || tail.indexOf("/") >= 0) { fail("关系部件路径无效：" + name); }
        return name.substring(0, marker + 1) + tail;
    }
    function relationshipPart(owner) {
        var slash = owner.lastIndexOf("/");
        return owner.substring(0, slash + 1) + "_rels/" + owner.substring(slash + 1) + ".rels";
    }
    function parseRelationships(state, doc, name) {
        var node = expectRoot(doc, "Relationships", PACKAGE_REL, name), owner = relOwner(name), result = {list: [], byId: {}}, id, type, target, mode;
        if (owner && !own(state.meta.byName, owner)) { fail("关系所属部件缺失：" + owner); }
        elementChildren(node, function (child) {
            if (child.localName !== "Relationship" || child.namespaceURI !== PACKAGE_REL) { fail("关系 XML 含不支持的元素：" + name); }
            id = child.getAttribute("Id"); type = child.getAttribute("Type"); target = child.getAttribute("Target"); mode = child.getAttribute("TargetMode");
            if (!id || /\s/.test(id) || own(result.byId, id) || !type || !/^[a-zA-Z][a-zA-Z0-9+.-]*:[^\s]+$/.test(type)) { fail("关系 ID/类型无效或重复：" + name); }
            if (mode && mode !== "Internal") {
                if (mode === "External") { fail("不支持外部关系，未检索任何外部资源：" + name + " (" + id + ")"); }
                fail("不支持的关系 TargetMode：" + mode);
            }
            if (/vbaProject|macroEnabled|digital-signature/i.test(type)) { fail("不支持宏或签名工作簿关系"); }
            target = normalizedTarget(state, owner, target);
            mode = {id: id, type: type, target: target};
            result.list.push(mode); put(result.byId, id, mode);
            elementChildren(child, function () { fail("Relationship 不应包含子元素"); });
        });
        return result;
    }
    function contentTypes(state, doc) {
        var node = expectRoot(doc, "Types", CONTENT_NS, "[Content_Types].xml"), defaults = {}, overrides = {}, extension, type, part;
        elementChildren(node, function (child) {
            if (child.namespaceURI !== CONTENT_NS) { fail("内容类型命名空间无效"); }
            type = child.getAttribute("ContentType");
            if (!type || /[\s]/.test(type) || /macroEnabled|vbaProject|binary.macroEnabled/i.test(type)) { fail("不支持宏、二进制或无效内容类型"); }
            if (child.localName === "Default") {
                extension = child.getAttribute("Extension");
                if (!extension || !/^[a-zA-Z0-9_-]+$/.test(extension) || own(defaults, extension.toLowerCase())) { fail("默认内容类型扩展名无效或重复"); }
                put(defaults, extension.toLowerCase(), type);
            } else if (child.localName === "Override") {
                part = child.getAttribute("PartName");
                if (!part || part.charAt(0) !== "/") { fail("覆盖内容类型 PartName 必须从 / 开始"); }
                part = normalizedTarget(state, "", part);
                if (own(overrides, part)) { fail("重复的内容类型覆盖：" + part); }
                put(overrides, part, type);
            } else { fail("内容类型包含未知元素"); }
            elementChildren(child, function () { fail("内容类型声明不应有子元素"); });
        });
        return function (name) {
            var dot = name.lastIndexOf(".");
            return get(overrides, name) || (dot >= 0 ? get(defaults, name.substring(dot + 1).toLowerCase()) : null) || "";
        };
    }
    function officeType(type, suffix) { return type === OFFICE_REL + "/" + suffix || type === STRICT_REL + "/" + suffix; }
    function parseWorkbook(state, doc, part, relationships) {
        var node = expectRoot(doc, "workbook", [MAIN, STRICT_MAIN], part), namespace = node.namespaceURI, props = singleton(node, "workbookPr", namespace, false), sheetList = singleton(node, "sheets", namespace, true);
        var sheets = [], names = {}, ids = {}, relIds = {};
        state.date1904 = props ? booleanAttribute(props, "date1904", false) : false;
        elementChildren(sheetList, function (child) {
            var name, id, relationId, relation, visibility;
            if (child.namespaceURI !== namespace || child.localName !== "sheet") { fail("工作簿 sheets 结构不支持"); }
            name = child.getAttribute("name"); id = child.getAttribute("sheetId");
            if (!name || name.length > 31 || /[\[\]:*?\/\\]/.test(name) || own(names, name.toLowerCase())) { fail("工作表名称无效或重复：" + name); }
            id = boundedInteger(id, 4294967295, "sheetId", false);
            if (own(ids, String(id))) { fail("工作簿含重复 sheetId"); }
            relationId = child.getAttributeNS(namespace === MAIN ? OFFICE_REL : STRICT_REL, "id");
            if (!relationId || own(relIds, relationId)) { fail("工作表关系 ID 缺失或重复：" + name); }
            relation = get(relationships.byId, relationId);
            if (!relation) { fail("工作表关系缺失：" + name); }
            if (officeType(relation.type, "chartsheet")) { fail("不支持图表工作表（chartsheet）：" + name); }
            if (!officeType(relation.type, "worksheet")) { fail("只支持普通 worksheet 工作表：" + name); }
            if (state.typeOf(relation.target) !== WORKSHEET_CT) { fail("工作表部件内容类型无效：" + name); }
            visibility = child.getAttribute("state");
            if (visibility && visibility !== "visible" && visibility !== "hidden" && visibility !== "veryHidden") { fail("工作表可见性状态无效：" + name); }
            put(names, name.toLowerCase(), true); put(ids, String(id), true); put(relIds, relationId, true);
            sheets.push({name: name, part: relation.target, state: visibility || "visible"});
        });
        if (!sheets.length) { fail("工作簿没有普通工作表"); }
        return sheets;
    }

    function splitFormat(format) {
        var sections = [], current = "", quoted = false, bracket = false, i, character;
        for (i = 0; i < format.length; i += 1) {
            character = format.charAt(i);
            if (character === "\\" || character === "_" || character === "*") {
                if (i + 1 >= format.length) { fail("数字格式转义不完整"); }
                current += character + format.charAt(i + 1); i += 1; continue;
            }
            if (character === '"') { quoted = !quoted; current += character; continue; }
            if (!quoted && character === "[") { if (bracket) { fail("数字格式括号嵌套无效"); } bracket = true; }
            if (!quoted && character === "]") { if (!bracket) { fail("数字格式括号不匹配"); } bracket = false; }
            if (!quoted && !bracket && character === ";") { sections.push(current); current = ""; } else { current += character; }
        }
        if (quoted || bracket) { fail("数字格式引号/括号不完整"); }
        sections.push(current);
        if (sections.length > 4) { fail("数字格式分段超过四段"); }
        return sections;
    }
    function classifySection(format) {
        var i = 0, text = "", character, end, token, condition = false, elapsed = false;
        while (i < format.length) {
            character = format.charAt(i);
            if (character === "\"") {
                i += 1; while (i < format.length && format.charAt(i) !== "\"") { i += 1; } i += 1; continue;
            }
            if (character === "\\" || character === "_" || character === "*") { i += 2; continue; }
            if (character === "[") {
                end = format.indexOf("]", i + 1); token = format.substring(i + 1, end).toLowerCase();
                if (/^[hms]+$/.test(token)) { elapsed = true; text += token; }
                else if (/^[<>=]/.test(token)) { condition = true; }
                i = end + 1; continue;
            }
            text += character.toLowerCase(); i += 1;
        }
        return {date: /[ymdhs]/.test(text) && text !== "general", day: /[yd]/.test(text) || (/[m]/.test(text) && !elapsed && !/[hs]/.test(text) && text.indexOf("am/pm") < 0 && text.indexOf("a/p") < 0), time: /[hs]/.test(text) || text.indexOf("am/pm") >= 0 || text.indexOf("a/p") >= 0, elapsed: elapsed, condition: condition};
    }
    function builtInFormat(id) {
        if ((id >= 0 && id <= 13) || (id >= 37 && id <= 44) || id === 48 || id === 49) { return [{date: false}]; }
        if ((id >= 14 && id <= 17) || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)) { return [{date: true, day: true, time: false, elapsed: false}]; }
        if (id >= 18 && id <= 21) { return [{date: true, day: false, time: true, elapsed: false}]; }
        if (id === 22) { return [{date: true, day: true, time: true, elapsed: false}]; }
        if (id === 45 || id === 47) { return [{date: true, day: false, time: true, elapsed: false}]; }
        if (id === 46) { return [{date: true, day: false, time: true, elapsed: true}]; }
        fail("不支持未声明的数字格式编号：" + id);
    }
    function parseStyles(state, doc, part) {
        var node = expectRoot(doc, "styleSheet", [MAIN, STRICT_MAIN], part), namespace = node.namespaceURI, custom = {}, customCodes = {}, base = [], styles = [], formats, bases, xfs, collectionCounts = {};
        ["fonts", "fills", "borders"].forEach(function (name) {
            var collection = singleton(node, name, namespace, false), count = 0;
            if (collection) {
                elementChildren(collection, function (item) {
                    if (item.namespaceURI !== namespace || item.localName !== (name === "fonts" ? "font" : (name === "fills" ? "fill" : "border"))) { fail("样式集合结构无效：" + name); }
                    count += 1; if (count > MAX_STYLES) { fail("样式集合超过 65536：" + name); }
                });
                listCount(collection, count, name);
            }
            collectionCounts[name] = count;
        });
        function listCount(parent, length, label) {
            if (parent && parent.hasAttribute("count") && boundedInteger(parent.getAttribute("count"), MAX_STYLES, label + " count", true) !== length) { fail(label + " count 与实际记录数不一致"); }
        }
        function formatFor(id) { return own(custom, String(id)) ? get(custom, String(id)) : builtInFormat(id); }
        function xfsInto(parent, target, isBase) {
            if (!parent) { return; }
            elementChildren(parent, function (xf) {
                var id, baseId = null, effective, apply;
                if (xf.namespaceURI !== namespace || xf.localName !== "xf") { fail("styles xf 结构无效"); }
                if (target.length >= MAX_STYLES) { fail("单元格样式超过 " + MAX_STYLES); }
                if (xf.hasAttribute("xfId")) {
                    baseId = boundedInteger(xf.getAttribute("xfId"), MAX_STYLES - 1, "xfId", true);
                    if (isBase || baseId >= base.length) { fail("样式 xfId 引用无效"); }
                }
                id = xf.hasAttribute("numFmtId") ? boundedInteger(xf.getAttribute("numFmtId"), 65535, "numFmtId", true) : null;
                apply = booleanAttribute(xf, "applyNumberFormat", null);
                effective = id === null ? (baseId === null ? 0 : base[baseId].id) : id;
                if (apply === false && baseId !== null) { effective = base[baseId].id; }
                target.push({id: effective, code: get(customCodes, String(effective)) || "", formats: formatFor(effective)});
                if (id !== null) { formatFor(id); }
                ["fontId", "fillId", "borderId"].forEach(function (attribute) {
                    if (xf.hasAttribute(attribute)) {
                        var index = boundedInteger(xf.getAttribute(attribute), MAX_STYLES - 1, attribute, true), count = collectionCounts[attribute === "fontId" ? "fonts" : (attribute === "fillId" ? "fills" : "borders")];
                        if (index >= count && (index !== 0 || count !== 0)) { fail("样式 " + attribute + " 引用越界"); }
                    }
                });
            });
            listCount(parent, target.length, "xf");
        }
        formats = singleton(node, "numFmts", namespace, false);
        if (formats) {
            var actual = 0;
            elementChildren(formats, function (format) {
                var id, code, sections, compiled = [], anyDate = false, conditional = false;
                if (format.namespaceURI !== namespace || format.localName !== "numFmt") { fail("numFmt 结构无效"); }
                id = boundedInteger(format.getAttribute("numFmtId"), 65535, "numFmtId", true); code = format.getAttribute("formatCode");
                if (code === null || code === "" || code.length > 4096 || own(custom, String(id))) { fail("numFmt 缺少格式、超过 4096 字符或编号重复"); }
                sections = splitFormat(code);
                sections.forEach(function (section) { var value = classifySection(section); compiled.push(value); anyDate = anyDate || value.date; conditional = conditional || value.condition; });
                if (anyDate && conditional) { fail("不支持带条件比较的日期格式：" + id); }
                put(custom, String(id), compiled); put(customCodes, String(id), code); actual += 1;
                if (actual > MAX_STYLES) { fail("数字格式数量超过 65536"); }
            });
            listCount(formats, actual, "numFmt");
        }
        bases = singleton(node, "cellStyleXfs", namespace, false); xfs = singleton(node, "cellXfs", namespace, true);
        xfsInto(bases, base, true); xfsInto(xfs, styles, false);
        if (!styles.length) { fail("styles.xml 的 cellXfs 不能为空"); }
        return styles;
    }
    function numericIsZero(value) { return !/[1-9]/.test(value.split(/[eE]/)[0]); }
    function numericPrecision(value) {
        var match = /^([+-]?)([0-9]*)(?:\.([0-9]*))?(?:[eE]([+-]?[0-9]+))?$/.exec(value), digits, exponent, integerDigits;
        if (!match) { return true; }
        digits = (match[2] + (match[3] || "")).replace(/^0+/, "");
        if (!digits) { return false; }
        exponent = Number(match[4] || "0");
        integerDigits = digits.length + exponent - (match[3] || "").length;
        return !isFinite(exponent) || integerDigits > 15 || digits.replace(/0+$/, "").length > 15 || integerDigits < -307 || (integerDigits === -307 && Math.abs(Number(value)) < 2.2250738585072014e-308);
    }
    function selectedFormat(style, value) {
        var formats = style.formats;
        if (formats.length >= 3 && numericIsZero(value)) { return formats[2]; }
        if (formats.length >= 2 && value.charAt(0) === "-" && !numericIsZero(value)) { return formats[1]; }
        return formats[0];
    }
    function pad(value, digits) { var result = String(value); while (result.length < digits) { result = "0" + result; } return result; }
    function timeText(milliseconds) {
        var hours = Math.floor(milliseconds / 3600000), minutes = Math.floor((milliseconds % 3600000) / 60000), seconds = Math.floor((milliseconds % 60000) / 1000), fraction = milliseconds % 1000;
        return pad(hours, 2) + ":" + pad(minutes, 2) + ":" + pad(seconds, 2) + (fraction ? "." + pad(fraction, 3).replace(/0+$/, "") : "");
    }
    function dateSerial(value, format, date1904) {
        var serial, days, milliseconds, epoch, date, dateText, durationDays, rest, hours, minutes, seconds;
        if (value.length > 128) { return null; }
        serial = Number(value);
        if (!isFinite(serial) || serial < 0 || serial > (date1904 ? 2957003.99999999 : 2958465.99999999)) { return null; }
        days = Math.floor(serial); milliseconds = Math.round((serial - days) * 86400000);
        if (milliseconds >= 86400000) { milliseconds = 0; days += 1; }
        if (format.elapsed) {
            durationDays = days; rest = milliseconds; hours = Math.floor(rest / 3600000); rest %= 3600000; minutes = Math.floor(rest / 60000); rest %= 60000; seconds = rest / 1000;
            return "P" + (durationDays ? durationDays + "D" : "") + "T" + (hours ? hours + "H" : "") + (minutes ? minutes + "M" : "") + (seconds || (!hours && !minutes) ? String(seconds) + "S" : "");
        }
        if (!date1904 && days === 60) { return null; }
        if (!format.day && days === 0) { return timeText(milliseconds); }
        epoch = Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 31);
        date = new Date(epoch + (days - (!date1904 && days > 60 ? 1 : 0)) * 86400000);
        if (date.getUTCFullYear() < 1 || date.getUTCFullYear() > 9999) { return null; }
        dateText = pad(date.getUTCFullYear(), 4) + "-" + pad(date.getUTCMonth() + 1, 2) + "-" + pad(date.getUTCDate(), 2);
        return dateText + (format.time || milliseconds ? "T" + timeText(milliseconds) : "");
    }
    function validIso(value) {
        var match = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(Z|[+-]\d{2}:\d{2})?)?$/.exec(value), year, month, day, days, zone;
        if (!match) { return false; }
        year = parseInt(match[1], 10); month = parseInt(match[2], 10); day = parseInt(match[3], 10);
        if (year < 1 || month < 1 || month > 12) { return false; }
        days = [31, (year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        if (day < 1 || day > days[month - 1]) { return false; }
        if (match[4] && (parseInt(match[4], 10) > 23 || parseInt(match[5], 10) > 59 || parseInt(match[6], 10) > 59)) { return false; }
        zone = match[7];
        if (zone && zone !== "Z" && (parseInt(zone.substring(1, 3), 10) > 14 || parseInt(zone.substring(4, 6), 10) > 59 || (zone.substring(1, 3) === "14" && zone.substring(4, 6) !== "00"))) { return false; }
        return true;
    }
    function parseSharedStrings(state, doc, part) {
        var node = expectRoot(doc, "sst", [MAIN, STRICT_MAIN], part), namespace = node.namespaceURI, child = node.firstChild, strings = [];
        return new state.P(function (resolve, reject) {
            function step() {
                var processed = 0, unique;
                try {
                    check(state.options);
                    while (child && processed < 512) {
                        if (child.nodeType === 1) {
                            if (child.namespaceURI !== namespace || child.localName !== "si") { fail("共享字符串表结构不支持"); }
                            if (strings.length >= MAX_CELLS) { fail("共享字符串条目超过 5000000"); }
                            strings.push(richText(child, namespace)); processed += 1;
                        } else if ((child.nodeType === 3 || child.nodeType === 4) && /[^\x20\t\r\n]/.test(child.nodeValue || "")) { fail("共享字符串表含意外文本"); }
                        child = child.nextSibling;
                    }
                    if (child) { root.setTimeout(step, 0); } else {
                        if (node.hasAttribute("uniqueCount")) { unique = boundedInteger(node.getAttribute("uniqueCount"), MAX_CELLS, "共享字符串 uniqueCount", true); if (unique !== strings.length) { fail("共享字符串 uniqueCount 与实际不一致"); } }
                        if (node.hasAttribute("count")) { boundedInteger(node.getAttribute("count"), 4294967295, "共享字符串 count", true); }
                        check(state.options); resolve(strings);
                    }
                } catch (error) { reject(error); }
            }
            step();
        });
    }
    function columnNumber(letters, maximum) {
        var result = 0, i, upper = letters.toUpperCase();
        for (i = 0; i < upper.length; i += 1) { result = result * 26 + upper.charCodeAt(i) - 64; if (result > maximum) { fail("物理列超过上限 " + maximum); } }
        return result - 1;
    }
    function styleIndex(state, value) {
        var index = boundedInteger(value, MAX_STYLES - 1, "单元格样式索引", true);
        if (index >= state.styles.length) { fail("单元格样式索引越界：" + value); }
        return index;
    }
    function parseCell(state, node, namespace, defaultStyle, counts, where) {
        var type = node.getAttribute("t") || "n", style = node.hasAttribute("s") ? styleIndex(state, node.getAttribute("s")) : defaultStyle, v = null, inline = null, formula = null, value, risk = "", format, converted, rawValue = null, stringIndex, effectiveStyle = state.styles[style], result;
        if (node.hasAttribute("cm") || node.hasAttribute("vm")) { fail("不支持含富数据/元数据索引的单元格：" + where); }
        if (["s", "n", "b", "d", "e", "str", "inlineStr"].indexOf(type) < 0) { fail("不支持单元格类型 " + type + "：" + where); }
        elementChildren(node, function (child) {
            if (child.namespaceURI !== namespace) { fail("单元格命名空间不支持：" + where); }
            if (child.localName === "v") { if (v) { fail("单元格重复 v：" + where); } v = child; }
            else if (child.localName === "is") { if (inline) { fail("单元格重复 is：" + where); } inline = child; }
            else if (child.localName === "f") { if (formula) { fail("单元格重复公式：" + where); } formula = child; }
            else { fail("不支持的单元格子元素 " + child.localName + "：" + where); }
        });
        if (formula) {
            value = formula.getAttribute("t");
            if (value && ["normal", "shared"].indexOf(value) < 0) { fail("首版不支持数组、数据表或其他范围公式的缓存，请先在 Excel 中另存值工作簿：" + where); }
            scalar(formula, "公式");
            if (!v || type === "inlineStr" || inline) { fail("公式缺少可用的保存缓存，不能计算：" + where); }
            counts.formulas += 1;
        }
        if (type === "inlineStr") {
            if (v || !inline) { fail("inlineStr 结构无效：" + where); }
            value = richText(inline, namespace); type = "s";
        } else {
            if (inline) { fail("非 inlineStr 单元格含 is：" + where); }
            if (!v) {
                if (type === "n" && !formula) {
                    return {type: "n", value: "", risk: "", format: {numFmtId: effectiveStyle.id, code: effectiveStyle.code || ""}};
                }
                fail("单元格缺少值：" + where);
            }
            value = scalar(v, "单元格 v");
            if (type === "s") {
                if (!state.strings) { fail("单元格引用共享字符串，但共享字符串表缺失：" + where); }
                stringIndex = boundedInteger(value, MAX_CELLS - 1, "共享字符串索引", true);
                if (stringIndex >= state.strings.length) { fail("共享字符串索引越界：" + where); }
                value = state.strings[stringIndex];
            } else if (type === "str") { value = xstring(value); type = "s"; }
            else if (type === "n") {
                if (!NUMBER_RE.test(value)) { fail("数字字面量无效（未进行 Number 转换）：" + where); }
                format = selectedFormat(state.styles[style], value);
                if (format.date) {
                    rawValue = value; converted = dateSerial(value, format, state.date1904); counts.dates += 1; type = "d";
                    if (converted === null) { risk = "无效或超范围日期"; } else { value = converted; }
                } else if (numericPrecision(value)) { risk = "数字超过15位整数/有效位或超出Excel安全数值范围，原值可能已失真"; counts.precision += 1; }
            } else if (type === "b") { if (value !== "0" && value !== "1") { fail("布尔单元格必须为 0/1：" + where); } }
            else if (type === "e") {
                if (!hasOwn.call(ERROR_CODES, value)) { fail("不支持的 Excel 错误值：" + where + " " + value); }
                counts.errors += 1; risk = "Excel错误值";
            } else if (type === "d") { counts.dates += 1; if (!validIso(value)) { risk = "无效ISO日期/时间"; } }
        }
        if (formula) { risk = "公式缓存可能过期"; }
        if (value !== "") { state.nonempty += 1; if (state.nonempty > MAX_CELLS) { fail("工作簿非空单元格超过 5000000"); } }
        result = {type: type, value: value, risk: risk, format: {numFmtId: effectiveStyle.id, code: effectiveStyle.code || ""}};
        if (rawValue !== null) { result.rawValue = rawValue; result.date1904 = !!state.date1904; }
        return result;
    }
    function parseWorksheet(state, doc, sheet) {
        var node = expectRoot(doc, "worksheet", [MAIN, STRICT_MAIN], sheet.part), namespace = node.namespaceURI, data = singleton(node, "sheetData", namespace, true), cols = singleton(node, "cols", namespace, false), columnStyles = [], columnSeen = [], rows = [], counts = warnings(), rowNode = data.firstChild, previousRow = -1, lastNonempty = -1;
        if (cols) {
            elementChildren(cols, function (col) {
                var min, max, index, i;
                if (col.namespaceURI !== namespace || col.localName !== "col") { fail("列样式结构不支持：" + sheet.name); }
                min = boundedInteger(col.getAttribute("min"), 16384, "列样式 min", false); max = boundedInteger(col.getAttribute("max"), 16384, "列样式 max", false);
                if (max < min) { fail("列样式范围倒置"); }
                index = col.hasAttribute("style") ? styleIndex(state, col.getAttribute("style")) : 0;
                for (i = min - 1; i < Math.min(max, MAX_COLS); i += 1) {
                    if (columnSeen[i]) { fail("不支持相互重叠的列样式范围"); }
                    columnSeen[i] = true; columnStyles[i] = index;
                }
            });
        }
        return new state.P(function (resolve, reject) {
            function step() {
                var processed = 0, rowIndex, rowStyle, row, previousColumn, reference, match, column, cellRow, cell, rowHasValue, current;
                try {
                    check(state.options);
                    while (rowNode && processed < 128) {
                        current = rowNode; rowNode = rowNode.nextSibling;
                        if (current.nodeType !== 1) {
                            if ((current.nodeType === 3 || current.nodeType === 4) && /[^\x20\t\r\n]/.test(current.nodeValue || "")) { fail("sheetData 含意外文本"); }
                            continue;
                        }
                        if (current.namespaceURI !== namespace || current.localName !== "row") { fail("sheetData 包含非 row 元素"); }
                        rowIndex = current.hasAttribute("r") ? boundedInteger(current.getAttribute("r"), MAX_ROWS, "物理行", false) - 1 : previousRow + 1;
                        if (rowIndex >= MAX_ROWS) { fail("工作表物理行超过 200001：" + sheet.name); }
                        if (rowIndex <= previousRow) { fail("工作表行重复或未按物理行升序排列：" + sheet.name); }
                        rowStyle = current.hasAttribute("s") ? styleIndex(state, current.getAttribute("s")) : null;
                        if (!booleanAttribute(current, "customFormat", false)) { rowStyle = null; }
                        row = []; previousColumn = -1; rowHasValue = false;
                        elementChildren(current, function (cellNode) {
                            var defaultStyle;
                            if (cellNode.namespaceURI !== namespace || cellNode.localName !== "c") { fail("row 包含不支持元素：" + sheet.name); }
                            reference = cellNode.getAttribute("r");
                            if (reference) {
                                match = /^([a-zA-Z]+)([1-9][0-9]*)$/.exec(reference);
                                if (!match) { fail("单元格坐标无效：" + reference); }
                                column = columnNumber(match[1], MAX_COLS); cellRow = boundedInteger(match[2], MAX_ROWS, "单元格物理行", false) - 1;
                                if (cellRow !== rowIndex) { fail("单元格坐标与所属行不一致：" + reference); }
                            } else { column = previousColumn + 1; }
                            if (column >= MAX_COLS) { fail("工作表物理列超过 256：" + sheet.name); }
                            if (column <= previousColumn) { fail("单元格重复或未按列升序排列：" + sheet.name + " " + reference); }
                            defaultStyle = rowStyle !== null ? rowStyle : (columnStyles[column] === undefined ? 0 : columnStyles[column]);
                            cell = parseCell(state, cellNode, namespace, defaultStyle, counts, sheet.name + "!" + (reference || columnLetters(column) + (rowIndex + 1)));
                            while (row.length <= column) { row.push(null); }
                            row[column] = cell; previousColumn = column;
                            if (cell && cell.value !== "") { rowHasValue = true; }
                        });
                        while (rows.length < rowIndex) { rows.push([]); }
                        rows.push(row); previousRow = rowIndex;
                        if (rowHasValue) { lastNonempty = rowIndex; }
                        processed += 1;
                    }
                    progress(state.options, "正在读取「" + sheet.name + "」：" + (previousRow + 1) + " 个物理行");
                    if (rowNode) { root.setTimeout(step, 0); } else {
                        rows.length = lastNonempty + 1;
                        check(state.options); resolve({name: sheet.name, rows: rows, warnings: counts, state: sheet.state || "visible"});
                    }
                } catch (error) { reject(error); }
            }
            step();
        });
    }

    function checkFilename(name) {
        if (typeof name !== "string" || !/\.xlsx$/i.test(name) || /[\x00-\x1f]/.test(name)) { fail("仅支持普通未加密 .xlsx 文件（不支持 xls/xlsm/xlsb）"); }
        return name;
    }
    function decode(buffer, name, options) {
        var env = runtime(), P = env.Promise;
        return P.resolve().then(function () {
            var bytes, tag = arrayTag.call(buffer), state;
            options = options || {}; check(options); name = checkFilename(name || "workbook.xlsx");
            if (tag === "[object ArrayBuffer]") { if (buffer.byteLength > MAX_INPUT) { fail("输入 XLSX 超过 64 MiB 压缩文件上限"); } bytes = new root.Uint8Array(buffer); }
            else if (tag === "[object Uint8Array]") { if (buffer.byteLength > MAX_INPUT) { fail("输入 XLSX 超过 64 MiB 压缩文件上限"); } bytes = new root.Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength); }
            else { fail("decode 仅接受 ArrayBuffer 或 Uint8Array"); }
            progress(options, "正在检查 ZIP 中央目录和大小限制");
            state = {P: P, options: options, meta: preflight(bytes, options), zip: null, rels: {}, styles: [{id: 0, code: "", formats: builtInFormat(0)}], strings: null, nonempty: 0};
            if (!own(state.meta.byName, "[Content_Types].xml") || !own(state.meta.byName, "_rels/.rels")) { fail("缺少 XLSX 内容类型或包关系部件"); }
            check(options);
            return new env.Zip().loadAsync(bytes, {checkCRC32: false, createFolders: false, decodeFileName: legacyName}).then(function (zip) {
                var names = Object.keys(zip.files), i, metadata, relationNames = [], chain;
                state.zip = zip; check(options);
                if (names.length !== state.meta.entries.length) { fail("JSZip 读取的部件数量与预检不一致"); }
                for (i = 0; i < names.length; i += 1) {
                    metadata = get(state.meta.byName, names[i]);
                    if (!metadata || !!zip.files[names[i]].dir !== metadata.directory) { fail("JSZip 读取的名称/类型与预检不一致"); }
                    if (/\.rels$/i.test(names[i]) && !metadata.directory) { relationNames.push(names[i]); }
                }
                return xmlPart(state, "[Content_Types].xml").then(function (doc) {
                    state.typeOf = contentTypes(state, doc); chain = P.resolve();
                    relationNames.forEach(function (part) {
                        chain = chain.then(function () {
                            progress(options, "正在检查本地关系：" + part);
                            return xmlPart(state, part).then(function (relationDoc) { put(state.rels, part, parseRelationships(state, relationDoc, part)); });
                        });
                    });
                    return chain;
                }).then(function () {
                    var rootRelationships = get(state.rels, "_rels/.rels"), office = [], part, relations;
                    if (!rootRelationships) { fail("包关系部件缺失"); }
                    rootRelationships.list.forEach(function (relation) { if (officeType(relation.type, "officeDocument")) { office.push(relation); } });
                    if (office.length !== 1) { fail("必须恰好存在一个 officeDocument 工作簿关系"); }
                    part = office[0].target;
                    if (state.typeOf(part) !== WORKBOOK_CT) { fail("仅支持普通 XLSX workbook 类型，不支持宏/二进制/模板工作簿"); }
                    relations = get(state.rels, relationshipPart(part));
                    if (!relations) { fail("工作簿关系部件缺失：" + relationshipPart(part)); }
                    return xmlPart(state, part).then(function (doc) {
                        var sheets = parseWorkbook(state, doc, part, relations), styles = [], strings = [], preparation = P.resolve();
                        relations.list.forEach(function (relation) {
                            if (officeType(relation.type, "styles")) { styles.push(relation.target); }
                            if (officeType(relation.type, "sharedStrings")) { strings.push(relation.target); }
                        });
                        if (styles.length > 1 || strings.length > 1) { fail("工作簿有重复 styles/sharedStrings 关系"); }
                        if (styles.length) {
                            if (state.typeOf(styles[0]) !== STYLES_CT) { fail("styles 内容类型无效"); }
                            preparation = preparation.then(function () { progress(options, "正在读取样式和日期格式"); return xmlPart(state, styles[0]).then(function (styleDoc) { state.styles = parseStyles(state, styleDoc, styles[0]); }); });
                        }
                        if (strings.length) {
                            if (state.typeOf(strings[0]) !== STRINGS_CT) { fail("sharedStrings 内容类型无效"); }
                            preparation = preparation.then(function () { progress(options, "正在读取共享字符串"); return xmlPart(state, strings[0]).then(function (stringDoc) { return parseSharedStrings(state, stringDoc, strings[0]); }).then(function (values) { state.strings = values; }); });
                        }
                        return preparation.then(function () {
                            var result = {name: name, sheets: [], warnings: warnings()}, loadSheets = P.resolve();
                            sheets.forEach(function (sheet) {
                                loadSheets = loadSheets.then(function () {
                                    progress(options, "正在解压并校验「" + sheet.name + "」");
                                    return xmlPart(state, sheet.part).then(function (sheetDoc) { return parseWorksheet(state, sheetDoc, sheet); }).then(function (parsed) { result.sheets.push(parsed); addWarnings(result.warnings, parsed.warnings); });
                                });
                            });
                            return loadSheets.then(function () { progress(options, "读取完成"); state.zip = null; state.strings = null; state.rels = null; return result; });
                        });
                    });
                });
            });
        });
    }
    function load(file, options) {
        var env = runtime(), P = env.Promise;
        return new P(function (resolve, reject) {
            var reader;
            try {
                options = options || {}; check(options);
                if (!root.FileReader || !file || arrayTag.call(file) !== "[object File]") { fail("load 需要浏览器 File 和 FileReader"); }
                checkFilename(file.name);
                if (typeof file.size !== "number" || !isFinite(file.size) || file.size < 0 || file.size > MAX_INPUT) { fail("输入 XLSX 文件大小无效或超过 64 MiB 压缩上限"); }
                progress(options, "正在本地读取文件"); reader = new root.FileReader();
                reader.onerror = function () { reject(new Error("无法读取本地文件：" + (reader.error && reader.error.message ? reader.error.message : file.name))); };
                reader.onabort = function () { reject(new Error("操作已取消")); };
                reader.onprogress = function () { try { check(options); } catch (error) { reader.abort(); reject(error); } };
                reader.onload = function () { try { check(options); resolve(decode(reader.result, file.name, options)); } catch (error) { reject(error); } };
                reader.readAsArrayBuffer(file);
            } catch (error) { reject(error); }
        });
    }

    function utf8Length(text) {
        var length = 0, i, code;
        for (i = 0; i < text.length; i += 1) {
            code = text.charCodeAt(i);
            if (code < 128) { length += 1; } else if (code < 2048) { length += 2; }
            else if (code >= 55296 && code <= 56319 && i + 1 < text.length && text.charCodeAt(i + 1) >= 56320 && text.charCodeAt(i + 1) <= 57343) { length += 4; i += 1; }
            else { length += 3; }
        }
        return length;
    }
    function xmlBuilder(options, label, ledger) {
        var parts = [], buffer = "", bytes = 0;
        label = label || "XML 部件";
        return {
            add: function (text) {
                var size = utf8Length(text), next = bytes + size, context = ledger && ledger.context ? "；" + ledger.context : "";
                check(options);
                if (next > MAX_OUTPUT_XML) { fail("导出 " + label + " 未压缩 XML 为 " + (next / MIB).toFixed(2) + " MiB，超过 192 MiB 上限" + context); }
                if (ledger && ledger.generatedBytes + size > MAX_OUTPUT_TOTAL) { fail("导出总未压缩 XML 超过 384 MiB 上限" + context); }
                bytes = next;
                if (ledger) { ledger.generatedBytes += size; }
                buffer += text;
                if (buffer.length >= 65536) { parts.push(buffer); buffer = ""; }
            },
            finish: function () {
                var text;
                check(options);
                if (buffer) { parts.push(buffer); buffer = ""; }
                text = parts.join(""); parts = [];
                return {text: text, bytes: bytes};
            }
        };
    }
    function escapeAttribute(value) { return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;").replace(/\r/g, "&#13;").replace(/\n/g, "&#10;").replace(/\t/g, "&#9;"); }
    function appendString(builder, value, options) {
        var i, code, next, character, chunk = "";
        if (value.length > MAX_OUTPUT_XML) { fail("导出单个字符串超过 192 MiB XML 部件上限"); }
        for (i = 0; i < value.length; i += 1) {
            if (i % 4096 === 0) { check(options); }
            code = value.charCodeAt(i); character = value.charAt(i);
            if (character === "_" && /^_x[0-9a-fA-F]{4}_/.test(value.substring(i, i + 7))) { chunk += "_x005F_"; }
            else if ((code < 32 && code !== 9 && code !== 10) || code === 65534 || code === 65535 || (code >= 56320 && code <= 57343)) { chunk += "_x" + pad(code.toString(16).toUpperCase(), 4) + "_"; }
            else if (code >= 55296 && code <= 56319) {
                next = value.charCodeAt(i + 1);
                if (next >= 56320 && next <= 57343) { chunk += character + value.charAt(i + 1); i += 1; }
                else { chunk += "_x" + pad(code.toString(16).toUpperCase(), 4) + "_"; }
            } else if (character === "&") { chunk += "&amp;"; }
            else if (character === "<") { chunk += "&lt;"; }
            else if (character === ">") { chunk += "&gt;"; }
            else if (character === "\"") { chunk += "&quot;"; }
            else if (character === "'") { chunk += "&apos;"; }
            else { chunk += character; }
            if (chunk.length >= 4096) { builder.add(chunk); chunk = ""; }
        }
        if (chunk) { builder.add(chunk); }
    }
    function addUnsigned(left, right) {
        var result = "", carry = 0, i = left.length - 1, j = right.length - 1, sum;
        while (i >= 0 || j >= 0 || carry) {
            sum = (i >= 0 ? left.charCodeAt(i) - 48 : 0) + (j >= 0 ? right.charCodeAt(j) - 48 : 0) + carry;
            result = String(sum % 10) + result; carry = Math.floor(sum / 10); i -= 1; j -= 1;
        }
        return result.replace(/^0+(?=\d)/, "");
    }
    function addSerialDays(value, days) {
        value = value.replace(/^([+]?)[.]/, "$10.");
        var match = /^([+]?)([0-9]+)(?:\.([0-9]*))?(?:[eE]([+-]?[0-9]+))?$/.exec(value), integer, fraction, exponent, point, digits;
        if (!match || !isFinite(Number(value)) || Number(value) < 0 || Number(value) > 2958465.99999999) { return null; }
        integer = match[2]; fraction = match[3] || ""; exponent = Number(match[4] || "0");
        if (!isFinite(exponent) || Math.abs(exponent) > 128) { return null; }
        digits = integer + fraction; point = integer.length + exponent;
        if (point <= 0) { digits = new Array(1 - point).join("0") + digits; point = 1; integer = "0"; fraction = digits; }
        else if (point > digits.length) { integer = digits + new Array(point - digits.length + 1).join("0"); fraction = ""; }
        else { integer = digits.substring(0, point); fraction = digits.substring(point); }
        integer = addUnsigned(integer.replace(/^0+/, "") || "0", String(days));
        return integer + (fraction ? "." + fraction : "");
    }
    function formatDescriptor(cell, effectiveType) {
        var format = cell.format, id = 0, code = "";
        if (format !== undefined && format !== null) {
            if (typeof format !== "object" || typeof format.numFmtId !== "number" || Math.floor(format.numFmtId) !== format.numFmtId || format.numFmtId < 0 || format.numFmtId > 65535 || typeof format.code !== "string" || format.code.length > 4096) { fail("导出单元格数字格式元数据无效"); }
            id = format.numFmtId; code = format.code;
        }
        if (id >= 164) {
            if (!code) { fail("自定义数字格式缺少原始 format.code"); }
            splitFormat(code); classifySection(code);
        } else if (id !== 49) { builtInFormat(id); }
        if (effectiveType === "s" && id === 0 && !code) { id = 49; }
        return {numFmtId: id, code: code};
    }
    function outputStyle(state, cell, effectiveType) {
        var format = formatDescriptor(cell, effectiveType), id = format.numFmtId, code = format.code, mapped, key, index;
        if (id >= 164 || code) {
            if (code && own(state.outputCodes, code)) {
                id = get(state.outputCodes, code);
            } else if (code && id < 164) {
                while (own(state.outputCustomIds, String(state.nextCustomId))) { state.nextCustomId += 1; }
                if (state.nextCustomId > 65535) { fail("合并的自定义数字格式超过 65372 种"); }
                id = state.nextCustomId; state.nextCustomId += 1;
            } else if (own(state.outputCustomIds, String(id)) && get(state.outputCustomIds, String(id)) !== code) {
                while (own(state.outputCustomIds, String(state.nextCustomId))) { state.nextCustomId += 1; }
                if (state.nextCustomId > 65535) { fail("合并的自定义数字格式超过 65372 种"); }
                id = state.nextCustomId; state.nextCustomId += 1;
            }
            if (id >= 164) {
                if (!own(state.outputCustomIds, String(id))) { put(state.outputCustomIds, String(id), code); state.outputCustomRecords.push({id: id, code: code}); }
                if (!own(state.outputCodes, code)) { put(state.outputCodes, code, id); }
            }
        }
        mapped = {numFmtId: id, code: id >= 164 ? code : ""};
        key = String(mapped.numFmtId) + "|" + mapped.code;
        if (own(state.outputStyleMap, key)) { return get(state.outputStyleMap, key); }
        index = state.outputStyles.length;
        if (index >= MAX_STYLES) { fail("导出单元格数字样式超过 65536"); }
        state.outputStyles.push(mapped); put(state.outputStyleMap, key, index);
        return index;
    }
    function sharedString(state, value) {
        var index;
        if (own(state.sharedMap, value)) { index = get(state.sharedMap, value); }
        else {
            if (state.sharedStrings.length >= MAX_OUTPUT_CELLS) { fail("导出唯一字符串超过 8000000 个"); }
            index = state.sharedStrings.length; state.sharedStrings.push(value); put(state.sharedMap, value, index);
        }
        state.sharedCount += 1;
        return index;
    }
    function columnLetters(column) {
        var result = "", value = column + 1;
        while (value > 0) { value -= 1; result = String.fromCharCode(65 + value % 26) + result; value = Math.floor(value / 26); }
        return result;
    }
    function validSheetName(name) {
        var i, code;
        if (typeof name !== "string" || !name || name.length > 31 || /[\[\]:*?\/\\]/.test(name) || name.charAt(0) === "'" || name.charAt(name.length - 1) === "'") { fail("导出工作表名称无效（1–31 字符，不能含 []:*?/\\ 或首尾单引号）"); }
        for (i = 0; i < name.length; i += 1) {
            code = name.charCodeAt(i);
            if (code < 32 || code === 65534 || code === 65535 || (code >= 56320 && code <= 57343)) { fail("导出工作表名含非法字符"); }
            if (code >= 55296 && code <= 56319) { if (!(name.charCodeAt(i + 1) >= 56320 && name.charCodeAt(i + 1) <= 57343)) { fail("导出工作表名 Unicode 无效"); } i += 1; }
        }
        return name;
    }
    function writeCell(builder, cell, reference, state) {
        var type, value, format, styleIndexValue, asShared = false, serial, styleType;
        if (cell === null || cell === undefined) { return; }
        if (typeof cell !== "object" || typeof cell.value !== "string" || typeof cell.risk !== "string" || ["s", "n", "b", "d", "e"].indexOf(cell.type) < 0) { fail("导出单元格必须符合 {type,value:string,risk:string}：" + reference); }
        state.occupied += 1;
        if (state.occupied > MAX_OUTPUT_CELLS) { fail("导出占用单元格超过8000000：工作表「"+state.context+"」单元格 "+reference+"；请精简明细或拆分正文。"); }
        type = cell.type; value = cell.value; format = cell.format;
        if (type === "n" && value !== "" && !NUMBER_RE.test(value)) { fail("导出数字字面量无效：" + reference); }
        if (type === "b" && value !== "0" && value !== "1") { fail("导出布尔值必须为 0/1：" + reference); }
        if (type === "e" && !hasOwn.call(ERROR_CODES, value)) { fail("导出 Excel 错误值不支持：" + reference); }
        if (type === "n" && value !== "" && (numericPrecision(value) || /超过15|有效位|可能已失真/.test(cell.risk))) { asShared = true; }
        if (type === "s") { asShared = true; }
        if (type === "d" && cell.risk && cell.rawValue === undefined) { asShared = true; }
        styleType = asShared ? "s" : type;
        styleIndexValue = outputStyle(state, cell, styleType);
        if (asShared) {
            if (type !== "s") { styleIndexValue = outputStyle(state, {type: "s", value: value, risk: cell.risk, format: {numFmtId: 49, code: ""}}, "s"); }
            builder.add("<c r=\"" + reference + "\" s=\"" + styleIndexValue + "\" t=\"s\"><v>" + sharedString(state, value) + "</v></c>");
            return;
        }
        if (value === "") {
            builder.add("<c r=\"" + reference + "\" s=\"" + styleIndexValue + "\"/>");
            return;
        }
        if (type === "d" && cell.rawValue !== undefined && cell.rawValue !== null) {
            if (!NUMBER_RE.test(cell.rawValue)) { fail("日期 rawValue 数字字面量无效：" + reference); }
            format = selectedFormat({formats:cell.format && cell.format.code ? splitFormat(cell.format.code).map(classifySection) : builtInFormat(cell.format ? cell.format.numFmtId : 0)}, cell.rawValue);
            serial = cell.date1904 && format.day && !format.elapsed ? addSerialDays(cell.rawValue, 1462) : cell.rawValue;
            if (serial === null) { fail("日期 rawValue 超出可安全重建范围：" + reference); }
            builder.add("<c r=\"" + reference + "\" s=\"" + styleIndexValue + "\" t=\"n\"><v>" + escapeAttribute(serial) + "</v></c>");
            return;
        }
        if (type === "d") {
            if (!validIso(value)) { fail("日期值不是有效 ISO 日期/时间，无法导出为 t=d：" + reference); }
            builder.add("<c r=\"" + reference + "\" s=\"" + styleIndexValue + "\" t=\"d\"><v>" + escapeAttribute(value) + "</v></c>");
            return;
        }
        builder.add("<c r=\"" + reference + "\" s=\"" + styleIndexValue + "\" t=\"" + type + "\"><v>" + escapeAttribute(value) + "</v></c>");
    }
    function writeWorksheet(state, rows, name) {
        var builder = xmlBuilder(state.options, name, state), rowIndex = 0;
        if (!isArray(rows) || rows.length > MAX_OUTPUT_ROWS) { return state.P.reject(new Error("导出每张工作表最多 200001 行，rows 必须为数组：" + name)); }
        builder.add("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"" + MAIN + "\"><sheetData>");
        return new state.P(function (resolve, reject) {
            function step() {
                var end = Math.min(rows.length, rowIndex + 128), row, column;
                try {
                    check(state.options);
                    while (rowIndex < end) {
                        row = rows[rowIndex];
                        if (!isArray(row) || row.length > MAX_OUTPUT_COLS) { fail("导出行必须为数组且最多 263 列：" + name + " 第 " + (rowIndex + 1) + " 行"); }
                        builder.add("<row r=\"" + (rowIndex + 1) + "\">");
                        for (column = 0; column < row.length; column += 1) { writeCell(builder, row[column], columnLetters(column) + (rowIndex + 1), state); }
                        builder.add("</row>"); rowIndex += 1;
                    }
                    progress(state.options, "正在生成「" + name + "」：" + rowIndex + "/" + rows.length + " 行");
                    if (rowIndex < rows.length) { root.setTimeout(step, 0); } else { builder.add("</sheetData></worksheet>"); resolve(builder.finish()); }
                } catch (error) { reject(error); }
            }
            step();
        });
    }
    function writeSharedStrings(state) {
        var builder = xmlBuilder(state.options, "sharedStrings.xml", state), i;
        builder.add("<?xml version=\"1.0\" encoding=\"UTF-8\"?><sst xmlns=\"" + MAIN + "\" count=\"" + state.sharedCount + "\" uniqueCount=\"" + state.sharedStrings.length + "\">");
        for (i = 0; i < state.sharedStrings.length; i += 1) {
            check(state.options);
            builder.add("<si><t xml:space=\"preserve\">"); appendString(builder, state.sharedStrings[i], state.options); builder.add("</t></si>");
            if (i % 256 === 0) { progress(state.options, "正在生成共享字符串：" + i + "/" + state.sharedStrings.length); }
        }
        builder.add("</sst>");
        return builder.finish();
    }
    function writeStyles(state) {
        var builder = xmlBuilder(state.options, "styles.xml", state), i, style, custom;
        builder.add("<?xml version=\"1.0\" encoding=\"UTF-8\"?><styleSheet xmlns=\"" + MAIN + "\">");
        if (state.outputCustomRecords.length) {
            builder.add("<numFmts count=\"" + state.outputCustomRecords.length + "\">");
            for (i = 0; i < state.outputCustomRecords.length; i += 1) { custom = state.outputCustomRecords[i]; builder.add("<numFmt numFmtId=\"" + custom.id + "\" formatCode=\"" + escapeAttribute(custom.code) + "\"/>"); }
            builder.add("</numFmts>");
        }
        builder.add("<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border/></borders>");
        builder.add("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"" + state.outputStyles.length + "\">");
        for (i = 0; i < state.outputStyles.length; i += 1) { style = state.outputStyles[i]; builder.add("<xf numFmtId=\"" + style.numFmtId + "\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"1\"/>"); }
        builder.add("</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles><dxfs count=\"0\"/><tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleMedium9\"/></styleSheet>");
        return builder.finish();
    }
    function normalizedMappingRows(mapping) {
        var result = [], i, j, row, cell;
        if (!isArray(mapping)) { fail("result.columnMapping 必须为二维数组"); }
        for (i = 0; i < mapping.length; i += 1) {
            row = mapping[i]; if (!isArray(row)) { fail("result.columnMapping 的每行必须为数组"); } result.push([]);
            for (j = 0; j < row.length; j += 1) { cell = row[j]; result[i].push(cell === null || cell === undefined ? null : (typeof cell === "object" && typeof cell.value === "string" && typeof cell.type === "string" ? cell : {type: "s", value: String(cell), risk: ""})); }
        }
        return result;
    }
    function generateBlob(state, zip) {
        return new state.P(function (resolve, reject) {
            var stream, settled = false, chunks = [], length = 0, reports = 0;
            function stop(error) { if (settled) { return; } settled = true; chunks = []; if (stream) { stream.pause(); } reject(error); }
            try {
                check(state.options);
                stream = zip.generateInternalStream({type: "uint8array", compression: "DEFLATE", compressionOptions: {level: 6}, streamFiles: true, mimeType: MIME});
                stream.on("data", function (chunk, metadata) {
                    if (settled) { return; }
                    try {
                        check(state.options); length += chunk.length;
                        state.compressedBytes = length;
                        if (length > MAX_OUTPUT_COMPRESSED) { fail("生成的 XLSX 压缩大小为 " + (length / MIB).toFixed(2) + " MiB，超过 64 MiB 输出上限"); }
                        chunks.push(chunk); reports += 1;
                        if (reports % 32 === 0) { progress(state.options, "正在压缩新 XLSX：" + Math.floor(metadata && metadata.percent ? metadata.percent : 0) + "%"); }
                    } catch (error) { stop(error); }
                });
                stream.on("error", function (error) { stop(new Error("生成 XLSX 失败：" + (error && error.message ? error.message : String(error)))); });
                stream.on("end", function () {
                    var blob;
                    if (settled) { return; }
                    try {
                        check(state.options);
                        blob = new root.Blob(chunks, {type: MIME});
                        state.metrics = {partBytes: {}, totalUncompressedBytes: state.totalOutputBytes, generatedBytes: state.generatedBytes, compressedBytes: length, compressedLimitBytes: MAX_OUTPUT_COMPRESSED};
                        Object.keys(state.partBytes).forEach(function (key) { state.metrics.partBytes[key] = state.partBytes[key]; });
                        if (state.options && typeof state.options.metrics === "function") { state.options.metrics(state.metrics); }
                        chunks = []; progress(state.options, "新 XLSX 已生成"); settled = true; resolve(blob);
                    } catch (error) { stop(error); }
                });
                stream.resume();
            } catch (error) { stop(error); }
        });
    }
    function exportWorkbook(result, filename, options) {
        var env = runtime(), P = env.Promise;
        return P.resolve().then(function () {
            var state = {P: P, options: options || {}, occupied: 0, generatedBytes: 0, totalOutputBytes: 0, partBytes: {}, context: "", sharedMap: {}, sharedStrings: [], sharedCount: 0, outputStyles: [], outputStyleMap: {}, outputCustomIds: {}, outputCodes: {}, outputCustomRecords: [], nextCustomId: 164}, zip = new env.Zip(), sheets, detailsName = "明细", mappingName = "列对应", total = 0, chain = P.resolve(), typeXml, relXml, workbookXml, workbookRels, stylesXml, sharedXml;
            check(state.options);
            if (!root.Blob) { fail("浏览器缺少 Blob，无法生成本地 XLSX"); }
            if (filename !== undefined && filename !== null) { checkFilename(filename); }
            if (!result || !isArray(result.rows) || typeof result.sheetName !== "string") { fail("export 需要 result.rows 数组和 sheetName"); }
            if (result.canExport === false) { fail("严格模式结果禁止导出：请先处理问题或明确开启仅处理有效项并重新预览。"); }
            sheets = [{name: validSheetName(result.sheetName), rows: result.rows}];
            function uniqueName(base) { var candidate = base, suffix = 1, found, i;do { found = false;for (i = 0; i < sheets.length; i += 1) { if (sheets[i].name.toLowerCase() === candidate.toLowerCase()) { found = true;break; } }if (found) { suffix += 1;candidate = base + suffix; } } while (found);return validSheetName(candidate); }
            if (result.details !== undefined && result.details !== null) {
                if (!isArray(result.details)) { fail("result.details 必须为数组"); }
                if (result.details.length > 1 && result.details.length <= MAX_AUDIT_ROWS) { sheets.push({name: uniqueName("明细"), rows: result.details}); }
                else if(result.details.length>1) { var detailAt = 1, detailRows;while (detailAt < result.details.length) { detailRows = [result.details[0]].concat(result.details.slice(detailAt, detailAt + MAX_AUDIT_ROWS - 1));sheets.push({name: uniqueName("明细"), rows: detailRows});detailAt += MAX_AUDIT_ROWS - 1; } }
            }
            if (result.columnMapping !== undefined && result.columnMapping !== null) { sheets.push({name: uniqueName("列对应"), rows: normalizedMappingRows(result.columnMapping)}); }
            if (result.stages !== undefined && result.stages !== null) {
                if (!isArray(result.stages)) { fail("result.stages 必须为数组"); }
                var stageRows = [["步骤", "执行状态", "结果说明", "统计 / 处理参数"]], statusNames = {completed:"已完成", blocked:"严格模式阻断", skipped:"未执行"};
                result.stages.forEach(function (stage) { stageRows.push([stage.name || "", statusNames[stage.status] || stage.status || "", stage.summary || "", JSON.stringify({parameters:stage.parameters || {},stats:stage.stats || {}})]); });
                stageRows = stageRows.map(function (row) { return row.map(function (text) { return {type:"s", value:String(text), risk:"", format:{numFmtId:49,code:""}}; }); });
                sheets.push({name: uniqueName("处理步骤"), rows: stageRows});
            }
            if (result.detailSummary) {
                var ds=result.detailSummary, modeNames={issues:"仅问题样例",none:"不附明细",full:"完整记录"}, summaryRows=[["明细记录方式","累计可记录事件","需核对/所选记录总数","实际保留记录","未附记录","未保留的所选记录","说明"],[modeNames[ds.mode]||ds.mode,String(ds.totalRecords),String(ds.eligibleRecords),String(ds.retainedRecords),String(ds.omittedRecords),String(ds.omittedEligible),"正文全部保留，明细策略不减少校验范围或问题统计；样例按处理顺序保留。"]];
                sheets.push({name:uniqueName("记录摘要"),rows:summaryRows.map(function(row){return row.map(function(text){return {type:"s",value:String(text),risk:"",format:{numFmtId:49,code:""}};});})});
            }
            var preflightCells=0, preflightParts=[];
            sheets.forEach(function(sheet){var i,j,row,count=0;if(!isArray(sheet.rows)||sheet.rows.length>MAX_OUTPUT_ROWS){fail("导出「"+sheet.name+"」超过200,001物理行。");}for(i=0;i<sheet.rows.length;i+=1){if(i%256===0){check(state.options);}row=sheet.rows[i];if(!isArray(row)||row.length>MAX_OUTPUT_COLS){fail("导出行必须为数组且最多263列："+sheet.name+" 第"+(i+1)+"行");}for(j=0;j<row.length;j+=1){if(row[j]!==null&&row[j]!==undefined){count+=1;}}}preflightCells+=count;preflightParts.push(sheet.name+" "+count+"格");});
            if(preflightCells>MAX_OUTPUT_CELLS){fail("导出预检查：正文与附加表共 "+preflightCells+" 个占用单元格，超过 "+MAX_OUTPUT_CELLS+" 上限（"+preflightParts.join("；")+"）。请将明细设为仅问题样例/不附明细，或拆分正文后重试；正文不会截断。");}
            function addPart(name, text, size) {
                size = size === undefined ? utf8Length(text) : size;
                if (size > MAX_OUTPUT_XML) { fail("导出 XML 部件 " + name + " 为 " + (size / MIB).toFixed(2) + " MiB，超过 192 MiB 上限"); }
                if (state.totalOutputBytes + size > MAX_OUTPUT_TOTAL) { fail("导出总未压缩 XML 超过 384 MiB 上限"); }
                state.totalOutputBytes += size; state.partBytes[name] = size; total += size; zip.file(name, text, {binary: false, createFolders: false});
            }
            state.totalOutputBytes = 0;
            typeXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"" + CONTENT_NS + "\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"" + WORKBOOK_CT + "\"/>";
            relXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"" + PACKAGE_REL + "\"><Relationship Id=\"rId1\" Type=\"" + OFFICE_REL + "/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>";
            workbookXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><workbook xmlns=\"" + MAIN + "\" xmlns:r=\"" + OFFICE_REL + "\"><sheets>";
            workbookRels = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"" + PACKAGE_REL + "\">";
            sheets.forEach(function (sheet, index) {
                var number = index + 1;
                typeXml += "<Override PartName=\"/xl/worksheets/sheet" + number + ".xml\" ContentType=\"" + WORKSHEET_CT + "\"/>";
                workbookXml += "<sheet name=\"" + escapeAttribute(sheet.name) + "\" sheetId=\"" + number + "\" r:id=\"rId" + number + "\"/>";
                workbookRels += "<Relationship Id=\"rId" + number + "\" Type=\"" + OFFICE_REL + "/worksheet\" Target=\"worksheets/sheet" + number + ".xml\"/>";
                chain = chain.then(function () { state.context = sheet.name; return writeWorksheet(state, sheet.rows, sheet.name).then(function (xml) { addPart("xl/worksheets/sheet" + number + ".xml", xml.text, xml.bytes); }); });
            });
            typeXml += "</Types>"; workbookXml += "</sheets></workbook>";
            return chain.then(function () {
                if (!state.outputStyles.length) { outputStyle(state, {type: "s", value: "", risk: "", format: {numFmtId: 49, code: ""}}, "s"); }
                stylesXml = writeStyles(state); addPart("xl/styles.xml", stylesXml.text, stylesXml.bytes);
                if (state.sharedStrings.length) { sharedXml = writeSharedStrings(state); addPart("xl/sharedStrings.xml", sharedXml.text, sharedXml.bytes); }
                typeXml = typeXml.replace("</Types>", "<Override PartName=\"/xl/styles.xml\" ContentType=\"" + STYLES_CT + "\"/>" + (state.sharedStrings.length ? "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"" + STRINGS_CT + "\"/>" : "") + "</Types>");
                workbookXml = workbookXml;
                workbookRels += "<Relationship Id=\"rIdStyles\" Type=\"" + OFFICE_REL + "/styles\" Target=\"styles.xml\"/>";
                if (state.sharedStrings.length) { workbookRels += "<Relationship Id=\"rIdShared\" Type=\"" + OFFICE_REL + "/sharedStrings\" Target=\"sharedStrings.xml\"/>"; }
                workbookRels += "</Relationships>";
                addPart("[Content_Types].xml", typeXml); addPart("_rels/.rels", relXml); addPart("xl/workbook.xml", workbookXml); addPart("xl/_rels/workbook.xml.rels", workbookRels);
                progress(state.options, "正在压缩全新 XLSX"); return generateBlob(state, zip);
            });
        });
    }

    function display(cell) {
        if (cell === null || cell === undefined) { return ""; }
        if (typeof cell !== "object" || typeof cell.value !== "string") { return String(cell); }
        return cell.value;
    }

    return {load: load, decode: decode, "export": exportWorkbook, display: display};
}));

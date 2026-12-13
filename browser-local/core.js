(function (root, factory) {
    if (typeof module === "object" && module.exports) { module.exports = factory(require("./blank.js"),require("./policy.js")); }
    else { root.ExcelWorkbenchCore = factory(root.ExcelWorkbenchBlank,root.ExcelWorkbenchPolicy); }
}(this, function (Blank, Policy) {
    "use strict";
    var EDGE = /^[ \t\r\n]+|[ \t\r\n]+$/g;
    function cell(value) {
        if (value && typeof value === "object" && typeof value.type === "string" && Object.prototype.hasOwnProperty.call(value, "value")) return value;
        if (value === null || typeof value === "undefined") return null;
        if (typeof value === "number") return {type:"n", value:String(value), risk:""};
        if (typeof value === "boolean") return {type:"b", value:value ? "1" : "0", risk:""};
        return {type:"s", value:String(value), risk:""};
    }
    function text(value) {
        var c = cell(value);
        return c === null ? "" : String(c.value);
    }
    function isBlank(value, options) { return Blank.isBlank(cell(value), options); }
    function risky(value) { return value && (value.risk || value.formula || value.type === "e"); }
    function own(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }
    function error(message) { throw new Error(message); }
    function cancelled(options, row) {
        if (options && typeof options.cancelled === "function" && options.cancelled()) error("操作已取消");
    }
    function normalizedDecimal(raw) {
        var match = /^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(String(raw));
        if (!match || (!match[2] && !match[3])) return null;
        var negative = match[1] === "-", whole = match[2] || "0", fraction = match[3] || "", exp = parseInt(match[4] || "0", 10);
        if (!isFinite(exp) || Math.abs(exp) > 500) return null;
        var digits = (whole + fraction).replace(/^0+/, ""), exponent = exp - fraction.length;
        if (!digits) return "0";
        while (digits.length > 1 && digits.charAt(digits.length - 1) === "0") { digits = digits.slice(0, -1); exponent += 1; }
        return (negative ? "-" : "") + digits + "e" + String(exponent);
    }
    function keyInfo(value, options) {
        var c = cell(value), raw, canonical, opts = options || {};
        if (risky(c)) return {empty:false, risk:true, reason:c.risk || "公式或错误单元格", key:""};
        if (isBlank(c, opts)) return {empty:true, risk:false, key:""};
        raw = String(c.value);
        if (c.type === "n") {
            canonical = normalizedDecimal(raw);
            if (canonical === null) return {empty:false, risk:true, reason:"数值格式无法精确解析", key:""};
            return {empty:false, risk:false, key:"n:" + canonical};
        }
        if (c.type === "b") return {empty:false, risk:false, key:"b:" + (raw === "1" || raw.toLowerCase() === "true" ? "1" : "0")};
        if (c.type === "d") return {empty:false, risk:false, key:"d:" + raw};
        if (opts.trim !== false) raw = raw.replace(EDGE, "");
        if (opts.ignoreCase) raw = raw.toLowerCase();
        if (raw === "") return {empty:true, risk:false, key:""};
        return {empty:false, risk:false, key:"s:" + raw};
    }
    function validateSheet(item, label) {
        if (!item || !Array.isArray(item.rows)) error(label + "：工作表数据不可用");
        if (typeof item.headerIndex !== "number" || !isFinite(item.headerIndex) || Math.floor(item.headerIndex) !== item.headerIndex || item.headerIndex < 0 || item.headerIndex >= item.rows.length) error(label + "：表头行超出工作表范围");
        if (item.rows.length - item.headerIndex - 1 > Policy.limits.dataRows) error(label + "：超过 200,000 个数据行上限");
    }
    function validateColumn(column, label) {
        if (typeof column !== "number" || column < 0 || column > 255 || Math.floor(column) !== column) error(label + "：请选择第 1 到第 256 列");
    }
    function cloneRow(row) { return Array.isArray(row) ? row.slice(0) : []; }
    function pad(row, width) { var out = cloneRow(row); while (out.length < width) out.push(null); return out; }
    function maxColumns(rows) { var max = 0, i; for (i = 0; i < rows.length; i += 1) if (rows[i] && rows[i].length > max) max = rows[i].length; return max; }
    function outputCell(value) { return {type:"s", value:String(value), risk:""}; }
    function headerText(value, options) {
        var info = keyInfo(value, options);
        if (info.risk) error("表头包含不可判定的风险单元格，请先在 Excel 中修正表头");
        return info.empty ? "" : info.key;
    }
    function physicalIdentity(a, b) {
        if (a.sheetName !== b.sheetName) return false;
        if (a.fileId !== undefined && b.fileId !== undefined) return a.fileId === b.fileId;
        return a.rows === b.rows || (!!a.fileName && !!b.fileName && a.fileName.toLowerCase() === b.fileName.toLowerCase());
    }
    function cloneCell(value) {
        var source = cell(value), result, k;
        if (source === null) return null;
        result = {};
        for (k in source) if (own(source, k)) {
            if (k === "format" && source.format) result.format = {numFmtId:source.format.numFmtId, code:source.format.code || ""};
            else result[k] = source[k];
        }
        return result;
    }
    function limitedRows(hits, reference, full, skip, count) {
        var labels = [], i = 0, emitted = 0, limit = Math.min(count, 20);
        while (i < hits.length && emitted < limit) {
            if (hits[i].row !== skip) {
                labels.push(full ? (reference.fileName || "") + " / " + (reference.sheetName || "") + " 第" + hits[i].row + "行" : String(hits[i].row)); emitted += 1;
            }
            i += 1;
        }
        if (count > emitted) labels.push("另有 " + (count - emitted) + " 行");
        return labels.join(full ? "；" : ", ");
    }
    function compare(reference, target, options) {
        var opts = options || {}, index = Object.create(null), targetGroups = Object.create(null), indexedRows = Object.create(null), riskyReference = 0, audit = Policy.audit(opts);
        validateSheet(reference, "查找范围表"); validateSheet(target, "待检查表");
        validateColumn(opts.referenceColumn, "查找范围的匹配列"); validateColumn(opts.targetColumn, "待检查表的匹配列");
        var sameIdentity = physicalIdentity(reference, target), rr, tr, sourceRow, entry, hits, skip, count, info;
        if (sameIdentity && opts.referenceColumn !== opts.targetColumn) error("同表查重请在待检查表和查找范围中选择同一匹配列，以便准确排除当前物理行。");
        for (rr = reference.headerIndex + 1; rr < reference.rows.length; rr += 1) {
            cancelled(opts, rr); sourceRow = reference.rows[rr] || []; entry = keyInfo(sourceRow[opts.referenceColumn], opts);
            if (entry.risk) { riskyReference += 1; continue; }
            if (entry.empty) continue;
            if (!own(index, entry.key)) index[entry.key] = [];
            index[entry.key].push({row:rr + 1}); indexedRows[rr] = entry.key;
        }
        var width = Math.max(maxColumns(target.rows.slice(target.headerIndex)), opts.targetColumn + 1);
        var header = pad(target.rows[target.headerIndex], width);
        ["查重结果", "查找范围行号", "其他匹配数", "原始行号"].forEach(function (name) { header.push(outputCell(name)); });
        var rows = [header], records = [], details = [], stats = {matched:0, multiple:0, notFound:0, uncertain:0, emptyKey:0, riskyKey:0, targetRows:0, duplicateGroups:0, duplicateRows:0, selfComparison:sameIdentity ? 1 : 0};
        var status, row, rowNumbers, group;
        for (tr = target.headerIndex + 1; tr < target.rows.length; tr += 1) {
            cancelled(opts, tr); row = pad(target.rows[tr], width); entry = keyInfo(row[opts.targetColumn], opts);
            hits = !entry.risk && !entry.empty && own(index, entry.key) ? index[entry.key] : [];
            skip = sameIdentity && own(indexedRows, String(tr)) && indexedRows[tr] === entry.key ? tr + 1 : -1;
            count = hits.length - (skip >= 0 ? 1 : 0);
            if (entry.risk) { status = "需核对（待检查键风险）"; stats.riskyKey += 1; }
            else if (entry.empty) { status = "空键（不参与查重）"; stats.emptyKey += 1; }
            else if (count) {
                status = sameIdentity ? "重复（另有 " + count + " 行）" : (count > 1 ? "查找范围多条匹配（" + count + "）" : "匹配 1 行");
                if (count > 1) stats.multiple += 1; else stats.matched += 1;
            } else if (riskyReference) { status = "未找到（查找范围含风险键，需核对）"; stats.uncertain += 1; }
            else { status = sameIdentity ? "无重复（已排除自身）" : "未找到"; stats.notFound += 1; }
            rowNumbers = limitedRows(hits, reference, false, skip, count);
            row.push(outputCell(status)); row.push(outputCell(rowNumbers)); row.push({type:"n", value:String(count), risk:""}); row.push({type:"n", value:String(tr + 1), risk:""});
            info = {row:row, physicalRow:tr + 1, group:null}; records.push(info); stats.targetRows += 1;
            if (!entry.risk && !entry.empty) {
                if (!own(targetGroups, entry.key)) targetGroups[entry.key] = {first:tr + 1, count:0};
                group = targetGroups[entry.key]; group.count += 1; info.group = group;
            }
            if ((entry.risk || status.indexOf("需核对") >= 0 || count > 1 || (sameIdentity && count > 0)) && audit.accept(entry.risk || status.indexOf("需核对") >= 0)) details.push([outputCell(status), outputCell(target.fileName || ""), outputCell(target.sheetName || ""), outputCell(String(tr + 1)), cloneCell(row[opts.targetColumn]), outputCell(limitedRows(hits, reference, true, skip, count))]);
        }
        Object.keys(targetGroups).forEach(function (key) { var g = targetGroups[key]; if (g.count > 1) { stats.duplicateGroups += 1; stats.duplicateRows += g.count; } });
        if (opts.groupDuplicatesFirst !== false) records.sort(function (a, b) {
            var ad = !!a.group && a.group.count > 1, bd = !!b.group && b.group.count > 1;
            if (ad !== bd) return ad ? -1 : 1;
            if (ad && a.group.first !== b.group.first) return a.group.first - b.group.first;
            return a.physicalRow - b.physicalRow;
        });
        for (tr = 0; tr < records.length; tr += 1) { cancelled(opts, tr); rows.push(records[tr].row); }
        stats.referenceRiskRows = riskyReference; stats.outputRows = stats.targetRows;
        return {rows:rows, stats:stats, details:details, detailSummary:audit.summary(), sheetName:"查重结果", warnings:[sameIdentity ? "同表查重按同一工作簿、同一工作表及原始行号排除自身；其他行相同值仍计为重复。" : "只输出待检查表的数据；查找范围只提供匹配依据，不会展开成多行。", opts.groupDuplicatesFirst === false ? "结果保持待检查表原行序。" : "待检查表中重复键对应的行优先显示，按首次出现顺序分组，组内保留原行序；风险键和空键不分组。"]};
    }
    function columnName(column) {
        var result = "", number = column + 1;
        while (number) { number -= 1; result = String.fromCharCode(65 + number % 26) + result; number = Math.floor(number / 26); }
        return result;
    }
    function merge(items, options) {
        var opts = options || {};
        if (!items || items.length < 2) error("请至少选择两张工作表进行合并");
        var i, r, c, item, h, width = 0, widths = [], head = [], count = 0, row, rows, warnings = [], conflicts = 0, padded = 0, labels, selected;
        for (i = 0; i < items.length; i += 1) { validateSheet(items[i], "第 " + (i + 1) + " 张表"); widths[i] = maxColumns(items[i].rows.slice(items[i].headerIndex)); width = Math.max(width, widths[i]); }
        if (width > 256) error("合并输入超过 256 列上限");
        warnings.push("列按物理位置对应：A 对 A、B 对 B，以最宽表的 " + width + " 列为基准；缺失列补空，不按列名重新排列。请确认各表相同位置的列含义一致。");
        var mapping = [[outputCell("结果列"), outputCell("结果表头"), outputCell("各来源原表头（按列表顺序）")]];
        for (c = 0; c < width; c += 1) {
            selected = null; labels = []; var distinct = Object.create(null), distinctCount = 0;
            for (i = 0; i < items.length; i += 1) {
                h = items[i].rows[items[i].headerIndex] || []; var value = h[c], label = text(value), normalized = headerText(value, opts);
                labels.push((i + 1) + ":" + (label || "（空）"));
                if (normalized) { if (!selected) selected = cloneCell(value); if (!own(distinct, normalized)) { distinct[normalized] = true; distinctCount += 1; } }
            }
            if (!selected) selected = outputCell(columnName(c) + "列");
            head.push(selected); mapping.push([outputCell(columnName(c)), cloneCell(selected), outputCell(labels.join("；"))]);
            if (distinctCount > 1) { conflicts += 1; if (conflicts <= 20) warnings.push(columnName(c) + " 列原表头不一致（" + labels.join("；") + "），结果采用第一个非空表头“" + text(selected) + "”；原数据仍按列位置保留。"); }
        }
        if (conflicts > 20) warnings.push("另有 " + (conflicts - 20) + " 列表头不同，完整对应关系见下载的“列对应”工作表。");
        head.push(outputCell("来源文件")); head.push(outputCell("来源工作表")); head.push(outputCell("来源行号")); rows = [head];
        for (i = 0; i < items.length; i += 1) {
            item = items[i];
            for (r = item.headerIndex + 1; r < item.rows.length; r += 1) {
                cancelled(opts, count); row = pad(item.rows[r], width); padded += Math.max(0, width - widths[i]);
                row.push(outputCell(item.fileName || "")); row.push(outputCell(item.sheetName || "")); row.push({type:"n",value:String(r + 1),risk:""}); rows.push(row); count += 1;
                if (count > Policy.limits.dataRows) error("合并结果超过 200,000 行上限");
            }
        }
        return {rows:rows, stats:{sources:items.length, mergedRows:count, widestColumns:width, headerConflicts:conflicts, paddedCells:padded}, details:[], columnMapping:mapping, warnings:warnings, sheetName:"合并结果"};
    }
    function filterPass(row, source, options) {
        var fcol = source.filterColumn;
        if (fcol === null || typeof fcol === "undefined" || fcol < 0 || Blank.isBlank(source.filterText, options)) return {pass:true, uncertain:false};
        var c = cell(row[fcol]), expected = String(source.filterText), actual, canonicalCell, canonicalFilter;
        if (risky(c)) return {pass:false, uncertain:true};
        actual = isBlank(c, options) ? "" : text(c);
        if (Blank.isBlankText(expected, options)) expected = "";
        if (options.trim !== false) { actual = actual.replace(EDGE, ""); expected = expected.replace(EDGE, ""); }
        if (source.filterMode === "equals") {
            if (c && c.type === "n") {
                canonicalCell = normalizedDecimal(c.value); canonicalFilter = normalizedDecimal(expected);
                if (canonicalCell === null || canonicalFilter === null) return {pass:false, uncertain:true};
                return {pass:canonicalCell === canonicalFilter, uncertain:false};
            }
            if (options.ignoreCase) { actual = actual.toLowerCase(); expected = expected.toLowerCase(); }
            return {pass:actual === expected, uncertain:false};
        }
        if (options.ignoreCase) { actual = actual.toLowerCase(); expected = expected.toLowerCase(); }
        if (source.filterMode === "starts") return {pass:actual.indexOf(expected) === 0, uncertain:false};
        if (source.filterMode === "notcontains") return {pass:actual.indexOf(expected) < 0, uncertain:false};
        return {pass:actual.indexOf(expected) >= 0, uncertain:false};
    }
    function fill(target, sources, options) {
        var opts = options || {}, policy = options && options.conflictPolicy ? options.conflictPolicy : "same", audit = Policy.audit(opts);
        if (policy !== "same" && policy !== "first" && policy !== "last") error("请选择有效的候选值冲突策略");
        validateSheet(target, "目标表"); validateColumn(opts.targetKeyColumn, "目标匹配列"); validateColumn(opts.writeColumn, "目标写入列");
        if (!sources || !sources.length) error("请至少选择一张来源工作表");
        var index = Object.create(null), blankValues = Object.create(null), riskyValues = Object.create(null), riskySourceKeys = 0, riskyFilters = 0, sourceDataRows = 0, i, r, item, row, entry, candidate, f, k;
        for (i = 0; i < sources.length; i += 1) {
            item = sources[i]; validateSheet(item, "第 " + (i + 1) + " 张来源表"); validateColumn(item.keyColumn, "来源匹配列"); validateColumn(item.valueColumn, "来源取值列");
            if (item.filterColumn >= 0) validateColumn(item.filterColumn, "来源筛选列");
            sourceDataRows += item.rows.length - item.headerIndex - 1;
            if (sourceDataRows > Policy.limits.dataRows) error("所选来源表合计超过 200,000 个数据行上限");
            for (r = item.headerIndex + 1; r < item.rows.length; r += 1) {
                cancelled(opts, r); row = item.rows[r] || []; f = filterPass(row, item, opts);
                if (f.uncertain) { riskyFilters += 1; continue; }
                if (!f.pass) continue;
                entry = keyInfo(row[item.keyColumn], opts);
                if (entry.risk) { riskySourceKeys += 1; continue; }
                if (entry.empty) continue;
                candidate = {cell:cell(row[item.valueColumn]), fileName:item.fileName || "", sheetName:item.sheetName || "", rowNumber:r + 1};
                if (!candidate.cell) candidate.cell = {type:"s", value:"", risk:""};
                if (risky(candidate.cell)) { if (!own(riskyValues, entry.key)) riskyValues[entry.key] = []; riskyValues[entry.key].push(candidate); continue; }
                if (isBlank(candidate.cell, opts)) { if (!own(blankValues, entry.key)) blankValues[entry.key] = []; blankValues[entry.key].push(candidate); continue; }
                if (!own(index, entry.key)) index[entry.key] = [];
                index[entry.key].push(candidate);
            }
        }
        var targetWidth = Math.max(maxColumns(target.rows.slice(target.headerIndex)), opts.writeColumn + 1), header = pad(target.rows[target.headerIndex], targetWidth);
        if (isBlank(header[opts.writeColumn], opts)) header[opts.writeColumn] = outputCell(opts.outputHeader || "匹配回填");
        header.push(outputCell("回填状态")); header.push(outputCell("候选数")); header.push(outputCell("命中来源"));
        var rows = [header], details = [], stats = {filled:0, keptExisting:0, notFound:0, conflicts:0, uncertain:0, emptyKey:0, emptyValue:0, firstChosen:0, lastChosen:0, targetRows:0};
        var targetRow, candidates, status, chosen, same, base, c, candidateSources, original, key;
        for (targetRow = target.headerIndex + 1; targetRow < target.rows.length; targetRow += 1) {
            cancelled(opts, targetRow); row = pad(target.rows[targetRow], targetWidth); entry = keyInfo(row[opts.targetKeyColumn], opts); key = entry.key;
            candidates = !entry.risk && !entry.empty && own(index, key) ? index[key] : [];
            var uncertainCandidates = !entry.risk && !entry.empty && own(riskyValues, key) ? riskyValues[key] : [];
            original = row[opts.writeColumn]; chosen = null; candidateSources = [];
            if (entry.risk) { status = "需核对（目标键风险）"; stats.uncertain += 1; }
            else if (entry.empty) { status = "空键"; stats.emptyKey += 1; }
            else if (opts.onlyEmpty !== false && !isBlank(original, opts)) {
                status = risky(original) ? "保留原值（值需核对）" : "保留原值"; stats.keptExisting += 1;
            } else if (risky(original)) { status = "需核对（目标原值含风险，保留）"; stats.uncertain += 1; }
            else if (riskySourceKeys) { status = "需核对（来源含不可判定键）"; stats.uncertain += 1; }
            else if (riskyFilters) { status = "需核对（筛选条件无法判断）"; stats.uncertain += 1; }
            else if (uncertainCandidates.length) { status = "需核对（匹配候选含风险值）"; stats.uncertain += 1; }
            else if (candidates.length) {
                same = true; base = keyInfo(candidates[0].cell, {trim:false, ignoreCase:false});
                for (c = 1; c < candidates.length; c += 1) {
                    var candidateKey = keyInfo(candidates[c].cell, {trim:false, ignoreCase:false});
                    if (candidateKey.risk) same = false;
                    else if (candidateKey.key !== base.key) same = false;
                }
                if (!same && policy === "same") { status = "冲突（候选值不同）"; stats.conflicts += 1; }
                else {
                    chosen = policy === "last" && !same ? candidates[candidates.length - 1] : candidates[0];
                    row[opts.writeColumn] = cloneCell(chosen.cell);
                    status = same ? "已填入（候选同值）" : (policy === "last" ? "已填入（取末条）" : "已填入（取首条）");
                    stats.filled += 1;
                    if (!same && policy === "first") stats.firstChosen += 1;
                    if (!same && policy === "last") stats.lastChosen += 1;
                }
            } else if (own(blankValues, key)) { status = "匹配值为空"; stats.emptyValue += 1; }
            else { status = "未找到"; stats.notFound += 1; }
            var allSources = candidates.concat(uncertainCandidates);
            for (c = 0; c < allSources.length && c < 3; c += 1) candidateSources.push(allSources[c].fileName + " / " + allSources[c].sheetName + " 第" + allSources[c].rowNumber + "行");
            if (allSources.length > 3) candidateSources.push("另有 " + (allSources.length - 3) + " 条");
            row.push(outputCell(status)); row.push(outputCell(String(candidates.length + uncertainCandidates.length + (own(blankValues, key) ? blankValues[key].length : 0)))); row.push(outputCell(candidateSources.join("；")));
            rows.push(row); stats.targetRows += 1;
            if ((status.indexOf("核对") >= 0 || status.indexOf("冲突") >= 0 || status.indexOf("为空") >= 0) && audit.accept(true)) details.push([outputCell(status), outputCell(target.fileName || ""), outputCell(target.sheetName || ""), outputCell(String(targetRow + 1)), outputCell(text(row[opts.targetKeyColumn])), outputCell(candidateSources.join("；"))]);
        }
        stats.sourceRows = sourceDataRows; stats.indexedCandidates = Object.keys(index).length; stats.riskySourceKeys = riskySourceKeys; stats.riskyFilters = riskyFilters;
        return {rows:rows, stats:stats, details:details, detailSummary:audit.summary(), sheetName:"回填结果"};
    }
    return {cell:cell, text:text, isBlank:isBlank, keyInfo:keyInfo, compare:compare, merge:merge, fill:fill};
}));

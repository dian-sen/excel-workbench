'use strict';

var assert = require('assert');
var Core = require('../core.js');
var passed = 0;
var failed = 0;

function cell(type, value, extra) {
    var out = {type:type, value:String(value), risk:''};
    var key;
    if (extra) for (key in extra) if (Object.prototype.hasOwnProperty.call(extra, key)) out[key] = extra[key];
    return out;
}
function s(value, extra) { return value === null || typeof value === 'undefined' ? null : cell('s', value, extra); }
function n(value, extra) { return cell('n', value, extra); }
function item(rows, fileName, sheetName, headerIndex) {
    return {fileName:fileName, sheetName:sheetName, rows:rows, headerIndex:typeof headerIndex === 'number' ? headerIndex : 0};
}
function compareOptions(extra) {
    var options = {referenceColumn:0, targetColumn:0};
    var key;
    if (extra) for (key in extra) if (Object.prototype.hasOwnProperty.call(extra, key)) options[key] = extra[key];
    return options;
}
function headerColumn(header, predicate, label) {
    var i;
    for (i = 0; i < header.length; i += 1) {
        if (predicate(String(header[i] && header[i].value || ''))) return i;
    }
    throw new Error('Missing ' + label + ' result column; headers=' + header.map(function (c) { return c && c.value; }).join('|'));
}
function compareColumns(result) {
    var header = result.rows[0];
    return {
        key:0,
        label:1,
        status:headerColumn(header, function (v) { return /状态|结果|重复/.test(v); }, 'status'),
        physical:headerColumn(header, function (v) { return /(?:目标|原始|物理).*(?:行号|行)|(?:目标|原始)行号/.test(v); }, 'original target physical row'),
        others:headerColumn(header, function (v) { return /其他匹配数|匹配数|其它匹配数/.test(v); }, 'other-match count')
    };
}
function valueAt(row, index) {
    return row[index] === null || typeof row[index] === 'undefined' ? null : row[index].value;
}
function findByLabel(result, columns, label) {
    var i;
    for (i = 1; i < result.rows.length; i += 1) if (valueAt(result.rows[i], columns.label) === label) return result.rows[i];
    throw new Error('Output row not found: ' + label);
}
function test(name, fn) {
    try {
        fn();
        passed += 1;
        console.log('PASS ' + name);
    } catch (error) {
        failed += 1;
        console.error('FAIL ' + name + '\n' + (error && error.stack ? error.stack : String(error)));
    }
}
function outputSourceName(row, index) { return valueAt(row, index); }

// Merge is positional: aliases choose the first nonblank source label, not a field-name join.
test('merge takes widest 2/4/3-column shape, aliases, fallback labels, warnings, and source order', function () {
    var a1 = s('A-1', {format:{numFmtId:49, code:'@'}, rawValue:'A-1'});
    var a2 = s('A-2');
    var b1 = n('12345678901234567890', {format:{numFmtId:1, code:'0.00'}, rawValue:'12345678901234567890'});
    var c1 = cell('d', '2024-01-02', {format:{numFmtId:14, code:'mm-dd-yy'}, rawValue:'45293', date1904:false});
    var first = item([
        [s('ID'), s('')],
        [a1, a2],
        [null, null]
    ], 'first.xlsx', 'Data', 0);
    var second = item([
        [s('编号'), s('Name'), s('Notes'), s('')],
        [b1]
    ], 'second.xlsx', 'Data', 0);
    var third = item([
        [s('Code'), s('Nombre'), s('Comment')],
        [c1, s('C-2'), s('C-3')]
    ], 'third.xlsx', 'Data', 0);
    var sources = [first, second, third];
    var before = JSON.stringify(sources);
    var result = Core.merge(sources);
    var width = 4;
    var dataRows = result.rows.slice(1);
    var sourceFileColumn = width;
    var sourceSheetColumn = width + 1;
    var sourceRowColumn = width + 2;
    var warnings = (result.warnings || []).join(' ');
    assert.strictEqual(result.rows[0].length, width + 3);
    assert.deepStrictEqual(result.rows[0].slice(0, width).map(function (c) { return c && c.value ? c.value.replace(/列$/, '') : c && c.value; }), ['ID', 'Name', 'Notes', 'D']);
    assert.strictEqual(result.stats.widestColumns, 4);
    assert.strictEqual(result.stats.headerConflicts, 3);
    assert.strictEqual(result.stats.paddedCells, 5);
    assert.strictEqual(result.columnMapping.length, width + 1);
    assert.strictEqual(valueAt(result.columnMapping[1], 0), 'A');
    assert.strictEqual(valueAt(result.columnMapping[1], 1), 'ID');
    assert.ok(valueAt(result.columnMapping[1], 2).indexOf('编号') >= 0);
    assert.ok(Array.isArray(result.warnings), 'merge result must expose readable warnings');
    assert.ok(/冲突|不同|不一致/.test(warnings), 'conflicting source header aliases need a warning');
    assert.ok(warnings.indexOf('ID') >= 0 && warnings.indexOf('编号') >= 0, 'header conflict warning should name the selected and competing aliases');
    assert.strictEqual(dataRows.length, 4, 'keep all physical data rows, including the blank row');
    assert.deepStrictEqual(dataRows.map(function (row) { return outputSourceName(row, sourceFileColumn); }), ['first.xlsx', 'first.xlsx', 'second.xlsx', 'third.xlsx']);
    assert.deepStrictEqual(dataRows.map(function (row) { return outputSourceName(row, sourceSheetColumn); }), ['Data', 'Data', 'Data', 'Data']);
    assert.deepStrictEqual(dataRows.map(function (row) { return outputSourceName(row, sourceRowColumn); }), ['2', '3', '2', '2']);
    assert.strictEqual(valueAt(dataRows[0], 0), 'A-1');
    assert.strictEqual(valueAt(dataRows[0], 1), 'A-2');
    assert.strictEqual(dataRows[1][0], null);
    assert.strictEqual(dataRows[1][1], null);
    assert.strictEqual(valueAt(dataRows[2], 0), '12345678901234567890');
    assert.strictEqual(dataRows[2][1], null, 'short row must be null-padded');
    assert.strictEqual(dataRows[2][2], null);
    assert.strictEqual(dataRows[2][3], null);
    assert.deepStrictEqual(dataRows[2][0], b1, 'numeric cell type/format/raw literal must survive merge');
    assert.deepStrictEqual(dataRows[3][0], c1, 'date format, raw serial, and date-system metadata must survive merge');
    assert.strictEqual(JSON.stringify(sources), before, 'merge must not mutate any input sheet');
});

test('merge width includes cells beyond short headers without dropping data', function () {
    var wideValue = n('2.75', {format:{numFmtId:2, code:'0.00'}, rawValue:'2.750'});
    var shortHeader = item([[s('Key'), s('Value')], [s('x'), s('y'), s('extra'), null, wideValue]], 'short.xlsx', 'S', 0);
    var other = item([[s('Key'), s('Value'), s('Extra')], [s('z'), s('q'), s('r')]], 'other.xlsx', 'S', 0);
    var result = Core.merge([shortHeader, other]);
    assert.strictEqual(result.rows[0].length, 8, 'five physical columns plus three provenance columns');
    assert.deepStrictEqual(result.rows[0].slice(0, 5).map(function (c) { return c && c.value ? c.value.replace(/列$/, '') : c && c.value; }), ['Key', 'Value', 'Extra', 'D', 'E']);
    assert.strictEqual(result.stats.widestColumns, 5);
    assert.strictEqual(result.stats.paddedCells, 2);
    assert.deepStrictEqual(result.rows[1].slice(0, 5).map(function (c) { return c && c.value; }), ['x', 'y', 'extra', null, '2.75']);
    assert.deepStrictEqual(result.rows[2].slice(0, 5).map(function (c) { return c && c.value; }), ['z', 'q', 'r', null, null]);
    assert.deepStrictEqual(result.rows[1][4], wideValue);
});

test('self compare excludes each physical row and groups duplicate keys stably with first rows annotated', function () {
    var rows = [
        [s('Title')],
        [null],
        [s('key'), s('label')],
        [s('solo'), s('solo-row')],
        [s('duo'), s('duo-first')],
        [s('trio'), s('trio-first')],
        [s('900719925474099312345'), s('twenty-a')],
        [s('duo', {risk:'公式缓存可能过期'}), s('risky-duo')],
        [s('trio'), s('trio-second')],
        [null, s('blank-key')],
        [s('900719925474099312346'), s('twenty-b')],
        [s('duo'), s('duo-last')],
        [s('trio'), s('trio-third')]
    ];
    var sheet = item(rows, 'self.xlsx', 'Data', 2);
    var before = JSON.stringify(sheet);
    var result = Core.compare(sheet, sheet, compareOptions());
    var longText = item([[s('key')], [s('900719925474099312345')]], 'long-text.xlsx', 'A', 0);
    var longNumber = item([[s('key')], [n('900719925474099312345')]], 'long-number.xlsx', 'B', 0);
    var typedLongResult = Core.compare(longText, longNumber, compareOptions());
    var typedColumns = compareColumns(typedLongResult);
    var columns = compareColumns(result);
    var labels = result.rows.slice(1).map(function (row) { return valueAt(row, columns.label); });
    assert.strictEqual(typedLongResult.rows[1][typedColumns.status].value, '未找到', 'identical 20-digit text and numeric literals remain type-distinct');
    assert.strictEqual(Boolean(result.stats.selfComparison), true);
    assert.strictEqual(result.stats.duplicateGroups, 2);
    assert.strictEqual(result.stats.duplicateRows, 5);
    assert.deepStrictEqual(labels, ['duo-first', 'duo-last', 'trio-first', 'trio-second', 'trio-third', 'solo-row', 'twenty-a', 'risky-duo', 'blank-key', 'twenty-b']);
    assert.strictEqual(valueAt(findByLabel(result, columns, 'solo-row'), columns.others), '0', 'a unique row must not count itself');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'duo-first'), columns.others), '1');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'duo-last'), columns.others), '1');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'trio-first'), columns.others), '2');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'trio-second'), columns.others), '2');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'trio-third'), columns.others), '2');
    assert.ok(/重复/.test(valueAt(findByLabel(result, columns, 'trio-second'), columns.status)));
    assert.ok(/重复/.test(valueAt(findByLabel(result, columns, 'trio-third'), columns.status)));
    assert.strictEqual(valueAt(findByLabel(result, columns, 'twenty-a'), columns.others), '0', 'nearby 20-digit text identifiers remain distinct');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'twenty-b'), columns.others), '0');
    assert.ok(/重复/.test(valueAt(findByLabel(result, columns, 'duo-first'), columns.status)), 'first occurrence of a duplicate group must be marked');
    assert.ok(/重复/.test(valueAt(findByLabel(result, columns, 'trio-first'), columns.status)), 'first occurrence of a three-row group must be marked');
    assert.ok(/重复/.test(valueAt(findByLabel(result, columns, 'duo-last'), columns.status)));
    assert.strictEqual(String(valueAt(findByLabel(result, columns, 'duo-first'), columns.physical)), '5');
    assert.strictEqual(String(valueAt(findByLabel(result, columns, 'duo-last'), columns.physical)), '12');
    assert.strictEqual(String(valueAt(findByLabel(result, columns, 'trio-first'), columns.physical)), '6');
    assert.strictEqual(String(valueAt(findByLabel(result, columns, 'blank-key'), columns.physical)), '10');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'blank-key'), columns.others), '0');
    assert.ok(/空键/.test(valueAt(findByLabel(result, columns, 'blank-key'), columns.status)));
    assert.strictEqual(valueAt(findByLabel(result, columns, 'risky-duo'), columns.others), '0', 'risky keys are not indexable matches');
    assert.ok(/需核对/.test(valueAt(findByLabel(result, columns, 'risky-duo'), columns.status)));
    assert.ok(!/重复|匹配/.test(valueAt(findByLabel(result, columns, 'risky-duo'), columns.status)), 'risky key must not enter a match or duplicate group');
    assert.strictEqual(JSON.stringify(sheet), before, 'self compare must leave its shared input unchanged');
    assert.strictEqual(result.stats.outputRows, 10, 'v0.2 contract requires total output rows in stats');
});

test('self compare grouping toggle preserves source order when disabled', function () {
    var sheet = item([
        [s('key'), s('label')],
        [s('dupe'), s('first')],
        [s('single'), s('middle')],
        [s('dupe'), s('last')]
    ], 'toggle.xlsx', 'Data', 0);
    var grouped = Core.compare(sheet, sheet, compareOptions());
    var ungrouped = Core.compare(sheet, sheet, compareOptions({groupDuplicatesFirst:false}));
    var groupColumns = compareColumns(grouped);
    var plainColumns = compareColumns(ungrouped);
    assert.deepStrictEqual(grouped.rows.slice(1).map(function (row) { return valueAt(row, groupColumns.label); }), ['first', 'last', 'middle']);
    assert.deepStrictEqual(ungrouped.rows.slice(1).map(function (row) { return valueAt(row, plainColumns.label); }), ['first', 'middle', 'last']);
    assert.strictEqual(ungrouped.stats.duplicateGroups, 1, 'disabling prioritization must not disable duplicate detection');
    assert.strictEqual(valueAt(findByLabel(ungrouped, plainColumns, 'first'), plainColumns.others), '1');
});

test('cross-table compare groups repeated target keys only and keeps each group stable', function () {
    var reference = item([
        [s('key'), s('ref')],
        [s('shared'), s('r1')],
        [s('ref-repeat'), s('r2')],
        [s('shared'), s('r3')],
        [s('shared'), s('r4')],
        [s('ref-repeat'), s('r5')]
    ], 'reference.xlsx', 'A', 0);
    var target = item([
        [s('key'), s('label')],
        [s('absent'), s('before')],
        [s('shared'), s('shared-first')],
        [s('ref-repeat'), s('reference-only-multiplicity')],
        [s('shared'), s('shared-second')],
        [s('tail'), s('after')]
    ], 'target.xlsx', 'B', 0);
    var result = Core.compare(reference, target, compareOptions());
    var columns = compareColumns(result);
    assert.strictEqual(Boolean(result.stats.selfComparison), false);
    assert.strictEqual(result.stats.duplicateGroups, 1);
    assert.strictEqual(result.stats.duplicateRows, 2);
    assert.deepStrictEqual(result.rows.slice(1).map(function (row) { return valueAt(row, columns.label); }), ['shared-first', 'shared-second', 'before', 'reference-only-multiplicity', 'after']);
    assert.strictEqual(valueAt(findByLabel(result, columns, 'shared-first'), columns.others), '3');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'shared-second'), columns.others), '3');
    assert.ok(!/重复/.test(valueAt(findByLabel(result, columns, 'reference-only-multiplicity'), columns.status)), 'multiple A hits alone must not classify a unique B row as duplicate');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'reference-only-multiplicity'), columns.others), '2');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'before'), columns.physical), '2');
    assert.strictEqual(valueAt(findByLabel(result, columns, 'shared-first'), columns.physical), '3');
});

test('fill copies selected format, raw literal, and date metadata without mutating source', function () {
    var format = {numFmtId:164, code:'yyyy-mm-dd "period"'};
    var sourceValue = cell('d', '2024-03-01T00:00:00', {
        format:format,
        rawValue:'45252',
        date1904:true
    });
    var target = item([
        [s('key'), s('result')],
        [s('k'), null]
    ], 'target.xlsx', 'T', 0);
    var source = item([
        [s('key'), s('value')],
        [s('k'), sourceValue]
    ], 'source.xlsx', 'S', 0);
    source.keyColumn = 0;
    source.valueColumn = 1;
    source.filterColumn = -1;
    var before = JSON.stringify([target, source]);
    var result = Core.fill(target, [source], {
        targetKeyColumn:0,
        writeColumn:1,
        onlyEmpty:true
    });
    var chosen = result.rows[1][1];
    assert.deepStrictEqual(chosen, {
        type:'d',
        value:'2024-03-01T00:00:00',
        risk:'',
        format:{numFmtId:164, code:'yyyy-mm-dd "period"'},
        rawValue:'45252',
        date1904:true
    });
    assert.notStrictEqual(chosen, sourceValue, 'chosen cell must be a fresh object');
    assert.notStrictEqual(chosen.format, sourceValue.format, 'nested number-format metadata must be cloned');
    assert.strictEqual(JSON.stringify([target, source]), before, 'fill must not mutate source or target inputs');
});

console.log('\n' + passed + ' passed, ' + failed + ' failed');
if (failed) process.exitCode = 1;

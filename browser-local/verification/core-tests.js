'use strict';

var assert = require('assert');
var Core = require('../core.js');
var passed = 0;
var failed = 0;

function typed(type, value, risk) {
    assert.strictEqual(typeof String(value), 'string');
    return {type:type, value:String(value), risk:risk || ''};
}
function s(value, risk) { return typed('s', value, risk); }
function n(value, risk) { return typed('n', value, risk); }
function b(value, risk) { return typed('b', value, risk); }
function d(value, risk) { return typed('d', value, risk); }
function item(rows, fileName, sheetName, headerIndex) {
    return {fileName:fileName, sheetName:sheetName, rows:rows, headerIndex:typeof headerIndex === 'number' ? headerIndex : 0, keyColumn:0, valueColumn:1, filterColumn:-1, filterMode:'contains', filterText:''};
}
function comparePair(referenceKey, targetKey) {
    var reference = item([[s('key')], [referenceKey]], 'reference.xlsx', 'A', 0);
    var target = item([[s('key')], [targetKey]], 'target.xlsx', 'B', 0);
    return Core.compare(reference, target, {referenceColumn:0, targetColumn:0});
}
function fillBase(target, sources, extra) {
    var options = {targetKeyColumn:0, writeColumn:1, onlyEmpty:true};
    var key;
    if (extra) for (key in extra) if (Object.prototype.hasOwnProperty.call(extra, key)) options[key] = extra[key];
    return Core.fill(target, sources, options);
}
function expectFilled(result, value) {
    assert.strictEqual(result.rows[1][1].value, value);
    assert.strictEqual(result.rows[1][2].value, '已填入（候选同值）');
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

// These pairs are independently specified examples, not a copy of core's normalizer.
test('numeric keys normalize exponent, leading-zero, fractional, and signed-zero forms exactly', function () {
    var pairs = [
        ['123', '1.23e2'],
        ['000123.00', '123'],
        ['.001', '1e-3'],
        ['-0.000', '0e+9'],
        ['10.00', '1e1']
    ];
    var i, result;
    for (i = 0; i < pairs.length; i += 1) {
        result = comparePair(n(pairs[i][0]), n(pairs[i][1]));
        assert.strictEqual(result.rows[1][1].value, '匹配 1 行', pairs[i].join(' should match '));
    }
    result = comparePair(n('123'), n('123.0001'));
    assert.strictEqual(result.rows[1][1].value, '未找到');
});

test('text keys preserve 18-digit tails, leading zeros, and type distinctions', function () {
    var differentTail = comparePair(s('900719925474099312'), s('900719925474099313'));
    var sameTail = comparePair(s('900719925474099312'), s('900719925474099312'));
    var frontZero = comparePair(s('001234567890123456'), s('1234567890123456'));
    var textVsNumber = comparePair(s('1234'), n('1234'));
    var boolVsText = comparePair(b('1'), s('1'));
    var dateVsText = comparePair(d('2026-12-11'), s('2026-12-11'));
    var numberVsNumber = comparePair(n('1234'), n('1234.0'));
    assert.strictEqual(differentTail.rows[1][1].value, '未找到');
    assert.strictEqual(sameTail.rows[1][1].value, '匹配 1 行');
    assert.strictEqual(frontZero.rows[1][1].value, '未找到');
    assert.strictEqual(textVsNumber.rows[1][1].value, '未找到');
    assert.strictEqual(boolVsText.rows[1][1].value, '未找到');
    assert.strictEqual(dateVsText.rows[1][1].value, '未找到');
    assert.strictEqual(numberVsNumber.rows[1][1].value, '匹配 1 行');
    assert.strictEqual(Core.text(s('900719925474099312')), '900719925474099312');
});

test('filter modes honor edge trim and case options without collapsing inner spaces', function () {
    function run(actual, filterText, mode, options) {
        var target = item([[s('key'), s('destination')], [s('k'), null]], 'target.xlsx', 'T', 0);
        var source = item([[s('key'), s('value'), s('filter')], [s('k'), s('accepted'), actual]], 'source.xlsx', 'S', 0);
        var opts = {};
        var key;
        source.filterColumn = 2; source.filterMode = mode; source.filterText = filterText;
        if (options) for (key in options) if (Object.prototype.hasOwnProperty.call(options, key)) opts[key] = options[key];
        return fillBase(target, [source], opts);
    }
    var result;
    result = run(s(' \tNorth\r\n'), 'north', 'equals', {trim:true, ignoreCase:true});
    assert.strictEqual(result.rows[1][1].value, 'accepted');
    result = run(s(' North '), 'North', 'equals', {trim:false, ignoreCase:false});
    assert.strictEqual(result.rows[1][2].value, '未找到');
    result = run(s('Baltic Sea'), 'sea', 'contains', {trim:true, ignoreCase:true});
    assert.strictEqual(result.rows[1][1].value, 'accepted');
    result = run(s('Northwest'), 'north', 'starts', {ignoreCase:true});
    assert.strictEqual(result.rows[1][1].value, 'accepted');
    result = run(s('South'), 'north', 'notcontains', {ignoreCase:true});
    assert.strictEqual(result.rows[1][1].value, 'accepted');
    result = run(s('North'), 'north', 'notcontains', {ignoreCase:true});
    assert.strictEqual(result.rows[1][2].value, '未找到');
    result = run(s('a  b'), 'a b', 'equals', {trim:true});
    assert.strictEqual(result.rows[1][2].value, '未找到');
    result = run(s('anything'), '', 'equals', {trim:true});
    assert.strictEqual(result.rows[1][1].value, 'accepted');
});

test('default conflicts stop, while first and last choose deterministic source order', function () {
    var target = item([[s('key'), s('destination')], [s('k'), null]], 'target.xlsx', 'T', 0);
    function sources() {
        return [
            item([[s('key'), s('value')], [s('k'), s('first')], [s('k'), s('second')]], 'one.xlsx', 'S1', 0),
            item([[s('key'), s('value')], [s('k'), s('third')]], 'two.xlsx', 'S2', 0)
        ];
    }
    var defaults = fillBase(target, sources(), {});
    var first = fillBase(target, sources(), {conflictPolicy:'first'});
    var last = fillBase(target, sources(), {conflictPolicy:'last'});
    assert.strictEqual(defaults.rows[1][1], null);
    assert.strictEqual(defaults.rows[1][2].value, '冲突（候选值不同）');
    assert.strictEqual(defaults.stats.conflicts, 1);
    assert.strictEqual(first.rows[1][1].value, 'first');
    assert.strictEqual(first.rows[1][2].value, '已填入（取首条）');
    assert.strictEqual(first.stats.firstChosen, 1);
    assert.strictEqual(last.rows[1][1].value, 'third');
    assert.strictEqual(last.rows[1][2].value, '已填入（取末条）');
    assert.strictEqual(last.stats.lastChosen, 1);
});

test('risky cached keys and values stay uncertain, including first/last selection', function () {
    var target = item([[s('key'), s('destination')], [s('k'), null]], 'target.xlsx', 'T', 0);
    var riskKeySource = item([[s('key'), s('value')], [s('k', '公式缓存可能过期'), s('would-fill')]], 'risk-key.xlsx', 'S', 0);
    var riskKeyResult = fillBase(target, [riskKeySource], {});
    assert.strictEqual(riskKeyResult.rows[1][1], null);
    assert.strictEqual(riskKeyResult.rows[1][2].value, '需核对（来源含不可判定键）');
    var riskValueSource = item([[s('key'), s('value')], [s('k'), s('cached', '公式缓存可能过期')]], 'risk-value.xlsx', 'S', 0);
    var safeValueSource = item([[s('key'), s('value')], [s('k'), s('safe')]], 'safe.xlsx', 'S', 0);
    var riskValueResult = fillBase(target, [riskValueSource, safeValueSource], {conflictPolicy:'last'});
    assert.strictEqual(riskValueResult.rows[1][1], null);
    assert.strictEqual(riskValueResult.rows[1][2].value, '需核对（匹配候选含风险值）');
    var compareRisk = comparePair(n('123', '公式缓存可能过期'), n('123'));
    assert.strictEqual(compareRisk.rows[1][1].value, '未找到（查找范围含风险键，需核对）');
});

test('unindexable source keys conservatively block safe hits, and numeric equals filters use exact literals', function () {
    // A risky blank cached key may collide with any apparent key, so v2-5-fill.md:37
    // requires every otherwise-writable empty target to remain "需核对".
    var target = item([[s('key'), s('destination')], [s('safe-key'), null]], 'target.xlsx', 'T', 0);
    var source = item(
        [[s('key'), s('value')], [s('safe-key'), s('known')], [s('', '公式缓存可能过期'), s('uncertain')]],
        'source.xlsx', 'S', 0
    );
    var result = fillBase(target, [source], {});
    assert.strictEqual(result.rows[1][1], null);
    assert.strictEqual(result.rows[1][2].value, '需核对（来源含不可判定键）');

    // Numeric equality is canonical: numeric 123 equals filter literal 1.23e2.
    var numericTarget = item([[s('key'), s('destination')], [s('k'), null]], 'numeric-target.xlsx', 'T', 0);
    var numericSource = item([[s('key'), s('value'), s('filter')], [s('k'), s('accepted'), n('123')]], 'numeric-source.xlsx', 'S', 0);
    numericSource.filterColumn = 2;
    numericSource.filterMode = 'equals';
    numericSource.filterText = '1.23e2';
    var numericResult = fillBase(numericTarget, [numericSource], {});
    assert.strictEqual(numericResult.rows[1][1].value, 'accepted');
    assert.strictEqual(numericResult.rows[1][2].value, '已填入（候选同值）');
});

test('a risky existing destination is preserved when onlyEmpty is enabled', function () {
    var original = s('review-me', '公式缓存可能过期');
    var target = item([[s('key'), s('destination')], [s('k'), original]], 'target.xlsx', 'T', 0);
    var source = item([[s('key'), s('value')], [s('k'), s('replacement')]], 'source.xlsx', 'S', 0);
    var result = fillBase(target, [source], {});
    assert.strictEqual(result.rows[1][1].value, 'review-me');
    assert.strictEqual(result.rows[1][1].risk, '公式缓存可能过期');
    assert.strictEqual(result.rows[1][2].value, '保留原值（值需核对）');
});

test('all blank source values report empty and never overwrite with blank', function () {
    var target = item([[s('key'), s('destination')], [s('k'), null]], 'target.xlsx', 'T', 0);
    var source = item([[s('key'), s('value')], [s('k'), s('')], [s('k'), null]], 'source.xlsx', 'S', 0);
    var result = fillBase(target, [source], {});
    assert.strictEqual(result.rows[1][1], null);
    assert.strictEqual(result.rows[1][2].value, '匹配值为空');
    assert.strictEqual(result.stats.emptyValue, 1);
    assert.strictEqual(result.rows[1][3].value, '2');
});

test('source row limit counts physical data rows before filters are applied', function () {
    function makeSource(count, prefix) {
        var rows = [[s('key'), s('value'), s('filter')]], i;
        for (i = 0; i < count; i += 1) rows.push([s(prefix + i), s('unused'), s('skip')]);
        var source = item(rows, prefix + '.xlsx', 'S', 0);
        source.filterColumn = 2; source.filterMode = 'equals'; source.filterText = 'keep';
        return source;
    }
    var target = item([[s('key'), s('destination')], [s('absent'), null]], 'target.xlsx', 'T', 0);
    var exactlyLimit = fillBase(target, [makeSource(25000, 'a'), makeSource(25000, 'b')], {
        filterColumn:2, filterMode:'equals', filterText:'keep'
    });
    assert.strictEqual(exactlyLimit.stats.sourceRows, 50000);
    assert.strictEqual(exactlyLimit.rows[1][2].value, '未找到');
    assert.throws(function () {
        fillBase(target, [makeSource(25000, 'c'), makeSource(25001, 'd')], {
            filterColumn:2, filterMode:'equals', filterText:'keep'
        });
    }, /合计超过 50,000 个数据行上限/);
});

test('fill preserves target row order and its internal blank row', function () {
    var target = item([
        [s('key'), s('destination')],
        [s('a'), null],
        [null, null],
        [s('b'), null]
    ], 'target.xlsx', 'T', 0);
    var source = item([[s('key'), s('value')], [s('a'), s('A')], [s('b'), s('B')]], 'source.xlsx', 'S', 0);
    var result = fillBase(target, [source], {});
    assert.strictEqual(result.rows.length, 4);
    assert.strictEqual(result.rows[1][0].value, 'a');
    assert.strictEqual(result.rows[1][1].value, 'A');
    assert.strictEqual(result.rows[2][0], null);
    assert.strictEqual(result.rows[2][1], null);
    assert.strictEqual(result.rows[2][2].value, '空键');
    assert.strictEqual(result.rows[3][0].value, 'b');
    assert.strictEqual(result.rows[3][1].value, 'B');
});

test('merge keeps columns by position and warns about header conflicts', function () {
    var first = item([[s('id'), s('Name')], [s('1'), s('one')]], 'one.xlsx', 'A', 0);
    var caseMismatch = item([[s('ID'), s('Name')], [s('2'), s('two')]], 'two.xlsx', 'B', 0);
    var mixed = Core.merge([first, caseMismatch]);
    assert.strictEqual(mixed.stats.headerConflicts, 1);
    assert.strictEqual(mixed.rows[2][0].value, '2');
    var cleaned = Core.merge([
        item([[s(' ID '), s(' Name ')], [s('1'), s('one')]], 'one.xlsx', 'A', 0),
        item([[s('id'), s('name')], [s('2'), s('two')]], 'two.xlsx', 'B', 0)
    ], {trim:true, ignoreCase:true});
    assert.strictEqual(cleaned.stats.headerConflicts, 0);
    var extraColumn = item([[s('id'), s('Name')], [s('3'), s('three'), s('unheaded')]], 'extra.xlsx', 'C', 0);
    var widest = Core.merge([first, extraColumn]);
    assert.strictEqual(widest.stats.widestColumns, 3);
    assert.strictEqual(widest.rows[1][2], null);
    assert.strictEqual(widest.rows[2][2].value, 'unheaded');
});

test('merge preserves source order, internal blanks, and physical source row numbers', function () {
    var first = item([
        [s('title')],
        [s('id'), s('name')],
        [s('A'), s('alpha')],
        [null, null],
        [s('B'), s('beta')]
    ], 'first.xlsx', 'First', 1);
    var second = item([[s('id'), s('name')], [s('C'), s('gamma')]], 'second.xlsx', 'Second', 0);
    var result = Core.merge([first, second]);
    assert.strictEqual(result.rows.length, 5);
    assert.strictEqual(result.rows[1][0].value, 'A');
    assert.strictEqual(result.rows[2][0], null);
    assert.strictEqual(result.rows[2][4].value, '4');
    assert.strictEqual(result.rows[3][0].value, 'B');
    assert.strictEqual(result.rows[3][4].value, '5');
    assert.strictEqual(result.rows[4][0].value, 'C');
    assert.strictEqual(result.rows[4][2].value, 'second.xlsx');
    assert.strictEqual(result.rows[4][4].value, '2');
});

test('compare excludes the current physical row but permits another sheet', function () {
    var reference = item([[s('key')], [s('x')]], 'book.xlsx', 'Data', 0);
    var sameSheet = item([[s('key')], [s('x')]], 'book.xlsx', 'Data', 0);
    var self = Core.compare(reference, sameSheet, {referenceColumn:0, targetColumn:0});
    assert.strictEqual(self.rows[1][3].value, '0');
    assert.strictEqual(self.rows[1][1].value, '无重复（已排除自身）');
    var otherSheet = item([[s('key')], [s('x')]], 'book.xlsx', 'Archive', 0);
    var result = Core.compare(reference, otherSheet, {referenceColumn:0, targetColumn:0});
    assert.strictEqual(result.rows[1][1].value, '匹配 1 行');
});

test('fill, compare, and merge leave all source JSON unchanged and copy changed cells', function () {
    var target = item([[s('key'), s('destination')], [s('k'), null]], 'target.xlsx', 'T', 0);
    var source = item([[s('key'), s('value')], [s('k'), s('result')]], 'source.xlsx', 'S', 0);
    var reference = item([[s('key')], [s('k')]], 'ref.xlsx', 'R', 0);
    var compareTarget = item([[s('key')], [s('k')]], 'query.xlsx', 'Q', 0);
    var mergeA = item([[s('id')], [s('a')]], 'a.xlsx', 'A', 0);
    var mergeB = item([[s('id')], [s('b')]], 'b.xlsx', 'B', 0);
    var objects = [target, source, reference, compareTarget, mergeA, mergeB];
    var before = JSON.stringify(objects);
    var fillResult = fillBase(target, [source], {});
    Core.compare(reference, compareTarget, {referenceColumn:0, targetColumn:0});
    Core.merge([mergeA, mergeB]);
    assert.strictEqual(JSON.stringify(objects), before);
    assert.notStrictEqual(fillResult.rows[1][1], source.rows[1][1]);
    assert.deepStrictEqual(fillResult.rows[1][1], {type:'s', value:'result', risk:''});
});

console.log('\n' + passed + ' passed, ' + failed + ' failed');
if (failed) process.exitCode = 1;

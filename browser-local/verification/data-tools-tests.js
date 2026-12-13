'use strict';

// Contract tests: in-memory cells, independent literal dates/serials, no browser or fixtures.
var assert = require('assert');
var DataTools = require('../data-tools.js');
var passed = 0;
var failed = 0;
var DATE_SYSTEM = 'date1904';
var AUDIT_HEADER = ['结果类别', '物理行号', '列', '处理前', '处理后', '处理', '异常 / 保留原因'];
var NUMBER_FORMAT = '0.############################';

function own(object, key) { return Object.prototype.hasOwnProperty.call(object, key); }
function copy(value) { return JSON.parse(JSON.stringify(value)); }
function cell(type, value, extra) {
    var result = {type:type, value:String(value), risk:''}, key;
    if (extra) for (key in extra) if (own(extra, key)) result[key] = extra[key];
    return result;
}
function text(value, extra) { return cell('s', value, extra); }
function number(value, code, extra) {
    var result = cell('n', value, extra);
    result.format = {numFmtId:code === 'General' ? 0 : 164, code:code || 'General'};
    return result;
}
function iso(value, extra) { return cell('d', value, extra); }
function nativeDate(value, raw, use1904, code, extra) {
    var result = iso(value, extra);
    result.rawValue = raw;
    result[DATE_SYSTEM] = use1904;
    result.format = {numFmtId:164, code:code || 'yyyy-mm-dd hh:mm:ss'};
    return result;
}
function options(extra) {
    var result = {defaultYear:2026, minimumYear:1900, maximumYear:2031, twoDigitYearBase:2000, sevenDigitLayout:'auto'}, key;
    if (extra) for (key in extra) if (own(extra, key)) result[key] = extra[key];
    return result;
}
function runOptions(mode, extra) {
    var result = options({mode:mode, columnA:0}), key;
    if (mode === 'columns') result.columnB = 1;
    if (extra) for (key in extra) if (own(extra, key)) result[key] = extra[key];
    return result;
}
function item(rows, headerIndex) {
    return {rows:rows, fileName:'literal-input.xlsx', sheetName:'数据', fileId:'literal-file', headerIndex:typeof headerIndex === 'undefined' ? 0 : headerIndex};
}
function valueAt(row, column) {
    return row[column] === null || typeof row[column] === 'undefined' ? null : row[column].value;
}
function values(row) { return row.map(function (entry) { return entry === null ? null : entry.value; }); }
function displayFormat(entry) {
    if (!entry || !entry.format) return null;
    if (entry.format.code) return entry.format.code;
    if (entry.format.numFmtId === 49) return '@';
    if (entry.format.numFmtId === 0) return 'General';
    return '';
}
function test(name, body) {
    try {
        body(); passed += 1; console.log('PASS ' + name);
    } catch (error) {
        failed += 1;
        console.error('FAIL ' + name + '\n' + (error && error.stack ? error.stack : String(error)));
    }
}
function shape(result) {
    assert.ok(result && typeof result === 'object', 'convertDate returns a result');
    ['success', 'isBlank', 'requiresConfirmation'].forEach(function (name) {
        assert.strictEqual(typeof result[name], 'boolean', name + ' is boolean');
    });
    assert.strictEqual(typeof result.error, 'string', 'error is readable text');
    assert.strictEqual(typeof result.warning, 'string', 'warning is readable text');
}
function checkDateCell(actual, expectedIso, expectedSerial) {
    assert.ok(actual && (actual.type === 'n' || actual.type === 'd'), 'dates remain typed native values');
    assert.strictEqual(typeof actual.value, 'string');
    assert.strictEqual(actual.risk, '', 'accepted output must not retain an unresolved reader risk');
    assert.ok(actual.format, 'date style must be explicit');
    assert.strictEqual(actual.format.code, 'yyyy-mm-dd');
    if (actual.type === 'd') {
        // With a raw serial, its exact fractional spelling is the authoritative stored time.
        // Native n input may expose only the date in its derived display value.
        var lexicalExpected = expectedSerial === null ? expectedIso : expectedIso.slice(0, 10);
        assert.strictEqual(actual.value.slice(0, lexicalExpected.length), lexicalExpected, 'independent ISO calendar expectation');
        if (expectedSerial !== null) assert.strictEqual(actual.rawValue, expectedSerial, 'independent exact native serial expectation');
    } else {
        assert.notStrictEqual(expectedSerial, null, 'a fractional ISO case must retain its lossless ISO lexical value');
        assert.strictEqual(actual.value, expectedSerial, 'independent exact native serial expectation');
    }
}
function expectDate(source, expectedIso, expectedSerial, extra) {
    var before = copy(source), result = DataTools.convertDate(source, options(extra));
    shape(result);
    assert.strictEqual(result.success, true, source.value + ': ' + result.error);
    assert.strictEqual(result.isBlank, false);
    assert.strictEqual(result.requiresConfirmation, false);
    assert.strictEqual(result.error, '');
    checkDateCell(result.cell, expectedIso, expectedSerial);
    assert.deepStrictEqual(source, before, 'conversion must not mutate source');
    assert.notStrictEqual(result.cell, source, 'accepted cell is a clone');
    if (source.format) assert.notStrictEqual(result.cell.format, source.format, 'date style metadata is cloned');
    return result;
}
function rejectDate(source, extra) {
    var before = copy(source), result = DataTools.convertDate(source, options(extra));
    shape(result);
    assert.strictEqual(result.success, false, 'must reject ' + source.type + ' ' + source.value);
    assert.strictEqual(result.isBlank, false, 'invalid data is never silently blank');
    assert.ok(result.error.length > 0, 'rejection needs a concrete reason');
    assert.deepStrictEqual(source, before, 'rejection leaves original input intact');
    assert.deepStrictEqual(result.cell, before, 'rejected original value, type, risk and metadata are retained');
    assert.notStrictEqual(result.cell, source, 'rejected cell is also a clone');
    if (source.format) assert.notStrictEqual(result.cell.format, source.format, 'rejected style metadata is cloned');
    return result;
}
function audit(result) {
    assert.ok(Array.isArray(result.details), 'every run has a full audit table');
    assert.deepStrictEqual(values(result.details[0]), AUDIT_HEADER);
    result.details.forEach(function (row, index) {
        assert.strictEqual(row.length, 7, 'audit row ' + index + ' has the documented width');
        row.forEach(function (entry) {
            assert.ok(entry && typeof entry.value === 'string', 'audit contains typed cells');
            assert.ok(entry.type === 's' || entry.type === 'n', 'audit never contains formulas, errors or native dates');
            assert.strictEqual(entry.risk, '', 'audit does not create unsafe cells');
        });
        if (index) {
            assert.strictEqual(row[3].type, 's', 'before value is protected audit text');
            assert.strictEqual(row[4].type, 's', 'after value is protected audit text');
        }
    });
}
function resultShape(result, source, mode, allowPartial) {
    assert.ok(Array.isArray(result.rows));
    assert.strictEqual(result.rows.length, source.rows.length, 'all physical rows are retained');
    assert.strictEqual(result.previewHeaderIndex, source.headerIndex);
    assert.strictEqual(result.mode, mode);
    assert.strictEqual(typeof result.canExport, 'boolean');
    assert.ok(Array.isArray(result.warnings));
    ['dataRows', 'changedCells', 'filledCells', 'formattedCells', 'blankRows', 'unchangedRows', 'issueCells', 'outputRows'].forEach(function (name) {
        var count = result.stats[name];
        assert.strictEqual(typeof count, 'number', 'stats.' + name);
        assert.ok(isFinite(count) && count >= 0 && Math.floor(count) === count, 'stats.' + name + ' is a nonnegative integer');
    });
    assert.strictEqual(result.stats.dataRows, source.rows.length - source.headerIndex - 1);
    assert.strictEqual(result.stats.outputRows, source.rows.length - source.headerIndex - 1);
    assert.strictEqual(result.stats.allowPartial, allowPartial);
    audit(result);
}
function throwsValidation(body) {
    assert.throws(body, function (error) {
        return error instanceof Error && error.message.length > 0 && !/not a function|Cannot find module|is not defined/.test(error.message);
    }, 'validation must reject with a concrete error');
}

test('public API exports pure conversion, blank detection and run', function () {
    ['convertDate', 'isBlank', 'run'].forEach(function (name) { assert.strictEqual(typeof DataTools[name], 'function', name); });
});

['260120', '2026120', '26.1.20', '1.20', '2026-1-20', '20260120', '26/01/20', '2026.01.20', '01/20', '1-20', '2026-01-20'].forEach(function (raw) {
    test('exact text grammar ' + JSON.stringify(raw) + ' is 2026-01-20 / 46042', function () {
        expectDate(text(raw), '2026-01-20', '46042');
    });
});
['260120', '2026120', '20260120', '260120.00', '+260120', '000260120'].forEach(function (raw) {
    test('whole numeric date code ' + raw + ' is explicitly decoded', function () {
        expectDate(number(raw, 'General'), '2026-01-20', '46042');
    });
});
['s', 'n'].forEach(function (type) {
    test(type + ' seven-digit auto 2026123 reports both legal dates', function () {
        var source = type === 's' ? text('2026123') : number('2026123', 'General');
        var result = rejectDate(source);
        assert.strictEqual(result.requiresConfirmation, true);
        assert.ok(result.error.indexOf('2026-01-23') >= 0, 'first candidate is Jan 23');
        assert.ok(result.error.indexOf('2026-12-03') >= 0, 'second candidate is Dec 3');
    });
    [['yyyyMdd', '2026-01-23', '46045'], ['yyyyMMd', '2026-12-03', '46359']].forEach(function (expected) {
        test(type + ' seven-digit ' + expected[0] + ' uses literal ' + expected[1], function () {
            expectDate(type === 's' ? text('2026123') : number('2026123', 'General'), expected[1], expected[2], {sevenDigitLayout:expected[0]});
        });
    });
    test(type + ' seven-digit auto accepts only legal candidate and explicit wrong layout fails', function () {
        var source = type === 's' ? text('2026029') : number('2026029', 'General');
        expectDate(source, '2026-02-09', '46062');
        rejectDate(source, {sevenDigitLayout:'yyyyMdd'});
        rejectDate(type === 's' ? text('2026120') : number('2026120', 'General'), {sevenDigitLayout:'yyyyMMd'});
    });
});
test('two-digit base 1900 produces 1926-01-20 / 9517', function () {
    expectDate(text('260120'), '1926-01-20', '9517', {twoDigitYearBase:1900});
    expectDate(text('26-1-20'), '1926-01-20', '9517', {twoDigitYearBase:1900});
    expectDate(number('260120', 'General'), '1926-01-20', '9517', {twoDigitYearBase:1900});
});
test('explicit defaultYear changes only month/day and leap validation', function () {
    expectDate(text('2.29'), '2024-02-29', '45351', {defaultYear:2024});
    rejectDate(text('2.29'));
    expectDate(text('26.1.20'), '2026-01-20', '46042', {defaultYear:2024});
    expectDate(text('1.2'), '2026-01-02', '46024');
});
test('1900 through explicit maximumYear 2031 is inclusive', function () {
    expectDate(text('1900-1-1'), '1900-01-01', '1');
    expectDate(text('1900-2-28'), '1900-02-28', '59');
    expectDate(text('1900-3-1'), '1900-03-01', '61');
    expectDate(text('2031-12-31'), '2031-12-31', '48213');
    rejectDate(text('2032-1-1'));
    rejectDate(text('1899-12-31'));
});
test('narrow year range and month/day default outside that range fail', function () {
    var range = {minimumYear:2026, maximumYear:2026};
    expectDate(text('2026-01-20'), '2026-01-20', '46042', range);
    rejectDate(text('2025-12-31'), range);
    rejectDate(text('2027-1-1'), range);
    rejectDate(text('1.20'), {minimumYear:2026, maximumYear:2026, defaultYear:2025});
});
[
    {defaultYear:0}, {defaultYear:2026.5}, {defaultYear:'2026'}, {defaultYear:Infinity}, {defaultYear:NaN},
    {minimumYear:1899}, {minimumYear:1900.5}, {minimumYear:'1900'},
    {maximumYear:10000}, {maximumYear:2031.5}, {maximumYear:'2031'}, {minimumYear:2027, maximumYear:2026},
    {twoDigitYearBase:1950}, {twoDigitYearBase:1899}, {twoDigitYearBase:10000}, {twoDigitYearBase:2000.5}, {twoDigitYearBase:'2000'},
    {sevenDigitLayout:'auto '}, {sevenDigitLayout:'YYYYMDD'}, {sevenDigitLayout:1}
].forEach(function (invalid, index) {
    test('date options reject invalid integer/range/layout #' + (index + 1), function () { rejectDate(text('260120'), invalid); });
});
[
    '20260229', '260229', '2026-4-31', '2026-0-20', '2026-13-1', '2026-1-0', '2026000', '2026132', '20269999',
    '1900-2-29', '2100-2-29', '2234-1-20', '22340120', '２０２６０１２０', '2026/1-20', '26.1/20',
    '2026--1-20', '20/1/2026', 'Jan 20 2026', '2026年1月20日', '=DATE(2026,1,20)', '20260120123456789012',
    ' 260120', '260120 ', '\t260120', '2026-1-20\n', '260\u200b120', '26.1.\ufeff20', '26\u200d0120',
    '26\u200c0120', '2026-1-2\r0', '+260120', '260120.00', '000260120', '1E2', '2.60120E5', '0', 'NULL', '\u200c', '\u200d'
].forEach(function (raw) {
    test('exact text grammar or visual blank ' + JSON.stringify(raw), function () { if(raw==='\u200c'||raw==='\u200d'){assert.strictEqual(DataTools.convertDate(text(raw),options()).isBlank,true);}else{rejectDate(text(raw));} });
});
[['20240229', '45351'], ['24.2.29', '45351']].forEach(function (entry) {
    test('valid leap spelling ' + entry[0], function () { expectDate(text(entry[0]), '2024-02-29', entry[1]); });
});
['1', '20', '60', '46042', '0', '-1', '-0', '-260120', '1,20', '260120  ', '26\u200b0120', '1e2', '2.6012E5', '4.6042E4', '1E32767', 'NaN', 'Infinity', '12345678901234567', '20260120123456789012', '.', '+'].forEach(function (raw) {
    test('General numeric lexical value is not an implicit serial: ' + JSON.stringify(raw), function () {
        rejectDate(number(raw, 'General'));
    });
});
['General', '0.00', '0.00E+00', '0.00" month/day"'].forEach(function (format) {
    ['1.2', '1.20'].forEach(function (raw) {
        test('fractional number ' + raw + ' in ' + format + ' cannot guess text month/day', function () {
            var result = rejectDate(number(raw, format));
            assert.strictEqual(result.requiresConfirmation, true);
        });
    });
});

test('General 46042 rejects while d raw native calendar 46042 succeeds', function () {
    rejectDate(number('46042', 'General'));
    var source = nativeDate('2026-01-20', '46042', false, 'mm/dd/yy');
    var result = expectDate(source, '2026-01-20', '46042');
    assert.strictEqual(result.cell[DATE_SYSTEM], false);
});
test('native 1900 date retains complete raw fractional lexical spelling', function () {
    var result = expectDate(nativeDate('2026-01-20T12:00:00', '46042.5000', false), '2026-01-20T12:00:00', '46042.5000');
    assert.strictEqual(result.cell.rawValue, '46042.5000');
    assert.strictEqual(result.cell[DATE_SYSTEM], false);
});
test('native 1904 raw 44580.5000 is not rebased or rounded in the pure core', function () {
    var source = nativeDate('2026-01-20T12:00:00', '44580.5000', true);
    var result = expectDate(source, '2026-01-20T12:00:00', '44580.5000');
    assert.strictEqual(result.cell.type, 'd');
    assert.strictEqual(result.cell.rawValue, '44580.5000');
    assert.strictEqual(result.cell[DATE_SYSTEM], true);
});
[
    ['1', '1900-01-01'], ['59', '1900-02-28'], ['61.5000', '1900-03-01T12:00:00'],
    ['46042.123456789', '2026-01-20']
].forEach(function (entry) {
    test('numeric native calendar serial retains ' + entry[0], function () {
        expectDate(number(entry[0], 'yyyy-mm-dd hh:mm:ss.000'), entry[1], entry[0]);
    });
});
[
    ['0.5000', '1904-01-01T12:00:00'], ['60', '1904-03-01'], ['60.5', '1904-03-01T12:00:00'], ['44580.123456789', '2026-01-20']
].forEach(function (entry) {
    test('1904 epoch has its own valid native serial ' + entry[0], function () {
        var source = number(entry[0], 'yyyy-mm-dd hh:mm:ss.000'); source[DATE_SYSTEM] = true;
        var result = expectDate(source, entry[1], entry[0]);
        assert.strictEqual(result.cell[DATE_SYSTEM], true);
    });
});
['60', '60.5', '0', '0.5', '-1', '-0.1', '2958466', '999999999999999', '46042.123456789012345'].forEach(function (raw) {
    test('1900 calendar serial rejects invalid leap/range/precision ' + raw, function () { rejectDate(number(raw, 'yyyy-mm-dd')); });
});
test('reader native d does not hide Excel serial 60 behind a valid-looking ISO value', function () {
    rejectDate(nativeDate('1900-02-28', '60', false));
    rejectDate(nativeDate('1900-03-01T12:00:00', '60.5', false));
    rejectDate(nativeDate('2234-01-20', '122012', false));
});
test('plausible serial wins over a date-code interpretation with an explicit wide range', function () {
    var result = expectDate(number('100101', 'yyyy-mm-dd'), '2174-01-23', '100101', {maximumYear:9999});
    assert.strictEqual(result.warning, '');
});
['260120', '2026120', '20260120'].forEach(function (raw) {
    test('out-of-range native whole ' + raw + ' recovers explicit date code with warning', function () {
        var result = expectDate(number(raw, 'yyyy-mm-dd'), '2026-01-20', '46042');
        assert.ok(result.warning.length > 0, 'date-code recovery is visible');
    });
});
test('only the reader invalid-date risk with explicit raw code can recover', function () {
    var source = nativeDate('20260120', '20260120', false, 'yyyy-mm-dd', {risk:'无效或超范围日期'});
    var result = expectDate(source, '2026-01-20', '46042');
    assert.ok(result.warning.length > 0);
    rejectDate(nativeDate('46042', '46042', false, 'yyyy-mm-dd', {risk:'无效或超范围日期'}));
    rejectDate(nativeDate('20260120', '20260120', false, 'yyyy-mm-dd', {risk:'公式缓存可能过期'}));
    rejectDate(nativeDate('20260120', '20260120', false, 'yyyy-mm-dd', {risk:'数值精度可能丢失'}));
});
test('invalid-date risk recovery uses original 1904 date system', function () {
    var result = expectDate(nativeDate('260120', '260120', true, 'yyyy-mm-dd', {risk:'无效或超范围日期'}), '2026-01-20', '44580');
    assert.strictEqual(result.cell[DATE_SYSTEM], true);
    assert.ok(result.warning.length > 0);
});
test('native date code ambiguity or real far-future calendar date stays blocked', function () {
    var ambiguity = rejectDate(number('2026123', 'yyyy-mm-dd'));
    assert.strictEqual(ambiguity.requiresConfirmation, true);
    rejectDate(number('122008', 'yyyy-mm-dd'));
    rejectDate(iso('2234-01-20'));
});

[
    'yyyy-mm-dd', 'mm/dd/yy', 'd-mmm-yy', 'mmm-yy', 'yyyy年m月d日', '[$-409]m/d/yy h:mm', '[Red]yyyy-mm-dd',
    'yyyy-mm-dd;yyyy-mm-dd;yyyy-mm-dd;@', 'yyyy-mm-dd hh:mm:s.0', 'yyyy-mm-dd hh:mm:ss.000',
    'yyyy-mm-dd hh:mm:ss.0000000', 'yyyy-mm-dd hh:mm:ss.000 AM/PM'
].forEach(function (code) {
    test('calendar format recognizes ' + code, function () { expectDate(number('46042.5000', code), '2026-01-20T12:00:00', '46042.5000'); });
});
[14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 57, 58].forEach(function (id) {
    test('native calendar built-in ID ' + id, function () {
        expectDate(cell('n', '46042', {format:{numFmtId:id, code:''}}), '2026-01-20', '46042');
    });
});
[
    'General', '0.00', '0.00E+00', '@', 'h:mm', 'hh:mm:ss', 'mm:ss', 'mmss.0', '[h]:mm', '[m]', '0"yyyy-mm-dd"', '0\\d',
    'yyyy-mm-dd;0', '[>=1]yyyy-mm-dd', 'yyyy-mm-dd [h]', 'yyyy-mm-dd 0.00', '0.00m', '[broken', '"yyyy-mm-dd', 'yyyy-mm-dd\\',
    'yyyy-mm-dd hh:mm:ss 0.00', 'yyyy-mm-dd hh:mm:ss .000', 'yyyy-mm-dd hh:mm:ss0.00',
    'yyyy-mm-dd hh:mm:ss.000 0.00', 'yyyy-mm-dd hh:mm:ss.000.00', 'yyyy-mm-dd hh:mm:ss,000',
    'yyyy-mm-dd hh:mm:ss"."000', 'yyyy-mm-dd hh:mm:ss.000#', 'yyyy-mm-dd hh:mm:ss.000?', 'yyyy-mm-dd hh:mm:sss.000',
    'yyyy-mm-dd hh:mm:ss. 000', 'yyyy-mm-dd hh:mm:ssAM/PM.000', 'yyyy-mm-dd hh:mm:ssA/P.000'
].forEach(function (code) {
    test('noncalendar/mixed/conditional/malformed format rejects ' + JSON.stringify(code), function () { rejectDate(number('46042', code)); });
});
[18, 19, 20, 21, 45, 46, 47, 49, 999].forEach(function (id) {
    test('time/text/unknown built-in ID ' + id + ' is not a native calendar', function () {
        rejectDate(cell('n', '46042', {format:{numFmtId:id, code:''}}));
    });
});
['s', 'd'].forEach(function (type) {
    ['2026-01-20', '2026-01-20T12:00', '2026-01-20T12:00:00'].forEach(function (raw, index) {
        test(type + ' ISO date/time ' + raw + ' is timezone-free', function () {
            expectDate(cell(type, raw), '2026-01-20', index === 0 ? '46042' : '46042.5');
        });
    });
    ['2026-01-20T00:00:00.0000001', '2026-01-20T12:34:56.1234567'].forEach(function (raw) {
        test(type + ' full seven-digit ISO fraction survives without Date roundtrip: ' + raw, function () {
            var result = expectDate(cell(type, raw), raw, null);
            assert.strictEqual(result.cell.type, 'd');
            assert.strictEqual(result.cell.value, raw);
        });
    });
    [
        '2026-01-20T12:00:00Z', '2026-01-20T12:00:00+08:00', '2026-01-20T12:00:00-05:00', '2026-01-20Z',
        '2026-01-20T24:00', '2026-01-20T12:60', '2026-01-20T12:00:60', '2026-01-20T00:00:00.',
        '2026-01-20T00:00:00.12345678', '2026-01-20 12:00', '2026-01-20t12:00'
    ].forEach(function (raw) {
        test(type + ' ISO rejects timezone/invalid time ' + raw, function () { rejectDate(cell(type, raw)); });
    });
});
['2026-01-20T00:00:01', '2026-01-20T00:00:00.1234567'].forEach(function (raw) {
    test('new text ISO ' + raw + ' stays exact through reconversion and both column fill directions', function () {
        var original = text(raw), beforeOriginal = copy(original);
        var first = expectDate(original, raw, null);
        assert.strictEqual(first.cell.type, 'd'); assert.strictEqual(first.cell.value, raw);
        assert.strictEqual(own(first.cell, 'rawValue'), false, 'new exact ISO must not acquire an unsafe approximate decimal serial');
        var beforeFirst = copy(first.cell), second = expectDate(first.cell, raw, null);
        assert.deepStrictEqual(second.cell, beforeFirst, 'reconversion is a lossless typed native date operation');
        assert.strictEqual(own(second.cell, 'rawValue'), false);
        var source = item([[text('A'), text('B')], [first.cell, null], [null, second.cell]]), before = copy(source);
        var result = DataTools.run(source, runOptions('columns'));
        resultShape(result, source, 'columns', false);
        assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0); assert.strictEqual(result.stats.filledCells, 2);
        [1, 2].forEach(function (row) {
            [0, 1].forEach(function (column) {
                var actual = result.rows[row][column];
                assert.strictEqual(actual.type, 'd'); assert.strictEqual(actual.value, raw); assert.strictEqual(actual.risk, '');
                assert.strictEqual(actual.format.code, 'yyyy-mm-dd'); assert.strictEqual(own(actual, 'rawValue'), false);
            });
            assert.notStrictEqual(result.rows[row][0], result.rows[row][1]);
            assert.notStrictEqual(result.rows[row][0].format, result.rows[row][1].format);
        });
        assert.deepStrictEqual(original, beforeOriginal); assert.deepStrictEqual(first.cell, beforeFirst); assert.deepStrictEqual(source, before);
    });
});
test('existing native raw serial above 15 significant digits is rejected rather than dropped for ISO fallback', function () {
    var unsafe = nativeDate('2026-01-20T00:00:01', '46042.0000115740740740740740740741', false, 'yyyy-mm-dd hh:mm:ss');
    rejectDate(unsafe);
    var source = item([[text('A'), text('B')], [unsafe, null]]), before = copy(source);
    var strict = DataTools.run(source, runOptions('columns'));
    var partial = DataTools.run(source, runOptions('columns', {allowPartial:true}));
    [strict, partial].forEach(function (result, index) {
        resultShape(result, source, 'columns', index === 1);
        assert.strictEqual(result.stats.issueCells, 1); assert.strictEqual(result.stats.filledCells, 0); assert.strictEqual(result.stats.changedCells, 0);
        assert.deepStrictEqual(result.rows, before.rows, 'existing unsafe raw serial and blank partner must remain unchanged');
    });
    assert.strictEqual(strict.canExport, false); assert.strictEqual(partial.canExport, true); assert.deepStrictEqual(source, before);
});
test('native d is ISO-only, not loose date text', function () { rejectDate(iso('26.1.20')); });
['hh:mm:ss', '[h]:mm', 'yyyy-mm-dd;0', '[>=1]yyyy-mm-dd'].forEach(function (code) {
    test('native d raw does not override a noncalendar or ambiguous style ' + code, function () {
        var source = nativeDate('2026-01-20T12:00:00', '46042.5000', false, code);
        rejectDate(source);
        var original = item([[text('A'), text('B')], [source, null]]), before = copy(original);
        var result = DataTools.run(original, runOptions('columns', {allowPartial:true}));
        assert.strictEqual(result.stats.issueCells, 1); assert.strictEqual(result.stats.filledCells, 0);
        assert.deepStrictEqual(result.rows, before.rows); assert.deepStrictEqual(original, before);
    });
});
test('empty source formula flags cannot make a formula eligible for blank fill', function () {
    var source = text('', {formula:true, hasCachedValue:true});
    assert.strictEqual(DataTools.isBlank(source), false);
    rejectDate(source);
    var original = item([[text('A'), text('B')], [source, text('keep other')]]), before = copy(original);
    var result = DataTools.run(original, runOptions('columns', {allowPartial:true}));
    assert.strictEqual(result.stats.filledCells, 0); assert.strictEqual(result.stats.issueCells, 1);
    assert.deepStrictEqual(result.rows[1][0], before.rows[1][0]); assert.deepStrictEqual(original, before);
});

test('Unicode whitespace/control/format text is blank, excluding joiners', function () {
    var blanks = [null, text(''), number('', '0.00'), text(' \t\r\n\u00a0\u3000\u200b\ufeff\u2060\u0001\udb40\udc01'), text('\u00ad\u061c\u180e\u200e\u200f\u202a\u202e\u2066\u2069')];
    blanks.forEach(function (source) {
        var before = source === null ? null : copy(source), result;
        assert.strictEqual(DataTools.isBlank(source), true, 'wholly blank Unicode text or safe styled empty');
        result = DataTools.convertDate(source, options()); shape(result);
        assert.strictEqual(result.success, true); assert.strictEqual(result.isBlank, true);
        assert.strictEqual(result.requiresConfirmation, false); assert.strictEqual(result.error, '');
        assert.deepStrictEqual(result.cell, before);
        if (source !== null) { assert.notStrictEqual(result.cell, source); assert.deepStrictEqual(source, before); }
    });
});
[['U+08E2', '\u08e2'], ['U+110BD', '\ud804\udcbd'], ['U+1D173', '\ud834\udd73']].forEach(function (entry) {
    test('Unicode format character ' + entry[0] + ' is blank and replaceable in either column', function () {
        var blank = text(entry[1]), beforeBlank = copy(blank), converted;
        assert.strictEqual(DataTools.isBlank(blank), true);
        converted = DataTools.convertDate(blank, options()); shape(converted);
        assert.strictEqual(converted.success, true); assert.strictEqual(converted.isBlank, true);
        assert.strictEqual(converted.error, ''); assert.deepStrictEqual(converted.cell, beforeBlank);
        assert.notStrictEqual(converted.cell, blank);
        var source = item([[text('A'), text('B')], [blank, text('left')], [text('right'), blank]]), before = copy(source);
        var result = DataTools.run(source, runOptions('columns'));
        resultShape(result, source, 'columns', false);
        assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0); assert.strictEqual(result.stats.filledCells, 2);
        assert.deepStrictEqual(values(result.rows[1]), ['left', 'left']);
        assert.deepStrictEqual(values(result.rows[2]), ['right', 'right']);
        assert.deepStrictEqual(blank, beforeBlank); assert.deepStrictEqual(source, before);
    });
});
test('unassigned U+2065 is nonblank, never discarded or overwritten as a format character', function () {
    var value = text('\u2065');
    assert.strictEqual(DataTools.isBlank(value), false); rejectDate(value);
    var source = item([[text('A'), text('B')], [value, null], [null, value], [value, text('other')]]), before = copy(source);
    var result = DataTools.run(source, runOptions('columns'));
    resultShape(result, source, 'columns', false);
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0); assert.strictEqual(result.stats.filledCells, 2);
    assert.deepStrictEqual(values(result.rows[1]), ['\u2065', '\u2065']);
    assert.deepStrictEqual(values(result.rows[2]), ['\u2065', '\u2065']);
    assert.deepStrictEqual(values(result.rows[3]), ['\u2065', 'other']);
    assert.deepStrictEqual(source, before);
});
[
    text('0'), text('NULL'), number('0', 'General'),
    text('a\u200bb'), text('', {risk:'公式缓存可能过期', formula:'=""', hasCachedValue:true}),
    number('', 'General', {risk:'原始数值风险'}), cell('e', '#N/A'), cell('e', '')
].forEach(function (source, index) {
    test('zero/NULL/joiner/formula/error/risk is not blank #' + (index + 1), function () {
        assert.strictEqual(DataTools.isBlank(source), false);
    });
});
[
    number('46042', 'yyyy-mm-dd', {risk:'公式缓存可能过期', formula:'DATE(2026,1,20)', hasCachedValue:true}),
    text('', {risk:'公式缓存可能过期', formula:'=""', hasCachedValue:true}), cell('e', '#VALUE!'), cell('b', '1'),
    text('260120', {risk:'超过15位数值/导入风险'}), number('', 'General', {risk:'风险保留'})
].forEach(function (source, index) {
    test('date conversion rejects formula/error/boolean/reader risk #' + (index + 1), function () { rejectDate(source); });
});

test('columns fill both directions in the same physical row, preserving 20-digit text, zeros and NULL', function () {
    var source = item([
        [text('Left'), text('Right'), text('Unselected')],
        [text('12345678901234567890'), null, text('keep-1')],
        [null, text('00123'), text('keep-2')],
        [text(' \t\u00a0\u200b\ufeff\u2060\u0001\udb40\udc01'), text('NULL'), text('keep-3')],
        [number('0', 'General'), null, text('keep-4')],
        [text('left'), text('right'), text('keep-5')],
        [text('\u200b'), text('\t ')],
        [number('1.2345E+4', '0.00E+00'), null],
        [null, text('\u200d')],
        [text('\u200c'), null],
        [text('line\r\nvalue\rEND literal_x000D_\u0001'), null]
    ]), before = copy(source), result = DataTools.run(source, runOptions('columns'));
    resultShape(result, source, 'columns', false);
    assert.strictEqual(result.canExport, true);
    assert.strictEqual(result.stats.issueCells, 0);
    assert.strictEqual(result.stats.filledCells, 6);
    assert.strictEqual(result.stats.blankRows, 3);
    [[1, '12345678901234567890'], [2, '00123'], [3, 'NULL'], [10, 'line\r\nvalue\rEND literal_x000D_\u0001']].forEach(function (expected) {
        [0, 1].forEach(function (column) {
            assert.strictEqual(result.rows[expected[0]][column].type, 's');
            assert.strictEqual(valueAt(result.rows[expected[0]], column), expected[1]);
            assert.strictEqual(displayFormat(result.rows[expected[0]][column]), '@');
        });
    });
    [0, 1].forEach(function (column) {
        assert.strictEqual(result.rows[4][column].type, 'n'); assert.strictEqual(valueAt(result.rows[4], column), '0');
        assert.strictEqual(result.rows[4][column].format.code, NUMBER_FORMAT);
        assert.strictEqual(result.rows[7][column].type, 'n'); assert.strictEqual(valueAt(result.rows[7], column), '1.2345E+4');
        assert.strictEqual(result.rows[7][column].format.code, NUMBER_FORMAT);
    });
    assert.strictEqual(valueAt(result.rows[5], 0), 'left'); assert.strictEqual(valueAt(result.rows[5], 1), 'right');
    assert.deepStrictEqual(result.rows[6], before.rows[6], 'both blank cells keep their original lexical values and styles');
    [1, 2, 3, 4, 5].forEach(function (row) { assert.deepStrictEqual(result.rows[row][2], before.rows[row][2]); });
    result.rows.forEach(function (row, index) { assert.strictEqual(row.length, source.rows[index].length, 'no appended status columns'); });
    assert.deepStrictEqual(source, before);
});
test('reversing selected column order keeps fill direction driven only by the blank cell', function () {
    var source = item([[text('A'), text('B')], [text('alpha'), null], [null, text('beta')]]);
    var result = DataTools.run(source, runOptions('columns', {columnA:1, columnB:0}));
    assert.strictEqual(result.canExport, true);
    assert.deepStrictEqual(values(result.rows[1]), ['alpha', 'alpha']);
    assert.deepStrictEqual(values(result.rows[2]), ['beta', 'beta']);
    assert.strictEqual(result.stats.filledCells, 2);
});
test('both nonblank cells only receive safe display formats and never exchange values', function () {
    var source = item([[text('A'), text('B')], [text('000123', {format:{numFmtId:0, code:'General'}}), number('12.5000', '0.00E+00')]]);
    var result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true);
    assert.strictEqual(result.stats.filledCells, 0);
    assert.strictEqual(result.stats.changedCells, 2);
    assert.strictEqual(result.stats.formattedCells, 2);
    assert.strictEqual(result.rows[1][0].type, 's'); assert.strictEqual(result.rows[1][0].value, '000123'); assert.strictEqual(displayFormat(result.rows[1][0]), '@');
    assert.strictEqual(result.rows[1][1].type, 'n'); assert.strictEqual(result.rows[1][1].value, '12.5000'); assert.strictEqual(result.rows[1][1].format.code, NUMBER_FORMAT);
    assert.strictEqual(result.details.length, 3, 'audit records both format-only changes');
});
test('boolean fill retains boolean type/raw and uses General display', function () {
    var source = item([[text('A'), text('B')], [null, cell('b', '0', {format:{numFmtId:49, code:'@'}})]]);
    var result = DataTools.run(source, runOptions('columns'));
    [0, 1].forEach(function (column) {
        assert.strictEqual(result.rows[1][column].type, 'b'); assert.strictEqual(result.rows[1][column].value, '0');
        assert.strictEqual(displayFormat(result.rows[1][column]), 'General');
    });
});
test('columns clone native 1904 date raw/fraction/system/style intact in both directions', function () {
    var left = nativeDate('2026-01-20T12:00:00', '44580.5000', true, 'yyyy-mm-dd hh:mm:ss.000');
    var right = nativeDate('2026-01-20T12:00:00', '46042.5000', false, 'mm/dd/yy hh:mm');
    var source = item([[text('A'), text('B')], [left, null], [null, right]]), before = copy(source);
    var result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.filledCells, 2);
    [[1, left], [2, right]].forEach(function (entry) {
        [0, 1].forEach(function (column) {
            assert.deepStrictEqual(result.rows[entry[0]][column], entry[1], 'calendar values and format are not normalized as plain numbers');
            assert.notStrictEqual(result.rows[entry[0]][column], entry[1]);
            assert.notStrictEqual(result.rows[entry[0]][column].format, entry[1].format);
        });
        assert.notStrictEqual(result.rows[entry[0]][0], result.rows[entry[0]][1]);
        assert.notStrictEqual(result.rows[entry[0]][0].format, result.rows[entry[0]][1].format);
    });
    assert.deepStrictEqual(source, before);
});
test('columns retain native numeric calendar formats and ISO seven-digit fractional time', function () {
    var calendar = number('46042.5000', 'yyyy-mm-dd hh:mm:ss.000');
    var source = item([[text('A'), text('B')], [calendar, null], [null, iso('2026-01-20T12:34:56.1234567')]]);
    var result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true);
    [0, 1].forEach(function (column) {
        assert.deepStrictEqual(result.rows[1][column], calendar);
        assert.strictEqual(result.rows[2][column].type, 'd'); assert.strictEqual(result.rows[2][column].value, '2026-01-20T12:34:56.1234567');
        assert.strictEqual(result.rows[2][column].format.code, 'yyyy-mm-dd');
    });
});
['999999999999999', '-999999999999999', '0.123456789012345', '1e-28'].forEach(function (raw) {
    test('columns safe numeric precision boundary copies exact ' + raw, function () {
        var source = item([[text('A'), text('B')], [number(raw, 'General'), null]]);
        var result = DataTools.run(source, runOptions('columns'));
        assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0); assert.strictEqual(result.stats.filledCells, 1);
        [0, 1].forEach(function (column) { assert.strictEqual(result.rows[1][column].type, 'n'); assert.strictEqual(result.rows[1][column].value, raw); assert.strictEqual(result.rows[1][column].format.code, NUMBER_FORMAT); });
    });
});
[
    number('1000000000000000', 'General'), number('-1000000000000000', 'General'), number('1234567890123456', 'General'),
    number('0.1234567890123456', 'General'), number('1e-29', 'General'), number('1e-1000', 'General'), number('NaN', 'General'),
    text('', {risk:'公式缓存可能过期', formula:'=""', hasCachedValue:true}), cell('e', '#N/A'), text('safe-looking', {risk:'原始风险'}),
    iso('2026-01-20T00:00:00Z'), iso('1899-12-31'), iso('2032-01-01'), number('60', 'yyyy-mm-dd'),
    number('260120', 'yyyy-mm-dd'), number('46042', 'yyyy-mm-dd;0'), number('46042', '[>=1]yyyy-mm-dd')
].forEach(function (unsafe, index) {
    test('columns strict blocks but partial only fills safe row, unsafe case #' + (index + 1) + ' ' + unsafe.type + ':' + unsafe.value, function () {
        var source = item([[text('A'), text('B')], [unsafe, null], [null, text('safe', {format:{numFmtId:49, code:''}})]]), before = copy(source);
        var strict = DataTools.run(source, runOptions('columns'));
        var partial = DataTools.run(source, runOptions('columns', {allowPartial:true}));
        [strict, partial].forEach(function (result, position) {
            resultShape(result, source, 'columns', position === 1);
            assert.strictEqual(result.stats.issueCells, 1); assert.strictEqual(result.stats.filledCells, 1);
            assert.strictEqual(result.rows[2][0].type, 's'); assert.strictEqual(result.rows[2][0].value, 'safe');
            assert.deepStrictEqual(result.rows[1], before.rows[1], 'unsafe source and blank partner stay exactly original');
            assert.strictEqual(result.details.length, 3, 'all issues and changes are audited');
        });
        assert.strictEqual(strict.canExport, false); assert.strictEqual(partial.canExport, true);
        assert.ok(partial.warnings.length > 0, 'explicit partial explains protected original cells');
        assert.deepStrictEqual(source, before);
    });
});
['true', 'false', 1, 0, null].forEach(function (partial) {
    test('partial export requires boolean true, not ' + JSON.stringify(partial), function () {
        var source = item([[text('A'), text('B')], [number('1000000000000000', 'General'), null], [text('safe'), null]]), before = copy(source);
        var result = DataTools.run(source, runOptions('columns', {allowPartial:partial}));
        assert.strictEqual(result.canExport, false); assert.strictEqual(result.stats.allowPartial, false);
        assert.strictEqual(result.stats.issueCells, 1); assert.strictEqual(result.stats.filledCells, 1);
        assert.deepStrictEqual(result.rows[1], before.rows[1]); assert.strictEqual(result.rows[2][1].value, 'safe');
        assert.deepStrictEqual(source, before);
    });
});
test('formula-empty target cannot be treated as blank or overwritten by the other cell', function () {
    var formula = text('', {risk:'公式缓存可能过期', formula:'=""', hasCachedValue:true});
    var source = item([[text('A'), text('B')], [formula, text('must not replace formula')]]), before = copy(source);
    var result = DataTools.run(source, runOptions('columns', {allowPartial:true}));
    assert.strictEqual(result.stats.filledCells, 0); assert.strictEqual(result.stats.issueCells, 1);
    assert.deepStrictEqual(result.rows[1][0], before.rows[1][0]);
    assert.strictEqual(result.rows[1][1].value, 'must not replace formula'); assert.strictEqual(displayFormat(result.rows[1][1]), '@');
    assert.deepStrictEqual(source, before);
});
test('risk on an unselected column does not block the selected safe transformation', function () {
    var untouched = text('', {risk:'公式缓存可能过期', formula:'=""', format:{numFmtId:49, code:'@'}});
    var source = item([[text('A'), text('B'), text('Other')], [text('safe'), null, untouched]]);
    var result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0);
    assert.deepStrictEqual(result.rows[1][2], untouched); assert.notStrictEqual(result.rows[1][2], untouched);
    assert.notStrictEqual(result.rows[1][2].format, untouched.format);
});

test('dates strict blocks issues while showing safe proposed changes; partial retains each issue exactly', function () {
    var invalid = [text('2026123'), number('1.2', 'General'), text('2026-02-29'), iso('2026-01-20T12:00:00Z'), text('', {risk:'公式缓存可能过期'})];
    var rows = [[text('Date'), text('Other')], [text('20260120'), text('keep')]];
    invalid.forEach(function (source, index) { rows.push([source, text('issue-' + index)]); });
    var source = item(rows), before = copy(source), strict = DataTools.run(source, runOptions('dates'));
    var partial = DataTools.run(source, runOptions('dates', {allowPartial:true}));
    [strict, partial].forEach(function (result, index) {
        resultShape(result, source, 'dates', index === 1);
        assert.strictEqual(result.stats.changedCells, 1); assert.strictEqual(result.stats.filledCells, 0); assert.strictEqual(result.stats.issueCells, 5);
        checkDateCell(result.rows[1][0], '2026-01-20', '46042');
        invalid.forEach(function (unused, position) { assert.deepStrictEqual(result.rows[position + 2], before.rows[position + 2]); });
        assert.strictEqual(result.details.length, 7, 'one valid change and all five issue cells are visible');
    });
    assert.strictEqual(strict.canExport, false); assert.strictEqual(partial.canExport, true); assert.ok(partial.warnings.length > 0);
    assert.deepStrictEqual(source, before);
});
test('dates forwards year base and seven-digit layout, and exposes recovery warnings', function () {
    var source = item([[text('Date')], [text('260120')], [text('2026123')], [number('20260120', 'yyyy-mm-dd')]]);
    var result = DataTools.run(source, runOptions('dates', {twoDigitYearBase:1900, sevenDigitLayout:'yyyyMMd'}));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.issueCells, 0);
    checkDateCell(result.rows[1][0], '1926-01-20', '9517'); checkDateCell(result.rows[2][0], '2026-12-03', '46359');
    checkDateCell(result.rows[3][0], '2026-01-20', '46042'); assert.ok(result.warnings.length > 0);
});
['dates', 'columns'].forEach(function (mode) {
    test(mode + ' preserves titles/header, physical audit rows and unaffected deep clones', function () {
        var untouched = text('untouched', {format:{numFmtId:164, code:'0.000'}, rawValue:'original-raw'});
        var selected = mode === 'dates' ? text('20260120') : text('copy-me');
        var source = item([[text('Title'), null, text('metadata')], [text('second title')], [text('A'), text('B'), text('Other')], [selected, null, untouched]], 2);
        var before = copy(source), result = DataTools.run(source, runOptions(mode));
        resultShape(result, source, mode, false);
        assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.dataRows, 1);
        [0, 1, 2].forEach(function (row) { assert.deepStrictEqual(result.rows[row], before.rows[row]); assert.notStrictEqual(result.rows[row], source.rows[row]); });
        assert.deepStrictEqual(result.rows[3][2], before.rows[3][2]); assert.notStrictEqual(result.rows[3][2], untouched); assert.notStrictEqual(result.rows[3][2].format, untouched.format);
        result.rows.forEach(function (row, index) { assert.strictEqual(row.length, source.rows[index].length, 'no appended columns on any physical row'); });
        result.details.slice(1).forEach(function (row) { assert.strictEqual(row[1].value, '4', 'audit uses physical row 4, not data-row 1'); });
        result.rows[0][0].value = 'changed result title'; result.rows[3][2].format.code = 'result-only';
        assert.deepStrictEqual(source, before, 'caller changes to output clones must not affect input');
    });
});
test('frozen inputs do not prevent a complete independent proposed output', function () {
    var source = item([[text('A'), text('B')], [text('value', {format:{numFmtId:0, code:'General'}}), null]]), before = copy(source);
    source.rows.forEach(function (row) { row.forEach(function (entry) { if (entry) { if (entry.format) Object.freeze(entry.format); Object.freeze(entry); } }); Object.freeze(row); });
    Object.freeze(source.rows); Object.freeze(source);
    var result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.rows[1][1].value, 'value'); assert.deepStrictEqual(source, before);
});
test('explicit @ text format is equivalent to built-in text format and creates no fake audit row', function () {
    var source = item([[text('A'), text('B')], [text('a', {format:{numFmtId:49, code:'@'}}), text('b', {format:{numFmtId:49, code:'@'}})]]), before = copy(source);
    var result = DataTools.run(source, runOptions('columns'));
    resultShape(result, source, 'columns', false);
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.changedCells, 0);
    assert.strictEqual(result.stats.formattedCells, 0); assert.strictEqual(result.stats.filledCells, 0);
    assert.strictEqual(result.stats.unchangedRows, 1); assert.strictEqual(result.details.length, 1, 'effective-format equivalent cells have no audit change');
    assert.deepStrictEqual(result.rows[1], before.rows[1]); assert.deepStrictEqual(source, before);
});
test('General text format still changes to explicit text display format', function () {
    var source = item([[text('A'), text('B')], [text('general', {format:{numFmtId:0, code:'General'}}), text('already', {format:{numFmtId:49, code:''}})]]), before = copy(source);
    var result = DataTools.run(source, runOptions('columns'));
    resultShape(result, source, 'columns', false);
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.changedCells, 1);
    assert.strictEqual(result.stats.formattedCells, 1); assert.strictEqual(result.stats.filledCells, 0);
    assert.strictEqual(result.details.length, 2, 'General-to-text is a real format change');
    assert.strictEqual(result.rows[1][0].value, 'general'); assert.strictEqual(displayFormat(result.rows[1][0]), '@');
    assert.deepStrictEqual(result.rows[1][1], before.rows[1][1]); assert.deepStrictEqual(source, before);
});
test('an already formatted unchanged sheet still permits a new copy and a header-only audit', function () {
    var source = item([[text('A'), text('B')], [text('a', {format:{numFmtId:49, code:''}}), text('b', {format:{numFmtId:49, code:''}})]]);
    var result = DataTools.run(source, runOptions('columns'));
    resultShape(result, source, 'columns', false);
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.stats.changedCells, 0); assert.strictEqual(result.stats.filledCells, 0);
    assert.strictEqual(result.stats.unchangedRows, 1); assert.strictEqual(result.details.length, 1); assert.deepStrictEqual(result.rows, source.rows);
});

test('50,000 physical data rows after a later header are accepted including every empty row', function () {
    var rows = [[text('Title')], [text('Title two')], [text('A'), text('B')]], index;
    for (index = 0; index < 50000; index += 1) rows.push([null, null]);
    var source = item(rows, 2), result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.rows.length, 50003); assert.strictEqual(result.previewHeaderIndex, 2);
    assert.strictEqual(result.stats.dataRows, 50000); assert.strictEqual(result.stats.blankRows, 50000); assert.strictEqual(result.stats.changedCells, 0);
    assert.strictEqual(result.details.length, 1); assert.deepStrictEqual(result.rows[0], rows[0]); assert.deepStrictEqual(result.rows[50002], [null, null]);
});
test('50,001 physical data rows reject even when the final row is blank', function () {
    var rows = [[text('A'), text('B')]], index;
    for (index = 0; index < 50001; index += 1) rows.push([null, null]);
    var source = item(rows);
    throwsValidation(function () { DataTools.run(source, runOptions('columns', {allowPartial:true})); });
    assert.strictEqual(source.rows.length, 50002); assert.deepStrictEqual(source.rows[50001], [null, null]);
});
test('all 100,000 selected cell issues are audited, without silently truncating at the preview size', function () {
    var rows = [[text('A'), text('B')]], index, risk = text('', {risk:'公式缓存可能过期'});
    for (index = 0; index < 50000; index += 1) rows.push([risk, risk]);
    var source = item(rows), result = DataTools.run(source, runOptions('columns'));
    assert.strictEqual(result.canExport, false); assert.strictEqual(result.stats.issueCells, 100000); assert.strictEqual(result.stats.changedCells, 0);
    assert.strictEqual(result.details.length, 100001, 'audit contains one header plus all issue cells');
    assert.strictEqual(result.details[1][1].value, '2'); assert.strictEqual(result.details[100000][1].value, '50001');
    assert.deepStrictEqual(risk, text('', {risk:'公式缓存可能过期'}));
});
test('256 physical columns allow selected index 255 and preserve the existing sheet width', function () {
    var header = [], row = [], index;
    for (index = 0; index < 256; index += 1) { header.push(text('H' + index)); row.push(null); }
    row[255] = text('20260120');
    var source = item([header, row]), result = DataTools.run(source, runOptions('dates', {columnA:255}));
    assert.strictEqual(result.canExport, true); assert.strictEqual(result.rows[0].length, 256); assert.strictEqual(result.rows[1].length, 256);
    checkDateCell(result.rows[1][255], '2026-01-20', '46042'); assert.strictEqual(result.details[1][2].value, 'IV');
});
test('257 input columns reject even if the extra column is unselected', function () {
    var header = [], index;
    for (index = 0; index < 257; index += 1) header.push(text('H' + index));
    throwsValidation(function () { DataTools.run(item([header, [text('20260120')]]), runOptions('dates')); });
});
[
    {mode:'unknown', columnA:0}, {mode:'dates', columnA:-1}, {mode:'dates', columnA:256}, {mode:'dates', columnA:0.5}, {mode:'dates', columnA:'0'},
    {mode:'columns', columnA:0, columnB:0}, {mode:'columns', columnA:0, columnB:256}, {mode:'columns', columnA:0, columnB:1.5},
    {mode:'columns', columnA:0, columnB:'1'}, {mode:'columns', columnA:0}
].forEach(function (invalid, index) {
    test('run validates mode and integer distinct columns #' + (index + 1), function () {
        throwsValidation(function () { DataTools.run(item([[text('A'), text('B')], [text('20260120'), null]]), options(invalid)); });
    });
});
[-1, 0.5, '0', 2].forEach(function (headerIndex) {
    test('run rejects invalid header index ' + JSON.stringify(headerIndex), function () {
        throwsValidation(function () { DataTools.run(item([[text('A')], [text('20260120')]], headerIndex), runOptions('dates')); });
    });
});
test('cancelled before processing throws and leaves the complete input unchanged', function () {
    var source = item([[text('A'), text('B')], [text('value'), null]]), before = copy(source), calls = 0;
    assert.throws(function () { DataTools.run(source, runOptions('columns', {cancelled:function () { calls += 1; return true; }})); }, /取消|cancel/i);
    assert.ok(calls > 0); assert.deepStrictEqual(source, before);
});
test('cancellation remains responsive during processing and never mutates partly processed input', function () {
    var rows = [[text('A'), text('B')]], index, calls = 0;
    for (index = 0; index < 1000; index += 1) rows.push([text('row-' + index), null]);
    var source = item(rows), before = copy(source);
    assert.throws(function () { DataTools.run(source, runOptions('columns', {cancelled:function () { calls += 1; return calls >= 3; }})); }, /取消|cancel/i);
    assert.ok(calls >= 3, 'cancellation is checked beyond startup'); assert.deepStrictEqual(source, before);
});

console.log('\nData tools contract: ' + passed + ' passed, ' + failed + ' failed');
if (failed) process.exitCode = 1;

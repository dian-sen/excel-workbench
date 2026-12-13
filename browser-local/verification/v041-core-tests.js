#!/usr/bin/env node
'use strict';

// v0.4.1 core contract regression. All inputs are synthetic and in memory.
// Run: node --expose-gc browser-local/verification/v041-core-tests.js
// This harness never writes artifacts or changes any production module.
// Detail counts exclude DataTools/Pipeline table headers. File-reader/writer
// physical-row/cell limits are checked here as Policy constants only.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const util = require('node:util');

const moduleDir = path.resolve(__dirname, '..');
const moduleNames = ['policy.js', 'core.js', 'data-tools.js', 'pipeline.js'];
function fingerprints() {
  return Object.fromEntries(moduleNames.map(name => [name, crypto.createHash('sha256').update(fs.readFileSync(path.join(moduleDir, name))).digest('hex')]));
}
const sourceHashes = fingerprints();
const Policy = require('../policy.js');
const Core = require('../core.js');
const DataTools = require('../data-tools.js');
const Pipeline = require('../pipeline.js');
const DATE = Object.freeze({defaultYear: 2024, minimumYear: 1900, maximumYear: 2099, twoDigitYearBase: 2000, sevenDigitLayout: 'auto'});
const DATA_LIMIT = 200000;
const SAMPLE_LIMIT = 1000;
const MANY_ISSUES = 1205;
const cases = [];
const evidence = [];

function test(name, body) { cases.push({name, body}); }
function s(value, extra) { return Object.assign({type: 's', value: String(value), risk: ''}, extra); }
function n(value, extra) { return Object.assign({type: 'n', value: String(value), risk: ''}, extra); }
function v(cell) { return cell == null ? '' : String(cell.value); }
function sheet(id, rows, headerIndex = 0) { return {fileId: id, fileName: id + '.xlsx', sheetName: 'Data', headerIndex, rows}; }
function source(id, rows, extra) { return Object.assign(sheet(id, rows), {keyColumn: 0, valueColumn: 1}, extra); }
function deepFreeze(value) {
  if (value && typeof value === 'object' && !Object.isFrozen(value)) {
    Object.freeze(value);
    for (const key of Object.keys(value)) deepFreeze(value[key]);
  }
  return value;
}
function snapshot(value) { return JSON.stringify(value); }
function dateOptions(extra) { return Object.assign({}, DATE, {mode: 'dates', columns: [0]}, extra); }
function columnOptions(extra) { return Object.assign({}, DATE, {mode: 'columns', columnA: 0, columnB: 1}, extra); }
function detailRows(result, header = false) {
  assert.ok(Array.isArray(result.details), 'details must remain a usable array');
  return header ? result.details.slice(1) : result.details;
}
function retained(result, header = false) {
  const count = detailRows(result, header).length;
  assert.equal(result.detailSummary.retainedRecords, count, 'summary must equal actual retained data records');
  assert.equal(result.detailSummary.omittedRecords, result.detailSummary.totalRecords - count, 'all omitted records must be counted');
  assert.equal(result.detailSummary.omittedEligible, result.detailSummary.eligibleRecords - count, 'eligible omitted records must be counted');
  return count;
}
function sameComputation(left, right) {
  for (const key of ['rows', 'stats', 'canExport', 'stages', 'columnMapping']) {
    assert.deepEqual(left[key], right[key], key + ' must not depend on detailMode');
  }
}
function explicitLimitError(fn) {
  assert.throws(fn, error => error instanceof Error && /(?:200,000|200000|20万)/.test(error.message) && /(?:超过|最多|上限)/.test(error.message), 'must explicitly reject data beyond 200000 rows');
}
function sparseSheet(id, count, width = 1, tail = [s('tail')]) {
  const rows = new Array(count + 1);
  rows[0] = Array.from({length: width}, (_, index) => s('Column ' + (index + 1)));
  if (count) rows[count] = tail;
  return sheet(id, rows);
}
function ambiguousItems(count) {
  const middle = Math.ceil(count / 2);
  const rowsA = [[s('Date'), s('Copy')]];
  const rowsB = [[s('Date'), s('Copy')]];
  for (let index = 0; index < count; index += 1) (index < middle ? rowsA : rowsB).push([s('2024111'), null]);
  return deepFreeze([sheet('ambiguous-a', rowsA), sheet('ambiguous-b', rowsB)]);
}
function ambiguitySteps() {
  return [
    {kind: 'dates', options: Object.assign({}, DATE, {columns: [0]})},
    {kind: 'columns', options: {columnA: 0, columnB: 1}},
    {kind: 'compare', options: {column: 0}}
  ];
}
function healthyItems() {
  return deepFreeze([
    sheet('healthy-a', [[s('Title')], [s('Date'), s('Copy')], [s('2024/1/2'), null], [s('2024/2/3'), null]], 1),
    sheet('healthy-b', [[s('Date'), s('Copy')], [s('20240102'), null], [s('20240203'), null]])
  ]);
}
function origins(items) {
  const found = new Map();
  for (const item of items) for (let row = item.headerIndex + 1; row < item.rows.length; row += 1) {
    found.set(JSON.stringify([item.fileName, item.sheetName, String(row + 1)]), item.rows[row]);
  }
  return found;
}
function assertOrigins(result, items, businessWidth) {
  const wanted = origins(items);
  const actual = new Set();
  for (let row = 1; row < result.rows.length; row += 1) {
    const cells = result.rows[row];
    const key = JSON.stringify([v(cells[businessWidth]), v(cells[businessWidth + 1]), v(cells[businessWidth + 2])]);
    assert.ok(wanted.has(key), 'source provenance must reference an original physical row: ' + key);
    assert.ok(!actual.has(key), 'provenance must remain unique');
    actual.add(key);
  }
  assert.equal(actual.size, wanted.size, 'every original data row must remain represented');
}
function assertQuarantine(result, count, mode) {
  assert.equal(result.rows.length, count + 1);
  assert.equal(result.stats.stepsCompleted, 3);
  assert.equal(result.stats.issueCells, count * 3, 'each of the three stages must count every issue');
  assert.equal(result.stats.filledCells, 0, 'ambiguous date must never be copied');
  assert.equal(result.stages[3].stats.riskyKey, count, 'all ambiguous keys must be excluded from comparison');
  assert.equal(result.stages[3].stats.duplicateRows, 0, 'identical ambiguous strings are not matching keys');
  assert.equal(result.stages[3].stats.matched, 0);
  assert.equal(result.stages[3].stats.multiple, 0);
  for (let row = 1; row <= count; row += 1) {
    const cells = result.rows[row];
    assert.equal(v(cells[0]), '2024111', 'ambiguous original text must be retained at data row ' + row);
    assert.match(cells[0].risk, /前序步骤需核对/, 'risk must survive beyond the sample cap at data row ' + row);
    assert.ok(Core.isBlank(cells[1]), 'ambiguous value must not fill the blank at data row ' + row);
    assert.match(v(cells[5]), /需核对/, 'ambiguous key must remain uncertain at data row ' + row);
    assert.equal(v(cells[7]), '0', 'ambiguous key must have no matches at data row ' + row);
  }
  assert.equal(retained(result, true), mode === 'none' ? 0 : mode === 'full' ? count * 3 : Math.min(count * 3, SAMPLE_LIMIT));
}

test('policy: physical rows, data rows and cell limits match v0.4.1', () => {
  assert.deepEqual({dataRows: Policy.limits.dataRows, inputRows: Policy.limits.inputRows, inputCells: Policy.limits.inputCells, outputCells: Policy.limits.outputCells, outputRows: Policy.limits.outputRows},
    {dataRows: DATA_LIMIT, inputRows: 200001, inputCells: 5000000, outputCells: 8000000, outputRows: 200001});
  evidence.push({name: 'resource-limit-constants', dataRows: DATA_LIMIT, inputPhysicalRows: 200001, inputNonemptyCells: 5000000, outputCells: 8000000, outputRows: 200001, scope: 'Policy constants; reader/writer enforcement is outside these four modules'});
});

test('policy: default issues mode skips ordinary records and caps samples at 1000', () => {
  const audit = Policy.audit();
  for (let index = 0; index < 10; index += 1) assert.equal(audit.accept(false), false);
  let kept = 0;
  for (let index = 0; index < MANY_ISSUES; index += 1) kept += Number(audit.accept(true));
  assert.equal(kept, SAMPLE_LIMIT);
  assert.deepEqual(audit.summary(), {mode: 'issues', limit: 1000, totalRecords: 1215, eligibleRecords: 1205, retainedRecords: 1000, omittedRecords: 215, omittedEligible: 205});
});

test('policy: an oversized explicit issues budget cannot exceed the 1000-sample contract', () => {
  let audit;
  try { audit = Policy.audit({detailMode: 'issues', detailLimit: 2000}); }
  catch (error) { assert.match(error.message, /(?:1000|1,000|样例|明细)/, 'an invalid budget must be rejected explicitly'); return; }
  let kept = 0;
  for (let index = 0; index < MANY_ISSUES; index += 1) kept += Number(audit.accept(true));
  assert.ok(kept <= SAMPLE_LIMIT, 'issues mode retained ' + kept + ' records with detailLimit=2000; absolute maximum is 1000');
});

test('policy: none preserves exact issue accounting without retaining any record', () => {
  const audit = Policy.audit({detailMode: 'none'});
  for (let index = 0; index < MANY_ISSUES; index += 1) assert.equal(audit.accept(true), false);
  assert.equal(audit.accept(false), false);
  assert.deepEqual(audit.summary(), {mode: 'none', limit: 1000, totalRecords: 1206, eligibleRecords: 1205, retainedRecords: 0, omittedRecords: 1206, omittedEligible: 1205});
});

test('policy: full keeps every change and issue, independent of sample budget', () => {
  const audit = Policy.audit({detailMode: 'full', detailLimit: 0});
  for (let index = 0; index < MANY_ISSUES; index += 1) { assert.equal(audit.accept(false), true); assert.equal(audit.accept(true), true); }
  assert.deepEqual(audit.summary(), {mode: 'full', limit: null, totalRecords: 2410, eligibleRecords: 2410, retainedRecords: 2410, omittedRecords: 0, omittedEligible: 0});
});

test('data-tools dates: default success produces zero detail records', () => {
  const item = deepFreeze(sheet('normal-dates', [[s('Date')], [s('2024/1/2')], [s('240203')], [null]]));
  const before = snapshot(item);
  const result = DataTools.run(item, dateOptions());
  assert.equal(result.detailSummary.mode, 'issues');
  assert.equal(retained(result, true), 0);
  assert.equal(result.stats.issueCells, 0);
  assert.equal(result.stats.changedCells, 2);
  assert.equal(result.stats.blankCells, 1);
  assert.equal(v(result.rows[1][0]), '2024-01-02');
  assert.equal(v(result.rows[2][0]), '2024-02-03');
  assert.equal(result.canExport, true);
  assert.equal(snapshot(item), before);
});

test('data-tools columns: default normal fill produces zero detail records', () => {
  const item = deepFreeze(sheet('normal-columns', [[s('A'), s('B')], [s('alpha'), null], [null, n('42')]]));
  const before = snapshot(item);
  const result = DataTools.run(item, columnOptions());
  assert.equal(result.stats.filledCells, 2);
  assert.equal(result.stats.issueCells, 0);
  assert.equal(retained(result, true), 0);
  assert.equal(v(result.rows[1][1]), 'alpha');
  assert.equal(v(result.rows[2][0]), '42');
  assert.equal(snapshot(item), before);
});

test('core compare: default duplicate hits produce zero detail records', () => {
  const item = deepFreeze(sheet('normal-duplicates', [[s('Key')], [s('a')], [s('b')], [s('a')], [s('b')]]));
  const result = Core.compare(item, item, {referenceColumn: 0, targetColumn: 0});
  assert.equal(result.stats.duplicateRows, 4);
  assert.equal(result.stats.duplicateGroups, 2);
  assert.equal(result.stats.matched, 4);
  assert.equal(retained(result), 0);
  assert.equal(result.detailSummary.eligibleRecords, 0);
  const full = Core.compare(item, item, {referenceColumn: 0, targetColumn: 0, detailMode: 'full'});
  assert.equal(retained(full), 4);
  sameComputation(result, full);
});

test('core fill: default successful fills produce zero detail records and preserve sources', () => {
  const target = deepFreeze(sheet('fill-target', [[s('Key'), s('Value')], [s('a'), null]]));
  const sources = deepFreeze([source('fill-source', [[s('Key'), s('Value')], [s('a'), s('filled', {format: {numFmtId: 49, code: '@'}})]])]);
  const before = snapshot([target, sources]);
  const result = Core.fill(target, sources, {targetKeyColumn: 0, writeColumn: 1});
  assert.equal(result.stats.filled, 1);
  assert.equal(v(result.rows[1][1]), 'filled');
  assert.equal(retained(result), 0);
  assert.notEqual(result.rows[1][1], sources[0].rows[1][1]);
  assert.notEqual(result.rows[1][1].format, sources[0].rows[1][1].format);
  assert.equal(snapshot([target, sources]), before);
});

for (const mode of ['issues', 'none', 'full']) {
  test('data-tools dates: ' + mode + ' counts 1205 problems and strictly blocks', () => {
    const rows = [[s('Date')]];
    for (let index = 0; index < MANY_ISSUES; index += 1) rows.push([s('2024111')]);
    const item = deepFreeze(sheet('many-date-issues', rows));
    const result = DataTools.run(item, dateOptions({detailMode: mode}));
    assert.equal(result.stats.issueCells, MANY_ISSUES);
    assert.equal(result.stats.dataRows, MANY_ISSUES);
    assert.equal(result.stats.changedCells, 0);
    assert.equal(result.canExport, false);
    assert.equal(result.detailSummary.eligibleRecords, MANY_ISSUES);
    assert.equal(retained(result, true), mode === 'none' ? 0 : mode === 'full' ? MANY_ISSUES : SAMPLE_LIMIT);
    assert.equal(v(result.rows[MANY_ISSUES][0]), '2024111');
  });
}

test('data-tools columns: none counts and preserves 1205 unsafe source cells', () => {
  const rows = [[s('A'), s('B')]];
  for (let index = 0; index < MANY_ISSUES; index += 1) rows.push([n('1234567890123456'), null]);
  const result = DataTools.run(deepFreeze(sheet('unsafe-columns', rows)), columnOptions({detailMode: 'none'}));
  assert.equal(result.stats.issueCells, MANY_ISSUES);
  assert.equal(result.stats.filledCells, 0);
  assert.equal(result.canExport, false);
  assert.equal(retained(result, true), 0);
  for (let row = 1; row <= MANY_ISSUES; row += 1) assert.equal(result.rows[row][1], null);
});

test('core compare: >1000 risky target keys remain exactly counted in every mode', () => {
  const rows = [[s('Key')]];
  for (let index = 0; index < MANY_ISSUES; index += 1) rows.push([s('same', {risk: 'synthetic risk'})]);
  const target = deepFreeze(sheet('risk-target', rows));
  const ref = deepFreeze(sheet('safe-reference', [[s('Key')], [s('same')]]));
  const results = ['issues', 'none', 'full'].map(detailMode => Core.compare(ref, target, {referenceColumn: 0, targetColumn: 0, detailMode}));
  for (let index = 0; index < results.length; index += 1) {
    const result = results[index];
    assert.equal(result.stats.riskyKey, MANY_ISSUES);
    assert.equal(result.stats.matched, 0);
    assert.equal(result.stats.duplicateRows, 0);
    assert.equal(retained(result), [1000, 0, 1205][index]);
    assert.equal(v(result.rows[MANY_ISSUES][3]), '0');
  }
  sameComputation(results[1], results[2]);
});

test('core compare: risky reference keys never become matches when details are disabled', () => {
  const ref = deepFreeze(sheet('risky-reference', [[s('Key')], [s('same', {risk: 'cached formula', formula: 'A1'})]]));
  const target = deepFreeze(sheet('plain-target', [[s('Key')], ...Array.from({length: MANY_ISSUES}, () => [s('same')])]));
  const result = Core.compare(ref, target, {referenceColumn: 0, targetColumn: 0, detailMode: 'none'});
  assert.equal(result.stats.referenceRiskRows, 1);
  assert.equal(result.stats.uncertain, MANY_ISSUES);
  assert.equal(result.stats.matched, 0);
  assert.equal(result.detailSummary.eligibleRecords, MANY_ISSUES);
  assert.equal(retained(result), 0);
  assert.equal(v(result.rows[MANY_ISSUES][3]), '0');
});

test('core fill: >1000 conflicting targets stay unfilled and exactly counted', () => {
  const target = deepFreeze(sheet('conflict-target', [[s('Key'), s('Value')], ...Array.from({length: MANY_ISSUES}, () => [s('same'), null])]));
  const sources = deepFreeze([source('conflicting-source', [[s('Key'), s('Value')], [s('same'), s('left')], [s('same'), s('right')]])]);
  const results = ['issues', 'none', 'full'].map(detailMode => Core.fill(target, sources, {targetKeyColumn: 0, writeColumn: 1, detailMode}));
  for (let index = 0; index < results.length; index += 1) {
    const result = results[index];
    assert.equal(result.stats.conflicts, MANY_ISSUES);
    assert.equal(result.stats.filled, 0);
    assert.equal(retained(result), [1000, 0, 1205][index]);
    assert.equal(result.detailSummary.eligibleRecords, MANY_ISSUES);
    assert.equal(result.rows[MANY_ISSUES][1], null);
  }
  sameComputation(results[1], results[2]);
});

test('data-tools: none/full yield identical values, risk metadata and strict decisions', () => {
  const item = deepFreeze(sheet('mixed-dates', [[s('Date')], [s('20240102')], [s('2024111')], [null], [n('20240103', {formula: 'A1+1', risk: 'formula cache'})], [{type: 'e', value: '#VALUE!', risk: 'source error'}]]));
  const before = snapshot(item);
  const none = DataTools.run(item, dateOptions({detailMode: 'none', allowPartial: true}));
  const full = DataTools.run(item, dateOptions({detailMode: 'full', allowPartial: true}));
  sameComputation(none, full);
  assert.equal(none.stats.issueCells, 3);
  assert.equal(retained(none, true), 0);
  assert.equal(retained(full, true), 4);
  assert.deepEqual(none.rows[4][0], item.rows[4][0]);
  assert.deepEqual(none.rows[5][0], item.rows[5][0]);
  assert.equal(snapshot(item), before);
});

test('core fill: none never copies risky candidates or overwrites risky target cells', () => {
  const target = deepFreeze(sheet('risk-fill-target', [[s('Key'), s('Value')], [s('a'), null], [s('b'), n('1234567890123456', {risk: 'saved precision risk', format: {numFmtId: 0, code: ''}})]]));
  const sources = deepFreeze([source('risk-fill-source', [[s('Key'), s('Value')], [s('a'), n('9', {formula: 'SUM(A1:A2)', risk: 'formula cache'})], [s('b'), s('safe')]])]);
  const before = snapshot([target, sources]);
  const none = Core.fill(target, sources, {targetKeyColumn: 0, writeColumn: 1, detailMode: 'none', onlyEmpty: false});
  const full = Core.fill(target, sources, {targetKeyColumn: 0, writeColumn: 1, detailMode: 'full', onlyEmpty: false});
  assert.equal(none.stats.filled, 0);
  assert.equal(none.stats.uncertain, 2);
  assert.equal(none.rows[1][1], null);
  assert.deepEqual(none.rows[2][1], target.rows[2][1]);
  assert.equal(retained(none), 0);
  sameComputation(none, full);
  assert.equal(snapshot([target, sources]), before);
});

test('pipeline: default healthy dates/fills/duplicate hits yield zero detail records', () => {
  const items = healthyItems();
  const before = snapshot(items);
  const result = Pipeline.run(items, ambiguitySteps());
  assert.equal(result.detailSummary.mode, 'issues');
  assert.equal(result.stats.issueCells, 0);
  assert.equal(result.stats.filledCells, 4);
  assert.equal(result.stages[3].stats.duplicateRows, 4);
  assert.equal(result.stats.stepsCompleted, 3);
  assert.equal(retained(result, true), 0);
  assert.equal(result.detailSummary.totalRecords, 12);
  assert.equal(result.detailSummary.eligibleRecords, 0);
  assertOrigins(result, items, 2);
  assert.equal(snapshot(items), before);
});

test('pipeline: full retains every ordinary change and duplicate hit with source/final-row trace', () => {
  const items = healthyItems();
  const result = Pipeline.run(items, ambiguitySteps(), {detailMode: 'full'});
  assert.equal(retained(result, true), 12);
  const counts = {};
  for (const row of detailRows(result, true)) {
    counts[v(row[1])] = (counts[v(row[1])] || 0) + 1;
    const finalRow = Number(v(row[11]));
    assert.ok(finalRow >= 2 && finalRow <= 5);
    assert.deepEqual([v(row[8]), v(row[9]), v(row[10])], result.rows[finalRow - 1].slice(2, 5).map(v));
  }
  assert.deepEqual(counts, {'1. 日期转换': 4, '2. 两列补齐': 4, '3. 表内查重': 4});
  assertOrigins(result, items, 2);
  assert.deepEqual(result.rows.slice(1).map(row => [v(row[2]), v(row[4])]), [['healthy-a.xlsx', '3'], ['healthy-b.xlsx', '2'], ['healthy-a.xlsx', '4'], ['healthy-b.xlsx', '3']]);
});

test('pipeline: none/full compute identical healthy results including reordered provenance', () => {
  const items = healthyItems();
  const none = Pipeline.run(items, ambiguitySteps(), {detailMode: 'none'});
  const full = Pipeline.run(items, ambiguitySteps(), {detailMode: 'full'});
  sameComputation(none, full);
  assert.equal(retained(none, true), 0);
});

test('pipeline: 1000-sample budget is global across all steps, never reset', () => {
  const result = Pipeline.run(ambiguousItems(650), ambiguitySteps(), {allowPartial: true});
  assert.equal(result.stats.issueCells, 1950);
  assert.equal(retained(result, true), 1000);
  assert.equal(result.detailSummary.totalRecords, 1950);
  assert.equal(result.detailSummary.eligibleRecords, 1950);
  assert.equal(result.detailSummary.omittedEligible, 950);
  const counts = {};
  for (const row of detailRows(result, true)) { assert.equal(v(row[0]), '需核对'); counts[v(row[1])] = (counts[v(row[1])] || 0) + 1; }
  assert.deepEqual(counts, {'1. 日期转换': 650, '2. 两列补齐': 350});
  assert.equal(result.stages[3].stats.riskyKey, 650);
  evidence.push({name: 'global-sample-budget', totalIssues: result.stats.issueCells, retained: 1000, retainedByStage: counts, finalStageRiskyKeys: 650});
});

for (const mode of ['issues', 'none', 'full']) {
  test('pipeline: ' + mode + ' quarantines all 1205 ambiguities through copy and match', () => {
    const items = ambiguousItems(MANY_ISSUES);
    const before = snapshot(items);
    const options = mode === 'issues' ? {allowPartial: true} : {allowPartial: true, detailMode: mode};
    const result = Pipeline.run(items, ambiguitySteps(), options);
    assertQuarantine(result, MANY_ISSUES, mode);
    assertOrigins(result, items, 2);
    assert.equal(snapshot(items), before);
    evidence.push({name: 'quarantine-' + mode, originalProblems: MANY_ISSUES, countedStageIssues: result.stats.issueCells, retained: result.detailSummary.retainedRecords, filled: result.stats.filledCells, riskyComparisonKeys: result.stages[3].stats.riskyKey, problem1001Copied: !Core.isBlank(result.rows[1001][1]), problem1205Matches: v(result.rows[1205][7])});
  });
}

test('pipeline: an oversized explicit issues budget cannot bypass the global maximum', () => {
  let result;
  try { result = Pipeline.run(ambiguousItems(650), ambiguitySteps(), {allowPartial: true, detailMode: 'issues', detailLimit: 2000}); }
  catch (error) { assert.match(error.message, /(?:1000|1,000|样例|明细)/, 'an invalid budget must be rejected explicitly'); return; }
  assert.equal(result.stats.issueCells, 1950);
  assert.ok(retained(result, true) <= SAMPLE_LIMIT, 'pipeline retained ' + result.detailSummary.retainedRecords + ' records with detailLimit=2000; global maximum is 1000');
});

test('pipeline: none/full compute identical problem results beyond the sample cap', () => {
  const items = ambiguousItems(MANY_ISSUES);
  const none = Pipeline.run(items, ambiguitySteps(), {allowPartial: true, detailMode: 'none'});
  const full = Pipeline.run(items, ambiguitySteps(), {allowPartial: true, detailMode: 'full'});
  sameComputation(none, full);
  assert.equal(retained(none, true), 0);
  assert.equal(retained(full, true), 3615);
});

test('pipeline: none strictly blocks 1205 problems and skips every downstream stage', () => {
  const result = Pipeline.run(ambiguousItems(MANY_ISSUES), ambiguitySteps(), {detailMode: 'none'});
  assert.equal(result.canExport, false);
  assert.equal(result.stats.issueCells, MANY_ISSUES);
  assert.equal(result.stats.blockedStep, 1);
  assert.equal(result.stats.stepsCompleted, 0);
  assert.deepEqual(result.stages.map(stage => stage.status), ['completed', 'blocked', 'skipped', 'skipped']);
  assert.equal(retained(result, true), 0);
  assert.equal(result.rows.length, MANY_ISSUES + 1);
  assert.equal(result.rows[1001][1], null);
  assert.equal(result.rows[MANY_ISSUES][1], null);
  assert.match(result.rows[MANY_ISSUES][0].risk, /前序步骤需核对/);
});

test('pipeline: zero explicit sample budget still quarantines and counts every problem', () => {
  const result = Pipeline.run(ambiguousItems(5), ambiguitySteps(), {detailLimit: 0, allowPartial: true});
  assert.equal(result.stats.issueCells, 15);
  assert.equal(result.stats.filledCells, 0);
  assert.equal(result.stages[3].stats.riskyKey, 5);
  assert.equal(retained(result, true), 0);
});

test('pipeline: original formula/error/precision risks survive with zero retained details', () => {
  const riskCells = [n('20240101', {risk: 'original formula risk', formula: '1+2', format: {numFmtId: 0, code: ''}}), {type: 'e', value: '#REF!', risk: 'original error risk'}, n('1234567890123456', {risk: 'original precision risk'})];
  const items = deepFreeze([sheet('risk-a', [[s('Date'), s('Copy')], [riskCells[0], null], [riskCells[1], null]]), sheet('risk-b', [[s('Date'), s('Copy')], [riskCells[2], null]])]);
  const before = snapshot(items);
  const result = Pipeline.run(items, ambiguitySteps(), {detailMode: 'none', allowPartial: true});
  assert.equal(retained(result, true), 0);
  assert.equal(result.stats.issueCells, 9);
  assert.equal(result.stats.filledCells, 0);
  assert.equal(result.stages[3].stats.riskyKey, 3);
  for (let index = 0; index < riskCells.length; index += 1) assert.deepEqual(result.rows[index + 1][0], riskCells[index]);
  assert.equal(snapshot(items), before);
  assertOrigins(result, items, 2);
});

test('pipeline async: none matches synchronous quarantine and strict blocking', async () => {
  const items = ambiguousItems(5);
  for (const allowPartial of [false, true]) {
    const options = {detailMode: 'none', allowPartial};
    const sync = Pipeline.run(items, ambiguitySteps(), options);
    const asyncResult = await Pipeline.runAsync(items, ambiguitySteps(), options);
    assert.deepEqual(asyncResult, sync);
  }
});

function wideItems() {
  const header = Array.from({length: 256}, (_, index) => s('C' + (index + 1)));
  const rowA = new Array(256); rowA[0] = s('20240102'); rowA[255] = s('far-right-a');
  const rowB = new Array(256); rowB[0] = s('20240102'); rowB[255] = s('far-right-b');
  return deepFreeze([sheet('wide-a', [header, rowA]), sheet('wide-b', [header.slice(), rowB])]);
}

test('wide results: merge/compare/fill retain columns beyond business column 256', () => {
  const items = wideItems();
  const before = snapshot(items);
  const merged = Core.merge(items);
  assert.equal(merged.rows[0].length, 259);
  assert.equal(merged.rows[2].length, 259);
  assert.equal(v(merged.rows[2][255]), 'far-right-b');
  assertOrigins(merged, items, 256);
  const compared = Core.compare(items[0], items[1], {referenceColumn: 0, targetColumn: 0, detailMode: 'none'});
  assert.equal(compared.rows[0].length, 260);
  assert.equal(compared.rows[1].length, 260);
  assert.equal(v(compared.rows[1][255]), 'far-right-b');
  assert.equal(v(compared.rows[1][258]), '1');
  const filled = Core.fill(items[0], [Object.assign({}, items[1], {keyColumn: 0, valueColumn: 255})], {targetKeyColumn: 0, writeColumn: 1, detailMode: 'none'});
  assert.equal(filled.rows[1].length, 259);
  assert.equal(v(filled.rows[1][1]), 'far-right-b');
  assert.equal(v(filled.rows[1][255]), 'far-right-a');
  assert.equal(snapshot(items), before);
});

test('wide pipeline: compare then dates/columns preserves all 263 output columns', () => {
  const items = wideItems();
  const steps = [{kind: 'compare', options: {column: 0}}, {kind: 'dates', options: Object.assign({}, DATE, {columns: [0]})}, {kind: 'columns', options: {columnA: 0, columnB: 1}}];
  const result = Pipeline.run(items, steps);
  assert.equal(result.stats.stepsCompleted, 3);
  assert.equal(result.stats.issueCells, 0);
  assert.equal(result.rows.length, 3);
  for (const row of result.rows) assert.equal(row.length, 263);
  assert.equal(v(result.rows[1][0]), '2024-01-02');
  assert.equal(v(result.rows[1][1]), '2024-01-02');
  assert.equal(v(result.rows[1][255]), 'far-right-a');
  assert.equal(v(result.rows[2][255]), 'far-right-b');
  assert.equal(v(result.rows[2][261]), '1');
  assert.equal(v(result.rows[2][262]), '3');
  assert.equal(retained(result, true), 0);
  assertOrigins(result, items, 256);
  evidence.push({name: 'wide-pipeline', businessColumns: 256, outputColumns: 263, outputDataRows: 2, tailPreserved: true});
});

test('large merge: exactly 200000 sparse data rows retain final row and provenance', () => {
  const left = sparseSheet('large-left', 100000, 1, [s('left-tail')]);
  const right = sparseSheet('large-right', 100000, 1, [s('right-tail')]);
  const result = Core.merge([left, right]);
  assert.equal(result.stats.mergedRows, DATA_LIMIT);
  assert.equal(result.rows.length, 200001);
  assert.equal(v(result.rows[100000][0]), 'left-tail');
  assert.equal(v(result.rows[200000][0]), 'right-tail');
  assert.deepEqual(result.rows[200000].slice(1).map(v), ['large-right.xlsx', 'Data', '100001']);
  assert.equal(1 in left.rows, false, 'sparse source rows must not be materialized in place');
});

test('large compare: exactly 200000 target data rows are not truncated', () => {
  const target = sparseSheet('large-compare-target', DATA_LIMIT);
  const ref = sheet('large-compare-reference', [[s('Key')], [s('tail')]]);
  const result = Core.compare(ref, target, {referenceColumn: 0, targetColumn: 0, detailMode: 'none', groupDuplicatesFirst: false});
  assert.equal(result.stats.targetRows, DATA_LIMIT);
  assert.equal(result.rows.length, 200001);
  assert.equal(result.stats.emptyKey, DATA_LIMIT - 1);
  assert.equal(result.stats.matched, 1);
  assert.equal(v(result.rows[200000][0]), 'tail');
  assert.equal(v(result.rows[200000][3]), '1');
  assert.equal(v(result.rows[200000][4]), '200001');
  assert.equal(retained(result), 0);
});

test('large compare: exactly 200000 reference data rows keep final lookup row', () => {
  const ref = sparseSheet('large-compare-reference', DATA_LIMIT);
  const target = sheet('small-compare-target', [[s('Key')], [s('tail')]]);
  const result = Core.compare(ref, target, {referenceColumn: 0, targetColumn: 0, detailMode: 'none'});
  assert.equal(result.stats.matched, 1);
  assert.equal(v(result.rows[1][2]), '200001');
});

test('large fill: exactly 200000 target data rows retain final filled row', () => {
  const target = sparseSheet('large-fill-target', DATA_LIMIT, 2, [s('tail'), null]);
  const sources = [source('small-fill-source', [[s('Key'), s('Value')], [s('tail'), s('last-value')]])];
  const result = Core.fill(target, sources, {targetKeyColumn: 0, writeColumn: 1, detailMode: 'none'});
  assert.equal(result.stats.targetRows, DATA_LIMIT);
  assert.equal(result.rows.length, 200001);
  assert.equal(result.stats.filled, 1);
  assert.equal(v(result.rows[200000][1]), 'last-value');
  assert.equal(target.rows[200000][1], null);
  assert.equal(retained(result), 0);
});

test('large fill: exactly 200000 source data rows keep final candidate', () => {
  const candidate = Object.assign(sparseSheet('large-fill-source', DATA_LIMIT, 2, [s('tail'), s('last-value')]), {keyColumn: 0, valueColumn: 1});
  const target = sheet('small-fill-target', [[s('Key'), s('Value')], [s('tail'), null]]);
  const result = Core.fill(target, [candidate], {targetKeyColumn: 0, writeColumn: 1, detailMode: 'none'});
  assert.equal(result.stats.sourceRows, DATA_LIMIT);
  assert.equal(result.stats.filled, 1);
  assert.equal(v(result.rows[1][1]), 'last-value');
  assert.match(v(result.rows[1][4]), /200001/);
});

for (const mode of ['dates', 'columns']) {
  test('large data-tools ' + mode + ': exactly 200000 sparse data rows survive', () => {
    const item = sparseSheet('large-data-' + mode, DATA_LIMIT, mode === 'dates' ? 1 : 2, mode === 'dates' ? [s('20240102')] : [s('tail'), null]);
    const options = mode === 'dates' ? dateOptions({detailMode: 'none'}) : columnOptions({detailMode: 'none'});
    const result = DataTools.run(item, options);
    assert.equal(result.stats.dataRows, DATA_LIMIT);
    assert.equal(result.stats.outputRows, DATA_LIMIT);
    assert.equal(result.rows.length, 200001);
    assert.equal(result.stats.issueCells, 0);
    assert.equal(result.canExport, true);
    assert.equal(retained(result, true), 0);
    assert.equal(v(result.rows[200000][mode === 'dates' ? 0 : 1]), mode === 'dates' ? '2024-01-02' : 'tail');
    assert.equal(1 in item.rows, false);
  });
}

test('large pipeline: 100005 rows pass through merge/date/compare without truncation', () => {
  const first = sparseSheet('large-pipeline-a', 100004, 1, [s('20240102')]);
  const second = sparseSheet('large-pipeline-b', 1, 1, [s('20240103')]);
  const steps = [{kind: 'dates', options: Object.assign({}, DATE, {columns: [0]})}, {kind: 'compare', options: {column: 0, groupDuplicatesFirst: false}}];
  const result = Pipeline.run([first, second], steps, {detailMode: 'none'});
  assert.equal(result.stats.outputRows, 100005);
  assert.equal(result.rows.length, 100006);
  assert.equal(result.stats.stepsCompleted, 2);
  assert.equal(result.stages[2].stats.targetRows, 100005);
  assert.equal(v(result.rows[100004][0]), '2024-01-02');
  assert.equal(v(result.rows[100005][0]), '2024-01-03');
  assert.deepEqual(result.rows[100005].slice(1, 4).map(v), ['large-pipeline-b.xlsx', 'Data', '2']);
  assert.equal(retained(result, true), 0);
  evidence.push({name: 'large-pipeline', dataRows: 100005, physicalOutputRows: 100006, lastDate: v(result.rows[100005][0]), finalSourceRow: v(result.rows[100005][3])});
});

test('limit merge: rejects a source with 200001 data rows explicitly', () => {
  explicitLimitError(() => Core.merge([sparseSheet('over-merge', 200001), sparseSheet('empty-merge', 0)]));
});

test('limit merge: rejects aggregate 200001 data rows across valid individual sources', () => {
  explicitLimitError(() => Core.merge([sparseSheet('merge-over-a', 100001), sparseSheet('merge-over-b', 100000)]));
});

for (const role of ['reference', 'target']) {
  test('limit compare: rejects 200001 data rows in ' + role, () => {
    const large = sparseSheet('over-compare', 200001);
    const small = sparseSheet('small-compare', 1);
    explicitLimitError(() => Core.compare(role === 'reference' ? large : small, role === 'target' ? large : small, {referenceColumn: 0, targetColumn: 0}));
  });
}

test('limit fill: rejects target with 200001 data rows explicitly', () => {
  explicitLimitError(() => Core.fill(sparseSheet('over-fill-target', 200001, 2), [source('tiny-source', [[s('Key'), s('Value')]])], {targetKeyColumn: 0, writeColumn: 1}));
});

test('limit fill: rejects a source with 200001 data rows explicitly', () => {
  const large = Object.assign(sparseSheet('over-fill-source', 200001, 2), {keyColumn: 0, valueColumn: 1});
  explicitLimitError(() => Core.fill(sparseSheet('tiny-target', 0, 2), [large], {targetKeyColumn: 0, writeColumn: 1}));
});

test('limit fill: rejects 200001 combined source data rows explicitly', () => {
  const sources = [sparseSheet('fill-over-a', 100001, 2), sparseSheet('fill-over-b', 100000, 2)].map(item => Object.assign(item, {keyColumn: 0, valueColumn: 1}));
  explicitLimitError(() => Core.fill(sparseSheet('tiny-target', 0, 2), sources, {targetKeyColumn: 0, writeColumn: 1}));
});

for (const mode of ['dates', 'columns']) {
  test('limit data-tools ' + mode + ': rejects 200001 data rows explicitly', () => {
    explicitLimitError(() => DataTools.run(sparseSheet('over-data-' + mode, 200001, 2), mode === 'dates' ? dateOptions() : columnOptions()));
  });
}

test('limit pipeline: rejects merge output beyond 200000 rows before downstream work', () => {
  explicitLimitError(() => Pipeline.run([sparseSheet('over-pipeline', 200001), sparseSheet('empty-pipeline', 0)], [{kind: 'dates', options: Object.assign({}, DATE, {columns: [0]})}], {detailMode: 'none'}));
});

async function main() {
  console.log('v0.4.1 core regression: synthetic data only; no browser/network/business files');
  console.log('RUNTIME ' + JSON.stringify({node: process.version, executable: process.execPath, script: __filename, gcAvailable: typeof global.gc === 'function'}));
  console.log('SOURCE_SHA256 ' + JSON.stringify(sourceHashes));
  const started = process.hrtime.bigint();
  let passed = 0;
  const failures = [];
  for (const item of cases) {
    if (typeof global.gc === 'function') global.gc();
    const start = process.hrtime.bigint();
    try {
      await item.body();
      passed += 1;
      console.log('PASS ' + item.name + ' (' + (Number(process.hrtime.bigint() - start) / 1e6).toFixed(1) + ' ms)');
    } catch (error) {
      const failure = {name: item.name, message: String(error && error.message || error), actual: error && error.actual, expected: error && error.expected, operator: error && error.operator};
      failures.push(failure);
      console.error('FAIL ' + item.name);
      console.error(error && error.stack || error);
      if (error && ('actual' in error || 'expected' in error)) console.error('ASSERTION ' + util.inspect({actual: error.actual, expected: error.expected, operator: error.operator}, {depth: 4, maxArrayLength: 12, breakLength: 120}));
    }
  }
  const finalHashes = fingerprints();
  const sourceChanged = moduleNames.some(name => finalHashes[name] !== sourceHashes[name]);
  if (sourceChanged) {
    failures.push({name: 'production source stable during execution', message: 'Source files changed during this run; rerun before relying on results.'});
    console.error('FAIL production source stable during execution');
    console.error('FINAL_SOURCE_SHA256 ' + JSON.stringify(finalHashes));
  }
  console.log('EVIDENCE ' + JSON.stringify(evidence));
  const summary = {total: cases.length + Number(sourceChanged), passed, failed: failures.length, durationMs: Math.round(Number(process.hrtime.bigint() - started) / 1e6), sourceChanged, failures: failures.map(({name, message, actual, expected, operator}) => ({name, message, actual, expected, operator}))};
  console.log('SUMMARY ' + JSON.stringify(summary));
  process.exitCode = failures.length ? 1 : 0;
}

main().catch(error => { console.error('HARNESS_ERROR ' + (error && error.stack || error)); process.exitCode = 1; });

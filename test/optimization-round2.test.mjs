import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

// 第二轮优化回归（2026-12）：
//   Word: 段落回读携带容器上下文（insideTable/tableIndex/...）；
//         format_paragraphs 默认拒绝表格内段落 + expectedTexts 防序号漂移；
//         apply_document_preset 默认跳过表格内段落；word.save_document 可用。
//   Excel: 纯格式块不再触发 TARGET_RANGE_NOT_EMPTY；values 里 "=" 开头的串按公式断言；
//          borderStyle 的 weight 值（Thin 等）写入 border.weight 而不是 border.style。
//   WPS:  write_blocks 校验对 leading "=" values 按公式文本比对，不再误报 WRITE_NOT_APPLIED。

const here = path.dirname(fileURLToPath(import.meta.url));
const TASKPANE_PATH = path.resolve(here, '../assets/office-addin/taskpane.js');
const MAIN_PATH = path.resolve(here, '../assets/wps-addin/main.js');
const OFFICE_SCHEMAS_PATH = path.resolve(here, '../assets/shared/officeToolSchemas.js');
const TASKPANE_SOURCE = fs.readFileSync(TASKPANE_PATH, 'utf8');
const MAIN_SOURCE = fs.readFileSync(MAIN_PATH, 'utf8');
const OFFICE_SCHEMAS_SOURCE = fs.readFileSync(OFFICE_SCHEMAS_PATH, 'utf8');

// ── taskpane.js 宿主 mock ──────────────────────────────────────────────────
function makeTaskpaneSandbox(wordContext = null) {
  const sandbox = {
    document: { getElementById: () => null, addEventListener: () => undefined },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    location: { origin: 'https://localhost:40261' },
    Office: {
      onReady: () => undefined,
      HostType: { Excel: 'Excel', Word: 'Word' },
      addin: { showAsTaskpane: () => undefined },
      context: { document: { settings: null } },
      StartupBehavior: { load: () => undefined },
      AsyncResultStatus: { Succeeded: 'Succeeded' },
    },
    Word: {
      InsertLocation: { replace: 'Replace', before: 'Before', after: 'After', end: 'End', start: 'Start' },
    },
    Excel: {
      BorderIndex: { edgeTop: 'EdgeTop', edgeBottom: 'EdgeBottom', edgeLeft: 'EdgeLeft', edgeRight: 'EdgeRight', insideHorizontal: 'InsideHorizontal', insideVertical: 'InsideVertical' },
    },
    fetch: async () => { throw new Error('network disabled in test'); },
    console: { error() {}, warn() {}, log() {} },
    setTimeout, clearTimeout, setInterval, clearInterval,
    crypto: { randomUUID: () => 'uuid' },
  };
  if (wordContext) {
    sandbox.Word.run = async (fn) => fn(wordContext);
    sandbox.__ctx = wordContext;
  }
  const context = vm.createContext(sandbox);
  vm.runInContext(TASKPANE_SOURCE, context, { filename: 'taskpane.js' });
  return { sandbox, context };
}

// ── Word 宿主 mock：parentTable / 表格集合 / document.save ─────────────────
function makeWordHost(specs, options = {}) {
  const sharedTable = { isNullObject: null, rowCount: 3, columnCount: 4, load() {} };
  const loaded = [];
  const items = specs.map((spec) => {
    const item = { text: spec.text };
    if (spec.inTable) item.parentTable = sharedTable;
    item.load = (props) => { loaded.push({ kind: 'paragraph', props }); };
    item.getRange = () => ({ font: { load: (props) => { loaded.push({ kind: 'font', props }); } } });
    return item;
  });
  const paragraphs = { items, load: (props) => { loaded.push({ kind: 'collection', props }); } };
  const tables = { items: options.tablesItems === undefined ? [sharedTable] : options.tablesItems, load: (props) => { loaded.push({ kind: 'tables', props }); } };
  const savedCalls = [];
  const document = {
    body: { paragraphs, tables },
  };
  if (options.save !== undefined) document.save = () => { savedCalls.push(1); };
  const context = {
    document,
    async sync() {
      loaded.splice(0);
      sharedTable.isNullObject = false;
    },
  };
  return { context, items, sharedTable, savedCalls };
}

// ── Word 容器上下文 ─────────────────────────────────────────────────────────
test('read_document_structure exposes container context for paragraphs inside a table', async () => {
  const host = makeWordHost([{ text: '标题' }, { text: '正文一段' }, { text: '表内段落', inTable: true }]);
  const { context } = makeTaskpaneSandbox(host.context);
  const result = await vm.runInContext('loadWordParagraphStructures(__ctx, { mode: "structure", includeText: true, includeContainer: true })', context);
  const tableEntry = result.structures.find((s) => s.text === '表内段落');
  const bodyEntry = result.structures.find((s) => s.text === '正文一段');
  assert.ok(tableEntry, 'table paragraph returned');
  assert.equal(tableEntry.insideTable, true);
  assert.equal(tableEntry.container, 'tableCell');
  assert.equal(tableEntry.tableIndex, 0);
  assert.equal(tableEntry.tableRowCount, 3);
  assert.equal(tableEntry.tableColumnCount, 4);
  assert.equal(bodyEntry.insideTable, false);
});

test('format_paragraphs refuses table-cell paragraphs unless allowTableParagraph', async () => {
  const host = makeWordHost([{ text: 'A1 内容', inTable: true }, { text: '正文' }]);
  const { context } = makeTaskpaneSandbox(host.context);

  const refused = await vm.runInContext('wordFormatParagraphs({ indexes: [0], format: { bold: true } })', context);
  assert.equal(refused.paragraphs[0].ok, false);
  assert.equal(refused.paragraphs[0].skipped, true);
  assert.match(refused.paragraphs[0].error, /inside a table cell/);
  assert.match(refused.paragraphs[0].error, /allowTableParagraph/);

  const allowed = await vm.runInContext('wordFormatParagraphs({ indexes: [0], format: { bold: true }, allowTableParagraph: true })', context);
  assert.equal(allowed.paragraphs[0].ok, true);
});

test('format_paragraphs skips writes on expectedTexts mismatch', async () => {
  const host = makeWordHost([{ text: '当前文本' }]);
  const { context } = makeTaskpaneSandbox(host.context);

  const mismatch = await vm.runInContext(
    'wordFormatParagraphs({ indexes: [0], expectedTexts: { "0": "过期文本" }, format: { bold: true } })',
    context,
  );
  assert.equal(mismatch.paragraphs[0].ok, false);
  assert.equal(mismatch.paragraphs[0].skipped, true);
  assert.match(mismatch.paragraphs[0].error, /expectedText mismatch/);
  assert.equal(mismatch.formattedParagraphCount, 0);

  const matched = await vm.runInContext(
    'wordFormatParagraphs({ indexes: [0], expectedTexts: { "0": "当前文本" }, format: { bold: true } })',
    context,
  );
  assert.equal(matched.paragraphs[0].ok, true);
});

test('apply_document_preset skips table-cell paragraphs with a reason', async () => {
  const host = makeWordHost([{ text: '表内正文段落', inTable: true }]);
  const { context } = makeTaskpaneSandbox(host.context);

  const result = await vm.runInContext('wordApplyDocumentPreset({ preset: "news_article" })', context);
  assert.equal(result.paragraphs[0].skipped, true);
  assert.match(result.paragraphs[0].reason, /inside a table cell/);
});

test('word.save_document saves and reports identity; missing save API fails with SAVE_UNSUPPORTED', async () => {
  const host = makeWordHost([{ text: 'x' }], { save: () => {} });
  const { context } = makeTaskpaneSandbox(host.context);
  vm.runInContext('readDocumentIdentity = async () => ({ name: "doc.docx", url: "file:///tmp/doc.docx" });', context);
  const saved = await vm.runInContext('wordSaveDocument()', context);
  assert.equal(saved.saved, true);
  assert.equal(host.savedCalls.length, 1);
  assert.equal(saved.documentKey, 'Word::file:///tmp/doc.docx');

  const hostNoSave = makeWordHost([{ text: 'x' }]);
  const { context: context2 } = makeTaskpaneSandbox(hostNoSave.context);
  await assert.rejects(
    () => vm.runInContext('wordSaveDocument()', context2),
    (error) => error.code === 'SAVE_UNSUPPORTED',
  );
});

test('word.save_document is registered as a tool (schema + dispatch)', () => {
  const schemas = vm.runInContext(
    `${OFFICE_SCHEMAS_SOURCE.replace(/export (const|function)/g, '$1')}; tools`,
    vm.createContext({}),
  );
  assert.ok(Array.isArray(schemas), 'officeToolSchemas exports a tools array');
  const schema = schemas.find((tool) => tool.name === 'word.save_document');
  assert.ok(schema, 'officeToolSchemas lists word.save_document');
  assert.match(TASKPANE_SOURCE, /"word\.save_document":\s*\(input\) => wordSaveDocument\(input\)/);
});

// ── Excel：纯格式块免覆盖确认 ───────────────────────────────────────────────
function makeRangeMock(values) {
  return {
    context: { sync: async () => {} },
    address: 'Sheet1!A1:B1',
    rowCount: 1,
    columnCount: 2,
    values,
    formulas: values,
    text: values,
    numberFormat: [['General', 'General']],
    load() {},
  };
}

test('previewWriteRange: format-only writes never trigger overwrite', async () => {
  const nonEmptyRange = makeRangeMock([['旧值', null]]);
  const sandbox = makeTaskpaneSandbox(null);
  sandbox.sandbox.__range = nonEmptyRange;
  const formatOnly = await vm.runInContext('previewWriteRange(__range, { format: { bold: true } }, null)', sandbox.context);
  assert.equal(formatOnly.writesContent, false);
  assert.equal(formatOnly.willOverwrite, false);

  const contentWrite = await vm.runInContext('previewWriteRange(__range, { values: [["新值", null]] }, null)', sandbox.context);
  assert.equal(contentWrite.writesContent, true);
  assert.equal(contentWrite.willOverwrite, true);
});

test('buildExcelBatchAssertions: leading "=" values assert as formulas', () => {
  const sandbox = makeTaskpaneSandbox(null);
  sandbox.sandbox.__records = [{
    block: { sheetName: 'Sheet1', address: 'A1:B1', values: [['=SUM(B1:B2)', '文本值']] },
    bounds: { startRowIndex: 0, startColumnIndex: 0, rowCount: 1, columnCount: 2 },
    index: 0,
    sheetName: 'Sheet1',
    formulaTargets: [],
  }];
  const assertions = vm.runInContext('buildExcelBatchAssertions(__records)', sandbox.context);
  const formulaAssertions = assertions.filter((a) => a.field === 'formula');
  const valueAssertions = assertions.filter((a) => a.field === 'value');
  assert.equal(formulaAssertions.length, 1);
  assert.equal(formulaAssertions[0].expected, '=SUM(B1:B2)');
  assert.equal(valueAssertions.length, 1);
  assert.equal(valueAssertions[0].expected, '文本值');
});

test('applyExcelFormatToRange routes weight values to border.weight, styles to border.style', () => {
  const sandbox = makeTaskpaneSandbox(null);
  const writes = [];
  const makeBorder = () => ({
    set style(v) { writes.push(['style', v]); },
    set weight(v) { writes.push(['weight', v]); },
    set color(v) { writes.push(['color', v]); },
  });
  sandbox.sandbox.__range = { format: { borders: { getItem: () => makeBorder() } } };
  sandbox.sandbox.__input = { borderStyle: 'Thin', borderColor: 'FF0000' };
  vm.runInContext('applyExcelFormatToRange(__range, null, __input)', sandbox.context);
  const styleWrites = writes.filter(([field]) => field === 'style');
  const weightWrites = writes.filter(([field]) => field === 'weight');
  assert.equal(styleWrites.length, 0);
  assert.equal(weightWrites.length, 6);
  assert.ok(weightWrites.every(([, v]) => v === 'Thin'));

  writes.length = 0;
  sandbox.sandbox.__input = { borderStyle: 'DashDot' };
  vm.runInContext('applyExcelFormatToRange(__range, null, __input)', sandbox.context);
  const styleOnly = writes.filter(([field]) => field === 'style');
  const weightAfter = writes.filter(([field]) => field === 'weight');
  assert.equal(weightAfter.length, 0);
  assert.equal(styleOnly.length, 6);
  assert.ok(styleOnly.every(([, v]) => v === 'DashDot'));
});

// ── Excel：format_range_batch 与共享格式字段 ───────────────────────────────
function makeFormatRangeHost() {
  const borderWrites = [];
  const makeBorder = () => ({
    set style(v) { borderWrites.push(['style', v]); },
    set weight(v) { borderWrites.push(['weight', v]); },
    set color(v) { borderWrites.push(['color', v]); },
  });
  const makeRange = (address) => ({
    address,
    rowCount: 1,
    columnCount: 1,
    format: {
      fill: {}, font: {}, borders: { getItem: () => makeBorder() },
      autofitColumns() {}, autofitRows() {},
    },
    merge() {}, unmerge() {},
    load() {},
  });
  const ranges = {};
  const sheet = {
    name: 'Sheet1',
    getRange: (address) => { ranges[address] = ranges[address] || makeRange(address); return ranges[address]; },
    autoFilter: { apply() {} },
    tables: { add() { return {}; } },
    freezePanes: { freezeAt() {}, unfreeze() {} },
  };
  const context = {
    sync: async () => {},
    workbook: {
      worksheets: {
        getItem: (name) => (name === 'Sheet1' ? sheet : (() => { throw new Error('Sheet not found'); })()),
        getActiveWorksheet: () => sheet,
      },
    },
  };
  return { sheet, ranges, borderWrites, run: async (fn) => fn(context) };
}

function loadTaskpaneWithExcelRun(runImpl) {
  const sandbox = makeTaskpaneSandbox(null);
  sandbox.sandbox.Excel.run = runImpl;
  return sandbox;
}

test('excel.format_range_batch applies items individually and isolates failures', async () => {
  const host = makeFormatRangeHost();
  const sandbox = loadTaskpaneWithExcelRun(host.run);
  const result = await vm.runInContext(
    'excelFormatRangeBatch({ items: ['
    + '{ sheetName: "Sheet1", address: "A1", bold: true },'
    + '{ sheetName: "Missing", address: "B2", bold: true },'
    + '{ address: "" }'
    + '] })',
    sandbox.context,
  );
  assert.equal(result.itemCount, 3);
  assert.equal(result.okCount, 1);
  assert.equal(result.failedCount, 2);
  assert.equal(result.results[0].ok, true);
  assert.equal(result.results[0].address, 'A1');
  assert.ok(result.results[1].error);
  assert.match(result.results[2].error, /address is required/);
});

test('excel.format_range_batch rejects empty batches and oversized batches', async () => {
  const sandbox = loadTaskpaneWithExcelRun(makeFormatRangeHost().run);
  await assert.rejects(
    () => vm.runInContext('excelFormatRangeBatch({ items: [] })', sandbox.context),
    (error) => error.code === 'INVALID_ARGUMENT',
  );
  const big = Array.from({ length: 51 }, (_, i) => ({ address: 'A1' }));
  sandbox.sandbox.__big = big;
  await assert.rejects(
    () => vm.runInContext('excelFormatRangeBatch({ items: __big })', sandbox.context),
    (error) => /at most 50/.test(error.message),
  );
});

test('excel.format_range routes weight borderStyle values to border.weight (shared fields)', async () => {
  const host = makeFormatRangeHost();
  const sandbox = loadTaskpaneWithExcelRun(host.run);
  await vm.runInContext('excelFormatRange({ sheetName: "Sheet1", address: "A1", borderStyle: "Thin", borderColor: "000000" })', sandbox.context);
  const weights = host.borderWrites.filter(([field]) => field === 'weight');
  const styles = host.borderWrites.filter(([field]) => field === 'style');
  assert.equal(weights.length, 6);
  assert.ok(weights.every(([, v]) => v === 'Thin'));
  assert.equal(styles.length, 0);
});

test('excel.format_range_batch is registered as a tool (schema + dispatch + capabilities)', () => {
  const schemas = vm.runInContext(
    `${OFFICE_SCHEMAS_SOURCE.replace(/export (const|function)/g, '$1')}; tools`,
    vm.createContext({}),
  );
  const schema = schemas.find((tool) => tool.name === 'excel.format_range_batch');
  assert.ok(schema, 'officeToolSchemas lists excel.format_range_batch');
  assert.match(TASKPANE_SOURCE, /"excel\.format_range_batch":\s*\(input\) => excelFormatRangeBatch\(input\)/);
  assert.match(TASKPANE_SOURCE, /"excel\.format_range_batch",/);
});

// ── WPS：write_blocks 校验对 leading "=" values 按公式比对 ─────────────────
function loadWpsVerify() {
  const context = vm.createContext({
    location: { origin: 'http://localhost:40260' },
    console: { error() {}, warn() {}, log() {} },
    setTimeout: (fn) => 0,
    clearTimeout: () => {},
    setInterval: (fn) => 0,
    clearInterval: () => {},
    crypto: { randomUUID: () => 'uuid' },
  });
  vm.runInContext(MAIN_SOURCE, context);
  return context;
}

test('wps write_blocks verification: leading "=" values compare as formula text, not Value2', () => {
  const context = loadWpsVerify();
  const range = {
    Row: 1,
    Column: 1,
    Value2: [[3]],
    Formula: [['=SUM(1,2)']],
  };
  const sheet = { Range: () => range };
  context.__sheet = sheet;
  vm.runInContext(
    'wpsConnectorSheet = (input = {}) => __sheet;'
    + 'globalThis.__verify = (block) => { const diffs = []; wpsConnectorEtVerifyBlockWrite({ block, preparedWrite: { sheet: __sheet }, output: { address: block.address } }, diffs); return diffs; };',
    context,
  );
  const noDiff = vm.runInContext('__verify({ sheetName: "Sheet1", address: "A1", values: [["=SUM(1,2)"]] })', context);
  assert.equal(noDiff.length, 0);

  const formulaMismatch = vm.runInContext('__verify({ sheetName: "Sheet1", address: "A1", values: [["=SUM(9,9)"]] })', context);
  assert.equal(formulaMismatch.length, 1);
  assert.equal(formulaMismatch[0].field, 'formulas');
  assert.equal(formulaMismatch[0].expected, '=SUM(9,9)');

  const valueStillChecked = vm.runInContext('__verify({ sheetName: "Sheet1", address: "A1", values: [["普通文本"]] })', context);
  assert.equal(valueStillChecked.length, 1);
  assert.equal(valueStillChecked[0].field, 'values');
});

test('wps write failure keeps WRITE_NOT_APPLIED code and splits applied/verificationOnly', () => {
  const context = loadWpsVerify();
  vm.runInContext(
    'globalThis.__failure = wpsConnectorEtWriteFailure({ address: "A1", requestedAddress: "A1", sheet: { Name: "Sheet1" }, fallbackSheetName: "Sheet1" }, { sheetProtected: false, expectedCount: 1, checkedCount: 1, mismatchCount: 1, diffs: [], truncated: false }, "verify");',
    context,
  );
  const failure = vm.runInContext('__failure', context);
  assert.equal(failure.code, 'WRITE_NOT_APPLIED');
  assert.equal(failure.applied, 'unknown');
  assert.equal(failure.verificationOnly, true);
  assert.match(failure.message, /formula cells are compared as formula text/);
});

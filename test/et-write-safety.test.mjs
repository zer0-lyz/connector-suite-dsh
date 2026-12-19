import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function columnIndex(name) {
  let n = 0;
  for (const ch of String(name).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}
function parseAddress(address) {
  const [start, end = start] = String(address).split(':');
  const parse = (part) => {
    const match = /^([A-Za-z]{1,3})(\d{1,7})$/.exec(part);
    if (!match) throw new Error(`bad address ${address}`);
    return { column: columnIndex(match[1]), row: Number(match[2]) };
  };
  const a = parse(start);
  const b = parse(end);
  return {
    row: Math.min(a.row, b.row),
    column: Math.min(a.column, b.column),
    rowCount: Math.abs(b.row - a.row) + 1,
    columnCount: Math.abs(b.column - a.column) + 1,
  };
}
function toMatrix(value) {
  if (!Array.isArray(value)) return [[value]];
  if (!Array.isArray(value[0])) return [value];
  return value;
}

// 有状态的 WPS 表格 mock：写入可回读；受保护表写入被宿主静默忽略（与真机一致）；
// 错误单元格 Value2 为 null 但 Text 为错误 token（与真机一致）。
function runtime(behavior = {}) {
  const store = new Map();
  const writes = [];
  const key = (row, column) => `${row}:${column}`;
  const cell = (row, column) => store.get(key(row, column)) || {};
  const cellText = (item) => {
    if (item.text !== undefined) return item.text;
    if (item.value === null || item.value === undefined) return '';
    return String(item.value);
  };
  const readMatrix = (shape, kind) => {
    const out = [];
    for (let r = 0; r < shape.rowCount; r += 1) {
      const row = [];
      for (let c = 0; c < shape.columnCount; c += 1) {
        const item = cell(shape.row + r, shape.column + c);
        if (kind === 'formula') row.push(item.formula ?? '');
        else if (kind === 'text') row.push(cellText(item));
        else row.push(item.value ?? null);
      }
      out.push(row);
    }
    return out;
  };
  const commit = (shape, value, prop, field) => {
    toMatrix(value).forEach((row, r) => row.forEach((item, c) => {
      store.set(key(shape.row + r, shape.column + c), { ...cell(shape.row + r, shape.column + c), [field]: item });
    }));
  };
  const sheet = {
    Name: 'Sheet1',
    ProtectContents: behavior.protected === true,
    get UsedRange() {
      let minRow = Infinity; let minCol = Infinity; let maxRow = 0; let maxCol = 0;
      for (const [key, item] of store.entries()) {
        if (item.value === undefined && item.formula === undefined) continue;
        const [row, column] = key.split(':').map(Number);
        minRow = Math.min(minRow, row); minCol = Math.min(minCol, column);
        maxRow = Math.max(maxRow, row); maxCol = Math.max(maxCol, column);
      }
      if (!maxRow) return sheet.Range('A1');
      const colName = (n) => { let name = ''; let value = n; while (value > 0) { const m = (value - 1) % 26; name = String.fromCharCode(65 + m) + name; value = Math.floor((value - 1) / 26); } return name; };
      return sheet.Range(`${colName(minCol)}${minRow}:${colName(maxCol)}${maxRow}`);
    },
    Range(address) {
      const shape = parseAddress(address);
      const single = shape.rowCount * shape.columnCount === 1;
      const range = {
        Address: address,
        Row: shape.row,
        Column: shape.column,
        Rows: { Count: shape.rowCount },
        Columns: { Count: shape.columnCount },
        Font: {},
        Interior: {},
        Borders: {},
      };
      Object.defineProperty(range, 'Value2', {
        enumerable: true,
        get: () => readMatrix(shape, 'value'),
        set(value) {
          writes.push({ address, prop: 'Value2', value });
          if (behavior.protected) return; // 宿主静默忽略
          commit(shape, value, 'Value2', 'value');
        },
      });
      Object.defineProperty(range, 'Formula', {
        enumerable: true,
        get: () => readMatrix(shape, 'formula'),
        set(value) {
          writes.push({ address, prop: 'Formula', value });
          if (behavior.protected) return;
          commit(shape, value, 'Formula', 'formula');
        },
      });
      Object.defineProperty(range, 'NumberFormatLocal', {
        enumerable: true,
        get: () => null,
        set(value) { writes.push({ address, prop: 'NumberFormatLocal', value }); },
      });
      Object.defineProperty(range, 'Text', {
        enumerable: true,
        get: () => (single ? cellText(cell(shape.row, shape.column)) : null),
      });
      return range;
    },
  };
  const worksheets = { Count: 1, Item: (key) => (key === 1 || key === 'Sheet1' ? sheet : null) };
  const app = { Worksheets: worksheets, ActiveSheet: sheet, ActiveWorkbook: { Worksheets: worksheets } };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  const runAsync = async (code) => JSON.parse(await vm.runInContext(`(async () => { try { return JSON.stringify(await ${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  const seed = (cells) => {
    for (const [address, item] of Object.entries(cells)) {
      const shape = parseAddress(address);
      store.set(key(shape.row, shape.column), { ...cell(shape.row, shape.column), ...item });
    }
  };
  const valueOf = (address) => {
    const shape = parseAddress(address);
    return cell(shape.row, shape.column).value;
  };
  return { run, runAsync, seed, valueOf, writes, store };
}

// ── 缺陷 2：覆盖确认 ────────────────────────────────────────────────

test('et.write_range refuses to overwrite non-empty cells without confirmation', () => {
  const r = runtime();
  r.seed({ A1: { value: 'old' } });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: [['new']] })`);
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'TARGET_RANGE_NOT_EMPTY');
  assert.equal(out.details.nonEmptyCellCount, 1);
  assert.equal(r.writes.length, 0, '确认前不得写入');
  assert.equal(r.valueOf('A1'), 'old', '原值必须保留');
});

test('et.write_range treats a formula displaying blank as occupied', () => {
  const r = runtime();
  r.seed({ A1: { value: '', formula: '=IF(TRUE,"","")', text: '' } });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: [['new']] })`);
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'TARGET_RANGE_NOT_EMPTY');
  assert.equal(out.details.nonEmptyCellCount, 1);
  assert.equal(r.writes.length, 0, '空字符串公式也必须受覆盖保护');
  assert.equal(r.store.get('1:1').formula, '=IF(TRUE,"","")', '原公式必须保留');
});

test('et.write_range overwrites when overwriteConfirmed is true', () => {
  const r = runtime();
  r.seed({ A1: { value: 'old' } });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: [['new']], overwriteConfirmed: true })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(r.valueOf('A1'), 'new');
});

test('et.write_range does not require confirmation for empty targets', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', values: [[1, 2], [3, 4]] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.address, 'A1:B2');
  assert.equal(out.rowCount, 2);
  assert.equal(out.columnCount, 2);
});

test('et.write_blocks refuses the whole batch when any block would overwrite unconfirmed', () => {
  const r = runtime();
  r.seed({ B1: { value: 'old' } });
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [
    { address: 'A1', values: [['x']] },
    { address: 'B1', values: [['y']] },
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.preflightFailed, true, JSON.stringify(out));
  assert.equal(r.writes.length, 0, '预检失败必须 0 写');
  assert.equal(out.okCount, 0);
  assert.ok(out.results.every((item) => item.ok === false), '所有块都必须标记失败');
  assert.ok(out.results.some((item) => item.error && item.error.code === 'TARGET_RANGE_NOT_EMPTY'), JSON.stringify(out.results));
  assert.equal(r.valueOf('B1'), 'old');
});

test('et.write_blocks preflights blank-result formulas before writing any block', () => {
  const r = runtime();
  const formula = '=IF(TRUE,"","")';
  r.seed({ B1: { value: '', formula, text: '' } });
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [
    { address: 'A1', values: [['x']] },
    { address: 'B1', values: [['y']] },
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.preflightFailed, true, JSON.stringify(out));
  assert.equal(r.writes.length, 0, '公式占用导致预检失败时整个批次必须 0 写');
  assert.equal(r.store.get('1:1'), undefined, '前置空单元格不得被提前写入');
  assert.equal(r.store.get('1:2').formula, formula, '原空字符串公式必须保留');
});

test('et.write_blocks accepts a block-level overwriteConfirmed', () => {
  const r = runtime();
  r.seed({ B1: { value: 'old' } });
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'B1', values: [['y']], overwriteConfirmed: true }] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.results[0].ok, true, JSON.stringify(out.results[0]));
  assert.equal(r.valueOf('B1'), 'y');
});

// ── 缺陷 1：写后生效校验 ────────────────────────────────────────────

test('et.write_range reports a silent no-op on a protected sheet instead of success', () => {
  const r = runtime({ protected: true });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: [['x']] })`);
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'SHEET_PROTECTED');
  assert.equal(out.details.sheetProtected, true);
  assert.ok(out.details.mismatchCount >= 1, JSON.stringify(out.details));
  assert.equal(r.valueOf('A1'), undefined, '宿主确实没有写入');
});

test('et.write_blocks marks a protected-sheet block failed even without verifyAfterBatch', () => {
  const r = runtime({ protected: true });
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'A1', values: [['x']] }] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.results[0].ok, false, JSON.stringify(out.results[0]));
  assert.equal(out.results[0].error.code, 'SHEET_PROTECTED');
  assert.equal(out.okCount, 0);
});

test('et.write_blocks verified path attributes the mismatch to the block', () => {
  const r = runtime({ protected: true });
  const out = r.run(`wpsConnectorEtWriteBlocks({ verifyAfterBatch: true, blocks: [{ address: 'A1', values: [['x']] }] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.results[0].ok, false, JSON.stringify(out.results[0]));
  assert.equal(out.results[0].error.code, 'SHEET_PROTECTED');
  assert.equal(out.verification.status, 'mismatch');
  assert.equal(out.blocksOk, false);
});

test('et.write_range returns a passed verification for a normal write', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: [['x']] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verified, true);
  assert.equal(out.verification.status, 'passed');
  assert.equal(out.address, 'A1');
});

test('et.write_blocks does not push a verify step when the write is verified', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'A1', values: [['x']] }] })`);
  assert.equal(out.results[0].ok, true, JSON.stringify(out.results[0]));
  assert.deepEqual(out.results[0].steps.map((step) => step.step), ['write']);
});

// ── 缺陷 4：公式错误可见性 ──────────────────────────────────────────

test('et.read_range exposes formula error cells that Value2 hides', async () => {
  const r = runtime();
  r.seed({ A1: { value: null, formula: '=1/0', text: '#DIV/0!' } });
  const out = await r.runAsync(`wpsConnectorEtReadRange({ address: 'A1', includeDisplayText: true, includeFormulas: true })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.formulaErrorCount, 1, JSON.stringify(out));
  assert.equal(out.formulaErrors[0].address, 'A1');
  assert.equal(out.formulaErrors[0].text, '#DIV/0!');
  assert.equal(out.displayText[0][0], '#DIV/0!', 'displayText 必须显示宿主错误文本');
});

test('et.verify_range fails when a formula error cell is present even though Value2 is null', () => {
  const r = runtime();
  r.seed({ A1: { value: null, formula: '=1/0', text: '#DIV/0!' } });
  const out = r.run(`wpsConnectorEtVerifyRange({ address: 'A1' })`);
  assert.equal(out.ok, false, JSON.stringify(out));
  assert.equal(out.formulaErrorCount, 1);
});

test('et.find_cells finds an error cell by its displayed error text', () => {
  const r = runtime();
  r.seed({ A1: { value: null, formula: '=1/0', text: '#DIV/0!' } });
  const out = r.run(`wpsConnectorEtFindCells({ address: 'A1:A1', query: '#DIV/0!' })`);
  assert.equal(out.count, 1, JSON.stringify(out));
  assert.equal(out.results[0].address, 'A1');
});

// ── 缺陷 5：文本预览截断必须显式声明 ────────────────────────────────

test('et.read_range flags a truncated text preview', async () => {
  const r = runtime();
  const out = await r.runAsync(`wpsConnectorEtReadRange({ address: 'A1:G5' })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.textPreview.truncated, true, JSON.stringify(out.textPreview));
  assert.equal(out.textPreview.rowCount, 5);
  assert.equal(out.textPreview.columnCount, 7);
  assert.equal(out.textPreview.previewRowCount, 4);
  assert.equal(out.textPreview.previewColumnCount, 6);
});

// ── 优化 1：公式比较容忍工作表引用引号差异（真实 WPS 回读会省引号）──

test('formula comparison tolerates WPS dropping sheet-name quotes on readback', () => {
  const r = runtime();
  const quoted = r.run(`wpsConnectorEtNormalizeFormulaText("=ROUND('复核报告结论表'!B5/10000,2)")`);
  const unquoted = r.run(`wpsConnectorEtNormalizeFormulaText("=ROUND(复核报告结论表!B5/10000,2)")`);
  assert.equal(quoted, unquoted);
  const diffs = r.run(`wpsConnectorEtCompareFormulaMatrix([["=ROUND('复核报告结论表'!B5/10000,2)"]], [["=ROUND(复核报告结论表!B5/10000,2)"]], 'B5')`);
  assert.equal(Array.isArray(diffs), true, JSON.stringify(diffs));
  assert.deepEqual(Array.from(diffs), [], '只少了工作表引用引号，应判定为同一公式');
});

test('formula comparison still distinguishes real differences and keeps string literals intact', () => {
  const r = runtime();
  // 字面量里的 'a'!b 不是工作表引用，不能被去掉引号。
  const literalWithQuotes = '="\'a\'!b"';
  assert.notEqual(
    r.run(`wpsConnectorEtNormalizeFormulaText(${JSON.stringify(literalWithQuotes)})`),
    r.run(`wpsConnectorEtNormalizeFormulaText('="a!b"')`),
  );
  // 归属工作表不同必须是差异。
  const diffs = r.run(`wpsConnectorEtCompareFormulaMatrix([["='复核报告结论表'!B5"]], [["='复核报告结论表-万元表'!B5"]], 'B5')`);
  assert.equal(diffs.length, 1, JSON.stringify(diffs));
  // 大小写与空白仍不敏感。
  assert.equal(r.run(`wpsConnectorEtNormalizeFormulaText('= SUM ( A1 : A2 )')`), r.run(`wpsConnectorEtNormalizeFormulaText('=sum(a1:a2)')`));
});

// ── 优化 2：批量格式 et.format_range_batch ─────────────────────────────

test('et.format_range_batch applies several ranges in one call and reports applied fields', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtFormatRangeBatch({ items: [
    { address: 'A1:D1', bold: true, fontSize: 14, horizontalAlignment: 'center', fillColor: '#D9E1F2' },
    { address: 'B5:D16', numberFormat: '#,##0.00', border: true },
    { address: 'A2', wrapText: false, fontColor: '#666666' }
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.itemCount, 3);
  assert.equal(out.okCount, 3, JSON.stringify(out));
  assert.equal(out.failedCount, 0);
  assert.equal(out.results[0].applied.includes('bold'), true);
  assert.equal(out.results[0].applied.includes('fillColor'), true);
  assert.equal(out.results[0].applied.includes('horizontalAlignment'), true);
  assert.equal(out.results[1].applied.includes('numberFormat'), true);
  assert.equal(out.results[1].applied.includes('border'), true);
  assert.equal(out.results[2].applied.includes('wrapText'), true);
});

test('et.format_range_batch preflight rejects the whole batch on unknown field (no partial apply)', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtFormatRangeBatch({ items: [
    { address: 'A1', bold: true },
    { address: 'A2', font: { bold: true } }
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.preflightFailed, true, JSON.stringify(out));
  assert.equal(out.okCount, 0);
  assert.equal(out.results[0].skipped, true, '第一项必须被跳过，整批 0 应用');
  assert.equal(out.results[1].error.code, 'INVALID_ARGUMENT');
  assert.equal(out.results[1].error.details.unknownFields[0], 'font');
});

test('et.format_range_batch preflight rejects a missing worksheet before applying any item', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtFormatRangeBatch({ items: [
    { sheetName: 'Sheet1', address: 'A1', bold: true },
    { sheetName: '不存在的表', address: 'A1', bold: true }
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.preflightFailed, true, JSON.stringify(out));
  assert.equal(out.okCount, 0);
  assert.equal(out.results[0].skipped, true);
  assert.equal(out.results[1].error.code, 'SHEET_NOT_FOUND');
});

test('et.format_range_batch rejects invalid alignment in preflight and empty items', () => {
  const r = runtime();
  const bad = r.run(`wpsConnectorEtFormatRangeBatch({ items: [{ address: 'A1', horizontalAlignment: 'middle' }] })`);
  assert.equal(bad.preflightFailed, true, JSON.stringify(bad));
  assert.equal(bad.results[0].error.code, 'INVALID_ARGUMENT');
  const empty = r.run(`wpsConnectorEtFormatRangeBatch({ items: [] })`);
  assert.equal(empty.__error, true, JSON.stringify(empty));
  assert.equal(empty.code, 'INVALID_ARGUMENT');
  const noFormat = r.run(`wpsConnectorEtFormatRangeBatch({ items: [{ address: 'A1' }] })`);
  assert.equal(noFormat.preflightFailed, true, JSON.stringify(noFormat));
  assert.equal(noFormat.results[0].error.code, 'INVALID_ARGUMENT');
});


test('et.read_used_range returns the used bounding range with values and metadata', async () => {
  const r = runtime();
  r.seed({ A1: { value: '标题' }, C2: { value: -12.5 } });
  const out = await r.runAsync(`wpsConnectorEtReadUsedRange({})`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.sheetName, 'Sheet1');
  assert.equal(out.address, 'A1:C2');
  assert.deepEqual(out.values, [['标题', null, null], [null, null, -12.5]]);
  assert.deepEqual(out.usedRange, { address: 'A1:C2', row: 1, column: 1, rowCount: 2, columnCount: 3 });
});

test('et.write_blocks still refuses an unconfirmed overwrite after the preflight optimization', () => {
  const r = runtime();
  r.seed({ A1: { value: 'keep' } });
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [
    { address: 'B1', values: [['x']] },
    { address: 'A1', values: [['y']] },
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.preflightFailed, true, JSON.stringify(out));
  assert.equal(r.writes.length, 0, '整批预检失败时一个单元格都不能写');
  assert.equal(r.valueOf('A1'), 'keep');
  assert.equal(r.valueOf('B1'), undefined);
});

test('et.write_blocks writes and verifies value-only blocks', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [
    { address: 'A1', values: [['中文']] },
    { address: 'B1', values: [[-3]] },
  ], verifyAfterBatch: true })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.okCount, 2, JSON.stringify(out));
  assert.equal(out.failedCount, 0, JSON.stringify(out));
  assert.equal(out.verification.ok, true, JSON.stringify(out));
  assert.equal(r.valueOf('A1'), '中文');
  assert.equal(r.valueOf('B1'), -3);
});

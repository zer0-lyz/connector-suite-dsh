import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function columnIndex(name) {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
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

function runtime() {
  const writes = [];
  // 写入必须可回读：写后校验要读回 Value2/Formula，只写不读的 mock 会把"已写入"误判成"没写进去"。
  const store = new Map();
  const key = (row, column) => `${row}:${column}`;
  const readMatrix = (shape, field) => {
    const out = [];
    for (let r = 0; r < shape.rowCount; r += 1) {
      const row = [];
      for (let c = 0; c < shape.columnCount; c += 1) {
        const item = store.get(key(shape.row + r, shape.column + c)) || {};
        row.push(field === 'formula' ? (item.formula ?? '') : (item.value ?? null));
      }
      out.push(row);
    }
    return out;
  };
  const commit = (shape, value, field) => {
    const matrix = Array.isArray(value) ? (Array.isArray(value[0]) ? value : [value]) : [[value]];
    matrix.forEach((row, r) => row.forEach((item, c) => {
      const cell = store.get(key(shape.row + r, shape.column + c)) || {};
      store.set(key(shape.row + r, shape.column + c), { ...cell, [field]: item });
    }));
  };
  const sheet = {
    Name: 'Sheet1',
    Range(address) {
      const shape = parseAddress(address);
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
        set(value) { writes.push({ address, prop: 'Value2', value }); commit(shape, value, 'value'); },
      });
      Object.defineProperty(range, 'Formula', {
        enumerable: true,
        get: () => readMatrix(shape, 'formula'),
        set(value) { writes.push({ address, prop: 'Formula', value }); commit(shape, value, 'formula'); },
      });
      Object.defineProperty(range, 'NumberFormatLocal', {
        enumerable: true,
        get: () => null,
        set(value) { writes.push({ address, prop: 'NumberFormatLocal', value }); },
      });
      return range;
    },
  };
  const app = { Worksheets: { Count: 1, Item: () => sheet }, ActiveSheet: sheet, ActiveWorkbook: { Worksheets: { Count: 1, Item: () => sheet } } };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { writes, run };
}

const matrix = (rows, columns, fill = 'x') => Array.from({ length: rows }, () => Array.from({ length: columns }, () => fill));

test('et.write_range refuses a matrix larger than the address instead of dropping cells', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1', values: ${JSON.stringify(matrix(13, 8))} })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.equal(out.details.matrixRowCount, 13);
  assert.equal(out.details.matrixColumnCount, 8);
  assert.equal(out.details.rangeRowCount, 1);
  assert.equal(out.details.rangeColumnCount, 1);
  assert.deepEqual(r.writes, [], 'nothing may be written when the matrix does not fit');
});

test('et.write_range refuses an oversized explicit formulas matrix and writes nothing', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify(matrix(4, 2, '=1'))} })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.equal(out.details.field, 'formulas');
  assert.deepEqual(r.writes, []);
});

test('et.write_range validates every matrix before the first write', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', values: ${JSON.stringify(matrix(2, 2))}, formulas: ${JSON.stringify(matrix(3, 2, '=1'))} })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.deepEqual(r.writes, [], 'values must not land before formulas are rejected');
});

test('et.write_range requires numberFormats to match the written range exactly', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', values: ${JSON.stringify(matrix(2, 2))}, numberFormats: ${JSON.stringify(matrix(3, 2, '0.00'))} })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.equal(out.details.field, 'numberFormats');
  assert.deepEqual(r.writes, []);
});

test('et.write_range writes an exact-size matrix and reports the requested address', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', values: ${JSON.stringify(matrix(2, 2))} })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.address, 'A1:B2');
  assert.equal(out.addressResized, false);
  assert.equal(out.rowCount, 2);
  assert.equal(out.columnCount, 2);
  assert.deepEqual(r.writes.map((w) => w.prop), ['Value2']);
});

test('et.write_range shrinks the range for a smaller matrix and says so', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:D4', values: ${JSON.stringify(matrix(2, 2))} })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.address, 'A1:B2');
  assert.equal(out.requestedAddress, 'A1:D4');
  assert.equal(out.addressResized, true);
  assert.equal(r.writes[0].address, 'A1:B2');
});

test('et.write_blocks reports an oversized block as failed and writes nothing', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [
    { address: 'A1', values: ${JSON.stringify(matrix(3, 3))} },
    { address: 'A1:B2', values: ${JSON.stringify(matrix(2, 2))} },
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.blockCount, 2);
  assert.equal(out.okCount, 0);
  assert.equal(out.failedCount, 1);
  assert.equal(out.results.length, 1, 'without continueOnError the run stops at the first failure');
  assert.equal(out.results[0].ok, false);
  assert.equal(out.results[0].error.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.deepEqual(r.writes, []);
});

test('et.write_blocks with continueOnError keeps going and still refuses the bad block', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ continueOnError: true, blocks: [
    { address: 'A1', values: ${JSON.stringify(matrix(3, 3))} },
    { address: 'A1:B2', values: ${JSON.stringify(matrix(2, 2))} },
  ] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.okCount, 1);
  assert.equal(out.failedCount, 1);
  assert.equal(out.results[0].error.code, 'ET_RANGE_SIZE_MISMATCH');
  assert.equal(out.results[1].ok, true);
  assert.deepEqual(r.writes.map((w) => w.address), ['A1:B2']);
});

test('et.format_range rejects an unsupported vertical alignment instead of skipping it', () => {
  const r = runtime();
  const bad = r.run(`wpsConnectorEtFormatRange({ address: 'A1', verticalAlignment: 'middle-left' })`);
  assert.equal(bad.__error, true);
  assert.equal(bad.code, 'INVALID_ARGUMENT');
  assert.equal(bad.details.field, 'verticalAlignment');
  const good = r.run(`wpsConnectorEtFormatRange({ address: 'A1', verticalAlignment: 'top', horizontalAlignment: 'left' })`);
  assert.equal(good.__error, undefined, JSON.stringify(good));
  assert.ok(good.applied.includes('verticalAlignment'));
  assert.ok(good.applied.includes('horizontalAlignment'));
});

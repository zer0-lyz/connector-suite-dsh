import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');
const schemaSource = readFileSync(new URL('../assets/shared/toolSchemas.js', import.meta.url), 'utf8');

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
function toMatrix(value) {
  if (!Array.isArray(value)) return [[value]];
  if (!Array.isArray(value[0])) return [value];
  return value;
}

// behavior:
//   matrixSetThrows   - a multi-cell Formula assignment throws (platform without 2-D Formula)
//   commitOnFailure   - 'none' | 'all' | 'first-row' : what the host already committed before throwing
//   formulaReadThrows - reading Formula back throws (cannot tell whether a partial commit happened)
function runtime(behavior = {}) {
  const store = new Map();
  const writes = [];
  const key = (row, column) => `${row}:${column}`;
  const cell = (row, column) => store.get(key(row, column)) || {};
  const readMatrix = (shape, kind) => {
    const out = [];
    for (let r = 0; r < shape.rowCount; r += 1) {
      const row = [];
      for (let c = 0; c < shape.columnCount; c += 1) {
        const item = cell(shape.row + r, shape.column + c);
        row.push(kind === 'formula' ? (item.formula ?? '') : (item.value ?? null));
      }
      out.push(row);
    }
    return out;
  };
  const commit = (shape, value, rowLimit = Infinity) => {
    toMatrix(value).forEach((row, r) => {
      if (r >= rowLimit) return;
      row.forEach((formula, c) => {
        if (typeof formula !== 'string' || !formula.trim()) return;
        store.set(key(shape.row + r, shape.column + c), { ...cell(shape.row + r, shape.column + c), formula });
      });
    });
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
        set(value) {
          writes.push({ address, prop: 'Value2', value });
          toMatrix(value).forEach((row, r) => row.forEach((item, c) => {
            store.set(key(shape.row + r, shape.column + c), { ...cell(shape.row + r, shape.column + c), value: item });
          }));
        },
      });
      Object.defineProperty(range, 'NumberFormatLocal', { enumerable: true, get: () => null, set(value) { writes.push({ address, prop: 'NumberFormatLocal', value }); } });
      Object.defineProperty(range, 'Formula', {
        enumerable: true,
        get() {
          if (behavior.formulaReadThrows) throw new Error('formula read blocked');
          return readMatrix(shape, 'formula');
        },
        set(value) {
          writes.push({ address, prop: 'Formula', value });
          const multi = shape.rowCount * shape.columnCount > 1;
          if (behavior.matrixSetThrows && multi) {
            if (behavior.commitOnFailure === 'all') commit(shape, value);
            else if (behavior.commitOnFailure === 'first-row') commit(shape, value, 1);
            throw new Error('matrix formula assign unsupported');
          }
          commit(shape, value);
        },
      });
      return range;
    },
  };
  const app = { Worksheets: { Count: 1, Item: () => sheet }, ActiveSheet: sheet, ActiveWorkbook: { Worksheets: { Count: 1, Item: () => sheet } } };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  const seed = (cells) => {
    for (const [address, item] of Object.entries(cells)) {
      const shape = parseAddress(address);
      store.set(key(shape.row, shape.column), { ...cell(shape.row, shape.column), ...item });
    }
  };
  const readFormulas = (address) => readMatrix(parseAddress(address), 'formula');
  const formulaWrites = () => writes.filter((item) => item.prop === 'Formula');
  return { run, seed, readFormulas, writes, formulaWrites };
}

function schemaBlock(name) {
  const start = schemaSource.indexOf(`name: "${name}"`);
  assert.ok(start > 0, `schema entry ${name} must exist`);
  const next = schemaSource.indexOf('name: "', start + 10);
  return schemaSource.slice(start, next > 0 ? next : schemaSource.length);
}

test('et.verify_range accepts matching expectedValues and reports zero mismatches', () => {
  const r = runtime();
  r.seed({ A1: { value: 1 }, B1: { value: 2 } });
  const out = r.run(`wpsConnectorEtVerifyRange({ address: 'A1:B1', expectedValues: [[1, 2]] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.ok, true);
  assert.equal(out.checks.values, true);
  assert.equal(out.valueMismatchCount, 0);
  assert.equal(out.formulaMismatchCount, 0);
});

test('et.verify_range fails ok and lists mismatches when expectedValues differ', () => {
  const r = runtime();
  r.seed({ A1: { value: 1 }, B1: { value: 2 } });
  const out = r.run(`wpsConnectorEtVerifyRange({ address: 'A1:B1', expectedValues: [[1, 99]] })`);
  assert.equal(out.ok, false);
  assert.equal(out.checks.values, false);
  assert.equal(out.valueMismatchCount, 1);
  assert.equal(out.valueMismatches.length, 1);
  assert.equal(out.truncated, false);
});

test('et.verify_range compares expectedFormulas and skips blank do-not-touch cells', () => {
  const r = runtime();
  r.seed({ A1: { formula: '=1+1' }, B1: { formula: '=2' } });
  const ok = r.run(`wpsConnectorEtVerifyRange({ address: 'A1:B1', expectedFormulas: [['=1+1', '']] })`);
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.equal(ok.checks.formulas, true);
  assert.equal(ok.formulaMismatchCount, 0);
  const bad = r.run(`wpsConnectorEtVerifyRange({ address: 'A1:B1', expectedFormulas: [['=9', '']] })`);
  assert.equal(bad.ok, false);
  assert.equal(bad.checks.formulas, false);
  assert.equal(bad.formulaMismatchCount, 1);
});

test('et.verify_range still reports formula error cells without any expectation', () => {
  const r = runtime();
  r.seed({ A1: { value: '#REF!' } });
  const out = r.run(`wpsConnectorEtVerifyRange({ address: 'A1' })`);
  assert.equal(out.ok, false);
  assert.equal(out.formulaErrorCount, 1);
  assert.equal(out.checks.formulaErrors, false);
  assert.equal(out.checks.values, undefined, 'no expectation means no value check');
});

test('et.verify_range rejects a non-matrix expectation instead of guessing', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtVerifyRange({ address: 'A1', expectedValues: [1, 2] })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'INVALID_ARGUMENT');
  assert.equal(out.details.field, 'expectedValues');
});

test('formula matrix failure with nothing committed repairs only the pending cells', () => {
  const r = runtime({ matrixSetThrows: true, commitOnFailure: 'none' });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify([['=1', '=2'], ['=3', '=4']])} })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.formulasApplied, true);
  const diag = r.run('wpsConnectorEtFormulaDiagnosticsSnapshot()');
  assert.equal(diag.matrixSupported, false);
  assert.equal(diag.matrixFailures, 1);
  assert.equal(diag.partialCommits, 0);
  assert.equal(diag.repairedCells, 4);
  assert.equal(r.formulaWrites().filter((item) => item.address.includes(':')).length, 1, 'only one failed block attempt');
  assert.equal(r.formulaWrites().length, 5);
  assert.deepEqual(r.readFormulas('A1:B2'), [['=1', '=2'], ['=3', '=4']]);
});

test('formula matrix failure that already committed everything is never replayed', () => {
  const r = runtime({ matrixSetThrows: true, commitOnFailure: 'all' });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify([['=1', '=2'], ['=3', '=4']])} })`);
  assert.equal(out.formulasApplied, true);
  const diag = r.run('wpsConnectorEtFormulaDiagnosticsSnapshot()');
  assert.equal(diag.partialCommits, 1);
  assert.equal(diag.repairedCells, 0);
  assert.equal(r.formulaWrites().length, 1, 'the host already applied the block, so no per-cell replay');
  assert.deepEqual(r.readFormulas('A1:B2'), [['=1', '=2'], ['=3', '=4']]);
});

test('formula matrix failure with a partial commit repairs only the missing rows', () => {
  const r = runtime({ matrixSetThrows: true, commitOnFailure: 'first-row' });
  r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify([['=1', '=2'], ['=3', '=4']])} })`);
  const diag = r.run('wpsConnectorEtFormulaDiagnosticsSnapshot()');
  assert.equal(diag.repairedCells, 2);
  assert.equal(r.formulaWrites().length, 3);
  assert.deepEqual(r.readFormulas('A1:B2'), [['=1', '=2'], ['=3', '=4']]);
});

test('formula matrix failure whose read-back also fails reports not applied and writes nothing extra', () => {
  const r = runtime({ matrixSetThrows: true, formulaReadThrows: true });
  const out = r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify([['=1', '=2'], ['=3', '=4']])}, overwriteConfirmed: true })`);
  assert.equal(out.formulasApplied, false, 'an unverifiable partial commit must not be reported as applied');
  const diag = r.run('wpsConnectorEtFormulaDiagnosticsSnapshot()');
  assert.equal(diag.unverifiedFailures, 1);
  assert.equal(diag.repairedCells, 0);
  assert.equal(r.formulaWrites().length, 1);
});

test('a negative formula capability probe is cached: later writes go straight to per-cell', () => {
  const r = runtime({ matrixSetThrows: true, commitOnFailure: 'none' });
  r.run(`wpsConnectorEtWriteRange({ address: 'A1:B2', formulas: ${JSON.stringify([['=1', '=2'], ['=3', '=4']])} })`);
  const before = r.formulaWrites().length;
  r.run(`wpsConnectorEtWriteRange({ address: 'A3:B4', formulas: ${JSON.stringify([['=5', '=6'], ['=7', '=8']])} })`);
  const diag = r.run('wpsConnectorEtFormulaDiagnosticsSnapshot()');
  assert.equal(diag.matrixFailures, 1, 'the second write must not probe the block assignment again');
  const second = r.formulaWrites().slice(before);
  assert.equal(second.length, 4);
  assert.equal(second.filter((item) => item.address.includes(':')).length, 0);
  assert.deepEqual(r.readFormulas('A3:B4'), [['=5', '=6'], ['=7', '=8']]);
});

test('et.write_blocks keeps the already-applied steps when a later format step fails', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'A1:B1', values: [[1, 2]], format: { verticalAlignment: 'middle-left' } }] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.results[0].ok, false);
  assert.equal(out.results[0].error.code, 'INVALID_ARGUMENT');
  assert.equal(out.results[0].steps.length, 1, 'the successful write step must survive the failure');
  assert.equal(out.results[0].steps[0].step, 'write');
  assert.equal(out.results[0].steps[0].ok, true);
  assert.equal(r.writes.filter((item) => item.prop === 'Value2').length, 1, 'the values really were written');
});

test('read-only and verification parameters are exposed in the tool schemas', () => {
  const readRange = schemaBlock('et.read_range');
  assert.match(readRange, /chunkRows/);
  assert.match(readRange, /maxCellCount/);
  const verifyRange = schemaBlock('et.verify_range');
  assert.match(verifyRange, /expectedValues/);
  assert.match(verifyRange, /expectedFormulas/);
  const findCells = schemaBlock('et.find_cells');
  assert.match(findCells, /address: \{ type: "string"/);
  const writeBlocks = schemaBlock('et.write_blocks');
  assert.match(writeBlocks, /treatLeadingEqualsAsFormula/, 'a block must be able to turn off leading-equals formulas');
});

test('et.write_blocks honours treatLeadingEqualsAsFormula=false for one block', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'A1', values: [['=1+1']], treatLeadingEqualsAsFormula: false }] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.results[0].ok, true);
  assert.equal(r.formulaWrites().length, 0, 'the string must stay text');
  assert.equal(r.writes.filter((item) => item.prop === 'Value2').length, 1);
});

test('et.write_blocks still converts leading-equals values to formulas by default', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorEtWriteBlocks({ blocks: [{ address: 'A1', values: [['=1+1']] }] })`);
  assert.equal(out.results[0].ok, true, JSON.stringify(out));
  assert.equal(r.formulaWrites().length, 1);
  assert.deepEqual(r.readFormulas('A1'), [['=1+1']]);
});

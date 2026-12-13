import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/office-addin/taskpane.js', import.meta.url), 'utf8');
const excerpt = source.slice(source.indexOf('function matrixSize('), source.indexOf('function excelUiColumnWidthToOfficeJs(')) + '\n' + source.slice(source.indexOf('async function excelWriteBlocks('), source.indexOf('async function wordReadSelection('));
function runtime(initial = {}) {
  const cells = { ...initial };
  const Excel = { async run(fn) {
    let queued = [];
    const context = { async sync() { for (const op of queued) op(); queued = []; } };
    const sheet = { name: 'Sheet1', load() {}, getRange(address) {
      const m = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(address);
      if (!m) throw new Error('bad address');
      const col = m[1].charCodeAt(0), row = +m[2], cols = (m[3]?.charCodeAt(0) ?? col) - col + 1, rows = +(m[4] ?? row) - row + 1;
      const range = { context, address, rowCount: rows, columnCount: cols, load() {}, getCell(r, c) { if (r >= rows || c >= cols) throw new Error('out of bounds'); return sheet.getRange(String.fromCharCode(col + c) + (row + r)); }, format: {} };
      for (const prop of ['values', 'formulas', 'text']) Object.defineProperty(range, prop, { get() { return Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => cells[String.fromCharCode(col+c)+(row+r)] ?? '')); }, set(value) { queued.push(() => { for (let r=0;r<rows;r++) for(let c=0;c<cols;c++) cells[String.fromCharCode(col+c)+(row+r)] = value[r][c]; }); } });
      return range;
    } };
    context.workbook = { worksheets: { getItem: () => sheet, getActiveWorksheet: () => sheet } };
    const out = await fn(context);
    await context.sync(); // Office.run may flush pending commands on successful return
    return out;
  } };
  const ctx = vm.createContext({ Excel, formatOfficeError: e => e.message, applyExcelFormatToRange() { throw new Error('format failed'); }, rememberExcelDataValidation() {} });
  vm.runInContext(excerpt, ctx);
  return { ctx, cells };
}

test('single write preview and write detect occupied formulaRanges outside main range', async () => {
  const { ctx, cells } = runtime({ C1: 'old' });
  const input = { address: 'A1', values: [['new']], formulaRanges: [{ address: 'C1', formulas: [['=1']] }] };
  const preview = await ctx.excelWriteRange({ ...input, previewOnly: true });
  assert.equal(preview.willOverwrite, true);
  assert.equal(preview.formulaRangeNonEmptyCellCount, 1);
  await assert.rejects(ctx.excelWriteRange(input), /overwriteConfirmed/);
  assert.deepEqual(cells, { C1: 'old' });
  await ctx.excelWriteRange({ ...input, overwriteConfirmed: true });
  assert.equal(cells.C1, '=1');
});

test('failed block cannot leak queued changes into later successful block', async () => {
  const { ctx, cells } = runtime();
  const result = await ctx.excelWriteBlocks({ continueOnError: true, blocks: [
    { address: 'A1', values: [['bad']], format: {} },
    { address: 'B1', values: [['good']] },
  ] });
  assert.equal(result.results[0].ok, false);
  assert.equal(result.results[0].written, false);
  assert.equal(result.results[1].ok, true);
  assert.deepEqual(cells, { B1: 'good' });
});

test('batch rejects formulaRanges overwrite and continues without mutation', async () => {
  const { ctx, cells } = runtime({ C1: 'old' });
  const result = await ctx.excelWriteBlocks({ continueOnError: true, blocks: [
    { address: 'A1', values: [['bad']], formulaRanges: [{ address: 'C1', formulas: [['=1']] }] },
    { address: 'B1', values: [['good']] },
  ] });
  assert.equal(result.results[0].error.code, 'TARGET_RANGE_NOT_EMPTY');
  assert.deepEqual(cells, { C1: 'old', B1: 'good' });
});

test('matrix mismatch is detected before write and stop prevents later block', async () => {
  const { ctx, cells } = runtime();
  const result = await ctx.excelWriteBlocks({ blocks: [
    { address: 'A1', values: [['bad']], formulas: [['=1', '=2']] },
    { address: 'B1', values: [['later']] },
  ] });
  assert.equal(result.results.length, 1);
  assert.equal(result.results[0].error.code, 'RANGE_SIZE_MISMATCH');
  assert.deepEqual(cells, {});
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function makeBorder() {
  return { LineStyle: 0, LineWidth: 8, Color: 0, Weight: 8 };
}
function makeBorders() {
  const borders = { Enable: 0, LineStyle: 0, LineWidth: 8, Color: 0, Weight: 8 };
  const items = new Map();
  borders.Item = (index) => {
    if (!items.has(index)) items.set(index, makeBorder());
    return items.get(index);
  };
  return borders;
}
function makeRange() {
  return {
    Start: 0,
    End: 10,
    Font: { Name: 'Calibri', NameFarEast: '宋体', NameAscii: 'Calibri', Size: 10.5, Bold: 0, Italic: 0, Underline: 0, Color: 0, HighlightColor: 0 },
    ParagraphFormat: { Alignment: 0, SpaceBefore: 0, SpaceAfter: 0, LineSpacing: 12, LineSpacingRule: 0, LeftIndent: 0, FirstLineIndent: 0, RightIndent: 0, WordWrap: -1, KeepWithNext: 0, KeepTogether: 0, PageBreakBefore: 0 },
    Shading: { BackgroundPatternColor: 16777215, ForegroundPatternColor: 0, Texture: 0 },
    Borders: makeBorders(),
    Cells: { VerticalAlignment: 0, TopPadding: 0, BottomPadding: 0, LeftPadding: 0, RightPadding: 0 },
  };
}
function makeCell() {
  const range = makeRange();
  return { Range: range, Borders: range.Borders, Width: 120, Height: 20, VerticalAlignment: 0, TopPadding: 0, BottomPadding: 0, LeftPadding: 0, RightPadding: 0 };
}
function makeTable(rowCount = 2, columnCount = 2) {
  const cells = new Map();
  const table = { Rows: { Count: rowCount }, Columns: { Count: columnCount } };
  table.Cell = (row, column) => {
    const key = `${row}:${column}`;
    if (!cells.has(key)) cells.set(key, makeCell());
    return cells.get(key);
  };
  return table;
}

function runtime() {
  const table = makeTable();
  const tables = { Count: 1, Item: () => table };
  const app = { ActiveDocument: { Tables: tables } };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { context, table, run };
}

test('apply_cell_format writes flat keys into the host cell instead of dropping them', () => {
  const r = runtime();
  const cell = r.table.Cell(1, 1);
  const out = r.run(`wpsConnectorWppApplyCellFormat({ tableIndex: 1, row: 1, col: 1, format: {
    fontName: '黑体', fontSize: 14, bold: true, italic: false, fontColor: '#FF0000',
    alignment: 'center', leftIndent: 12,
    shadingColor: '#00FF00', paddingTop: 5,
    border: true, borderStyle: 'single', borderWidth: 1.5, borderColor: '#0000FF',
  } })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.unknownFields, []);
  assert.deepEqual(out.unsupportedFields, []);
  assert.equal(cell.Range.Font.Name, '黑体');
  assert.equal(cell.Range.Font.Size, 14);
  assert.equal(cell.Range.Font.Bold, -1);
  assert.equal(cell.Range.Font.Italic, 0);
  assert.equal(cell.Range.Font.Color, 255);
  assert.equal(cell.Range.ParagraphFormat.Alignment, 1);
  assert.equal(cell.Range.ParagraphFormat.LeftIndent, 12);
  assert.equal(cell.Range.Shading.BackgroundPatternColor, 65280);
  assert.equal(cell.TopPadding, 5);
  assert.equal(cell.Borders.Enable, true);
  assert.equal(cell.Borders.Item(-1).LineStyle, 1);
  assert.equal(cell.Borders.Item(-1).LineWidth, 12);
  assert.equal(cell.Borders.Item(-1).Color, 16711680);
});

test('apply_cell_format coerces boolean-like flat values and reports unknown keys', () => {
  const r = runtime();
  const cell = r.table.Cell(1, 1);
  const out = r.run(`wpsConnectorWppApplyCellFormat({ tableIndex: 1, row: 1, col: 1, format: { bold: 'true', italic: 0, fontName: '宋体', notAFormatKey: 1 } })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(cell.Range.Font.Bold, -1);
  assert.equal(cell.Range.Font.Italic, 0);
  assert.deepEqual(out.unknownFields, ['notAFormatKey']);
  assert.ok(out.unsupportedFields.includes('cells.notAFormatKey'));
});

test('apply_cell_format lets an explicit nested group win over its flat alias', () => {
  const r = runtime();
  const cell = r.table.Cell(2, 2);
  const out = r.run(`wpsConnectorWppApplyCellFormat({ tableIndex: 1, row: 2, col: 2, format: { fontName: 'Arial', font: { name: '楷体' }, shading: { backgroundColor: '#123456' }, shadingColor: '#ABCDEF' } })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(cell.Range.Font.Name, '楷体');
  assert.equal(cell.Range.Shading.BackgroundPatternColor, 0x563412);
});

test('apply_cell_format still rejects an out-of-bounds cell', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorWppApplyCellFormat({ tableIndex: 1, row: 9, col: 1, format: { bold: true } })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'INVALID_ARGUMENT');
});

test('format_table_range applies flat aliases instead of silently dropping them', () => {
  const r = runtime();
  const cell = r.table.Cell(1, 1);
  const out = r.run(`wpsConnectorWppFormatTableRange({ tableIndex: 1, startRow: 1, endRow: 1, startColumn: 1, endColumn: 1, format: {
    bold: true, fontColor: '#FF0000', horizontalAlignment: 'center', shadingColor: '#00FF00',
  } })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.applied, true);
  assert.deepEqual(out.unknownFields, []);
  assert.equal(cell.Range.Font.Bold, -1);
  assert.equal(cell.Range.Font.Color, 255);
  assert.equal(cell.Range.ParagraphFormat.Alignment, 1);
  assert.equal(cell.Range.Shading.BackgroundPatternColor, 65280);
});

test('format_table_range reports unknown flat keys instead of dropping them silently', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorWppFormatTableRange({ tableIndex: 1, startRow: 1, endRow: 1, startColumn: 1, endColumn: 1, format: { bold: true, notAFormatKey: 1 } })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.unknownFields, ['notAFormatKey']);
  assert.ok(out.unsupportedFields.includes('cells.notAFormatKey'));
  assert.equal(r.table.Cell(1, 1).Range.Font.Bold, -1);
});

test('read_table_format_sample expands group names and reports unknown fields', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorWppReadTableFormatSample({ tableIndex: 1, cells: [{ row: 1, col: 1 }], fields: ['font', 'verticalAlignment', 'nope'] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.unknownFields, ['nope']);
  assert.ok(out.resolvedFields.includes('font.size'));
  assert.ok(out.resolvedFields.includes('verticalAlignment'));
  const sample = out.cells[0];
  assert.equal(sample.row, 1);
  assert.equal(sample.column, 1);
  assert.equal(sample.format.font.size, 10.5);
  assert.equal(sample.format.verticalAlignment, 0);
  assert.equal(sample.format.paragraph, undefined);
});

test('read_table_format_sample throws when no requested field is readable', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorWppReadTableFormatSample({ tableIndex: 1, cells: [{ row: 1, col: 1 }], fields: ['nope'] })`);
  assert.equal(out.__error, true);
  assert.equal(out.code, 'INVALID_ARGUMENT');
  assert.deepEqual(out.details.unknownFields, ['nope']);
});

test('read_table_format_range expands group names and reports unknown fields', () => {
  const r = runtime();
  const out = r.run(`wpsConnectorWppReadTableFormatRange({ tableIndex: 1, fields: ['shading', 'padding', 'bogus'] })`);
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.unknownFields, ['bogus']);
  assert.equal(out.count, 4);
  assert.equal(out.cells[0].format.shading.backgroundColor, '#FFFFFF');
  assert.equal(out.cells[0].format.padding.top, 0);
  assert.equal(out.cells[0].format.font, undefined);
});

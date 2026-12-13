import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function makeContext() {
  const context = vm.createContext({ location: { origin: 'http://localhost:40260' }, console, Date, Math, Number, Array, Object, String, Boolean, Error });
  vm.runInContext(source, context);
  return context;
}

function setupTable(context, initialRows = 1) {
  let rows = initialRows;
  const mutations = [];
  const table = {
    get Rows() { return { Count: rows }; },
    get Columns() { return { Count: 1 }; },
    Cell() { return { Range: { Text: '' } }; },
    addRows(count) { rows += count; mutations.push(['insert', count]); },
  };
  context.Application = { ActiveDocument: { Tables: { Count: 1, Item: () => table } } };
  context.wpsConnectorWppInsertTableRows = ({ count }) => table.addRows(count);
  context.wpsConnectorWppDeleteTableRows = () => { throw new Error('unexpected row deletion'); };
  context.wpsConnectorWppWriteTableValues = () => ({ ok: true });
  context.wpsConnectorWppOneBasedTableIndex = () => 1;
  context.wpsConnectorWppTableValueText = String;
  return { table, mutations };
}

test('table row-count mismatch is denied by default and allowed only by explicit opt-in', () => {
  const context = makeContext();
  const { mutations } = setupTable(context, 1);

  assert.throws(
    () => vm.runInContext('wpsConnectorWppReplaceTableValues({ values: [["a"], ["b"]] })', context),
    (error) => error?.code === 'TABLE_ROW_MISMATCH',
  );
  assert.deepEqual(mutations, []);

  const result = vm.runInContext('wpsConnectorWppReplaceTableValues({ values: [["a"], ["b"]], allowStructuralChanges: true })', context);
  assert.deepEqual(mutations, [['insert', 1]]);
  assert.equal(result.ok, true);
});

test('cell range fallback removes only the terminal cell marker and preserves final text character', () => {
  const context = makeContext();
  const cellContents = 'abc\u0007';
  const calls = [];
  const originalRange = { Start: 5, End: 9 }; // "abc" plus WPS end-of-cell marker
  context.Application = {
    ActiveDocument: {
      Range(start, end) {
        calls.push([start, end]);
        return { Start: start, End: end, get Text() { return cellContents.slice(start - 5, end - 5); } };
      },
    },
  };
  context.mockCell = { Range: originalRange };

  const text = vm.runInContext('wpsConnectorWppCellRangeForText(mockCell).Text', context);
  assert.deepEqual(calls, [[5, 8]]);
  assert.equal(text, 'abc');
  assert.equal(text.at(-1), 'c');
});

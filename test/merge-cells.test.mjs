import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
import { ALLOWED } from "../documentTools.js";
import { tools as WPS_TOOL_SCHEMAS } from "../assets/shared/toolSchemas.js";
import { tools as OFFICE_TOOL_SCHEMAS } from "../assets/shared/officeToolSchemas.js";
import { expectedHostForTool, createStore, registerSession } from "../sessionStore.js";
import { saveAgentThread } from "../bindingStore.js";
import { dispatchToAgentSession } from "../toolRunner.js";

const WPS_SOURCE = readFileSync(new URL("../assets/wps-addin/main.js", import.meta.url), "utf8");
const OFFICE_SOURCE = readFileSync(new URL("../assets/office-addin/taskpane.js", import.meta.url), "utf8");

function columnName(number) {
  let value = number;
  let name = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}
function columnNumber(name) {
  let value = 0;
  for (const ch of String(name).toUpperCase()) value = value * 26 + (ch.charCodeAt(0) - 64);
  return value;
}
function parseA1(address) {
  const local = String(address || "").replace(/^.*!/, "").replace(/\$/g, "");
  const [first, second = first] = local.split(":");
  const parse = (part) => {
    const match = /^([A-Za-z]+)(\d+)$/.exec(part);
    if (!match) throw new Error(`invalid A1 address: ${address}`);
    return { row: Number(match[2]), column: columnNumber(match[1]) };
  };
  const a = parse(first);
  const b = parse(second);
  const startRow = Math.min(a.row, b.row);
  const startColumn = Math.min(a.column, b.column);
  const endRow = Math.max(a.row, b.row);
  const endColumn = Math.max(a.column, b.column);
  return {
    address: `${columnName(startColumn)}${startRow}:${columnName(endColumn)}${endRow}`,
    startRow, startColumn, endRow, endColumn,
    rowCount: endRow - startRow + 1,
    columnCount: endColumn - startColumn + 1,
  };
}
function inRect(row, column, rect) {
  return row >= rect.startRow && row <= rect.endRow && column >= rect.startColumn && column <= rect.endColumn;
}
function rectsOverlap(a, b) {
  return a.startRow <= b.endRow && a.endRow >= b.startRow && a.startColumn <= b.endColumn && a.endColumn >= b.startColumn;
}
function rectsEqual(a, b) {
  return a.startRow === b.startRow && a.startColumn === b.startColumn && a.endRow === b.endRow && a.endColumn === b.endColumn;
}
function plain(value) {
  return JSON.parse(JSON.stringify(value));
}
function xmlEscape(text) {
  return String(text ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/* ------------------------------------------------------------------ */
/* WPS 表格 et.*                                                       */
/* ------------------------------------------------------------------ */

function createEtRuntime() {
  const cells = new Map();
  const merges = [];
  const key = (row, column) => `${row}:${column}`;
  const cellData = (row, column) => cells.get(key(row, column)) || {};
  const findMerge = (row, column) => merges.find((region) => inRect(row, column, region)) || null;
  const cellProxy = (row, column) => ({
    Row: row,
    Column: column,
    get Value2() { return cellData(row, column).value ?? null; },
    set Value2(value) { cells.set(key(row, column), { ...cellData(row, column), value }); },
    get Formula() { return cellData(row, column).formula ?? ""; },
    set Formula(value) { cells.set(key(row, column), { ...cellData(row, column), formula: value }); },
    get HorizontalAlignment() { return cellData(row, column).alignment ?? null; },
    set HorizontalAlignment(value) { cells.set(key(row, column), { ...cellData(row, column), alignment: value }); },
    get NumberFormat() { return cellData(row, column).numberFormat ?? null; },
    get WrapText() { return cellData(row, column).wrapText ?? null; },
    get Font() { return { get Name() { return cellData(row, column).fontName ?? null; }, get Size() { return cellData(row, column).fontSize ?? null; }, get Bold() { return cellData(row, column).bold ?? null; }, get Color() { return cellData(row, column).fontColor ?? null; } }; },
    get Interior() { return { get Color() { return cellData(row, column).fillColor ?? null; } }; },
    get MergeArea() {
      const region = findMerge(row, column);
      const area = region || { startRow: row, startColumn: column, endRow: row, endColumn: column, rowCount: 1, columnCount: 1 };
      return {
        Row: area.startRow,
        Column: area.startColumn,
        Rows: { Count: area.endRow - area.startRow + 1 },
        Columns: { Count: area.endColumn - area.startColumn + 1 },
      };
    },
  });
  const makeRange = (rect) => {
    let alignValue = null;
    const range = {
      Address: `${columnName(rect.startColumn)}${rect.startRow}:${columnName(rect.endColumn)}${rect.endRow}`,
      Row: rect.startRow,
      Column: rect.startColumn,
      Rows: { Count: rect.rowCount },
      Columns: { Count: rect.columnCount },
      get HorizontalAlignment() { return alignValue ?? cellData(rect.startRow, rect.startColumn).alignment ?? null; },
      set HorizontalAlignment(value) {
        alignValue = value;
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
            cells.set(key(row, column), { ...cellData(row, column), alignment: value });
          }
        }
      },
      Cells: {
        Item: (rowOffset, columnOffset) => cellProxy(rect.startRow + rowOffset - 1, rect.startColumn + columnOffset - 1),
      },
      get Value2() {
        const rows = [];
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          const items = [];
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) items.push(cellData(row, column).value ?? null);
          rows.push(items);
        }
        return rect.rowCount === 1 && rect.columnCount === 1 ? rows[0][0] : rows;
      },
      get Formula() {
        const rows = [];
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          const items = [];
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) items.push(cellData(row, column).formula ?? "");
          rows.push(items);
        }
        return rect.rowCount === 1 && rect.columnCount === 1 ? rows[0][0] : rows;
      },
      Merge() {
        if (merges.some((region) => rectsOverlap(region, rect))) {
          const error = new Error("merge overlap");
          error.code = "MERGE_OVERLAP";
          throw error;
        }
        merges.push(rect);
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
            if (row === rect.startRow && column === rect.startColumn) continue;
            cells.delete(key(row, column));
          }
        }
      },
      UnMerge() {
        for (let index = merges.length - 1; index >= 0; index -= 1) {
          if (rectsOverlap(merges[index], rect)) merges.splice(index, 1);
        }
      },
      get NumberFormat() { return cellData(rect.startRow, rect.startColumn).numberFormat ?? null; },
      get WrapText() { return cellData(rect.startRow, rect.startColumn).wrapText ?? null; },
      get Font() { return cellProxy(rect.startRow, rect.startColumn).Font; },
      get Interior() { return cellProxy(rect.startRow, rect.startColumn).Interior; },
    };
    return range;
  };
  const sheet = {
    Name: "表1",
    Range(address) { return makeRange(parseA1(address)); },
    get UsedRange() { return makeRange(parseA1("A1:F10")); },
  };
  const worksheets = { Count: 1, Item: (keyValue) => (keyValue === 1 || keyValue === "表1" ? sheet : null) };
  const app = { Worksheets: worksheets, ActiveSheet: sheet, ActiveWorkbook: { Worksheets: worksheets } };
  const context = vm.createContext({
    location: { origin: "http://127.0.0.1:40260" },
    console: { error() {}, warn() {}, log() {} },
    setTimeout, clearTimeout, crypto: { randomUUID: () => "uuid" },
  });
  vm.runInContext(WPS_SOURCE, context, { filename: "main.js" });
  context.Application = app;
  const run = (expression) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${expression}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  const seed = (values) => {
    for (const [address, entry] of Object.entries(values)) {
      const rect = parseA1(address);
      cells.set(key(rect.startRow, rect.startColumn), { ...entry });
    }
  };
  return { cells, merges, run, seed, cellData: (row, column) => cellData(row, column) };
}

test("WPS et: merge_cells preserves top-left, reports dropped content, centers and verifies by MergeArea", () => {
  const runtime = createEtRuntime();
  runtime.seed({ H2: { value: "对应公司名称", formula: "H2" }, H3: { value: "甲" }, H4: { value: "乙" }, A1: { value: "其他", formula: "=1+1" } });
  const result = runtime.run("wpsConnectorEtMergeCells({ sheetName: '表1', address: 'H2:H4', center: true })");
  assert.equal(result.__error, undefined, JSON.stringify(result));
  assert.equal(result.host, "et");
  assert.equal(result.merged, true);
  assert.equal(result.verified, true);
  assert.equal(result.centered, true);
  assert.equal(result.topLeftPreserved, true);
  assert.equal(result.topLeftBefore.value, "对应公司名称");
  assert.equal(result.droppedCount, 2);
  assert.deepEqual(runtime.merges.map((region) => region.address), ["H2:H4"]);
  assert.equal(runtime.cellData(1, 1).value, "其他");
  assert.equal(runtime.cellData(1, 1).formula, "=1+1");
  assert.equal(runtime.cellData(2, 8).alignment, -4108);
  const read = runtime.run("wpsConnectorEtReadMergedCells({ sheetName: '表1', address: 'H2:H4' })");
  assert.equal(read.verified, true);
  assert.equal(read.complete, true);
  assert.equal(read.count, 1);
  assert.equal(read.mergedCells[0].address, "H2:H4");
  assert.equal(read.partial, false);
  const clipped = runtime.run("wpsConnectorEtReadMergedCells({ sheetName: '表1', address: 'H3' })");
  assert.equal(clipped.partial, true);
  assert.equal(clipped.partialCount, 1);
  assert.equal(clipped.partialMergedCells[0].address, "H2:H4");
});

test("WPS et: partial overlap is rejected without modifying merges; already-merged is idempotent", () => {
  const runtime = createEtRuntime();
  runtime.seed({ H2: { value: "A" }, H3: { value: "B" }, H4: { value: "C" } });
  assert.equal(runtime.run("wpsConnectorEtMergeCells({ address: 'H2:H4' })").verified, true);
  const overlap = runtime.run("wpsConnectorEtMergeCells({ address: 'H3:H5' })");
  assert.equal(overlap.__error, true);
  assert.equal(overlap.code, "MERGE_OVERLAP");
  assert.equal(runtime.merges.length, 1);
  const again = runtime.run("wpsConnectorEtMergeCells({ address: 'H2:H4' })");
  assert.equal(again.alreadyMerged, true);
  assert.equal(again.changed, false);
  assert.equal(again.verified, true);
  assert.equal(runtime.run("wpsConnectorEtMergeCells({ address: 'H2' })").code, "INVALID_ARGUMENT");
  assert.equal(runtime.run("wpsConnectorEtMergeCells({ address: 'bad' })").code, "INVALID_ADDRESS");
});

test("WPS et: unmerge_cells verifies native readback and leaves other merged regions alone", () => {
  const runtime = createEtRuntime();
  runtime.seed({ H2: { value: "A" }, H3: { value: "B" }, H4: { value: "C" }, K2: { value: "X" }, K3: { value: "Y" } });
  runtime.run("wpsConnectorEtMergeCells({ address: 'H2:H4' })");
  runtime.run("wpsConnectorEtMergeCells({ address: 'K2:K3' })");
  const partial = runtime.run("wpsConnectorEtUnmergeCells({ address: 'H3' })");
  assert.equal(partial.code, "UNMERGE_PARTIAL_REGION");
  assert.equal(runtime.merges.length, 2);
  const result = runtime.run("wpsConnectorEtUnmergeCells({ address: 'H2:H4' })");
  assert.equal(result.__error, undefined, JSON.stringify(result));
  assert.equal(result.unmerged, true);
  assert.equal(result.changed, true);
  assert.equal(result.verified, true);
  assert.equal(result.unmergedCount, 1);
  assert.deepEqual(result.remainingMergedCells, []);
  assert.deepEqual(runtime.merges.map((region) => region.address), ["K2:K3"]);
  const read = runtime.run("wpsConnectorEtReadMergedCells({ address: 'H2:H4' })");
  assert.equal(read.count, 0);
  assert.equal(read.verified, true);
  assert.equal(runtime.run("wpsConnectorEtReadMergedCells({ address: 'K2:K3' })").count, 1);
});

/* ------------------------------------------------------------------ */
/* WPS 文字 wpp.*                                                      */
/* ------------------------------------------------------------------ */

function buildTableOoxml(state) {
  const rows = [];
  for (let row = 0; row < state.rows; row += 1) {
    const cellsXml = [];
    let column = 0;
    while (column < state.columns) {
      const region = state.merges.find((item) => item.startRow === row && item.startColumn === column);
      const vertical = state.merges.find((item) => item.startColumn === column && item.startRow < row && row <= item.endRow);
      if (region) {
        const span = region.endColumn - region.startColumn + 1;
        const vMerge = region.endRow > region.startRow ? '<w:vMerge w:val="restart"/>' : "";
        const text = xmlEscape(state.values[row][column]);
        cellsXml.push(`<w:tc><w:tcPr><w:gridSpan w:val="${span}"/>${vMerge}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`);
        column += span;
        continue;
      }
      if (vertical) {
        const span = vertical.endColumn - vertical.startColumn + 1;
        cellsXml.push(`<w:tc><w:tcPr><w:gridSpan w:val="${span}"/><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>`);
        column += span;
        continue;
      }
      const text = xmlEscape(state.values[row][column]);
      cellsXml.push(`<w:tc><w:tcPr></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`);
      column += 1;
    }
    rows.push(`<w:tr>${cellsXml.join("")}</w:tr>`);
  }
  return `<w:document><w:body><w:tbl><w:tblPr/>${rows.join("")}</w:tbl></w:body></w:document>`;
}

function createWppRuntime(options = {}) {
  const state = {
    rows: 3,
    columns: 4,
    values: [
      ["项目", "金额", "备注", "X"],
      ["收入", "100", "A", "Y"],
      ["费用", "50", "B", "Z"],
    ],
    merges: [],
  };
  const anchorOf = (row, column) => state.merges.find((region) => inRect(row, column, region)) || null;
  const cellAt = (row, column) => {
    const region = anchorOf(row, column);
    if (region && !(region.startRow === row && region.startColumn === column)) throw new Error("cell is part of a merged region");
    return {
      row,
      column,
      get Range() { return { get Text() { return `${state.values[row - 1][column - 1]}\r\x07`; } }; },
      Merge(other) {
        const next = {
          startRow: row, startColumn: column,
          endRow: other.row, endColumn: other.column,
        };
        if (state.merges.some((region) => rectsOverlap(region, next))) throw new Error("merge overlap");
        const texts = [];
        for (let r = next.startRow; r <= next.endRow; r += 1) {
          for (let c = next.startColumn; c <= next.endColumn; c += 1) {
            if (String(state.values[r - 1][c - 1]).trim() !== "") texts.push(state.values[r - 1][c - 1]);
          }
        }
        state.merges.push(next);
        for (let r = next.startRow; r <= next.endRow; r += 1) {
          for (let c = next.startColumn; c <= next.endColumn; c += 1) {
            if (r === next.startRow && c === next.startColumn) continue;
            state.values[r - 1][c - 1] = "";
          }
        }
        state.values[next.startRow - 1][next.startColumn - 1] = texts.join("\n");
      },
      Split(rowCount, columnCount) {
        const region = state.merges.find((item) => item.startRow === row && item.startColumn === column);
        if (!region || region.endRow - region.startRow + 1 !== rowCount || region.endColumn - region.startColumn + 1 !== columnCount) throw new Error("bad split");
        state.merges.splice(state.merges.indexOf(region), 1);
      },
    };
  };
  const table = {
    get Rows() { return { Count: state.rows }; },
    get Columns() { return { Count: state.columns }; },
    Cell: cellAt,
    get Range() {
      const ooxmlState = {
        ...state,
        merges: state.merges.map((region) => ({
          ...region,
          startRow: region.startRow - 1,
          startColumn: region.startColumn - 1,
          endRow: region.endRow - 1,
          endColumn: region.endColumn - 1,
        })),
      };
      const range = { WordOpenXML: buildTableOoxml(ooxmlState) };
      if (options.noOoxml) {
        delete range.WordOpenXML;
      }
      return range;
    },
  };
  const tables = { Count: 1, Item: () => table };
  const app = { ActiveDocument: { Tables: tables } };
  const context = vm.createContext({ location: { origin: "http://127.0.0.1:40260" }, console: { error() {}, warn() {}, log() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => "uuid" } });
  vm.runInContext(WPS_SOURCE, context, { filename: "main.js" });
  context.Application = app;
  const run = (expression) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${expression}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { state, run };
}

test("WPS wpp: merge preserves text, verifies by WordOpenXML, reports 1-based coordinates and blocks overlap", () => {
  const runtime = createWppRuntime();
  const result = runtime.run("wpsConnectorWppMergeTableCells({ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 })");
  assert.equal(result.__error, undefined, JSON.stringify(result));
  assert.equal(result.host, "wpp");
  assert.equal(result.merged, true);
  assert.equal(result.verified, true);
  assert.equal(result.indexBase, 1);
  assert.equal(result.contentPreserved, true);
  assert.match(result.anchorText, /项目/);
  assert.match(result.anchorText, /收入/);
  assert.equal(result.count, 1);
  const read = runtime.run("wpsConnectorWppReadMergedCells({ tableIndex: 1 })");
  assert.equal(read.verified, true);
  assert.equal(read.complete, true);
  assert.equal(read.readMethod.includes("WordOpenXML"), true);
  assert.deepEqual(plain(read.mergedCells), [{ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2, rowSpan: 2, columnSpan: 2 }]);
  const overlap = runtime.run("wpsConnectorWppMergeTableCells({ startRow: 2, startColumn: 2, endRow: 3, endColumn: 3 })");
  assert.equal(overlap.__error, true);
  assert.equal(overlap.code, "MERGE_OVERLAP");
  assert.equal(runtime.state.values[0][3], "X");
  assert.equal(runtime.state.values[2][0], "费用");
});

test("WPS wpp: unmerge splits full regions and reports per-item verification; fallback without OOXML is unverified", () => {
  const runtime = createWppRuntime();
  runtime.run("wpsConnectorWppMergeTableCells({ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 })");
  runtime.run("wpsConnectorWppMergeTableCells({ startRow: 1, startColumn: 3, endRow: 3, endColumn: 3 })");
  const result = runtime.run("wpsConnectorWppUnmergeTableCells({ tableIndex: 1, mergedCells: [{ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 }] })");
  assert.equal(result.__error, undefined, JSON.stringify(result));
  assert.equal(result.unmerged, true);
  assert.equal(result.verified, true);
  assert.equal(result.unmergedCount, 1);
  assert.equal(result.results[0].verified, true);
  assert.deepEqual(plain(result.remainingMergedCells.map((region) => [region.startRow, region.startColumn, region.endRow, region.endColumn])), [[1, 3, 3, 3]]);
  const partial = runtime.run("wpsConnectorWppUnmergeTableCells({ tableIndex: 1, startRow: 2, startColumn: 3, endRow: 3, endColumn: 3 })");
  assert.equal(partial.__error, true);
  assert.equal(partial.code, "UNMERGE_PARTIAL_REGION");
  const all = runtime.run("wpsConnectorWppUnmergeTableCells({ tableIndex: 1, all: true })");
  assert.equal(all.verified, true);
  assert.equal(all.remainingMergedCount, 0);
  const fallback = createWppRuntime({ noOoxml: true });
  fallback.run("wpsConnectorWppMergeTableCells({ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 })");
  const read = fallback.run("wpsConnectorWppReadMergedCells({ tableIndex: 1 })");
  assert.equal(read.verified, false);
  assert.equal(read.complete, false);
  assert.equal(read.readMethod, "cell-probing");
});

/* ------------------------------------------------------------------ */
/* Office: Excel + Word                                                */
/* ------------------------------------------------------------------ */

function createOfficeSandbox() {
  const sandbox = {
    document: { getElementById: () => null, addEventListener: () => undefined },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    location: { origin: "https://localhost:40261" },
    Office: {
      onReady: () => undefined,
      HostType: { Excel: "Excel", Word: "Word" },
      addin: { showAsTaskpane: () => undefined },
      context: { document: { settings: null } },
      StartupBehavior: { load: () => undefined },
      AsyncResultStatus: { Succeeded: "Succeeded" },
    },
    Excel: {},
    Word: {},
    fetch: async () => { throw new Error("network disabled in test"); },
    console: { error() {}, warn() {}, log() {} },
    setTimeout, clearTimeout, setInterval, clearInterval,
    crypto: { randomUUID: () => "uuid" },
  };
  const context = vm.createContext(sandbox);
  vm.runInContext(OFFICE_SOURCE, context, { filename: "taskpane.js" });
  return { sandbox, context };
}

function createExcelMock() {
  const state = { sheetName: "Sheet1", cells: new Map(), merges: [] };
  const key = (row, column) => `${row}:${column}`;
  const valueAt = (row, column) => state.cells.get(key(row, column)) ?? "";
  const rangeFor = (rect) => {
    const range = {
      address: `${state.sheetName}!${rect.address}`,
      rowCount: rect.rowCount,
      columnCount: rect.columnCount,
      load() {},
      get values() {
        const rows = [];
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          const items = [];
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) items.push(valueAt(row, column));
          rows.push(items);
        }
        return rows;
      },
      getMergedAreasOrNullObject() {
        const areas = state.merges.filter((region) => rectsOverlap(region, rect));
        // 真实宿主行为（OfficeDev/office-js #1590/#3611）：RangeAreas 顶层 address
        // 只报每个合并区域的左上角单元格；完整矩形要从 areas 集合逐项取。
        const anchorAddress = (region) =>
          `${columnName(region.startColumn)}${region.startRow}`;
        return {
          isNullObject: areas.length === 0,
          address: areas.map((region) => `${state.sheetName}!${anchorAddress(region)}`).join(","),
          areaCount: areas.length,
          load() {},
          areas: {
            load() {},
            items: areas.map((region) => ({ address: `${state.sheetName}!${region.address}` })),
          },
        };
      },
      merge() {
        if (state.merges.some((region) => rectsOverlap(region, rect))) {
          const error = new Error("overlap");
          error.code = "MERGE_OVERLAP";
          throw error;
        }
        state.merges.push(rect);
        for (let row = rect.startRow; row <= rect.endRow; row += 1) {
          for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
            if (row === rect.startRow && column === rect.startColumn) continue;
            state.cells.delete(key(row, column));
          }
        }
      },
      unmerge() {
        for (let index = state.merges.length - 1; index >= 0; index -= 1) {
          if (rectsOverlap(state.merges[index], rect)) state.merges.splice(index, 1);
        }
      },
      format: {
        horizontalAlignment: null,
        fill: {},
        font: {},
        borders: { getItem() { return {}; } },
        load() {},
        autofitColumns() {},
        autofitRows() {},
      },
    };
    return range;
  };
  const sheet = {
    name: state.sheetName,
    getRange(address) { return rangeFor(parseA1(address)); },
    getUsedRange() { return rangeFor(parseA1("A1:F10")); },
  };
  const workbook = {
    worksheets: {
      getActiveWorksheet: () => sheet,
      getItem: (name) => { if (name !== state.sheetName) throw new Error("sheet not found"); return sheet; },
    },
  };
  const Excel = {
    run: async (callback) => callback({ workbook, sync: async () => undefined }),
  };
  return { state, Excel };
}

function createWordMock() {
  const state = {
    rows: 3,
    columns: 3,
    values: [
      ["项目", "金额", "备注"],
      ["收入", "100", "A"],
      ["费用", "50", "B"],
    ],
    merges: [],
  };
  const anchorOf = (row, column) => state.merges.find((region) => inRect(row, column, region)) || null;
  const cellAt = (row, column) => {
    const region = anchorOf(row, column);
    if (region && !(region.startRow === row && region.startColumn === column)) throw new Error("merged cell not addressable");
    return {
      row,
      column,
      getRange() {
        let text = state.values[row]?.[column] ?? "";
        return { load() {}, get text() { return text; } };
      },
      merge(other) {
        const next = { startRow: row, startColumn: column, endRow: other.row, endColumn: other.column, rowSpan: other.row - row + 1, columnSpan: other.column - column + 1 };
        if (state.merges.some((region) => rectsOverlap(region, next))) throw new Error("overlap");
        const texts = [];
        for (let r = next.startRow; r <= next.endRow; r += 1) {
          for (let c = next.startColumn; c <= next.endColumn; c += 1) {
            if (String(state.values[r][c] ?? "").trim() !== "") texts.push(state.values[r][c]);
          }
        }
        state.merges.push(next);
        for (let r = next.startRow; r <= next.endRow; r += 1) {
          for (let c = next.startColumn; c <= next.endColumn; c += 1) {
            if (r === next.startRow && c === next.startColumn) continue;
            state.values[r][c] = "";
          }
        }
        state.values[next.startRow][next.startColumn] = texts.join("\n");
      },
      split(rowCount, columnCount) {
        const region = state.merges.find((item) => item.startRow === row && item.startColumn === column);
        if (!region || region.rowSpan !== rowCount || region.columnSpan !== columnCount) throw new Error("bad split");
        state.merges.splice(state.merges.indexOf(region), 1);
      },
    };
  };
  const table = {
    get rowCount() { return state.rows; },
    get columnCount() { return state.columns; },
    get values() { return state.values.map((row) => row.slice()); },
    load() {},
    getCell: cellAt,
    getRange() {
      let xml = buildTableOoxml(state);
      return { getOoxml() { return { value: xml }; } };
    },
  };
  const tables = { items: [table], load() {} };
  const Word = {
    run: async (callback) => callback({ document: { body: { tables } }, sync: async () => undefined }),
  };
  return { state, Word };
}

test("Excel: merge/read/unmerge verifies merged areas, blocks overlap and protects multi-value data loss", async () => {
  const { sandbox, context } = createOfficeSandbox();
  const mock = createExcelMock();
  sandbox.Excel = mock.Excel;
  mock.state.cells.set("1:1", "A");
  mock.state.cells.set("3:3", "其他");
  vm.runInContext("globalThis.__api = { excelMergeCells, excelReadMergedCells, excelUnmergeCells, excelFormatRange };", context);
  const api = sandbox.__api;
  const merged = await api.excelMergeCells({ sheetName: "Sheet1", address: "A1:B2", allowDataLoss: true });
  assert.equal(merged.verified, true);
  assert.equal(merged.merged, true);
  assert.equal(merged.address, "A1:B2");
  assert.equal(mock.state.cells.get("1:1"), "A");
  assert.equal(mock.state.cells.get("3:3"), "其他");
  const read = await api.excelReadMergedCells({ sheetName: "Sheet1", address: "A1:B2" });
  assert.equal(read.verified, true);
  assert.equal(read.count, 1);
  assert.equal(read.mergedCells[0].address, "A1:B2");
  assert.equal(read.partial, false);
  const clipped = await api.excelReadMergedCells({ sheetName: "Sheet1", address: "A1" });
  assert.equal(clipped.partial, true);
  assert.equal(clipped.partialCount, 1);
  assert.equal(clipped.partialMergedCells[0].address, "A1:B2");
  await assert.rejects(() => api.excelMergeCells({ sheetName: "Sheet1", address: "B2:C3" }), (error) => error.code === "MERGE_OVERLAP");
  await assert.rejects(() => api.excelMergeCells({ sheetName: "Sheet1", address: "D1:D1" }), (error) => error.code === "INVALID_ARGUMENT");
  mock.state.cells.set("1:4", "x");
  mock.state.cells.set("1:5", "y");
  await assert.rejects(() => api.excelMergeCells({ sheetName: "Sheet1", address: "D1:E1" }), (error) => error.code === "MERGE_WOULD_DISCARD_VALUES");
  const unmerged = await api.excelUnmergeCells({ sheetName: "Sheet1", address: "A1:B2" });
  assert.equal(unmerged.verified, true);
  assert.equal(unmerged.unmerged, true);
  assert.equal(mock.state.merges.length, 0);
  const after = await api.excelReadMergedCells({ sheetName: "Sheet1", address: "A1:B2" });
  assert.equal(after.count, 0);
  const centered = await api.excelMergeCells({ sheetName: "Sheet1", address: "C3:D4", center: true, allowDataLoss: true });
  assert.equal(centered.verified, true);
  assert.equal(centered.centered, true);
  const partial = await api.excelUnmergeCells({ sheetName: "Sheet1", address: "C3" });
  assert.equal(partial.results[0].error, "UNMERGE_PARTIAL_REGION");
  assert.equal(partial.verified, false);
  assert.equal(mock.state.merges.length, 1);
  const formatted = await api.excelFormatRange({ sheetName: "Sheet1", address: "F1:G2", merge: true });
  assert.equal(formatted.formatted, true);
  assert.ok(mock.state.merges.some((region) => region.address === "F1:G2"), "legacy excel.format_range merge=true must still merge");
  const unformatted = await api.excelFormatRange({ sheetName: "Sheet1", address: "F1:G2", unmerge: true });
  assert.equal(unformatted.formatted, true);
  assert.ok(!mock.state.merges.some((region) => region.address === "F1:G2"), "legacy excel.format_range unmerge=true must still unmerge");
});

test("Excel: without the areas collection the readback falls back to top-left addresses instead of crashing", async () => {
  const { sandbox, context } = createOfficeSandbox();
  const mock = createExcelMock();
  sandbox.Excel = mock.Excel;
  vm.runInContext("globalThis.__api = { excelReadMergedCells, excelUnmergeCells };", context);
  const api = sandbox.__api;
  mock.state.merges.push(parseA1("B2:D4"));
  const merged = await api.excelReadMergedCells({ sheetName: "Sheet1", address: "B2:D4" });
  assert.equal(merged.count, 1);
  assert.ok(merged.mergedCells[0].address.startsWith("B2"));
  const unmerged = await api.excelUnmergeCells({ sheetName: "Sheet1", address: "B2:D4" });
  assert.equal(unmerged.unmerged, true);
  assert.equal(mock.state.merges.length, 0);
});

test("Word: merge/read/unmerge uses 0-based tableIndex and row/column indices, verifies by OOXML", async () => {
  const { sandbox, context } = createOfficeSandbox();
  const mock = createWordMock();
  sandbox.Word = mock.Word;
  vm.runInContext("globalThis.__api = { wordMergeTableCells, wordReadMergedCells, wordUnmergeTableCells };", context);
  const api = sandbox.__api;
  const merged = await api.wordMergeTableCells({ tableIndex: 0, startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 });
  assert.equal(merged.verified, true);
  assert.equal(merged.merged, true);
  assert.equal(merged.indexBase, 0);
  assert.equal(merged.contentPreserved, true);
  assert.match(merged.mergedText, /项目/);
  assert.match(merged.mergedText, /收入/);
  assert.equal(mock.state.values[2][0], "费用");
  const read = await api.wordReadMergedCells({ tableIndex: 0 });
  assert.equal(read.verified, true);
  assert.equal(read.complete, true);
  assert.deepEqual(plain(read.mergedCells), [{ startRow: 0, startColumn: 0, endRow: 1, endColumn: 1, rowSpan: 2, columnSpan: 2 }]);
  await assert.rejects(() => api.wordMergeTableCells({ tableIndex: 0, startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 }), (error) => error.code === "MERGE_OVERLAP");
  await assert.rejects(() => api.wordMergeTableCells({ tableIndex: 0, startRow: -1, startColumn: 0, endRow: 1, endColumn: 1 }), (error) => error.code === "INVALID_ARGUMENT");
  await assert.rejects(() => api.wordMergeTableCells({ tableIndex: 0, startRow: 0, startColumn: 0, endRow: 3, endColumn: 1 }), (error) => error.code === "INVALID_ARGUMENT");
  await assert.rejects(() => api.wordUnmergeTableCells({ tableIndex: 0, mergedCells: [{ startRow: 0, startColumn: 0, endRow: 3, endColumn: 1 }] }), (error) => error.code === "INVALID_ARGUMENT");
  const unmerged = await api.wordUnmergeTableCells({ tableIndex: 0, mergedCells: [{ startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 }] });
  assert.equal(unmerged.verified, true);
  assert.equal(unmerged.unmerged, true);
  assert.equal(unmerged.unmergedCount, 1);
  assert.equal(mock.state.merges.length, 0);
  const noop = await api.wordUnmergeTableCells({ tableIndex: 0, all: true });
  assert.equal(noop.verified, true);
  assert.equal(noop.unmerged, false);
  assert.equal(noop.results.length, 0);
});


test("contract: merge tool names are whitelisted, schematized, routed to host family, and offline sessions fail clearly", async () => {
  const mergeTools = [
    ["et.merge_cells", "et"], ["et.unmerge_cells", "et"], ["et.read_merged_cells", "et"],
    ["wpp.merge_table_cells", "wpp"], ["wpp.unmerge_table_cells", "wpp"], ["wpp.read_merged_cells", "wpp"],
    ["excel.merge_cells", "excel"], ["excel.unmerge_cells", "excel"], ["excel.read_merged_cells", "excel"],
    ["word.merge_table_cells", "word"], ["word.unmerge_table_cells", "word"], ["word.read_merged_cells", "word"],
  ];
  const schemas = new Set([...WPS_TOOL_SCHEMAS, ...OFFICE_TOOL_SCHEMAS].map((tool) => tool.name));
  for (const [name, host] of mergeTools) {
    assert.ok(ALLOWED.has(name), `missing from ALLOWED: ${name}`);
    assert.ok(schemas.has(name), `missing schema: ${name}`);
    assert.equal(expectedHostForTool(name), host, `wrong host family: ${name}`);
  }
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { threads: {} };
  const identity = { threadId: "T1", projectId: "shared" };
  for (const [name, host] of mergeTools.filter(([toolName]) => /merge_cells$|merge_table_cells$/.test(toolName))) {
    const session = registerSession(store, { sessionId: `offline-${host}`, host, documentKey: `/synthetic/${host}`, documentName: `offline-${host}`, commandProtocol: "execution-id-v1" });
    session.binding = { threadId: "T1", projectId: "shared", projectPath: "/shared", bindingId: `offline-${host}` };
    saveAgentThread(store, session, "deepseek", { threadId: "T1", projectId: "shared" });
    session.lastSeenAt = new Date(Date.now() - 60000).toISOString();
    await assert.rejects(
      () => dispatchToAgentSession(store, name, { sessionId: `offline-${host}` }, identity),
      (error) => error.code === "SESSION_OFFLINE",
      `offline ${name} must fail with SESSION_OFFLINE`,
    );
  }
  assert.equal(store.commands.size, 0, "offline sessions must not enqueue commands");
});

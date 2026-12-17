import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

// 严格 Office mock：属性必须 load + sync 之后才可读，写操作入队、sync 才提交，
// Excel.run 回调抛错时丢弃队列（模拟宿主不提交）。用于复现 excel.write_blocks 的假验证。

const here = path.dirname(fileURLToPath(import.meta.url));
const TASKPANE_PATH = path.resolve(here, "../assets/office-addin/taskpane.js");
const TASKPANE_SOURCE = fs.readFileSync(TASKPANE_PATH, "utf8");

class PropertyNotLoadedError extends Error {
  constructor(property) {
    super(`PropertyNotLoaded: ${property}`);
    this.code = "PropertyNotLoaded";
    this.property = property;
  }
}

const BORDER_IDS = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"];
const MIXED = "__MIXED__";

function columnNameFromIndex(index) {
  let value = index + 1;
  let name = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}

function columnIndexFromName(name) {
  let index = 0;
  for (const char of String(name).toUpperCase()) {
    index = index * 26 + (char.charCodeAt(0) - 64);
  }
  return index - 1;
}

function defaultCell() {
  const borders = {};
  for (const id of BORDER_IDS) borders[id] = { style: "None", color: null, weight: null };
  return {
    value: null,
    formula: null,
    numberFormat: "General",
    format: {
      fillColor: null,
      fontColor: "#000000",
      bold: false,
      fontName: "Calibri",
      fontSize: 11,
      horizontalAlignment: "General",
      verticalAlignment: "Bottom",
      wrapText: false,
      rowHeight: 15,
      columnWidth: 8.43,
      borders,
    },
    dataValidation: null,
    comment: null,
  };
}

function createHarness(options = {}) {
  const events = [];
  const state = {
    runCount: 0,
    syncCount: 0,
    writeSyncCount: 0,
    queuedWriteCount: 0,
    appliedWriteCount: 0,
    proxyCount: 0,
  };
  const sheetDefs = options.sheets || { Sheet1: {}, Sheet2: {} };
  const sheets = new Map();
  for (const [name, def] of Object.entries(sheetDefs)) {
    sheets.set(name, {
      name,
      rowCount: def.rowCount ?? 100,
      columnCount: def.columnCount ?? 26,
      cells: new Map(),
    });
  }
  let activeSheetName = options.activeSheet || [...sheets.keys()][0];

  function getSheet(name) {
    const sheet = sheets.get(name);
    if (!sheet) throw new Error(`ItemNotFound: worksheet ${name}`);
    return sheet;
  }

  function getCell(sheetName, row, column) {
    const sheet = getSheet(sheetName);
    if (row < 0 || column < 0 || row >= sheet.rowCount || column >= sheet.columnCount) {
      throw new Error(`InvalidRange: ${sheetName}!R${row + 1}C${column + 1}`);
    }
    const key = `${row},${column}`;
    if (!sheet.cells.has(key)) sheet.cells.set(key, defaultCell());
    return sheet.cells.get(key);
  }

  function parseAddress(sheetName, address) {
    const sheet = getSheet(sheetName);
    const text = String(address || "").replace(/\$/g, "");
    const bang = text.lastIndexOf("!");
    const local = bang >= 0 ? text.slice(bang + 1) : text;
    const parts = local.split(":");
    const parsePart = (part) => {
      const match = /^([A-Za-z]*)(\d*)$/.exec(part.trim());
      if (!match) throw new Error(`InvalidAddress: ${address}`);
      const columnText = match[1];
      const rowText = match[2];
      return {
        column: columnText ? columnIndexFromName(columnText) : null,
        row: rowText ? Number(rowText) - 1 : null,
      };
    };
    const first = parsePart(parts[0]);
    const last = parts[1] ? parsePart(parts[1]) : first;
    const startRow = first.row ?? 0;
    const endRow = last.row ?? sheet.rowCount - 1;
    const startColumn = first.column ?? 0;
    const endColumn = last.column ?? sheet.columnCount - 1;
    if (endRow < startRow || endColumn < startColumn) throw new Error(`InvalidAddress: ${address}`);
    return {
      startRow,
      startColumn,
      rowCount: endRow - startRow + 1,
      columnCount: endColumn - startColumn + 1,
    };
  }

  function localAddress(bounds) {
    const start = `${columnNameFromIndex(bounds.startColumn)}${bounds.startRow + 1}`;
    if (bounds.rowCount === 1 && bounds.columnCount === 1) return start;
    const end = `${columnNameFromIndex(bounds.startColumn + bounds.columnCount - 1)}${bounds.startRow + bounds.rowCount}`;
    return `${start}:${end}`;
  }

  function eachCell(sheetName, bounds, fn) {
    for (let r = 0; r < bounds.rowCount; r += 1) {
      for (let c = 0; c < bounds.columnCount; c += 1) {
        fn(getCell(sheetName, bounds.startRow + r, bounds.startColumn + c), r, c);
      }
    }
  }

  function readback(field, value, meta) {
    if (!options.readback) return value;
    if (state.writeSyncCount === 0) return value;
    return options.readback(field, value, meta);
  }

  function uniform(values) {
    const first = values[0];
    return values.every((item) => Object.is(item, first)) ? first : MIXED;
  }

  function createContext() {
    const context = {
      _queue: [],
      _pendingLoads: [],
      async sync() {
        state.syncCount += 1;
        const loads = context._pendingLoads.splice(0);
        for (const commit of loads) commit();
        const ops = context._queue.splice(0);
        let applied = 0;
        for (const op of ops) {
          if (options.failOnWrite && options.failOnWrite(op) && applied === 0) {
            events.push({ t: "sync:throw", index: state.syncCount, message: "SimulatedHostWriteFailure" });
            const error = new Error("SimulatedHostWriteFailure");
            error.code = "GeneralException";
            throw error;
          }
          op.apply();
          applied += 1;
          state.appliedWriteCount += 1;
        }
        if (applied > 0) state.writeSyncCount += 1;
        events.push({ t: "sync", index: state.syncCount, appliedWrites: applied });
      },
    };
    context.workbook = createWorkbook(context);
    return context;
  }

  function createWorkbook(context) {
    const comments = {
      add(address, text) {
        state.queuedWriteCount += 1;
        events.push({ t: "queue", kind: "comment", address });
        context._queue.push({
          kind: "write",
          apply() {
            const bounds = parseAddress(activeSheetName, address);
            const cell = getCell(activeSheetName, bounds.startRow, bounds.startColumn);
            cell.comment = text;
          },
        });
      },
    };
    return {
      comments,
      worksheets: {
        getItem(name) {
          if (options.deferSheetErrors) {
            const proxy = createSheet(context, name, true);
            return proxy;
          }
          return createSheet(context, name, false);
        },
        getActiveWorksheet() {
          return createSheet(context, activeSheetName, false);
        },
      },
    };
  }

  function createSheet(context, sheetName, deferredError) {
    const loaded = new Set();
    const sheet = {
      load(fields) {
        const list = Array.isArray(fields) ? fields : [fields];
        context._pendingLoads.push(() => {
          if (deferredError) {
            const error = new Error(`ItemNotFound: worksheet ${sheetName}`);
            error.code = "ItemNotFound";
            throw error;
          }
          for (const field of list) loaded.add(String(field));
        });
        return sheet;
      },
      getRange(address) {
        if (deferredError) return createRange(context, sheetName, { startRow: 0, startColumn: 0, rowCount: 1, columnCount: 1 });
        const bounds = parseAddress(sheetName, address);
        return createRange(context, sheetName, bounds);
      },
      autoFilter: {
        apply(range) {
          state.queuedWriteCount += 1;
          events.push({ t: "queue", kind: "autoFilter", sheetName });
          context._queue.push({ kind: "write", apply() { range.__autoFilterApplied = true; } });
        },
      },
      freezePanes: {
        freezeAt(range) {
          state.queuedWriteCount += 1;
          events.push({ t: "queue", kind: "freezePanes", sheetName });
          context._queue.push({ kind: "write", apply() { range.__frozen = true; } });
        },
        unfreeze() {
          state.queuedWriteCount += 1;
          events.push({ t: "queue", kind: "unfreeze", sheetName });
          context._queue.push({ kind: "write", apply() {} });
        },
      },
    };
    Object.defineProperty(sheet, "name", {
      enumerable: true,
      get() {
        if (!loaded.has("name")) throw new PropertyNotLoadedError("sheet.name");
        return sheetName;
      },
    });
    return sheet;
  }

  function createRange(context, sheetName, bounds) {
    const loaded = new Set();
    const addressText = () => `${sheetName}!${localAddress(bounds)}`;
    const meta = () => ({ sheetName, address: localAddress(bounds) });
    const READBACK_EXEMPT = new Set(["address", "rowCount", "columnCount"]);

    function queueWrite(kind, apply) {
      state.queuedWriteCount += 1;
      events.push({ t: "queue", kind, sheetName, address: localAddress(bounds) });
      context._queue.push({ kind: "write", apply });
    }

    function gatedProperty(target, property, read, write) {
      Object.defineProperty(target, property, {
        enumerable: true,
        get() {
          if (!loaded.has(property)) throw new PropertyNotLoadedError(property);
          events.push({ t: "read", field: property, sheetName, address: localAddress(bounds) });
          if (READBACK_EXEMPT.has(property)) return read();
          return readback(property, read(), meta());
        },
        set(value) {
          write(value);
        },
      });
    }

    const range = {
      context,
      load(fields) {
        const list = Array.isArray(fields) ? fields : [fields];
        context._pendingLoads.push(() => {
          for (const field of list) loaded.add(String(field));
        });
        return range;
      },
      getCell(row, column) {
        if (row < 0 || column < 0 || row >= bounds.rowCount || column >= bounds.columnCount) {
          throw new Error(`InvalidRange: getCell(${row},${column}) outside ${localAddress(bounds)}`);
        }
        state.proxyCount += 1;
        events.push({ t: "proxy", kind: "getCell", sheetName, row, column });
        return createRange(context, sheetName, {
          startRow: bounds.startRow + row,
          startColumn: bounds.startColumn + column,
          rowCount: 1,
          columnCount: 1,
        });
      },
      getResizedRange(rowDelta, columnDelta) {
        if (options.noGetResizedRange) throw new Error("getResizedRange unavailable");
        const rowCount = bounds.rowCount + rowDelta;
        const columnCount = bounds.columnCount + columnDelta;
        if (rowCount < 1 || columnCount < 1) throw new Error("InvalidRange: getResizedRange");
        state.proxyCount += 1;
        events.push({ t: "proxy", kind: "getResizedRange", sheetName, address: localAddress(bounds), rowDelta, columnDelta });
        return createRange(context, sheetName, {
          startRow: bounds.startRow,
          startColumn: bounds.startColumn,
          rowCount,
          columnCount,
        });
      },
      merge() {
        queueWrite("merge", () => eachCell(sheetName, bounds, (cell) => { cell.format.merged = true; }));
      },
      unmerge() {
        queueWrite("unmerge", () => eachCell(sheetName, bounds, (cell) => { cell.format.merged = false; }));
      },
    };

    // 旧宿主：完全没有 getResizedRange 方法（实现必须退回逐格写入）。
    if (options.noGetResizedRange) delete range.getResizedRange;

    gatedProperty(range, "address", () => addressText());
    gatedProperty(range, "rowCount", () => bounds.rowCount);
    gatedProperty(range, "columnCount", () => bounds.columnCount);
    gatedProperty(range, "values", () => {
      const matrix = [];
      for (let r = 0; r < bounds.rowCount; r += 1) {
        const rowValues = [];
        for (let c = 0; c < bounds.columnCount; c += 1) {
          rowValues.push(getCell(sheetName, bounds.startRow + r, bounds.startColumn + c).value);
        }
        matrix.push(rowValues);
      }
      return matrix;
    }, (matrix) => {
      queueWrite("values", () => {
        eachCell(sheetName, bounds, (cell, r, c) => {
          const value = matrix?.[r]?.[c];
          cell.value = value === undefined ? null : value;
          cell.formula = null;
        });
      });
    });
    gatedProperty(range, "formulas", () => {
      const matrix = [];
      for (let r = 0; r < bounds.rowCount; r += 1) {
        const rowValues = [];
        for (let c = 0; c < bounds.columnCount; c += 1) {
          const cell = getCell(sheetName, bounds.startRow + r, bounds.startColumn + c);
          rowValues.push(cell.formula ?? (cell.value === null || cell.value === undefined ? "" : cell.value));
        }
        matrix.push(rowValues);
      }
      return matrix;
    }, (matrix) => {
      queueWrite("formulas", () => {
        eachCell(sheetName, bounds, (cell, r, c) => {
          const value = matrix?.[r]?.[c];
          if (typeof value === "string" && value.startsWith("=")) {
            cell.formula = value;
            cell.value = null;
          } else {
            cell.formula = null;
            cell.value = value === undefined ? null : value;
          }
        });
      });
    });
    gatedProperty(range, "text", () => {
      const matrix = [];
      for (let r = 0; r < bounds.rowCount; r += 1) {
        const rowValues = [];
        for (let c = 0; c < bounds.columnCount; c += 1) {
          const cell = getCell(sheetName, bounds.startRow + r, bounds.startColumn + c);
          rowValues.push(cell.value === null || cell.value === undefined ? "" : String(cell.value));
        }
        matrix.push(rowValues);
      }
      return matrix;
    });
    gatedProperty(range, "numberFormat", () => {
      const matrix = [];
      for (let r = 0; r < bounds.rowCount; r += 1) {
        const rowValues = [];
        for (let c = 0; c < bounds.columnCount; c += 1) {
          rowValues.push(getCell(sheetName, bounds.startRow + r, bounds.startColumn + c).numberFormat);
        }
        matrix.push(rowValues);
      }
      return matrix;
    }, (value) => {
      queueWrite("numberFormat", () => {
        eachCell(sheetName, bounds, (cell, r, c) => {
          const entry = Array.isArray(value) ? value?.[r]?.[c] : value;
          cell.numberFormat = entry === undefined || entry === null ? "General" : String(entry);
        });
      });
    });

    range.format = createFormat(context, sheetName, bounds, loaded, queueWrite, readback, meta, eachCell, getCell);
    range.dataValidation = {
      get rule() { return null; },
      set rule(value) {
        queueWrite("dataValidation.rule", () => eachCell(sheetName, bounds, (cell) => { cell.dataValidation = { ...(cell.dataValidation || {}), rule: value }; }));
      },
      set prompt(value) {
        queueWrite("dataValidation.prompt", () => eachCell(sheetName, bounds, (cell) => { cell.dataValidation = { ...(cell.dataValidation || {}), prompt: value }; }));
      },
      set errorAlert(value) {
        queueWrite("dataValidation.errorAlert", () => eachCell(sheetName, bounds, (cell) => { cell.dataValidation = { ...(cell.dataValidation || {}), errorAlert: value }; }));
      },
      set ignoreBlanks(value) {
        queueWrite("dataValidation.ignoreBlanks", () => eachCell(sheetName, bounds, (cell) => { cell.dataValidation = { ...(cell.dataValidation || {}), ignoreBlanks: value }; }));
      },
      clear() {
        queueWrite("dataValidation.clear", () => eachCell(sheetName, bounds, (cell) => { cell.dataValidation = null; }));
      },
    };
    return range;
  }

  function createFormat(context, sheetName, bounds, rangeLoaded, queueWrite, readbackFn, meta, eachCellFn, getCellFn) {
    const loaded = new Set();
    const format = {
      load(fields) {
        const list = Array.isArray(fields) ? fields : [fields];
        context._pendingLoads.push(() => {
          for (const field of list) loaded.add(String(field));
        });
        return format;
      },
      autofitColumns() {
        queueWrite("autofitColumns", () => eachCellFn(sheetName, bounds, (cell) => { cell.format.columnWidth = 12; }));
      },
      autofitRows() {
        queueWrite("autofitRows", () => eachCellFn(sheetName, bounds, (cell) => { cell.format.rowHeight = 18; }));
      },
    };
    const readUniform = (getter) => {
      const values = [];
      eachCellFn(sheetName, bounds, (cell) => values.push(getter(cell)));
      return uniform(values);
    };
    const setAll = (kind, setter) => (value) => {
      queueWrite(kind, () => eachCellFn(sheetName, bounds, (cell) => setter(cell, value)));
    };
    const gated = (target, property, field, getter, setter) => {
      Object.defineProperty(target, property, {
        enumerable: true,
        get() {
          if (!loaded.has(field)) throw new PropertyNotLoadedError(field);
          return readbackFn(field, readUniform(getter), meta());
        },
        set: setAll(`format.${field}`, setter),
      });
    };
    gated(format, "horizontalAlignment", "horizontalAlignment", (cell) => cell.format.horizontalAlignment, (cell, value) => { cell.format.horizontalAlignment = value; });
    gated(format, "verticalAlignment", "verticalAlignment", (cell) => cell.format.verticalAlignment, (cell, value) => { cell.format.verticalAlignment = value; });
    gated(format, "wrapText", "wrapText", (cell) => cell.format.wrapText, (cell, value) => { cell.format.wrapText = value; });
    gated(format, "rowHeight", "rowHeight", (cell) => cell.format.rowHeight, (cell, value) => { cell.format.rowHeight = value; });
    gated(format, "columnWidth", "columnWidth", (cell) => cell.format.columnWidth, (cell, value) => { cell.format.columnWidth = value; });

    const fill = { load(fields) { const list = Array.isArray(fields) ? fields : [fields]; context._pendingLoads.push(() => { for (const f of list) loaded.add(`fill.${f}`); }); return fill; } };
    Object.defineProperty(fill, "color", {
      enumerable: true,
      get() {
        if (!loaded.has("fill.color")) throw new PropertyNotLoadedError("fill.color");
        return readbackFn("fill.color", readUniform((cell) => cell.format.fillColor), meta());
      },
      set: setAll("format.fill.color", (cell, value) => { cell.format.fillColor = value; }),
    });
    format.fill = fill;

    const font = { load(fields) { const list = Array.isArray(fields) ? fields : [fields]; context._pendingLoads.push(() => { for (const f of list) loaded.add(`font.${f}`); }); return font; } };
    for (const [property, field, getter, setter] of [
      ["color", "font.color", (cell) => cell.format.fontColor, (cell, value) => { cell.format.fontColor = value; }],
      ["bold", "font.bold", (cell) => cell.format.bold, (cell, value) => { cell.format.bold = value; }],
      ["name", "font.name", (cell) => cell.format.fontName, (cell, value) => { cell.format.fontName = value; }],
      ["size", "font.size", (cell) => cell.format.fontSize, (cell, value) => { cell.format.fontSize = value; }],
    ]) {
      Object.defineProperty(font, property, {
        enumerable: true,
        get() {
          if (!loaded.has(field)) throw new PropertyNotLoadedError(field);
          return readbackFn(field, readUniform(getter), meta());
        },
        set: setAll(`format.${field}`, setter),
      });
    }
    format.font = font;

    format.borders = {
      getItem(borderId) {
        const border = {
          load(fields) {
            const list = Array.isArray(fields) ? fields : [fields];
            context._pendingLoads.push(() => { for (const f of list) loaded.add(`border.${borderId}.${f}`); });
            return border;
          },
        };
        for (const property of ["style", "color", "weight"]) {
          Object.defineProperty(border, property, {
            enumerable: true,
            get() {
              if (!loaded.has(`border.${borderId}.${property}`)) throw new PropertyNotLoadedError(`border.${borderId}.${property}`);
              return readbackFn(`border.${borderId}.${property}`, readUniform((cell) => cell.format.borders[borderId][property]), meta());
            },
            set: setAll(`format.border.${borderId}.${property}`, (cell, value) => { cell.format.borders[borderId][property] = value; }),
          });
        }
        return border;
      },
    };
    return format;
  }

  const Excel = {
    BorderIndex: {
      edgeTop: "EdgeTop",
      edgeBottom: "EdgeBottom",
      edgeLeft: "EdgeLeft",
      edgeRight: "EdgeRight",
      insideHorizontal: "InsideHorizontal",
      insideVertical: "InsideVertical",
    },
    async run(callback) {
      state.runCount += 1;
      const context = createContext();
      events.push({ t: "run:start", index: state.runCount });
      try {
        const result = await callback(context);
        const pending = context._queue.splice(0);
        let applied = 0;
        for (const op of pending) {
          op.apply();
          applied += 1;
          state.appliedWriteCount += 1;
        }
        if (applied > 0) state.writeSyncCount += 1;
        events.push({ t: "run:end", index: state.runCount, flushedWrites: applied });
        return result;
      } catch (error) {
        // 宿主语义：回调抛错时丢弃队列，不提交任何排队操作。
        context._queue.length = 0;
        events.push({ t: "run:throw", index: state.runCount, message: error?.message });
        throw error;
      }
    },
  };

  const sandbox = {
    document: { getElementById: () => null },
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
    Excel,
    fetch: async () => { throw new Error("network disabled in test"); },
    setTimeout: (fn) => { void fn; return 0; },
    clearTimeout: () => {},
    setInterval: () => 0,
    clearInterval: () => {},
    crypto: { randomUUID: () => "00000000-0000-4000-8000-000000000000" },
    console,
  };
  const context = vm.createContext(sandbox);
  vm.runInContext(TASKPANE_SOURCE, context, { filename: "taskpane.js" });
  vm.runInContext("globalThis.__api = { excelWriteBlocks, excelWriteBlocksBatch };", context);
  const api = sandbox.__api;

  return {
    api,
    events,
    state,
    setActiveSheet(name) { activeSheetName = name; },
    cell(sheetName, row, column) { return getCell(sheetName, row, column); },
    setCell(sheetName, row, column, patch) { Object.assign(getCell(sheetName, row, column), patch); },
    matrix(sheetName, address, field = "value") {
      const bounds = parseAddress(sheetName, address);
      const out = [];
      for (let r = 0; r < bounds.rowCount; r += 1) {
        const rowValues = [];
        for (let c = 0; c < bounds.columnCount; c += 1) {
          const cell = getCell(sheetName, bounds.startRow + r, bounds.startColumn + c);
          rowValues.push(field === "formula" ? cell.formula : cell.value);
        }
        out.push(rowValues);
      }
      return out;
    },
  };
}

function valueBlocks(count, { sheetName = "Sheet1", column = "A", startRow = 1, valueAt = (index) => index + 1 } = {}) {
  return Array.from({ length: count }, (_, index) => ({
    sheetName,
    address: `${column}${startRow + index}`,
    values: [[valueAt(index)]],
  }));
}

async function runBatch(harness, input) {
  return harness.api.excelWriteBlocks({ verifyAfterBatch: true, ...input });
}

test("回读被篡改时必须判定验证失败（当前实现误报 passed）", async () => {
  const harness = createHarness({
    readback: (field) => (field === "values" ? [[-999]] : undefined),
  });
  const result = await runBatch(harness, { blocks: valueBlocks(20) });

  assert.equal(result.verification.ok, false, "回读与预期不符必须判定失败");
  assert.equal(result.verification.status, "mismatch");
  assert.equal(result.verification.expectedCount, 20);
  assert.equal(result.verification.checkedCount, 20);
  assert.equal(result.verification.mismatchCount, 20);
  assert.equal(result.blocksOk, false);
  assert.equal(result.verification.diffs.length, 20);
});

test("不匹配计数不截断、差异样本截断并标记 truncated", async () => {
  const harness = createHarness({
    readback: (field) => (field === "values" ? [[-1]] : undefined),
  });
  const result = await runBatch(harness, { blocks: valueBlocks(30) });

  assert.equal(result.verification.mismatchCount, 30, "计数必须覆盖全部断言");
  assert.equal(result.verification.diffs.length, 20, "差异样本必须截断");
  assert.equal(result.verification.truncated, true);
  assert.equal(result.verification.ok, false);
});

test("预检失败必须零写入（后段块占用不得导致前段已写）", async () => {
  const harness = createHarness();
  harness.setCell("Sheet1", 20, 0, { value: "occupied" });
  const blocks = valueBlocks(21);
  const result = await runBatch(harness, { blocks });

  assert.equal(result.status, "preflight_failed");
  assert.equal(result.blocksOk, false);
  assert.equal(result.results.length, 21);
  assert.ok(result.results.every((item) => item.ok === false), "预检失败时所有块都必须未写入");
  assert.equal(harness.state.queuedWriteCount, 0, "预检失败不得排队任何写操作");
  assert.equal(harness.state.appliedWriteCount, 0, "预检失败不得提交任何写操作");
  for (let index = 0; index < 20; index += 1) {
    assert.equal(harness.cell("Sheet1", index, 0).value, null, `A${index + 1} 必须保持未写`);
  }
  const failure = result.results.find((item) => item.error?.code === "TARGET_RANGE_NOT_EMPTY");
  assert.ok(failure, "必须报告 TARGET_RANGE_NOT_EMPTY");
  assert.equal(failure.index, 20);
});

test("overwriteConfirmed=true 仍必须校验 formulaRanges 越界且零写入", async () => {
  const harness = createHarness();
  harness.setCell("Sheet1", 0, 0, { value: "occupied" });
  const result = await runBatch(harness, {
    overwriteConfirmed: true,
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1",
        values: [[1]],
        overwriteConfirmed: true,
        formulaRanges: [{ address: "B1:B2", formulas: [["=1"], ["=2"], ["=3"]] }],
      },
    ],
  });

  assert.equal(result.status, "preflight_failed");
  assert.equal(harness.state.queuedWriteCount, 0);
  assert.equal(harness.state.appliedWriteCount, 0);
  assert.equal(harness.cell("Sheet1", 0, 0).value, "occupied");
  const error = result.results[0].error;
  assert.equal(error.code, "RANGE_SIZE_MISMATCH");
});

test("重复目标必须写前拒绝", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      { sheetName: "Sheet1", address: "A1", values: [[1]] },
      { sheetName: "Sheet1", address: "A1", values: [[2]] },
    ],
  });

  assert.equal(result.status, "preflight_failed");
  assert.equal(harness.state.appliedWriteCount, 0);
  assert.equal(result.results[0].error.code, "DUPLICATE_BATCH_TARGET");
});

test("重叠目标必须写前拒绝", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      { sheetName: "Sheet1", address: "A1:B2", values: [[1, 2], [3, 4]] },
      { sheetName: "Sheet1", address: "B2:C3", values: [[5, 6], [7, 8]] },
    ],
  });

  assert.equal(result.status, "preflight_failed");
  assert.equal(harness.state.appliedWriteCount, 0);
  assert.equal(result.results[0].error.code, "OVERLAPPING_BATCH_TARGET");
});

test("values 与 formulas 混合时公式格断言公式、值断言屏蔽公式格", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1:C1",
        values: [[1, 2, 3]],
        formulas: [[null, "=A1*2", null]],
      },
    ],
  });

  assert.equal(result.verification.ok, true, result.verification.status);
  assert.equal(result.verification.status, "passed");
  // 3 个值断言中 B1 被公式覆盖 → 2 个值断言 + 1 个公式断言
  assert.equal(result.verification.expectedCount, 3);
  assert.equal(result.verification.checkedCount, 3);
  assert.equal(harness.cell("Sheet1", 0, 1).formula, "=A1*2");
});

test("formulaRanges 子区必须独立验证", async () => {
  const harness = createHarness({
    readback: (field, value, meta) => (field === "formulas" && meta.address === "C1:C2" ? [["=1"], ["=WRONG"]] : value),
  });
  const result = await runBatch(harness, {
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1",
        values: [[1]],
        formulaRanges: [{ address: "C1:C2", formulas: [["=1"], ["=2"]] }],
      },
    ],
  });

  assert.equal(result.verification.ok, false);
  assert.equal(result.verification.status, "mismatch");
  assert.equal(result.verification.mismatchCount, 1);
  const diff = result.verification.diffs[0];
  assert.equal(diff.sheetName, "Sheet1");
  assert.equal(diff.address, "C2");
  assert.equal(diff.field, "formula");
});

test("稀疏公式矩阵必须保留空洞哨兵且代理数少于公式格数", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1:C4",
        values: [[1, 1, 1], [2, 2, 2], [3, 3, 3], [4, 4, 4]],
        formulas: [
          ["=A1", "=B1", ""],
          ["", "", "=C2"],
          ["=A3", "=B3", "=C3"],
          ["", "=B4", ""],
        ],
      },
    ],
  });

  assert.equal(result.verification.status, "passed", JSON.stringify(result.verification.diffs));
  assert.equal(harness.cell("Sheet1", 0, 2).value, 1, "空洞格必须保持 values 写入结果");
  assert.equal(harness.cell("Sheet1", 0, 2).formula, null, "空洞格不得被写入公式");
  assert.equal(harness.cell("Sheet1", 1, 0).value, 2, "空洞格不得被公式清空");
  assert.equal(harness.cell("Sheet1", 3, 0).value, 4);
  assert.equal(harness.cell("Sheet1", 3, 2).value, 4);
  assert.equal(harness.cell("Sheet1", 0, 1).formula, "=B1");
  assert.equal(harness.cell("Sheet1", 1, 2).formula, "=C2");
  assert.equal(harness.cell("Sheet1", 3, 1).formula, "=B4");
  const formulaCells = 7;
  assert.ok(harness.state.proxyCount < formulaCells, `代理数 ${harness.state.proxyCount} 必须少于公式格数 ${formulaCells}`);
});

test("无 getResizedRange 的旧宿主必须退回逐格且结果一致", async () => {
  const harness = createHarness({ noGetResizedRange: true });
  const result = await runBatch(harness, {
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1:C2",
        values: [[1, 1, 1], [2, 2, 2]],
        formulas: [["=A1", "", "=C1"], ["", "", "=C2"]],
      },
    ],
  });

  assert.equal(result.verification.status, "passed", JSON.stringify(result.verification.diffs));
  assert.equal(harness.cell("Sheet1", 0, 2).formula, "=C1");
  assert.equal(harness.cell("Sheet1", 1, 1).value, 2);
});

test("显式 verifyRanges 只能补充必验集，不能替换", async () => {
  const harness = createHarness({
    readback: (field, value, meta) => (field === "values" && meta.address === "A1" ? [[-1]] : value),
  });
  const result = await runBatch(harness, {
    blocks: valueBlocks(2),
    verifyRanges: [{ sheetName: "Sheet1", address: "D1", includeValues: true }],
  });

  assert.equal(result.verification.ok, false, "必验集被替换会漏检 A1");
  assert.equal(result.verification.mismatchCount, 1);
  const addresses = result.verification.ranges.map((item) => item.address);
  assert.ok(addresses.includes("Sheet1!A1"), "必验集必须保留");
  assert.ok(addresses.includes("Sheet1!D1"), "显式补充必须包含");
});

test("缺失回读不得算 passed", async () => {
  // 用一个只对第二个块返回回读的宿主：模拟回读缺失。
  const sparse = createHarness({
    readback: (field, value, meta) => (meta.address === "A2" ? undefined : value),
  });
  const result = await runBatch(sparse, { blocks: valueBlocks(2) });

  assert.equal(result.verification.ok, false);
  assert.notEqual(result.verification.status, "passed");
  assert.ok(result.verification.missingCount >= 1, "缺失回读必须计数");
});

test("写阶段异常不得提交残留队列、不得自动重放", async () => {
  const harness = createHarness({
    failOnWrite: (op) => op && op.kind === "write",
  });
  const result = await runBatch(harness, {
    blocks: [
      { sheetName: "Sheet1", address: "A1", values: [[1]] },
      { sheetName: "Sheet1", address: "A2", values: [[2]] },
    ],
  });

  assert.equal(result.status, "write_aborted");
  assert.equal(result.blocksOk, false);
  assert.equal(harness.state.appliedWriteCount, 0, "写失败不得留下已提交写入");
  assert.equal(harness.cell("Sheet1", 0, 0).value, null);
  assert.equal(harness.cell("Sheet1", 1, 0).value, null);
  assert.ok(harness.state.runCount <= 2, "只允许一次写尝试加一次只读收尾核验");
  assert.ok(result.reconciliation, "必须给出收尾核验结果");
  assert.ok(result.results.every((item) => item.ok === false));
});

test("continueOnError 与 verifyAfterBatch 冲突必须写前拒绝", async () => {
  const harness = createHarness();
  await assert.rejects(
    () => harness.api.excelWriteBlocks({ verifyAfterBatch: true, continueOnError: true, blocks: valueBlocks(2) }),
    (error) => error.code === "BATCH_MODE_CONFLICT",
  );
  assert.equal(harness.state.runCount, 0, "冲突必须在任何宿主调用之前拒绝");
  assert.equal(harness.state.queuedWriteCount, 0);
});

test("正常批次必须单次 run、同步次数不超过 3 且判定 passed", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, { blocks: valueBlocks(20) });

  assert.equal(result.verification.ok, true, JSON.stringify(result.verification));
  assert.equal(result.verification.status, "passed");
  assert.equal(result.blocksOk, true);
  assert.equal(harness.state.runCount, 1);
  assert.ok(harness.state.syncCount <= 3, `同步次数 ${harness.state.syncCount} 超过 3`);
  assert.equal(result.verification.expectedCount, 20);
  assert.equal(result.verification.mismatchCount, 0);
  assert.equal(result.verification.missingCount, 0);
  for (let index = 0; index < 20; index += 1) {
    assert.equal(harness.cell("Sheet1", index, 0).value, index + 1);
  }
});

test("同地址不同表必须按实际表名精确映射", async () => {
  const harness = createHarness({
    readback: (field, value, meta) => (field === "values" && meta.sheetName === "Sheet2" ? [[-1]] : value),
  });
  const result = await runBatch(harness, {
    blocks: [
      { sheetName: "Sheet1", address: "A1", values: [[1]] },
      { sheetName: "Sheet2", address: "A1", values: [[2]] },
    ],
  });

  assert.equal(result.verification.ok, false, "跨表同地址不得通配匹配");
  assert.equal(result.verification.mismatchCount, 1);
  assert.equal(result.verification.diffs[0].sheetName, "Sheet2");
});

test("numberFormats 与 format 确定性子集必须参与断言", async () => {
  const formatBlock = {
    sheetName: "Sheet1",
    address: "A1:B1",
    values: [[1, 2]],
    numberFormats: [["0.00", "0.00"]],
    format: {
      fillColor: "#FFF2CC",
      fontColor: "#1F4E79",
      fontName: "Microsoft YaHei",
      fontSize: 11,
      bold: true,
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: true,
      rowHeight: 22,
      columnWidth: 18,
      borderStyle: "Continuous",
      borderColor: "#808080",
    },
  };
  const clean = createHarness();
  const passed = await runBatch(clean, { blocks: [formatBlock] });
  assert.equal(passed.verification.status, "passed", JSON.stringify(passed.verification.diffs));
  assert.ok(passed.verification.expectedCount >= 12, `格式断言数不足：${passed.verification.expectedCount}`);

  const corrupted = createHarness({
    readback: (field, value) => (field === "fill.color" ? "#000000" : value),
  });
  const failed = await runBatch(corrupted, { blocks: [formatBlock] });
  assert.equal(failed.verification.ok, false);
  assert.equal(failed.verification.status, "mismatch");
  assert.ok(failed.verification.diffs.some((diff) => diff.field === "format.fillColor"));
});

test("无法验证的写入字段必须标 unsupported 而不是 passed", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      {
        sheetName: "Sheet1",
        address: "A1",
        values: [[1]],
        comment: { text: "note" },
        dataValidation: { rule: { list: { inCellDropdown: true, source: "1,2,3" } } },
        autofitColumns: true,
      },
    ],
  });

  assert.equal(result.verification.ok, false);
  assert.equal(result.verification.status, "unsupported");
  assert.ok(result.verification.unverifiedFields.includes("comment"));
  assert.ok(result.verification.unverifiedFields.includes("dataValidation"));
  assert.ok(result.verification.unverifiedFields.includes("autofitColumns"));
});

test("无写入批次必须为 no_op 而不是 passed", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [{ sheetName: "Sheet1", address: "A1" }],
  });

  assert.equal(result.verification.status, "no_op");
  assert.equal(result.verification.ok, false);
  assert.equal(harness.state.queuedWriteCount, 0);
});

test("目标表不存在必须写前失败且零写入", async () => {
  const harness = createHarness();
  const result = await runBatch(harness, {
    blocks: [
      { sheetName: "Sheet1", address: "A1", values: [[1]] },
      { sheetName: "NoSuchSheet", address: "A1", values: [[2]] },
    ],
  });

  assert.equal(result.status, "preflight_failed");
  assert.equal(harness.state.appliedWriteCount, 0);
  assert.equal(harness.cell("Sheet1", 0, 0).value, null);
  assert.equal(result.results[1].error.code, "SHEET_NOT_FOUND");
});

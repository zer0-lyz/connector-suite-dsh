import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

// 严格 Word mock：属性必须 load + sync 之后才可读；写操作入队、sync 才提交；
// Word.run 回调抛错时丢弃队列（模拟宿主不提交）。用于验证 word.replace_text_batch /
// word.replace_text_tracked 的修订授权、预检完整性、宿主交叠判定与完整末验。
//
// 红测复现：把 WORD_BATCH_TASKPANE 指向基线实现（git show HEAD:assets/office-addin/taskpane.js）
// 即可重跑「修复前必须失败」的证据。

const here = path.dirname(fileURLToPath(import.meta.url));
const TASKPANE_PATH = process.env.WORD_BATCH_TASKPANE
  ? path.resolve(process.env.WORD_BATCH_TASKPANE)
  : path.resolve(here, "../assets/office-addin/taskpane.js");
const TASKPANE_SOURCE = fs.readFileSync(TASKPANE_PATH, "utf8");

class PropertyNotLoadedError extends Error {
  constructor(property) {
    super(`PropertyNotLoaded: ${property}`);
    this.code = "PropertyNotLoaded";
    this.property = property;
  }
}

const INSERT_REPLACE = "Replace";

function isWordChar(char) {
  return /[0-9A-Za-z_]/.test(char);
}

// 与宿主一致的查找：命中不重叠（命中后跳过整个 needle），大小写/整词按 options。
function findOccurrences(haystack, needle, options = {}) {
  const source = options.matchCase ? haystack : haystack.toLowerCase();
  const pattern = options.matchCase ? needle : needle.toLowerCase();
  if (!pattern) return [];
  const out = [];
  let index = source.indexOf(pattern);
  while (index >= 0) {
    const end = index + pattern.length;
    let accepted = true;
    if (options.matchWholeWord) {
      const before = index > 0 ? source[index - 1] : "";
      const after = end < source.length ? source[end] : "";
      accepted = !isWordChar(before) && !isWordChar(after);
    }
    if (accepted) {
      out.push({ start: index, end });
      index = source.indexOf(pattern, end);
    } else {
      index = source.indexOf(pattern, index + 1);
    }
  }
  return out;
}

function relationOf(a, b) {
  const aStart = a._start;
  const aEnd = a._end;
  const bStart = b._start;
  const bEnd = b._end;
  if (aStart === bStart && aEnd === bEnd) return "Equal";
  if (aStart <= bStart && aEnd >= bEnd) return "Contains";
  if (bStart <= aStart && bEnd >= aEnd) return "Inside";
  if (aEnd < bStart) return "Before";
  if (bEnd < aStart) return "After";
  if (aEnd === bStart) return "AdjacentBefore";
  if (bEnd === aStart) return "AdjacentAfter";
  return "Overlaps";
}

function createWordHarness(options = {}) {
  const events = [];
  const state = {
    runCount: 0,
    syncCount: 0,
    searchCount: 0,
    queuedWriteCount: 0,
    appliedWriteCount: 0,
    writeSyncCount: 0,
    modeSetCount: 0,
    compareCallCount: 0,
  };
  let text = String(options.text ?? "");
  const revision = {
    mode: options.revisionMode ?? "Off",
    loadThrows: Boolean(options.revision?.loadThrows),
    readThrows: Boolean(options.revision?.readThrows),
    setThrows: Boolean(options.revision?.setThrows),
    setThrowsMessage: options.revision?.setThrowsMessage || "GeneralException: document is protected",
    ignoreSet: Boolean(options.revision?.ignoreSet),
    setThrowsAfterFirst: Boolean(options.revision?.setThrowsAfterFirst),
  };
  const liveRanges = [];
  const documents = [];
  let breakTriggered = false;

  function applyWrite(range, value) {
    const start = range._start;
    const end = range._end;
    if (!(start >= 0) || !(end >= start) || end > text.length) {
      throw new Error(`InvalidRange: ${start}-${end}`);
    }
    const before = text.slice(start, end);
    text = text.slice(0, start) + value + text.slice(end);
    const delta = value.length - (end - start);
    events.push({ t: "write", start, end, before, after: value });
    for (const other of liveRanges) {
      if (other === range) {
        other._end = start + value.length;
        continue;
      }
      if (other._end <= start) continue;
      if (other._start >= end) {
        other._start += delta;
        other._end += delta;
        continue;
      }
      other._invalid = true;
    }
  }

  function createContext() {
    const queue = [];
    const context = {
      _queue: queue,
      document: null,
      body: null,
      async sync() {
        state.syncCount += 1;
        const ops = queue.splice(0);
        const reads = ops.filter((op) => op.kind === "read");
        const modeSets = ops.filter((op) => op.kind === "modeSet");
        const writes = ops.filter((op) => op.kind === "write");
        for (const op of reads) op.resolve();
        for (const op of modeSets) op.apply();
        writes.sort((left, right) => right.range._start - left.range._start);
        let applied = 0;
        for (const op of writes) {
          if (options.dropWrites) {
            events.push({ t: "write:dropped", start: op.range._start });
            continue;
          }
          op.apply();
          applied += 1;
          state.appliedWriteCount += 1;
          if (options.breakWriteSync && !breakTriggered && applied >= options.breakWriteSync.afterWrites) {
            breakTriggered = true;
            if (applied > 0) state.writeSyncCount += 1;
            throw new Error("SyncFailed: connection lost");
          }
        }
        if (applied > 0) state.writeSyncCount += 1;
        return undefined;
      },
    };

    function createRange(start, end) {
      const range = {
        _start: start,
        _end: end,
        _textLoaded: false,
        _invalid: false,
        load(fields) {
          const list = Array.isArray(fields) ? fields : [fields];
          for (const field of list) {
            const name = String(field);
            if (name === "text" || name.split(",").map((part) => part.trim()).includes("text")) {
              context._queue.push({
                kind: "read",
                resolve() {
                  range._textLoaded = true;
                },
              });
            }
          }
          return range;
        },
        get text() {
          if (options.rangeTextThrowsAfterWrite && state.appliedWriteCount > 0) {
            throw new Error("GeneralException: text unavailable");
          }
          if (range._invalid) throw new Error("InvalidRange: stale range");
          if (!range._textLoaded) throw new PropertyNotLoadedError("text");
          const live = text.slice(range._start, range._end);
          return options.rangeTextOverride ? String(options.rangeTextOverride(range, live)) : live;
        },
        insertText(value, location) {
          if (location !== INSERT_REPLACE) {
            throw new Error(`Unsupported insert location: ${location}`);
          }
          state.queuedWriteCount += 1;
          context._queue.push({
            kind: "write",
            range,
            apply() {
              applyWrite(range, String(value ?? ""));
            },
          });
          return range;
        },
        compareLocationWith(other) {
          state.compareCallCount += 1;
          if (options.compareLocationWith === false) {
            throw new Error("NotSupported: compareLocationWith");
          }
          const result = {
            _value: null,
            _loaded: false,
            load() {
              context._queue.push({
                kind: "read",
                resolve() {
                  result._value = relationOf(range, other);
                  result._loaded = true;
                },
              });
              return result;
            },
            get value() {
              if (!result._loaded) throw new PropertyNotLoadedError("value");
              return result._value;
            },
          };
          return result;
        },
      };
      liveRanges.push(range);
      return range;
    }

    class DocumentProxy {
      constructor() {
        this._modeLoaded = false;
      }

      load(fields) {
        const self = this;
        const list = Array.isArray(fields) ? fields : [fields];
        for (const field of list) {
          const name = String(field);
          if (name === "changeTrackingMode" || name.split(",").map((part) => part.trim()).includes("changeTrackingMode")) {
            context._queue.push({
              kind: "read",
              resolve() {
                if (revision.loadThrows) throw new Error("NotSupported: changeTrackingMode");
                self._modeLoaded = true;
              },
            });
          }
        }
        return this;
      }

      // 注意：访问器定义在原型上——Object.prototype.hasOwnProperty.call(document, "changeTrackingMode")
      // 恒为 false，旧的「能力检查」因此永远判定为不支持。
      get changeTrackingMode() {
        if (revision.readThrows) throw new Error("GeneralException: changeTrackingMode unreadable");
        if (!this._modeLoaded) throw new PropertyNotLoadedError("changeTrackingMode");
        return revision.mode;
      }

      set changeTrackingMode(value) {
        if (revision.setThrows || (revision.setThrowsAfterFirst && state.modeSetCount >= 1)) {
          throw new Error(revision.setThrowsMessage);
        }
        context._queue.push({
          kind: "modeSet",
          apply() {
            state.modeSetCount += 1;
            events.push({ t: "mode:set", value: String(value) });
            if (!revision.ignoreSet) revision.mode = String(value);
          },
        });
      }
    }

    const documentProxy = new DocumentProxy();
    const bodyProxy = {
      search(needle, searchOpts = {}) {
        state.searchCount += 1;
        const collection = {
          _items: null,
          _requested: false,
          _loaded: false,
          load() {
            collection._requested = true;
            return collection;
          },
          get items() {
            if (!collection._loaded) throw new PropertyNotLoadedError("items");
            return collection._items;
          },
        };
        context._queue.push({
          kind: "read",
          resolve() {
            let occurrences = findOccurrences(text, String(needle), searchOpts);
            if (options.recheckReturnsEmpty && state.appliedWriteCount > 0) occurrences = [];
            collection._items = occurrences.map((occurrence) => createRange(occurrence.start, occurrence.end));
            collection._loaded = collection._requested;
            events.push({ t: "search", needle: String(needle), count: collection._items.length });
          },
        });
        return collection;
      },
    };
    // 生产代码通过 context.document.body.search 访问正文；body 作为自有属性挂到文档代理上
    // （changeTrackingMode 仍然只在原型上，用于复现旧 hasOwnProperty 能力检查失效）。
    documentProxy.body = bodyProxy;
    context.document = documentProxy;
    context.body = bodyProxy;
    documents.push(documentProxy);
    return context;
  }

  const Word = {
    InsertLocation: {
      replace: INSERT_REPLACE,
      start: "Start",
      end: "End",
      before: "Before",
      after: "After",
    },
    async run(callback) {
      state.runCount += 1;
      const context = createContext();
      events.push({ t: "run:start", index: state.runCount });
      try {
        const result = await callback(context);
        if (context._queue.length) await context.sync();
        events.push({ t: "run:end", index: state.runCount });
        return result;
      } catch (error) {
        // 宿主语义：回调抛错时丢弃队列，不提交任何排队操作。
        context._queue.length = 0;
        events.push({ t: "run:throw", index: state.runCount, code: error?.code, message: error?.message });
        throw error;
      }
    },
  };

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
    Word,
    Excel: {},
    fetch: async () => {
      throw new Error("network disabled in test");
    },
    setTimeout: (fn) => {
      void fn;
      return 0;
    },
    clearTimeout: () => {},
    setInterval: () => 0,
    clearInterval: () => {},
    crypto: { randomUUID: () => "00000000-0000-4000-8000-000000000000" },
    console,
  };
  const context = vm.createContext(sandbox);
  vm.runInContext(TASKPANE_SOURCE, context, { filename: "taskpane.js" });
  vm.runInContext("globalThis.__api = { wordReplaceTextBatch, wordReplaceTextTracked };", context);
  const api = sandbox.__api;

  return {
    api,
    events,
    state,
    documents,
    getText: () => text,
    getMode: () => revision.mode,
    writes: () => events.filter((event) => event.t === "write"),
  };
}

function batchItems(count, { prefix = "T", replaceWith = "R" } = {}) {
  // 固定宽度编号，避免 "T1" 成为 "T10" 的子串而制造真实交叠。
  return Array.from({ length: count }, (_, index) => {
    const tag = String(index).padStart(2, "0");
    return {
      opId: `op-${tag}`,
      findText: `${prefix}${tag}`,
      replaceText: `${replaceWith}${tag}`,
    };
  });
}

async function expectReject(promise) {
  try {
    const result = await promise;
    assert.fail(`expected rejection, got ${JSON.stringify(result)}`);
  } catch (error) {
    if (error instanceof assert.AssertionError) throw error;
    return error;
  }
  return null;
}

function assertZeroBodyWrites(harness, before) {
  assert.equal(harness.state.queuedWriteCount, 0, "失败路径不得排队任何正文写入");
  assert.equal(harness.state.appliedWriteCount, 0, "失败路径不得提交任何正文写入");
  assert.equal(harness.getText(), before, "失败路径不得改动正文");
}

// ---------------------------------------------------------------------------
// 修订授权
// ---------------------------------------------------------------------------

test("显式要求修订且当前未开启：必须设置 TrackAll 并回读确认，结束后恢复原模式", async () => {
  const harness = createWordHarness({ text: "alpha beta gamma", revisionMode: "Off" });
  const result = await harness.api.wordReplaceTextBatch({
    trackRevisions: true,
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.ok, true);
  assert.equal(result.verification.status, "passed");
  assert.equal(result.revision.originalMode, "Off");
  assert.equal(result.revision.changed, true);
  assert.equal(result.revision.mode, "TrackAll");
  assert.equal(result.revisionRestore.ok, true);
  assert.equal(result.revisionRestore.restoredMode, "Off");
  assert.equal(harness.getMode(), "Off", "批次结束后必须恢复用户原修订模式");
  assert.equal(harness.getText(), "ALPHA beta gamma");
  const modeSets = harness.events.filter((event) => event.t === "mode:set").map((event) => event.value);
  assert.deepEqual(modeSets, ["TrackAll", "Off"], "只允许开启一次并恢复一次");
});

test("未请求修订时必须继承用户模式，不得擅改 changeTrackingMode", async () => {
  const harness = createWordHarness({ text: "alpha beta", revisionMode: "Off" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.ok, true);
  assert.equal(result.revision.originalMode, "Off");
  assert.equal(result.revision.changed, false);
  assert.equal(result.revisionRestore, undefined, "未改模式就不需要恢复");
  assert.equal(harness.state.modeSetCount, 0, "不得擅自开启或关闭修订");
  assert.equal(harness.getMode(), "Off");
});

test("用户已开启修订时不得关闭、不得重复设置", async () => {
  const harness = createWordHarness({ text: "alpha beta", revisionMode: "TrackAll" });
  const result = await harness.api.wordReplaceTextBatch({
    trackRevisions: true,
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.ok, true);
  assert.equal(result.revision.originalMode, "TrackAll");
  assert.equal(result.revision.changed, false);
  assert.equal(result.revisionRestore, undefined);
  assert.equal(harness.state.modeSetCount, 0);
  assert.equal(harness.getMode(), "TrackAll", "原有修订不得被关闭");
});

test("changeTrackingMode 定义在原型上时，旧的 hasOwnProperty 判定失效；新实现必须仍能授权", async () => {
  const harness = createWordHarness({ text: "alpha", revisionMode: "Off" });
  const result = await harness.api.wordReplaceTextBatch({
    trackRevisions: true,
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  const documentProxy = harness.documents[0];
  assert.equal(
    Object.prototype.hasOwnProperty.call(documentProxy, "changeTrackingMode"),
    false,
    "Office 代理对象没有自有 changeTrackingMode，旧能力检查会误判为不支持",
  );
  assert.equal(result.ok, true);
  assert.equal(result.revision.mode, "TrackAll");
  assert.equal(harness.state.modeSetCount, 2);
});

test("文档锁定：设置修订抛错必须零正文写入并抛结构化错误", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({
    text: before,
    revisionMode: "Off",
    revision: { setThrows: true, setThrowsMessage: "GeneralException: document is protected" },
  });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      trackRevisions: true,
      items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
    }),
  );

  assert.equal(error.code, "REVISION_MODE_SET_FAILED");
  assertZeroBodyWrites(harness, before);
  assert.equal(harness.getMode(), "Off");
});

test("宿主不支持 changeTrackingMode（load 抛错）必须整批拒绝", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({ text: before, revision: { loadThrows: true } });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      trackRevisions: true,
      items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
    }),
  );

  assert.equal(error.code, "REVISION_MODE_UNSUPPORTED");
  assertZeroBodyWrites(harness, before);
});

test("修订模式读回抛错必须整批拒绝（能力检查不能用属性探测）", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({ text: before, revision: { readThrows: true } });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({ items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }] }),
  );

  assert.equal(error.code, "REVISION_MODE_UNSUPPORTED");
  assertZeroBodyWrites(harness, before);
});

test("设置无效（宿主静默忽略赋值）必须回读确认失败并零写入", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({
    text: before,
    revisionMode: "Off",
    revision: { ignoreSet: true },
  });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      trackRevisions: true,
      items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
    }),
  );

  assert.equal(error.code, "REVISION_MODE_CONFIRM_FAILED");
  assertZeroBodyWrites(harness, before);
});

test("恢复原模式失败必须单独报错，不得吞掉", async () => {
  const harness = createWordHarness({
    text: "alpha beta",
    revisionMode: "Off",
    revision: { setThrowsAfterFirst: true },
  });
  const result = await harness.api.wordReplaceTextBatch({
    trackRevisions: true,
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.verification.ok, true, "正文写入与末验本身通过");
  assert.equal(result.revisionRestore.ok, false, "恢复失败必须如实上报");
  assert.equal(result.revisionRestore.error.code, "REVISION_MODE_RESTORE_FAILED");
  assert.equal(result.ok, false, "恢复失败必须让整批 ok 为 false");
  assert.equal(result.blocksOk, false);
});

// ---------------------------------------------------------------------------
// 预检完整性与目标解析
// ---------------------------------------------------------------------------

test("12 个不同目标全部替换并通过完整末验", async () => {
  const text = batchItems(12).map((item) => item.findText).join(" ");
  const harness = createWordHarness({ text });
  const result = await harness.api.wordReplaceTextBatch({ items: batchItems(12) });

  assert.equal(result.itemCount, 12);
  assert.equal(result.replacedCount, 12);
  assert.equal(result.ok, true);
  assert.equal(result.verification.status, "passed");
  assert.equal(result.verification.expectedCount, 12);
  assert.equal(result.verification.checkedCount, 12);
  assert.equal(result.verification.mismatchCount, 0);
  assert.equal(result.verification.unknownCount, 0);
  assert.equal(result.verification.itemChecks.length, 12);
  for (const check of result.verification.itemChecks) {
    assert.equal(check.status, "passed");
    assert.equal(check.expectedRemaining, 0);
    assert.equal(check.actualRemaining, 0);
  }
  assert.equal(harness.getText(), batchItems(12).map((item) => item.replaceText).join(" "));
  assert.equal(harness.state.runCount, 1, "必须保持单次 Word.run 的批量结构");
});

test("缺第 12 项（未命中）必须整批零写入", async () => {
  const items = batchItems(12);
  const text = items.slice(0, 11).map((item) => item.findText).join(" ");
  const harness = createWordHarness({ text });
  const error = await expectReject(harness.api.wordReplaceTextBatch({ items }));

  assert.equal(error.code, "NO_MATCH");
  assert.equal(error.details.itemIndex, 11);
  assertZeroBodyWrites(harness, text);
});

test("未命中零写：单个目标不存在时不得写入任何正文", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({ items: [{ opId: "a", findText: "gamma", replaceText: "X" }] }),
  );

  assert.equal(error.code, "NO_MATCH");
  assertZeroBodyWrites(harness, before);
});

test("重复词指定第 2 处（occurrence 0-based=1）只替换该处，剩余计数复核通过", async () => {
  const harness = createWordHarness({ text: "dup dup dup" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "dup", replaceText: "DUP", occurrence: 1, matchCase: true }],
  });

  assert.equal(result.replacedCount, 1);
  assert.equal(harness.getText(), "dup DUP dup");
  assert.equal(result.ok, true);
  const check = result.verification.itemChecks[0];
  assert.equal(check.matchedCount, 3);
  assert.equal(check.replacedCount, 1);
  assert.equal(check.expectedRemaining, 2);
  assert.equal(check.actualRemaining, 2);
  assert.equal(check.status, "passed");
});

test("occurrence 越界必须整批零写入", async () => {
  const before = "dup dup";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [{ opId: "a", findText: "dup", replaceText: "DUP", occurrence: 5 }],
    }),
  );

  assert.equal(error.code, "OCCURRENCE_OUT_OF_RANGE");
  assertZeroBodyWrites(harness, before);
});

test("occurrence 非整数必须整批零写入", async () => {
  const before = "dup dup";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [{ opId: "a", findText: "dup", replaceText: "DUP", occurrence: "1.5" }],
    }),
  );

  assert.equal(error.code, "OCCURRENCE_OUT_OF_RANGE");
  assertZeroBodyWrites(harness, before);
});

test("expectedCount 与解析结果不符必须整批零写入", async () => {
  const before = "dup dup";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [{ opId: "a", findText: "dup", replaceText: "DUP", expectedCount: 5 }],
    }),
  );

  assert.equal(error.code, "EXPECTED_COUNT_MISMATCH");
  assertZeroBodyWrites(harness, before);
});

test("maxReplacements 非正整数必须整批零写入", async () => {
  const before = "dup dup";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [{ opId: "a", findText: "dup", replaceText: "DUP", maxReplacements: 0 }],
    }),
  );

  assert.equal(error.code, "INVALID_ARGUMENT");
  assertZeroBodyWrites(harness, before);
});

test("命中数达完整性上限时必须拒绝整批（无法证明查找完整）", async () => {
  const before = "A".repeat(1000);
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({ items: [{ opId: "a", findText: "A", replaceText: "B" }] }),
  );

  assert.equal(error.code, "SEARCH_COMPLETENESS_UNPROVEN");
  assertZeroBodyWrites(harness, before);
});

// ---------------------------------------------------------------------------
// 交叠判定必须来自宿主位置关系
// ---------------------------------------------------------------------------

test("局部交叠必须由 compareLocationWith 判定并整批零写入", async () => {
  const before = "ABCDE";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [
        { opId: "a", findText: "ABC", replaceText: "x" },
        { opId: "b", findText: "BCD", replaceText: "y" },
      ],
    }),
  );

  assert.equal(error.code, "OVERLAPPING_BATCH_TARGET");
  assert.equal(error.details.relation, "Overlaps");
  assert.equal(harness.state.compareCallCount, 1, "必须真实调用宿主位置比较");
  assertZeroBodyWrites(harness, before);
});

test("宿主不支持 compareLocationWith 时必须整批拒绝，不得退回按词判断", async () => {
  const before = "ABCDE";
  const harness = createWordHarness({ text: before, compareLocationWith: false });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [
        { opId: "a", findText: "ABC", replaceText: "x" },
        { opId: "b", findText: "BCD", replaceText: "y" },
      ],
    }),
  );

  assert.equal(error.code, "OVERLAP_CHECK_UNSUPPORTED");
  assertZeroBodyWrites(harness, before);
});

test("目标对数量超过可靠判定上限时必须整批拒绝并说明原因", async () => {
  const items = batchItems(90);
  const text = items.map((item) => item.findText).join(" ");
  const harness = createWordHarness({ text });
  const error = await expectReject(harness.api.wordReplaceTextBatch({ items }));

  assert.equal(error.code, "OVERLAP_CHECK_LIMIT_EXCEEDED");
  assert.equal(error.details.pairCount, (90 * 89) / 2);
  assert.equal(harness.state.compareCallCount, 0, "超限时不得发起不可靠的逐对比较");
  assertZeroBodyWrites(harness, text);
});

test("相邻但不交叠的目标必须放行", async () => {
  const harness = createWordHarness({ text: "ABCD" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [
      { opId: "a", findText: "AB", replaceText: "x" },
      { opId: "b", findText: "CD", replaceText: "y" },
    ],
  });

  assert.equal(result.ok, true);
  assert.equal(harness.getText(), "xy");
  assert.equal(result.overlapCheck.pairCount, 1);
  assert.equal(result.overlapCheck.compared, 1);
});

// ---------------------------------------------------------------------------
// 写入与长度变化
// ---------------------------------------------------------------------------

test("替换为空（删除）必须验证目标消失与剩余计数", async () => {
  const harness = createWordHarness({ text: "x|drop|y|drop|z" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "drop", replaceText: "" }],
  });

  assert.equal(harness.getText(), "x||y||z");
  assert.equal(result.ok, true);
  const check = result.verification.itemChecks[0];
  assert.equal(check.matchedCount, 2);
  assert.equal(check.replacedCount, 2);
  assert.equal(check.expectedRemaining, 0);
  assert.equal(check.actualRemaining, 0);
  assert.equal(result.verification.status, "passed");
});

test("长度变化（变长与变短）后后续目标偏移必须正确", async () => {
  const harness = createWordHarness({ text: "one two three four" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [
      { opId: "a", findText: "one", replaceText: "ONE-ONE-ONE" },
      { opId: "b", findText: "two", replaceText: "2" },
      { opId: "c", findText: "four", replaceText: "FOUR" },
    ],
  });

  assert.equal(result.ok, true);
  assert.equal(harness.getText(), "ONE-ONE-ONE 2 three FOUR");
  assert.equal(result.verification.checkedCount, 3);
});

test("文档里已存在同名新词时不得据此误判成功", async () => {
  const harness = createWordHarness({ text: "OLD and NEW" });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "OLD", replaceText: "NEW" }],
  });

  assert.equal(harness.getText(), "NEW and NEW");
  assert.equal(result.ok, true);
  const check = result.verification.itemChecks[0];
  assert.equal(check.expectedRemaining, 0);
  assert.equal(check.actualRemaining, 0);
});

test("写入被宿主静默丢弃时末验必须判定失败（不得回显输入当作成功）", async () => {
  const harness = createWordHarness({ text: "alpha beta", dropWrites: true });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.verification.ok, false);
  assert.equal(result.verification.status, "mismatch");
  assert.equal(result.ok, false);
  assert.equal(result.blocksOk, false);
  assert.equal(result.verification.mismatchCount >= 1, true);
  assert.equal(harness.getText(), "alpha beta");
});

test("剩余命中数复核不符必须判定失败", async () => {
  const harness = createWordHarness({ text: "dup dup", recheckReturnsEmpty: true });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "dup", replaceText: "DUP", occurrence: 0, matchCase: true }],
  });

  assert.equal(result.verification.ok, false);
  assert.equal(result.verification.status, "mismatch");
  assert.equal(result.ok, false);
  assert.equal(result.verification.itemChecks[0].status, "mismatch");
  assert.equal(result.verification.itemChecks[0].expectedRemaining, 1);
  assert.equal(result.verification.itemChecks[0].actualRemaining, 0);
});

test("读回不可得必须记 unknown、整批 ok:false，且不得自动重试", async () => {
  const harness = createWordHarness({ text: "alpha beta", rangeTextThrowsAfterWrite: true });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.verification.status, "unknown");
  assert.equal(result.verification.ok, false);
  assert.equal(result.verification.unknownCount >= 1, true);
  assert.equal(result.ok, false);
  assert.equal(harness.state.writeSyncCount, 1, "unknown 不得触发自动重试写入");
  assert.equal(harness.state.appliedWriteCount, 1);
});

test("修订开启时读回与完整替换文不一致必须记 unknown 而非通过", async () => {
  const harness = createWordHarness({
    text: "alpha beta",
    revisionMode: "TrackAll",
    rangeTextOverride: (range, live) => `${live}<ins>`,
  });
  const result = await harness.api.wordReplaceTextBatch({
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.verification.status, "unknown");
  assert.equal(result.verification.ok, false);
  assert.equal(result.ok, false);
});

test("写到一半断链必须抛出错误，不得声称成功", async () => {
  const harness = createWordHarness({
    text: "one two three",
    breakWriteSync: { afterWrites: 1 },
  });
  const error = await expectReject(
    harness.api.wordReplaceTextBatch({
      items: [
        { opId: "a", findText: "one", replaceText: "ONE" },
        { opId: "b", findText: "two", replaceText: "TWO" },
        { opId: "c", findText: "three", replaceText: "THREE" },
      ],
    }),
  );

  assert.match(String(error.message), /SyncFailed/);
  assert.equal(harness.state.appliedWriteCount, 1, "宿主只提交了部分写入");
});

test("verifyAfterBatch=false 不得让 blocksOk 冒充通过", async () => {
  const harness = createWordHarness({ text: "alpha beta" });
  const result = await harness.api.wordReplaceTextBatch({
    verifyAfterBatch: false,
    items: [{ opId: "a", findText: "alpha", replaceText: "ALPHA" }],
  });

  assert.equal(result.verification.status, "not_requested");
  assert.equal(result.verification.ok, false);
  assert.equal(result.ok, false);
  assert.equal(result.blocksOk, false);
});

// ---------------------------------------------------------------------------
// word.replace_text_tracked
// ---------------------------------------------------------------------------

test("wordReplaceTextTracked：未命中必须抛结构化错误且零写入", async () => {
  const before = "alpha beta";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextTracked({ text: "gamma", replaceText: "X" }),
  );

  assert.equal(error.code, "NO_MATCH");
  assertZeroBodyWrites(harness, before);
});

test("wordReplaceTextTracked：替换并通过完整末验，修订模式不被擅改", async () => {
  const harness = createWordHarness({ text: "alpha beta", revisionMode: "Off" });
  const result = await harness.api.wordReplaceTextTracked({ text: "alpha", replaceText: "ALPHA" });

  assert.equal(result.ok, true);
  assert.equal(result.changedCount, 1);
  assert.equal(result.verification.status, "passed");
  assert.equal(harness.getText(), "ALPHA beta");
  assert.equal(harness.state.modeSetCount, 0);
  assert.equal(harness.getMode(), "Off");
});

test("wordReplaceTextTracked：显式修订时开启并在 finally 恢复", async () => {
  const harness = createWordHarness({ text: "alpha beta", revisionMode: "Off" });
  const result = await harness.api.wordReplaceTextTracked({
    text: "alpha",
    replaceText: "ALPHA",
    trackRevisions: true,
  });

  assert.equal(result.ok, true);
  assert.equal(result.revision.mode, "TrackAll");
  assert.equal(result.revisionRestore.ok, true);
  assert.equal(result.revisionRestore.restoredMode, "Off");
  assert.equal(harness.getMode(), "Off");
});

test("wordReplaceTextTracked：maxReplacements 非正整数必须零写入并抛结构化错误", async () => {
  const before = "dup dup";
  const harness = createWordHarness({ text: before });
  const error = await expectReject(
    harness.api.wordReplaceTextTracked({ text: "dup", replaceText: "DUP", maxReplacements: 0 }),
  );

  assert.equal(error.code, "INVALID_ARGUMENT");
  assertZeroBodyWrites(harness, before);
});

test("wordReplaceTextTracked：maxReplacements 生效且剩余计数复核通过", async () => {
  const harness = createWordHarness({ text: "dup dup dup" });
  const result = await harness.api.wordReplaceTextTracked({
    text: "dup",
    replaceText: "DUP",
    maxReplacements: 2,
    matchCase: true,
  });

  assert.equal(result.changedCount, 2);
  assert.equal(harness.getText(), "DUP DUP dup");
  assert.equal(result.ok, true);
  const check = result.verification.itemChecks[0];
  assert.equal(check.matchedCount, 3);
  assert.equal(check.replacedCount, 2);
  assert.equal(check.expectedRemaining, 1);
  assert.equal(check.actualRemaining, 1);
});

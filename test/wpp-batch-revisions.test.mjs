import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function createDocument(options = {}) {
  const state = {
    raw: options.text ?? '',
    originalRaw: null,
    trackRevisions: Boolean(options.trackRevisions),
    trackedReadback: options.trackedReadback || 'original',
    trackRevisionsSets: [],
    writes: [],
    revisionCount: options.revisionCount ?? 0,
    closed: false,
    corruptWrite: options.corruptWrite || null,
    externalEditAfterWrite: options.externalEditAfterWrite || null,
    throwOnWriteIndex: options.throwOnWriteIndex ?? -1,
    throwOnReadAfterWrite: Boolean(options.throwOnReadAfterWrite),
    readCount: 0,
  };
  const visibleRaw = () => (state.trackRevisions && state.trackedReadback === 'original' ? (state.originalRaw ?? state.raw) : state.raw);
  const makeRange = (start, end) => {
    let findText = '';
    const range = {
      _start: start,
      _end: end,
      get Start() { return this._start; },
      get End() { return this._end; },
      get Text() {
        if (state.throwOnReadAfterWrite && state.writes.length > 0) throw new Error('host read failed');
        return visibleRaw().slice(this._start, this._end);
      },
      set Text(value) {
        const index = state.writes.length;
        if (state.throwOnWriteIndex >= 0 && index === state.throwOnWriteIndex) throw new Error('host write failed');
        const text = state.corruptWrite && state.corruptWrite.writeIndex === index ? state.corruptWrite.text : String(value ?? '');
        state.raw = state.raw.slice(0, this._start) + text + state.raw.slice(this._end);
        this._end = this._start + text.length;
        state.writes.push({ start: this._start, end: this._end, requested: String(value ?? ''), written: text });
        // Simulate a concurrent external edit landing right after this write, so
        // ranges planned earlier no longer describe the text they were planned for.
        if (state.externalEditAfterWrite && state.writes.length === state.externalEditAfterWrite.writeIndex + 1) {
          state.raw = state.externalEditAfterWrite.text;
        }
      },
      Duplicate() { return makeRange(this._start, this._end); },
      Select() {},
      Cells: { Count: 0 },
      Find: {
        ClearFormatting() {},
        get Text() { return findText; },
        set Text(value) { findText = String(value ?? ''); },
        Forward: true,
        Wrap: 0,
        MatchCase: false,
        MatchWholeWord: false,
        Execute() {
          const index = state.raw.indexOf(findText, range._start);
          if (index < 0 || index + findText.length > range._end) return false;
          range._start = index;
          range._end = index + findText.length;
          return true;
        },
      },
    };
    return range;
  };
  const document = {
    get Content() { return makeRange(0, state.raw.length); },
    Range(start, end) { return makeRange(start, end); },
    Revisions: { get Count() { return state.revisionCount; } },
    get TrackRevisions() { return state.trackRevisions; },
    set TrackRevisions(value) {
      state.trackRevisionsSets.push(Boolean(value));
      state.trackRevisions = Boolean(value);
      if (state.trackRevisions) state.originalRaw = state.raw;
    },
    Activate() { app.ActiveDocument = document; },
    Close() { state.closed = true; },
    Saved: true,
  };
  const app = { ActiveDocument: document, ActiveWindow: { View: { RevisionsView: 0, ShowRevisionsAndComments: true, ShowInsertionsAndDeletions: true } } };
  app.Documents = {
    Add() {
      const temp = createDocument({ text: '', trackedReadback: state.trackedReadback });
      temp.activate = () => { app.ActiveDocument = temp.document; };
      app.ActiveDocument = temp.document;
      return temp.document;
    },
  };
  return { state, document, app, makeRange };
}

function runtime(options = {}) {
  const created = createDocument(options);
  const context = vm.createContext({
    location: { origin: 'http://127.0.0.1:40260' },
    console: { error() {} },
    setTimeout,
    clearTimeout,
    crypto: { randomUUID: () => 'uuid' },
  });
  vm.runInContext(source, context);
  context.Application = created.app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { ...created, run, context };
}

test('wpp.replace_text_batch refuses to write when TrackRevisions is on and final-view readback cannot be proven', () => {
  const r = runtime({ text: '开头目标一目标二结尾', trackRevisions: true, trackedReadback: 'original' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标一", replaceText: "1．目标一" }], verifyAfterBatch: true })');
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'REVISION_VIEW_UNVERIFIABLE');
  assert.equal(r.state.raw, '开头目标一目标二结尾');
  assert.equal(r.state.writes.length, 0);
  assert.deepEqual(r.state.trackRevisionsSets, []);
  assert.equal(r.document.TrackRevisions, true);
});

test('wpp.replace_text_batch never toggles TrackRevisions and keeps the document mode when verification is possible', () => {
  const r = runtime({ text: '开头目标一目标二结尾', trackRevisions: true, trackedReadback: 'final', revisionCount: 3 });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标一", replaceText: "1．目标一" }, { findText: "目标二", replaceText: "11．目标二" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.replacedCount, 2);
  assert.equal(out.verification.status, 'passed', JSON.stringify(out.verification));
  assert.equal(out.verification.ok, true);
  assert.equal(out.blocksOk, true);
  assert.equal(out.trackChangesTemporarilyDisabled, undefined);
  assert.equal(out.revisionMode.trackChangesBefore, true);
  assert.equal(out.revisionMode.trackChangesAfter, true);
  assert.equal(out.revisionMode.modeChanged, false);
  assert.equal(out.revisionMode.revisionCountBefore, 3);
  assert.equal(out.revisionMode.revisionCountAfter, 3);
  assert.deepEqual(r.state.trackRevisionsSets, []);
  assert.equal(r.document.TrackRevisions, true);
  assert.equal(r.state.raw, '开头1．目标一11．目标二结尾');
});

test('wpp.replace_text_batch writes normally when TrackRevisions is off', () => {
  const r = runtime({ text: '开头目标一目标二结尾' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标一", replaceText: "1．目标一" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verification.status, 'passed');
  assert.equal(out.revisionMode.trackChangesBefore, false);
  assert.equal(out.revisionMode.modeChanged, false);
  assert.deepEqual(r.state.trackRevisionsSets, []);
  assert.equal(r.state.raw, '开头1．目标一目标二结尾');
});

test('wpp.replace_text_batch rejects the whole batch when target search cannot prove completeness', () => {
  const r = runtime({ text: '目标目标目标' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标", replaceText: "X", occurrence: "all", maxResults: 2 }], verifyAfterBatch: true })');
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'TARGET_SEARCH_INCOMPLETE');
  assert.equal(r.state.writes.length, 0);
  assert.equal(r.state.raw, '目标目标目标');
});

test('wpp.replace_text_batch writes nothing when one of twelve targets is missing', () => {
  const text = Array.from({ length: 12 }, (_, i) => `T${i + 1}`).join('|');
  const r = runtime({ text });
  const items = Array.from({ length: 12 }, (_, i) => ({ findText: `T${i + 1}`, replaceText: `R${i + 1}` }));
  items[11] = { findText: 'T12-MISSING', replaceText: 'R12' };
  const out = r.run(`wpsConnectorWppReplaceTextBatch({ items: ${JSON.stringify(items)}, verifyAfterBatch: true })`);
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'TEXT_NOT_FOUND');
  assert.equal(r.state.writes.length, 0);
  assert.equal(r.state.raw, text);
});

test('wpp.replace_text_batch replaces only the requested occurrence of a repeated word', () => {
  const r = runtime({ text: '重复|重复|重复' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "重复", replaceText: "X", occurrence: 2 }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.replacedCount, 1);
  assert.equal(r.state.raw, '重复|X|重复');
  assert.equal(out.verification.status, 'passed', JSON.stringify(out.verification));
});

test('wpp.replace_text_batch rejects overlapping targets with zero writes', () => {
  const r = runtime({ text: 'ABCDEF' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "ABCD", replaceText: "1" }, { findText: "CDEF", replaceText: "2" }], verifyAfterBatch: true })');
  assert.equal(out.__error, true, JSON.stringify(out));
  assert.equal(out.code, 'OVERLAPPING_REPLACEMENTS');
  assert.equal(r.state.writes.length, 0);
  assert.equal(r.state.raw, 'ABCDEF');
});

test('wpp.replace_text_batch verifies deletion by target disappearance and adjacent context', () => {
  const r = runtime({ text: '前中间后' });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "中间", replaceText: "" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(r.state.raw, '前后');
  assert.equal(out.verification.status, 'passed', JSON.stringify(out.verification));
  assert.ok(out.verification.contextChecks.every((check) => check.ok), JSON.stringify(out.verification.contextChecks));
  assert.ok(out.verification.countChecks.every((check) => check.ok), JSON.stringify(out.verification.countChecks));
});

test('wpp.replace_text_batch reports a mismatch when the host wrote a wrong tail and never retries', () => {
  const r = runtime({ text: '甲乙丙', corruptWrite: { writeIndex: 0, text: '甲乙丙WRONG' } });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "乙", replaceText: "乙二" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verification.ok, false);
  assert.equal(out.verification.status, 'mismatch');
  assert.equal(out.blocksOk, false);
  assert.equal(r.state.writes.length, 1);
});

test('wpp.replace_text_batch does not mistake a pre-existing new word for a successful write', () => {
  const r = runtime({ text: '新词旧词新词', corruptWrite: { writeIndex: 0, text: '新词旧词新词' } });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "旧词", replaceText: "新词" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verification.ok, false, JSON.stringify(out.verification));
  assert.equal(out.blocksOk, false);
});

test('wpp.replace_text_batch reports a broken write chain without retrying and still verifies applied targets', () => {
  const r = runtime({ text: '甲乙丙', throwOnWriteIndex: 1 });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "甲", replaceText: "A" }, { findText: "丙", replaceText: "C" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.status, 'write_aborted');
  assert.equal(out.blocksOk, false);
  assert.equal(out.replacedCount, 1);
  // Descending order writes the later target first; the failing second write is
  // never retried, so exactly one host write happened.
  assert.equal(r.state.writes.length, 1);
  assert.equal(r.state.raw, '甲乙C');
  assert.equal(out.error.code, 'HOST_UNSUPPORTED');
  assert.equal(out.verification.ok, false, JSON.stringify(out.verification));
});

test('wpp.replace_text_batch reports unknown verification when read-back is impossible and never retries', () => {
  const r = runtime({ text: '甲乙', throwOnReadAfterWrite: true });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "甲", replaceText: "A" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verification.status, 'unknown');
  assert.equal(out.verification.ok, false);
  assert.equal(out.blocksOk, false);
  assert.equal(r.state.writes.length, 1);
});

test('wpp.replace_text_batch stops before writing a target whose text changed after planning', () => {
  const r = runtime({ text: '甲乙丙', externalEditAfterWrite: { writeIndex: 0, text: 'X甲乙C' } });
  const out = r.run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "甲", replaceText: "A" }, { findText: "丙", replaceText: "C" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.status, 'stopped_before_write');
  assert.equal(out.blocksOk, false, JSON.stringify(out));
  assert.equal(out.stopped.length, 1);
  assert.equal(out.stopped[0].reason, 'TARGET_CHANGED');
  // The later target was written, then a concurrent edit landed and the earlier
  // target was refused before any write of its own.
  assert.equal(r.state.writes.length, 1);
  assert.equal(r.state.raw, 'X甲乙C');
  assert.equal(out.verification.ok, false, JSON.stringify(out.verification));
});

test('wpp.replace_between_anchors verifies the replaced region with context instead of a prefix include', () => {
  const r = runtime({ text: '前锚A中间内容尾锚后' });
  const out = r.run('wpsConnectorWppReplaceBetweenAnchors({ startAnchorText: "锚A", endAnchorText: "尾锚", replacementText: "新内容", verifyVisibleText: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(r.state.raw, '前锚A新内容尾锚后');
  assert.equal(out.verification.ok, true, JSON.stringify(out.verification));
  assert.equal(out.verification.status, 'passed');
  assert.ok(Array.isArray(out.verification.contextChecks));
  assert.ok(Array.isArray(out.verification.anchorChecks));
  assert.equal(out.verification.containsReplacement, undefined);
});

test('wpp.replace_between_anchors fails verification when the host wrote a wrong tail', () => {
  const r = runtime({ text: '前锚A中间内容尾锚后', corruptWrite: { writeIndex: 0, text: '前锚A新内容尾锚后WRONG' } });
  const out = r.run('wpsConnectorWppReplaceBetweenAnchors({ startAnchorText: "锚A", endAnchorText: "尾锚", replacementText: "新内容", verifyVisibleText: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.verification.ok, false, JSON.stringify(out.verification));
  assert.equal(out.verification.status, 'mismatch');
});

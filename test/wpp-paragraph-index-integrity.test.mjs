import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function sandbox() {
  const context = vm.createContext({
    location: { origin: 'http://127.0.0.1:40260' },
    console: { error() {} },
    setTimeout,
    clearTimeout,
    crypto: { randomUUID: () => 'uuid' },
  });
  vm.runInContext(source, context);
  return context;
}

function runner(context) {
  return (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
}

function structureCollection(value) {
  if (value === null) return undefined;
  if (value === 'count-unavailable') return { get Count() { return undefined; } };
  return { Count: value };
}

function paragraphOffsets(texts) {
  const offsets = [];
  let cursor = 0;
  for (const text of texts) {
    offsets.push({ start: cursor, end: cursor + text.length + 1 });
    cursor += text.length + 1;
  }
  return offsets;
}

// Read-only document whose Content.Text may disagree with the native paragraph
// collection, which is exactly the drift the paragraph-index guard must detect.
function readDocument({ nativeTexts, contentText, structure = {}, itemThrows = {} }) {
  const state = { contentTextReads: 0, itemCalls: 0, itemCallsByIndex: [] };
  const counts = { tables: 0, omaths: 0, fields: 0, revisions: 0, ...structure };
  const offsets = paragraphOffsets(nativeTexts);
  const nativeRaw = nativeTexts.join('\r') + '\r';
  const makeRange = (start, end) => ({
    Start: start,
    End: end,
    get Text() { return nativeRaw.slice(start, end); },
    Style: '正文',
    ParagraphFormat: {},
    Font: {},
    Information: () => false,
    Cells: { Count: 0 },
    Duplicate() { return makeRange(start, end); },
  });
  const paragraphs = {
    get Count() { return nativeTexts.length; },
    Item(index) {
      state.itemCalls += 1;
      state.itemCallsByIndex.push(index);
      if (itemThrows[index]) throw new Error(itemThrows[index]);
      const offset = offsets[index - 1];
      if (!offset) throw new Error('paragraph not found: ' + index);
      return { Range: makeRange(offset.start, offset.end) };
    },
  };
  const document = {
    Paragraphs: paragraphs,
    Tables: structureCollection(counts.tables),
    OMaths: structureCollection(counts.omaths),
    Fields: structureCollection(counts.fields),
    Revisions: structureCollection(counts.revisions),
    Content: {
      get Text() { state.contentTextReads += 1; return contentText; },
      Start: 0,
    },
    Range: (start = 0, end = nativeRaw.length) => makeRange(start, end),
    TrackRevisions: false,
  };
  for (const key of ['Tables', 'OMaths', 'Fields', 'Revisions']) {
    if (document[key] === undefined) delete document[key];
  }
  return { state, document, nativeRaw };
}

function fixture399() {
  const nativeTexts = [];
  for (let i = 1; i <= 399; i += 1) nativeTexts.push(`第${i}段`);
  nativeTexts[88] = '民法典第九十条';
  nativeTexts[89] = '城市房地产管理法';
  nativeTexts[95] = '商标法';
  nativeTexts[98] = '权属依据';
  nativeTexts[398] = '末段';
  return nativeTexts;
}

function cleanContent(nativeTexts) {
  return nativeTexts.join('\r') + '\r';
}

test('wpp.range_context assigns a paragraph boundary to the following paragraph', () => {
  const nativeTexts = ['第一段', '第二段'];
  const { document } = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts) });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const atBoundary = run('wpsConnectorWppRangeContext(Application.ActiveDocument.Range(4, 4))');
  assert.equal(atBoundary.paragraphIndex, 2);
});

test('wpp.range_context maps a document-end caret to the final paragraph', () => {
  const nativeTexts = ['第一段', '第二段'];
  const { document } = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts) });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const atDocumentEnd = run('wpsConnectorWppRangeContext(Application.ActiveDocument.Range(8, 8))');
  assert.equal(atDocumentEnd.paragraphIndex, 2);
});

// Same piece count as the native collection, but one paragraph gained an extra
// split and two paragraphs lost the mark between them: the historical 398/399
// drift that a count-only check cannot see.
function shiftedContent(nativeTexts) {
  const parts = [...nativeTexts];
  parts.splice(88, 0, '公式内部换行');
  const merged = parts[200] + parts[201];
  parts.splice(200, 2, merged);
  return parts.join('\r') + '\r';
}

test('wpp.list_paragraphs proves the split against native paragraphs on a clean 399-paragraph document', () => {
  const nativeTexts = fixture399();
  const { state, document } = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts) });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const out = run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], startIndex: 89, endIndex: 100, maxCount: 50 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, true, JSON.stringify(out.fastPathReason));
  assert.equal(out.fastPathProof.samplingIsDetectionOnly, true);
  assert.deepEqual(out.fastPathProof.structure, { tables: 0, omaths: 0, fields: 0, revisions: 0 });
  assert.deepEqual(out.paragraphs.map((p) => p.index), [89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99, 100]);
  assert.deepEqual(out.paragraphs.map((p) => p.text), nativeTexts.slice(88, 100));
  assert.ok(out.paragraphs.every((p) => p.indexSource === 'content-text-split'));
  assert.equal(state.contentTextReads, 1);
  assert.ok(out.fastPathProof.sampledIndexes.includes(89));
  assert.ok(out.fastPathProof.sampledIndexes.includes(100));
  assert.ok(state.itemCalls <= out.fastPathProof.sampledIndexes.length);
});

test('wpp.list_paragraphs rejects a shifted split whose piece count still matches the paragraph count', () => {
  const nativeTexts = fixture399();
  const { document } = readDocument({ nativeTexts, contentText: shiftedContent(nativeTexts) });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const full = run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 500 })');
  assert.equal(full.fastPath, false);
  assert.equal(full.fallbackReason, 'boundary-mismatch:160', JSON.stringify(full.fallbackReason));
  assert.equal(full.fastPathReason, full.fallbackReason);

  const windowed = run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], startIndex: 89, endIndex: 100, maxCount: 50 })');
  assert.equal(windowed.fastPath, false);
  assert.equal(windowed.fallbackReason, 'boundary-mismatch:89', JSON.stringify(windowed.fallbackReason));
  assert.deepEqual(windowed.paragraphs.map((p) => p.text), nativeTexts.slice(88, 100));
  assert.ok(windowed.paragraphs.every((p) => p.indexSource === 'native'));
});

test('wpp.list_paragraphs never pads the split to reach the paragraph count', () => {
  const nativeTexts = fixture399();
  const contentText = nativeTexts.slice(0, 398).join('\r') + '\r';
  const { document } = readDocument({ nativeTexts, contentText });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const out = run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], startIndex: 396, endIndex: 399, maxCount: 10 })');
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'split-count-mismatch:398!=399');
  assert.deepEqual(out.paragraphs.map((p) => p.text), nativeTexts.slice(395, 399));
  assert.ok(out.paragraphs.every((p) => p.indexSource === 'native'));
});

test('wpp.list_paragraphs refuses the split when a structural collection is unavailable or non-empty', () => {
  const nativeTexts = ['第一段', '第二段', '第三段'];
  const contentText = cleanContent(nativeTexts);
  const cases = [
    [{ tables: null }, 'unprovable-structure:tables-unavailable'],
    [{ omaths: null }, 'unprovable-structure:omaths-unavailable'],
    [{ fields: 'count-unavailable' }, 'unprovable-structure:fields-count-unavailable'],
    [{ revisions: null }, 'unprovable-structure:revisions-unavailable'],
    [{ tables: 1 }, 'unsupported-structure:tables:1'],
    [{ omaths: 2 }, 'unsupported-structure:omaths:2'],
    [{ fields: 1 }, 'unsupported-structure:fields:1'],
    [{ revisions: 3 }, 'unsupported-structure:revisions:3'],
  ];
  for (const [structure, reason] of cases) {
    const { document } = readDocument({ nativeTexts, contentText, structure });
    const context = sandbox();
    context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
    const out = runner(context)('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
    assert.equal(out.fastPath, false, reason);
    assert.equal(out.fallbackReason, reason);
    assert.deepEqual(out.paragraphs.map((p) => p.text), nativeTexts);
    assert.ok(out.paragraphs.every((p) => p.indexSource === 'native'));
  }
});

test('wpp.list_paragraphs refuses the split when Content.Text carries host control characters', () => {
  const nativeTexts = ['第一段', '第二段', '第三段'];
  const contentText = '第一段\r\x07第二段\r\x07\r\x07第三段\r';
  const { document } = readDocument({ nativeTexts, contentText });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const out = runner(context)('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'unsupported-structure:control-characters');
  assert.deepEqual(out.paragraphs.map((p) => p.text), nativeTexts);
});

test('wpp.list_paragraphs refuses the split when a sampled native paragraph cannot be read', () => {
  const nativeTexts = ['第一段', '第二段', '第三段'];
  const { document } = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts), itemThrows: { 3: 'host read failed' } });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const out = runner(context)('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.fastPath, false);
  assert.match(out.fallbackReason, /^boundary-read-failed:3:host read failed$/);
});

test('wpp.list_paragraphs re-reads the document on every call instead of caching a split', () => {
  const nativeTexts = ['第一段', '第二段', '第三段'];
  const doc = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts) });
  const context = sandbox();
  context.Application = { ActiveDocument: doc.document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const first = run('wpsConnectorWppListParagraphs({ fields: ["index", "text"], maxCount: 10 })');
  assert.equal(first.fastPath, true);
  assert.equal(first.paragraphs[1].text, '第二段');

  const mutated = readDocument({ nativeTexts: ['第一段', '第二段已改', '第三段'], contentText: '第一段\r第二段已改\r第三段\r' });
  context.Application = { ActiveDocument: mutated.document, ActiveWindow: { View: {} } };
  const second = run('wpsConnectorWppListParagraphs({ fields: ["index", "text"], maxCount: 10 })');
  assert.equal(second.fastPath, true);
  assert.equal(second.paragraphs[1].text, '第二段已改');
  assert.equal(doc.state.contentTextReads, 1);
  assert.equal(mutated.state.contentTextReads, 1);
});

function writeDocument(texts) {
  const state = { writes: [], formatSets: [] };
  const doc = { raw: texts.join('\r') + '\r' };
  const sync = () => { doc.texts = doc.raw.endsWith('\r') ? doc.raw.slice(0, -1).split('\r') : doc.raw.split('\r'); };
  sync();
  const offsets = () => paragraphOffsets(doc.texts);
  const makeRange = (start, end) => {
    const range = {
      _start: start,
      _end: end,
      get Start() { return this._start; },
      get End() { return this._end; },
      set End(value) { this._end = value; },
      get Text() { return doc.raw.slice(this._start, this._end); },
      set Text(value) {
        state.writes.push({ start: this._start, end: this._end, value: String(value) });
        doc.raw = doc.raw.slice(0, this._start) + String(value) + doc.raw.slice(this._end);
        this._end = this._start + String(value).length;
        sync();
      },
      Duplicate() { return makeRange(this._start, this._end); },
      Style: '正文',
      Font: {},
      Information: () => false,
      Cells: { Count: 0 },
      ParagraphFormat: new Proxy({}, {
        get(target, prop) { return target[prop]; },
        set(target, prop, value) { state.formatSets.push({ prop: String(prop), value }); target[prop] = value; return true; },
      }),
    };
    return range;
  };
  const document = {
    Paragraphs: {
      get Count() { return doc.texts.length; },
      Item(index) {
        const offset = offsets()[index - 1];
        if (!offset) throw new Error('paragraph not found: ' + index);
        return { Range: makeRange(offset.start, offset.end) };
      },
    },
    Tables: { Count: 0 },
    OMaths: { Count: 0 },
    Fields: { Count: 0 },
    Revisions: { Count: 0 },
    Content: { get Text() { return doc.raw; }, Start: 0 },
    Range: (start = 0, end = doc.raw.length) => makeRange(start, end),
    TrackRevisions: false,
  };
  return { state, doc, document };
}

test('wpp.replace_paragraph refuses to write by index when the native paragraph no longer matches expectedText', () => {
  const { state, doc, document } = writeDocument(['第一段', '第二段', '第三段']);
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const mismatch = run('wpsConnectorWppReplaceParagraph({ index: 2, text: "新文本", expectedText: "第二段旧版" })');
  assert.equal(mismatch.__error, true, JSON.stringify(mismatch));
  assert.equal(mismatch.code, 'PARAGRAPH_TEXT_MISMATCH');
  assert.equal(mismatch.details.expectedText, '第二段旧版');
  assert.equal(mismatch.details.actualText, '第二段');
  assert.equal(state.writes.length, 0);
  assert.equal(doc.raw, '第一段\r第二段\r第三段\r');

  const ok = run('wpsConnectorWppReplaceParagraph({ index: 2, text: "新文本", expectedText: "第二段" })');
  assert.equal(ok.__error, undefined, JSON.stringify(ok));
  assert.equal(ok.exactMatch, true);
  assert.equal(state.writes.length, 1);
  assert.equal(doc.raw, '第一段\r新文本\r第三段\r');
});

test('wpp.apply_paragraph_format_by_indexes refuses the whole batch when any expected text no longer matches', () => {
  const { state, document } = writeDocument(['第一段', '第二段', '第三段']);
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);

  const mismatch = run('wpsConnectorWppApplyParagraphFormatByIndexes({ paragraphIndexes: [1, 2], format: { alignment: 1 }, expectedTexts: { 1: "第一段", 2: "第二段旧版" } })');
  assert.equal(mismatch.__error, true, JSON.stringify(mismatch));
  assert.equal(mismatch.code, 'PARAGRAPH_TEXT_MISMATCH');
  assert.equal(state.formatSets.length, 0);

  const ok = run('wpsConnectorWppApplyParagraphFormatByIndexes({ paragraphIndexes: [1, 2], format: { alignment: 1 }, expectedTexts: { 1: "第一段", 2: "第二段" } })');
  assert.equal(ok.__error, undefined, JSON.stringify(ok));
  assert.ok(state.formatSets.some((entry) => entry.prop === 'Alignment' && entry.value === 1));
});

test('full paragraph listing shares document-wide reads without changing item semantics', () => {
  const nativeTexts = Array.from({ length: 33 }, (_, i) => `段${i}`);
  const { state, document } = readDocument({ nativeTexts, contentText: cleanContent(nativeTexts), structure: { tables: 1 } });
  document.Tables.Item = () => ({ Range: { Start: 0, End: 2 } });
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);
  const expected = run('wpsConnectorWppParagraphItem(1)');
  state.itemCalls = 0;
  state.contentTextReads = 0;
  const result = run('wpsConnectorWppListParagraphs({ maxCount: 33, maxMs: 60000 })');
  assert.equal(result.count, 33);
  assert.equal(result.fastPath, false);
  assert.equal(result.nextStartIndex, null);
  const { indexSource, ...actual } = result.paragraphs[0];
  assert.equal(indexSource, 'native');
  assert.deepEqual(actual, expected);
  assert.equal(state.contentTextReads, 1);
  assert.equal(state.itemCalls, 66);
  assert.equal(result.paragraphs[32].range.paragraphIndex, 33);
});

test('full listing retains overlap and final-end context semantics', () => {
  const { document } = readDocument({ nativeTexts: ['ab', 'cd'], contentText: 'ab\rcd\r' });
  const originalItem = document.Paragraphs.Item;
  document.Paragraphs.Item = (index) => {
    const item = originalItem(index);
    if (index === 1) item.Range.End = 6;
    return item;
  };
  const context = sandbox();
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = runner(context);
  const expected = run('wpsConnectorWppParagraphItem(2)');
  const result = run('wpsConnectorWppListParagraphs({ maxMs: 60000 })');
  assert.equal(result.paragraphs[1].range.paragraphIndex, expected.range.paragraphIndex);
  assert.equal(result.paragraphs[1].range.paragraphIndex, 2);
  assert.equal(run('wpsConnectorWppRangeContext(Application.ActiveDocument.Range(6, 6))').paragraphIndex, 2);
});

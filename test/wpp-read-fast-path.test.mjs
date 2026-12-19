import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function runtime({ texts = ['第一段', '第二段', '第三段'], contentText = null, count = null, format = {}, maths = null, structure = {}, style = '正文' } = {}) {
  const state = { contentTextReads: 0, itemCalls: 0, paragraphFormatGets: [] };
  const counts = { tables: 0, omaths: 0, fields: 0, revisions: 0, ...structure };
  const collection = (value) => (value === null ? undefined : { Count: value });
  const rawContent = contentText ?? texts.map((text) => text + '\r').join('');
  const ranges = texts.map((text, index) => {
    const pf = new Proxy(format, {
      get(target, prop) {
        if (typeof prop === 'string') state.paragraphFormatGets.push(prop);
        return target[prop];
      },
    });
    return {
      Start: index * 10,
      End: (index + 1) * 10,
      Text: text + '\r',
      Style: style,
      ParagraphFormat: pf,
      Font: {},
      Information: () => false,
      Cells: { Count: 0 },
      Duplicate: () => null,
    };
  });
  const paragraphs = {
    Count: count ?? texts.length,
    Item(index) {
      state.itemCalls += 1;
      const found = ranges[index - 1];
      if (!found) throw new Error('paragraph not found: ' + index);
      return { Range: found };
    },
  };
  const document = {
    Paragraphs: paragraphs,
    Tables: collection(counts.tables),
    OMaths: collection(counts.omaths),
    Fields: collection(counts.fields),
    Revisions: collection(counts.revisions),
    Content: {
      get Text() { state.contentTextReads += 1; return rawContent; },
      Start: 0,
    },
    Range: (start = 0, end = rawContent.length) => ({ Text: rawContent.slice(start, end), Start: start, End: end }),
    TrackRevisions: false,
  };
  if (maths) {
    document.OMaths = {
      Count: maths.length,
      Item(index) {
        const [start, end] = maths[index - 1];
        return { Range: { Start: start, End: end } };
      },
    };
  }
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { state, run };
}

test('wpp.list_paragraphs reads Content.Text once and only samples native paragraphs for text-only field requests', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "preview"], startIndex: 2, endIndex: 3, maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, true);
  assert.equal(out.fastPathProof.samplingIsDetectionOnly, true);
  assert.deepEqual(out.paragraphs, [
    { index: 2, text: '第二段', preview: '第二段' },
    { index: 3, text: '第三段', preview: '第三段' },
  ]);
  assert.equal(r.state.contentTextReads, 1);
  assert.ok(r.state.itemCalls >= 1);
  assert.ok(r.state.itemCalls <= out.fastPathProof.sampledIndexes.length);
});

test('wpp.list_paragraphs returns the style name when the host exposes Style as an object', () => {
  const r = runtime({ style: { NameLocal: '标题 1', Name: 'Heading 1' } });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "styleName"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.paragraphs.map((item) => item.styleName), ['标题 1', '标题 1', '标题 1']);
  assert.ok(!JSON.stringify(out).includes('[object Object]'));
});

test('wpp.list_paragraphs falls back per-paragraph when Content.Text splits disagree with Count', () => {
  const r = runtime({ contentText: '第一段\r第二段\r', count: 3 });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'split-count-mismatch:2!=3');
  assert.equal(out.paragraphs.length, 3);
  assert.ok(r.state.itemCalls >= 3);
});

test('wpp.list_paragraphs refuses the split instead of padding trailing empty host paragraphs', () => {
  const r = runtime({ texts: ['第一段', '第二段', ''], contentText: '第一段\r第二段\r', count: 3 });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "paragraphCount", "text", "indexSource"], startIndex: 2, endIndex: 3, maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'split-count-mismatch:2!=3');
  assert.deepEqual(out.paragraphs, [
    { index: 2, paragraphCount: 3, text: '第二段', indexSource: 'native' },
    { index: 3, paragraphCount: 3, text: '', indexSource: 'native' },
  ]);
});

test('wpp.list_paragraphs never uses the text fast path when range data is requested', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "range"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(r.state.itemCalls, 3);
  assert.ok(out.paragraphs[0].range);
});

test('wpp.list_paragraphs refuses the split when Content.Text carries table cell markers', () => {
  const r = runtime({
    contentText: '第一段\r\x07第二段\r\x07\r\x07第三段\r',
    count: 3,
  });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'unsupported-structure:control-characters');
  assert.deepEqual(out.paragraphs.map((p) => p.text), ['第一段', '第二段', '第三段']);
  assert.ok(out.paragraphs.every((p) => p.indexSource === 'native'));
});

test('wpp.list_paragraphs reports why the fast path was skipped when all splits disagree', () => {
  const r = runtime({ contentText: '第一段\r第二段\r', count: 3 });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text"], maxCount: 10 })');
  assert.equal(out.fastPath, false);
  assert.equal(out.fastPathReason, 'split-count-mismatch:2!=3');
  assert.equal(out.fallbackReason, out.fastPathReason);
});

test('wpp.list_paragraphs refuses the split when the document contains OMML formulas', () => {
  const contentText = '第一段\r第二段\r公式\r内部\r结束\r第三段\r';
  const mathStart = contentText.indexOf('公式');
  const mathEnd = contentText.indexOf('结束') + '结束'.length;
  const r = runtime({ texts: ['第一段', '第二段', '公式\n内部\n结束', '第三段'], contentText, count: 4, maths: [[mathStart, mathEnd]] });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'unsupported-structure:omaths:1');
  assert.deepEqual(out.paragraphs.map((p) => p.text), ['第一段', '第二段', '公式\n内部\n结束', '第三段']);
  assert.ok(out.paragraphs.every((p) => p.indexSource === 'native'));
});

test('wpp.list_paragraphs refuses the split when the document has no Fields collection', () => {
  const r = runtime({ structure: { fields: null } });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'unprovable-structure:fields-unavailable');
  assert.deepEqual(out.paragraphs.map((p) => p.text), ['第一段', '第二段', '第三段']);
});

test('wpp.list_paragraphs refuses the split when the document carries tracked revisions', () => {
  const r = runtime({ structure: { revisions: 2 } });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "indexSource"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.fallbackReason, 'unsupported-structure:revisions:2');
  assert.deepEqual(out.paragraphs.map((p) => p.text), ['第一段', '第二段', '第三段']);
});

test('wpp.replace_text_batch verifies against normalized coordinates when native offsets include control markers', () => {
  const doc = { raw: '开头\r\x07目标一\r\x07\r\x07目标二\r结尾\r' };
  const makeRange = (start, end) => {
    let findText = '';
    const range = {
      get Start() { return this._start; },
      get End() { return this._end; },
      _start: start,
      _end: end,
      get Text() { return doc.raw.slice(this._start, this._end); },
      set Text(value) {
        doc.raw = doc.raw.slice(0, this._start) + value + doc.raw.slice(this._end);
        this._end = this._start + value.length;
      },
      Duplicate() { return makeRange(this._start, this._end); },
      Select() {},
      Cells: { Count: 0 },
      Find: {
        ClearFormatting() {},
        get Text() { return findText; },
        set Text(value) { findText = value; },
        Forward: true,
        Wrap: 0,
        MatchCase: false,
        MatchWholeWord: false,
        Execute() {
          const index = doc.raw.indexOf(findText, range._start);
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
    get Content() { return makeRange(0, doc.raw.length); },
    Range(start, end) { return makeRange(start, end); },
    Revisions: { Count: 0 },
    TrackRevisions: true,
    Activate() { app.ActiveDocument = document; },
  };
  // The revision gate probes a throwaway document to prove that the final
  // visible text can be read back while TrackRevisions is on.
  const makeTempDocument = () => {
    const temp = { raw: '', trackRevisions: false };
    const tempRange = (start, end) => ({
      _start: start,
      _end: end,
      get Start() { return this._start; },
      get End() { return this._end; },
      get Text() { return temp.raw.slice(this._start, this._end); },
      set Text(value) {
        temp.raw = temp.raw.slice(0, this._start) + value + temp.raw.slice(this._end);
        this._end = this._start + value.length;
      },
      Duplicate() { return tempRange(this._start, this._end); },
    });
    return {
      get Content() { return tempRange(0, temp.raw.length); },
      Range: tempRange,
      Revisions: { Count: 0 },
      get TrackRevisions() { return temp.trackRevisions; },
      set TrackRevisions(value) { temp.trackRevisions = Boolean(value); },
      Saved: true,
      Close() { temp.closed = true; },
      Activate() {},
    };
  };
  const app = {
    ActiveDocument: document,
    ActiveWindow: { View: {} },
    Documents: { Add() { const temp = makeTempDocument(); app.ActiveDocument = temp; return temp; } },
  };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = app;
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));

  const out = run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标一", replaceText: "1．目标一" }, { findText: "目标二", replaceText: "11．目标二" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.replacedCount, 2);
  assert.equal(out.verification.status, 'passed', JSON.stringify(out.verification));
  assert.equal(out.verification.checkedCount, 2);
  assert.equal(out.verification.mismatchCount, 0);
  assert.equal(out.blocksOk, true);
  assert.equal(out.trackChangesTemporarilyDisabled, undefined);
  assert.equal(out.revisionMode.trackChangesBefore, true);
  assert.equal(out.revisionMode.trackChangesAfter, true);
  assert.equal(out.revisionMode.modeChanged, false);
  assert.equal(document.TrackRevisions, true);
  assert.equal(doc.raw, '开头\r\x071．目标一\r\x07\r\x0711．目标二\r结尾\r');
});

test('wpp.replace_text_batch maps native positions through FieldCode offsets before writes', () => {
  const fieldOffset = 7;
  const doc = { raw: '开头目标一目标二结尾' };
  const makeRange = (nativeStart, nativeEnd) => {
    let findText = '';
    const range = {
      get Start() { return this._start + fieldOffset; },
      get End() { return this._end + fieldOffset; },
      _start: nativeStart - fieldOffset,
      _end: nativeEnd - fieldOffset,
      get Text() { return doc.raw.slice(this._start, this._end); },
      set Text(value) {
        doc.raw = doc.raw.slice(0, this._start) + value + doc.raw.slice(this._end);
        this._end = this._start + value.length;
      },
      Duplicate() { return makeRange(this._start + fieldOffset, this._end + fieldOffset); },
      Select() {},
      Cells: { Count: 0 },
      Find: {
        ClearFormatting() {},
        get Text() { return findText; },
        set Text(value) { findText = value; },
        Forward: true,
        Wrap: 0,
        MatchCase: false,
        MatchWholeWord: false,
        Execute() {
          const index = doc.raw.indexOf(findText, range._start);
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
    get Content() { return makeRange(fieldOffset, fieldOffset + doc.raw.length); },
    Range(start, end) { return makeRange(start, end); },
    Revisions: { Count: 0 },
    TrackRevisions: false,
  };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));

  const out = run('wpsConnectorWppReplaceTextBatch({ items: [{ findText: "目标一", replaceText: "1．目标一" }, { findText: "目标二", replaceText: "11．目标二" }], verifyAfterBatch: true })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.replacedCount, 2);
  assert.equal(out.verification.status, 'passed', JSON.stringify(out.verification));
  assert.equal(out.verification.checkedCount, 2);
  assert.equal(out.verification.mismatchCount, 0);
  assert.equal(out.blocksOk, true);
  assert.equal(doc.raw, '开头1．目标一11．目标二结尾');
});

test('wpp.read_paragraph_format reads only requested format fields without whole-document paragraph scanning', () => {
  const r = runtime({ format: { Alignment: 1, FirstLineIndent: 24, SpaceBefore: 9, PageBreakBefore: 0 } });
  const out = r.run('wpsConnectorWppReadParagraphFormat({ paragraphIndexes: [1], fields: ["alignment", "firstLineIndent"], includeText: false, includeStyle: false, includeRange: false, includeFont: false })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(out.effectiveFormat, { alignment: 1, firstLineIndent: 24 });
  assert.equal(out.perParagraphFormats.length, 1);
  assert.equal(out.perParagraphFormats[0].affectedRange, null);
  assert.equal(r.state.itemCalls, 1);
  assert.ok(r.state.paragraphFormatGets.includes('Alignment'));
  assert.ok(r.state.paragraphFormatGets.includes('FirstLineIndent'));
  assert.ok(!r.state.paragraphFormatGets.includes('SpaceBefore'));
  assert.ok(!r.state.paragraphFormatGets.includes('PageBreakBefore'));
});

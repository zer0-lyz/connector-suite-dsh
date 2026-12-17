import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

function runtime({ texts = ['第一段', '第二段', '第三段'], contentText = null, count = null, format = {} } = {}) {
  const state = { contentTextReads: 0, itemCalls: 0, paragraphFormatGets: [] };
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
      Style: '正文',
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
    Tables: { Count: 0 },
    Content: {
      get Text() { state.contentTextReads += 1; return rawContent; },
      Start: 0,
    },
    Range: () => ({ Text: rawContent, Start: 0 }),
    Revisions: { Count: 0 },
    TrackRevisions: false,
  };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = { ActiveDocument: document, ActiveWindow: { View: {} } };
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { state, run };
}

test('wpp.list_paragraphs reads Content.Text once for text-only field requests', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "preview"], startIndex: 2, endIndex: 3, maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, true);
  assert.deepEqual(out.paragraphs, [
    { index: 2, text: '第二段', preview: '第二段' },
    { index: 3, text: '第三段', preview: '第三段' },
  ]);
  assert.equal(r.state.contentTextReads, 1);
  assert.equal(r.state.itemCalls, 0);
});

test('wpp.list_paragraphs falls back per-paragraph when Content.Text splits disagree with Count', () => {
  const r = runtime({ contentText: '第一段\r第二段\r', count: 3 });
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(out.paragraphs.length, 3);
  assert.equal(r.state.itemCalls, 3);
});

test('wpp.list_paragraphs never uses the text fast path when range data is requested', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppListParagraphs({ fields: ["index", "text", "range"], maxCount: 10 })');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.fastPath, false);
  assert.equal(r.state.itemCalls, 3);
  assert.ok(out.paragraphs[0].range);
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

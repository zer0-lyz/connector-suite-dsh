import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

// Regression: the paragraph insert used to concatenate the two-character
// sequence backslash + "r" instead of a real carriage return, so every
// wpp.insert_after_paragraph / wpp.insert_before_paragraph call wrote a
// literal "\r" into the document instead of starting a new paragraph.
function runtime() {
  const inserted = [];
  const makeRange = (start, end) => ({
    Start: start,
    End: end,
    Text: '',
    InsertBefore(text) { inserted.push(String(text)); },
  });
  const paragraphRanges = [makeRange(0, 10), makeRange(10, 20), makeRange(20, 30)];
  const paragraphs = { Count: paragraphRanges.length, Item: (i) => ({ Range: paragraphRanges[i - 1] }) };
  const document = {
    Paragraphs: paragraphs,
    Tables: { Count: 0 },
    Content: { Text: 'one\rtwo\rthree\r', Start: 0 },
    Range: (start, end) => makeRange(start, end),
  };
  const context = vm.createContext({ location: { origin: 'http://127.0.0.1:40260' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: () => 'uuid' } });
  vm.runInContext(source, context);
  context.Application = { ActiveDocument: document };
  const run = (code) => JSON.parse(vm.runInContext(`(() => { try { return JSON.stringify(${code}); } catch (error) { return JSON.stringify({ __error: true, code: error.code, message: error.message, details: error.details }); } })()`, context));
  return { inserted, run };
}

test('wpp.insert_after_paragraph starts a new paragraph with a real CR', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppInsertTextAtParagraph({ index: 2, text: "新增段落" }, "after")');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.equal(out.applied, true);
  assert.deepEqual(r.inserted, ['\r新增段落']);
});

test('wpp.insert_before_paragraph ends the new paragraph with a real CR', () => {
  const r = runtime();
  const out = r.run('wpsConnectorWppInsertTextAtParagraph({ index: 2, text: "前置段落" }, "before")');
  assert.equal(out.__error, undefined, JSON.stringify(out));
  assert.deepEqual(r.inserted, ['前置段落\r']);
});

test('paragraph insert never writes a literal backslash-r sequence', () => {
  const r = runtime();
  r.run('wpsConnectorWppInsertTextAtParagraph({ index: 1, text: "A" }, "after")');
  r.run('wpsConnectorWppInsertTextAtParagraph({ index: 1, text: "B" }, "before")');
  for (const written of r.inserted) {
    assert.ok(!written.includes('\\r'), `literal backslash-r leaked into the document: ${JSON.stringify(written)}`);
    assert.ok(written.includes('\r'), `no real carriage return in ${JSON.stringify(written)}`);
  }
});

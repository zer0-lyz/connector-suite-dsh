import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import vm from 'node:vm';

for (const client of ['wps', 'office']) {
  test(`${client}: retry identical receipt without repeating execution`, async () => {
    const file = client === 'wps' ? '../assets/wps-addin/main.js' : '../assets/office-addin/taskpane.js';
    const source = await readFile(new URL(file, import.meta.url), 'utf8');
    const start = source.indexOf(client === 'wps' ? 'async function wpsConnectorPollSession(' : 'async function pollOnce(');
    const end = source.indexOf(client === 'wps' ? '// 单会话循环' : 'async function startCommandLoop()', start);
    assert.ok(start >= 0 && end > start);
    const command = { commandId: 'C1', executionId: 'E1', toolName: 'word.test', target: { documentKey: 'K1' }, input: { __wpsConnectorTarget: { documentKey: 'K1', sessionId: 'S1', host: 'Word' } } };
    const receipts = []; let executions = 0; let tick; let clears = 0;
    const request = async (path, options = {}) => {
      if (path.includes('/commands/next')) return { command };
      if (path.endsWith('/heartbeat')) return { ok: true };
      receipts.push(options.body);
      if (receipts.length === 1) throw new Error('network lost');
      return { ok: true };
    };
    const context = {
      sessionId: 'S1', token: 'token', host: 'Word', Date, Math, JSON, Promise,
      setInterval: (fn) => { tick = fn; return 1; }, clearInterval: () => { clears++; },
      setTimeout: (fn) => { fn(); return 1; },
      request, wpsConnectorRequest: request,
      wpsConnectorPollStats: { nextRequests: 0, wakeCount: 0, wakeLatencyMsSum: 0, wakeLatencyMsMax: 0 },
      wpsConnectorActivateCommandTarget: () => {},
      wpsConnectorExecute: async () => { executions++; tick(); return { value: 1 }; },
      executeCommand: async () => { executions++; tick(); return { value: 1 }; },
      readDocumentIdentity: async () => ({ name: 'test' }), officeDocumentKey: () => 'K1',
      wpsConnectorErrorDetails: () => ({}), log: () => {},
    };
    vm.createContext(context);
    vm.runInContext(source.slice(start, end), context);
    await (client === 'wps' ? context.wpsConnectorPollSession('S1') : context.pollOnce());
    assert.equal(executions, 1);
    assert.equal(clears, 1);
    assert.equal(receipts.length, 2);
    assert.equal(receipts[0], receipts[1]);
    assert.equal(JSON.parse(receipts[0]).ok, true);
    assert.equal(JSON.parse(receipts[0]).executionId, 'E1');
  });
  for (const [code, status] of [['COMMAND_NOT_FOUND', 404], ['UNAUTHORIZED', 401], ['RECEIPT_CONFLICT', 409]]) {
    test(`${client}: ${code} blocks subsequent polls without retry`, async () => {
      const file = client === 'wps' ? '../assets/wps-addin/main.js' : '../assets/office-addin/taskpane.js';
      const source = await readFile(new URL(file, import.meta.url), 'utf8');
      const start = source.indexOf(client === 'wps' ? 'async function wpsConnectorPollSession(' : 'async function pollOnce(');
      const end = source.indexOf(client === 'wps' ? '// 单会话循环' : 'async function startCommandLoop()', start);
      const command = { commandId: 'C1', executionId: 'E1', toolName: 'word.test', input: { __wpsConnectorTarget: { documentKey: 'K1', sessionId: 'S1', host: 'Word' } } };
      let next = 0; let receipts = 0; let executions = 0; let visible = '';
      const request = async (path) => {
        if (path.includes('/commands/next')) { next++; return { command }; }
        receipts++; const error = new Error(code); error.code = code; error.httpStatus = status; throw error;
      };
      const context = {
        sessionId: 'S1', token: 'token', host: 'Word', Date, Math, JSON, Promise,
        setInterval: () => 1, clearInterval: () => {}, setTimeout: () => { throw new Error('unexpected retry'); },
        request, wpsConnectorRequest: request,
        wpsConnectorPollStats: { nextRequests: 0, wakeCount: 0, wakeLatencyMsSum: 0, wakeLatencyMsMax: 0 },
        wpsConnectorActivateCommandTarget: () => {},
        wpsConnectorExecute: async () => { executions++; return { value: 1 }; },
        executeCommand: async () => { executions++; return { value: 1 }; },
        readDocumentIdentity: async () => ({}), officeDocumentKey: () => 'K1',
        wpsConnectorErrorDetails: () => ({}), log: () => {}, setStatus: (message) => { visible = message; },
        console: { error: (message) => { visible = message; } },
      };
      vm.createContext(context);
      vm.runInContext(source.slice(start, end), context);
      const poll = () => client === 'wps' ? context.wpsConnectorPollSession('S1') : context.pollOnce();
      assert.equal((await poll()).blocked, true);
      assert.equal((await poll()).blocked, true);
      assert.equal(next, 1); assert.equal(receipts, 1); assert.equal(executions, 1);
      assert.match(visible, /阻断/);
      const blocks = client === 'wps' ? context.wpsConnectorReceiptBlocks : context.officeConnectorReceiptBlocks;
      assert.equal(JSON.parse(blocks.S1.receiptBody).executionId, 'E1');
    });
  }
}

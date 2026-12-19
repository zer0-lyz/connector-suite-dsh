import test from 'node:test';
import assert from 'node:assert/strict';
import { ALLOWED, registerDocumentTools } from '../documentTools.js';
import { registerStatusTool } from '../statusTool.js';

function context(tools, id) { return { get: () => tools, workspaceRegistry: { list: () => [{id:'P',path:'/p',title:'Project',sessionIds:[id]}] }, sessionController: { list: async () => ({items:[{sessionId:id}]}) } }; }

function registry(existing = {}) {
  const entries = new Map(Object.entries(existing));
  return {
    entries,
    get: name => entries.get(name),
    register(def) {
      if (entries.has(def.name)) throw new Error(`tool ${def.name} is already registered`);
      entries.set(def.name, def);
      return () => { if (entries.get(def.name) === def) entries.delete(def.name); };
    },
  };
}

test('independent WPS and Office names coexist with legacy tools and route via trusted identity', async () => {
  const legacy = { name: 'et_read_range', execute: () => 'legacy' };
  const tools = registry({ et_read_range: legacy, wpp_read_document_text: legacy });
  const state = {};
  const calls = [];
  const runner = async (...args) => { calls.push(args); return { ok: true }; };
  const ctx = context(tools, 'trusted');
  const off = await registerDocumentTools(ctx, state, { runner, registerLegacyAliases: true });
  for (const name of ALLOWED) assert.ok(tools.get(`connector_suite_${name.replace('.', '_')}`), name);
  assert.equal(state.documentToolsIndependent.length, ALLOWED.size);
  assert.equal(tools.get('et_read_range'), legacy);
  assert.equal(tools.get('wpp_read_document_text'), legacy);
  assert.ok(tools.get('excel_read_range'));
  assert.ok(tools.get('word_read_selection'));
  assert.deepEqual(state.documentToolsSkipped.sort(), ['et_read_range', 'wpp_read_document_text']);
  const input = { sessionId: 'doc-1', sheetName: 'S', address: 'A1', threadId: 'forged', projectId: 'forged', binding: { threadId: 'forged' }, documentKey: 'forged' };
  await tools.get('connector_suite_et_read_range').execute(input, { agent: { session: { id: 'trusted' } } });
  assert.deepEqual(calls, [['et.read_range', { sessionId: 'doc-1', sheetName: 'S', address: 'A1' }, { identity: { threadId:'trusted', threadTitle:'trusted', projectId:'P', projectName:'Project', projectPath:'/p', threadCwd:'/p' } }]]);
  assert.equal(input.threadId, 'forged');
  await assert.rejects(tools.get('connector_suite_wpp_read_document_text').execute({}, {}), /无法确认当前 DeepSeek 对话身份/);
  registerStatusTool(ctx, state);
  const status = await tools.get('connector_suite_status').execute();
  assert.equal(status.documentToolIndependentCount, ALLOWED.size);
  assert.ok(status.documentToolsIndependent.includes('connector_suite_wpp_read_document_text'));
  assert.equal(status.documentToolAliasCount, ALLOWED.size - 2);
  off();
  assert.equal(tools.get('et_read_range'), legacy);
  assert.equal(tools.get('connector_suite_et_read_range'), undefined);
});

test('legacy aliases are not registered by default, so the tool count stays under the upstream cap', async () => {
  const tools = registry();
  const state = {};
  await registerDocumentTools({ get: () => tools }, state, { runner: async () => ({ ok: true }) });
  assert.equal(state.documentToolsIndependent.length, ALLOWED.size);
  assert.equal(state.documentToolsAliases.length, 0);
  assert.equal(state.documentToolCount, ALLOWED.size);
  assert.equal(tools.get('et_read_range'), undefined);
  assert.equal(tools.get('excel_read_range'), undefined);
  assert.equal(tools.get('word_read_selection'), undefined);
  assert.ok(tools.get('connector_suite_et_read_range'));
  assert.equal(tools.get('connector_suite_et_write_range').parameters.properties.requestId.type, 'string');
  assert.equal(tools.get('connector_suite_word_replace_text_batch').parameters.properties.requestId.type, 'string');
});

test('existing independent name is not overwritten and runner errors propagate', async () => {
  const existing = { name: 'connector_suite_et_read_range' };
  const tools = registry({ connector_suite_et_read_range: existing });
  const state = {};
  await registerDocumentTools(context(tools, 'thread'), state, { runner: async () => ({ ok: false, error: { message: 'mock error' } }) });
  assert.equal(tools.get(existing.name), existing);
  assert.ok(state.documentToolsSkipped.includes(existing.name));
  await assert.rejects(tools.get('connector_suite_wpp_read_table').execute({}, { agent: { session: { id: 'thread' } } }), /mock error/);
});

test('verify_range preserves failed verification verdicts but throws execution errors', async () => {
  const tools = registry();
  let result = {
    ok: false,
    checks: { formulaErrors: false },
    formulaErrorCount: 1,
    formulaErrors: [{ address: 'C2', value: '#DIV/0!', formula: '=1/0' }],
  };
  await registerDocumentTools(context(tools, 'thread'), {}, { runner: async () => result });
  const execute = tools.get('connector_suite_et_verify_range').execute;
  const exec = { agent: { session: { id: 'thread' } } };
  assert.deepEqual(await execute({ address: 'C2' }, exec), result);
  result = { ok: false, error: { message: 'host failure' } };
  await assert.rejects(execute({ address: 'C2' }, exec), /host failure/);
  result = { ok: false };
  await assert.rejects(execute({ address: 'C2' }, exec), /et\.verify_range 执行失败/);
});

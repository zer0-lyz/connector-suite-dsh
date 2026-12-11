// Isolated synthetic HTTP requests: no real documents, add-ins or binding files.
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
const root = await mkdtemp(join(tmpdir(), 'strong-binding-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = root;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(root, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(root, 'state.json');
const { handleConnectorFetch, _store } = await import('../routes.js');
const origin = 'http://127.0.0.1:61344';
async function request(path, body, token) {
  return handleConnectorFetch(new Request('http://127.0.0.1' + path, { method:'POST', headers:{'content-type':'application/json', ...(token ? {'x-connector-token':token} : {})}, body:JSON.stringify(body) }), {origin});
}
test('HTTP claims and forwarding cannot issue commands or change binding', async () => {
  const hs = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), {origin});
  const {token} = await hs.json();
  const entries = [
    ['/api/tools/et/read_range', {threadId:'victim',sessionId:'x'}],
    ['/api/deepseek/tool', {threadId:'victim',tool:'et.read_range',input:{sessionId:'x'}}],
    ['/api/deepseek/sessions', {threadId:'victim'}],
    ['/api/sessions/x/binding', {threadId:'victim'}],
    ['/api/agent/x/provider-binding', {provider:'deepseek',binding:{threadId:'victim'}}],
    ['/api/agent/x/rebind', {provider:'deepseek'}],
    ['/api/sessions/x/operation-scope', {mode:'document'}],
    ['/api/sessions/x/active-context/refresh', {}],
  ];
  for (const [path,body] of entries) {
    const direct = await request(path,body,token);
    assert.equal(direct.status,403,path);
    const forward = await request('/api/call',{method:'POST',path,body},token);
    assert.equal(forward.status,403,`forward ${path}`);
  }
  assert.equal(_store.commands.size,0);
});
test('normalized aliases and forwarding reject untrusted identity even with valid token', async () => {
  const { token } = await (await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin })).json();
  const entries = [
    ['/api/connector/tools/et/write_range', { sessionId:'victim', threadId:'victim', address:'A1', values:[[42]] }],
    ['/api/connector/deepseek/tool', { threadId:'victim', tool:'et.write_range', input:{ sessionId:'victim', address:'A1' } }],
    ['/api/connector/sessions/victim/binding', { threadId:'victim', projectId:'p' }],
    ['/api/connector/agent/victim/rebind', { provider:'deepseek', threadId:'victim' }],
  ];
  const before = JSON.stringify({ bindings:_store.bindings, state:_store.agentProviderState, commands:[..._store.commands] });
  for (const [path, body] of entries) {
    for (const [outer, payload] of [[path, body], ['/api/connector/call', {method:'POST', path, body}]]) {
      const response = await request(outer, payload, token);
      assert.equal(response.status, 403, `${outer} -> ${path}`);
      assert.equal((await response.json()).error.code, 'TRUSTED_IDENTITY_REQUIRED');
    }
  }
  assert.equal(JSON.stringify({ bindings:_store.bindings, state:_store.agentProviderState, commands:[..._store.commands] }), before);
});

test('forwarding rejects recursive calls, non-api paths and unsupported methods', async () => {
  const { token } = await (await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin })).json();
  for (const body of [
    {method:'POST', path:'/api/call'},
    {method:'POST', path:'/api/connector/call'},
    {method:'POST', path:'/outside'},
    {method:'PATCH', path:'/api/sessions/victim/binding'},
  ]) {
    const response = await request('/api/call', body, token);
    assert.equal(response.status, 400, JSON.stringify(body));
    assert.equal((await response.json()).error.code, 'INVALID_ARGUMENT');
  }
  assert.equal(_store.commands.size, 0);
});

test.after(async () => { await rm(root,{recursive:true,force:true}); });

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
test.after(async () => { await rm(root,{recursive:true,force:true}); });

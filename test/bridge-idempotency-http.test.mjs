// HTTP 层回归：回执幂等、迟到回执对账、unknown 期间写锁保留。
// 全部用合成会话与合成命令，不碰真实文档、真实加载项和绑定文件。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const root = await mkdtemp(join(tmpdir(), 'bridge-idempotency-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = root;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(root, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(root, 'state.json');

const { handleConnectorFetch, _store } = await import('../routes.js');
const {
  registerSession, enqueueCommand, waitForCommand, COMMAND_STATUS,
} = await import('../sessionStore.js');

const origin = 'http://127.0.0.1:61345';
let token = '';
async function handshake() {
  if (token) return token;
  const response = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin });
  token = (await response.json()).token;
  return token;
}
async function post(path, body) {
  await handshake();
  return handleConnectorFetch(new Request('http://127.0.0.1' + path, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: JSON.stringify(body),
  }), { origin });
}
async function get(path) {
  await handshake();
  return handleConnectorFetch(new Request('http://127.0.0.1' + path, {
    method: 'GET', headers: { 'x-connector-token': token },
  }), { origin });
}
function receipt(command, body) {
  return { sessionId: command.sessionId, documentKey: command.target.documentKey, executionId: command.executionId, ...body };
}

let counter = 0;
function freshSession() {
  counter += 1;
  return registerSession(_store, {
    sessionId: `http-bridge-${counter}`, host: 'et', documentKey: `http-document-${counter}`, commandProtocol: 'execution-id-v1',
  });
}

test('重送同一份回执只返回已记账结论，不会让宿主再写一遍', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  const wait = waitForCommand(command, 500).catch((error) => error);
  const dispatched = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(dispatched.command.commandId, command.commandId);

  const first = await post(`/api/commands/${command.commandId}/result`, receipt(command, { ok: true, result: { rows: 1 } }));
  assert.equal(first.status, 200);
  assert.deepEqual(await first.json(), { ok: true, commandId: command.commandId, status: 'completed', duplicate: false, late: false });

  const again = await post(`/api/commands/${command.commandId}/result`, receipt(command, { result: { rows: 1 }, ok: true }));
  assert.equal(again.status, 200);
  const payload = await again.json();
  assert.equal(payload.duplicate, true);
  assert.equal(payload.status, 'completed');
  assert.deepEqual(command.result, { rows: 1 });
  assert.deepEqual(await wait, { rows: 1 });

  // 换一份内容就不是"同一份回执"了：必须拒绝，而不是覆盖已经记账的结论。
  const conflict = await post(`/api/commands/${command.commandId}/result`, receipt(command, { ok: true, result: { rows: 999 } }));
  assert.equal(conflict.status, 409);
  assert.equal((await conflict.json()).error.code, 'RECEIPT_CONFLICT');
  assert.deepEqual(command.result, { rows: 1 });
});

test('已派发超时后身份匹配的迟到回执自动对账', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  const wait = waitForCommand(command, 5);
  await get(`/api/sessions/${session.sessionId}/commands/next`);
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);

  assert.throws(() => enqueueCommand(_store, session, 'et.write_range', { address: 'B2', values: [[2]] }), { code: 'COMMAND_OUTCOME_UNKNOWN' });
  const busy = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(busy.busy, true);
  assert.equal(busy.command, null);

  const late = await post(`/api/commands/${command.commandId}/result`, receipt(command, { ok: true, result: { rows: 1 } }));
  assert.equal(late.status, 200);
  assert.deepEqual(await late.json(), { ok: true, commandId: command.commandId, status: 'unknown', duplicate: false, late: true });
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);
  assert.equal(command.result, undefined);
  assert.equal(command.lateReceipts.length, 1);
  assert.equal(command.reconciled.status, 'completed');

  const reconciled = await post(`/api/commands/${command.commandId}/reconcile`, { decision: 'accept' });
  assert.equal(reconciled.status, 200);
  const outcome = await reconciled.json();
  assert.equal(outcome.status, 'unknown');
  assert.equal(outcome.reconciledStatus, 'completed');
  assert.equal(outcome.writeLockReleased, true);
  assert.equal(outcome.duplicate, true);

  const follow = enqueueCommand(_store, session, 'et.write_range', { address: 'B2', values: [[2]] });
  const next = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(next.command.commandId, follow.commandId);

  // 相同对账请求重复不会重复执行。
  const twice = await post(`/api/commands/${command.commandId}/reconcile`, { decision: 'accept' });
  assert.equal(twice.status, 200);
  assert.equal((await twice.json()).duplicate, true);
});

test('对账须有回执，不能仅凭说明放弃未知执行', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  const wait = waitForCommand(command, 5);
  await get(`/api/sessions/${session.sessionId}/commands/next`);
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });

  const missing = await post(`/api/commands/${command.commandId}/reconcile`, { decision: 'accept' });
  assert.equal(missing.status, 409);
  assert.equal((await missing.json()).error.code, 'RECONCILE_RECEIPT_NOT_FOUND');

  const noReason = await post(`/api/commands/${command.commandId}/reconcile`, { decision: 'abandon' });
  assert.equal(noReason.status, 409);
  assert.equal((await noReason.json()).error.code, 'RECONCILE_UNSAFE_ABANDON');

  const abandoned = await post(`/api/commands/${command.commandId}/reconcile`, { decision: 'abandon', reason: '宿主确认未执行' });
  assert.equal(abandoned.status, 409);
  assert.equal((await abandoned.json()).error.code, 'RECONCILE_UNSAFE_ABANDON');
  assert.equal(command.reconciled, undefined);
});

test('没派发过的命令收到回执必须作废，不能之后又被派发一次', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  const wait = waitForCommand(command, 500).catch((error) => error);
  const receipt = await post(`/api/commands/${command.commandId}/result`, { ok: true, result: { rows: 1 } });
  assert.equal(receipt.status, 200);
  assert.equal((await receipt.json()).status, 'cancelled');
  assert.equal((await wait).code, 'RECEIPT_WITHOUT_DISPATCH');
  const next = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(next.command, null);
});

test('回执不能冒用别的会话、文档或工具身份', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  waitForCommand(command, 500).catch(() => {});
  await get(`/api/sessions/${session.sessionId}/commands/next`);
  for (const [body, code] of [
    [{ ok: true, result: {}, sessionId: 'someone-else' }, 'COMMAND_SESSION_MISMATCH'],
    [{ ok: true, result: {}, documentKey: 'another-document' }, 'COMMAND_DOCUMENT_MISMATCH'],
    [{ ok: true, result: {}, toolName: 'et.read_range' }, 'COMMAND_TOOL_MISMATCH'],
  ]) {
    const response = await post(`/api/commands/${command.commandId}/result`, body);
    assert.equal(response.status, 409);
    assert.equal((await response.json()).error.code, code);
  }
  assert.equal(command.status, COMMAND_STATUS.DISPATCHED);
  const missing = await post('/api/commands/does-not-exist/result', { ok: true, result: {} });
  assert.equal((await missing.json()).error.code, 'COMMAND_NOT_FOUND');
});

test('同一个稳定请求 ID 在 HTTP 层只会被派发一次', async () => {
  const session = freshSession();
  const first = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', requestId: 'http-req-1' }, { authScope: 'binding:http' });
  const second = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', requestId: 'http-req-1' }, { authScope: 'binding:http' });
  assert.equal(second.commandId, first.commandId);

  const dispatched = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(dispatched.command.commandId, first.commandId);
  // 幂等字段不能漏到宿主侧。
  assert.equal(Object.hasOwn(dispatched.command.input, 'requestId'), false);
  assert.equal(Object.hasOwn(dispatched.command.input, 'idempotencyKey'), false);

  const completed = await post(`/api/commands/${first.commandId}/result`, receipt(first, { ok: true, result: { rows: 1 } }));
  assert.equal(completed.status, 200);
  const again = await (await get(`/api/sessions/${session.sessionId}/commands/next`)).json();
  assert.equal(again.command, null);

  assert.throws(
    () => enqueueCommand(_store, session, 'et.write_range', { address: 'A2', requestId: 'http-req-1' }, { authScope: 'binding:http' }),
    { code: 'IDEMPOTENCY_CONFLICT' },
  );
});

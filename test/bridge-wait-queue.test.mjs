// 桥接长轮询回归：等待者唤醒、超时、客户端断开撤销、断开后放回队列、单会话单消费者、忙时立即返回。
// 全部用合成会话与合成命令，不碰真实文档、真实加载项和绑定文件。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const root = await mkdtemp(join(tmpdir(), 'bridge-wait-queue-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = root;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(root, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(root, 'state.json');

const { handleConnectorFetch, listenFixedPort, _store } = await import('../routes.js');
const {
  registerSession, enqueueCommand, requeueDispatchedCommand, pollMetricsSnapshot, submitReceipt,
  COMMAND_STATUS,
} = await import('../sessionStore.js');

const origin = 'http://127.0.0.1:61346';
let token = '';
async function handshake() {
  if (token) return token;
  const response = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin });
  token = (await response.json()).token;
  return token;
}
async function nextRequest(sessionId, waitMs, signal) {
  await handshake();
  const query = waitMs > 0 ? `?waitMs=${waitMs}` : '';
  return handleConnectorFetch(new Request(`http://127.0.0.1/api/sessions/${sessionId}/commands/next${query}`, {
    method: 'GET',
    headers: { 'x-connector-token': token },
    ...(signal ? { signal } : {}),
  }), { origin });
}
async function post(path, body) {
  await handshake();
  return handleConnectorFetch(new Request('http://127.0.0.1' + path, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: JSON.stringify(body),
  }), { origin });
}
async function postResult(command, body) {
  const response = await post(`/api/commands/${command.commandId}/result`, {
    sessionId: command.sessionId, documentKey: command.target.documentKey, executionId: command.executionId, ...body,
  });
  assert.equal(response.status, 200);
  return response;
}

let counter = 0;
function freshSession() {
  counter += 1;
  return registerSession(_store, {
    sessionId: `wait-queue-${counter}`, host: 'et', documentKey: `wait-queue-document-${counter}`, commandProtocol: 'execution-id-v1',
  });
}

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

test('入队立刻唤醒长轮询等待者，并记录唤醒延迟', async () => {
  const session = freshSession();
  const before = pollMetricsSnapshot(_store);
  const pending = nextRequest(session.sessionId, 2000).then((response) => response.json());
  await sleep(30);
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A1', values: [[1]] });
  const body = await pending;
  assert.equal(body.ok, true);
  assert.equal(body.command.commandId, command.commandId);
  const after = pollMetricsSnapshot(_store);
  assert.ok(after.wakeCount > before.wakeCount, '唤醒次数应当增加');
  assert.ok(after.wakeLatencyMsMax < 1000, `唤醒延迟应当很短，实际 ${after.wakeLatencyMsMax}ms`);
  // 收尾：把命令结掉，避免它占着写锁影响后续用例。
  await postResult(command, { ok: true, result: { rows: 1 } });
});

test('长轮询超时返回 waited:true，不派发任何命令', async () => {
  const session = freshSession();
  const before = pollMetricsSnapshot(_store);
  const body = await (await nextRequest(session.sessionId, 60)).json();
  assert.deepEqual(body, { ok: true, command: null, waited: true });
  const after = pollMetricsSnapshot(_store);
  assert.ok(after.timedOut > before.timedOut);
  assert.equal(session.inFlightCommandId || null, null);
});

test('等待期间客户端断开：等待者立刻撤销，命令仍然留在队列里', async () => {
  const session = freshSession();
  const controller = new AbortController();
  const before = pollMetricsSnapshot(_store);
  const pending = nextRequest(session.sessionId, 5000, controller.signal).then((response) => response.json());
  await sleep(30);
  controller.abort();
  const body = await pending;
  assert.deepEqual(body, { ok: true, command: null, aborted: true });
  assert.ok(pollMetricsSnapshot(_store).aborted > before.aborted);

  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A2', values: [[2]] });
  assert.equal(command.status, COMMAND_STATUS.QUEUED, '断开的等待者不能把命令带走');
  const fresh = await (await nextRequest(session.sessionId, 0)).json();
  assert.equal(fresh.command.commandId, command.commandId);
  await postResult(command, { ok: true, result: { rows: 1 } });
});

test('命令已标记派发但响应未写出时客户端断开：命令放回队列，不悬成 unknown', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A3', values: [[3]] });
  const controller = new AbortController();
  controller.abort();
  const before = pollMetricsSnapshot(_store);
  const body = await (await nextRequest(session.sessionId, 0, controller.signal)).json();
  assert.deepEqual(body, { ok: true, command: null, aborted: true });
  assert.equal(command.status, COMMAND_STATUS.QUEUED);
  assert.equal(session.inFlightCommandId || null, null);
  assert.equal(command.requeueCount, 1);
  assert.ok(pollMetricsSnapshot(_store).requeued > before.requeued);

  const again = await (await nextRequest(session.sessionId, 0)).json();
  assert.equal(again.command.commandId, command.commandId, '放回队列的命令必须还能被正常领取');
  await postResult(command, { ok: true, result: { rows: 1 } });
});

test('已有结论的命令绝不会被放回队列', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A4', values: [[4]] });
  const taken = await (await nextRequest(session.sessionId, 0)).json();
  assert.equal(taken.command.commandId, command.commandId);
  await postResult(command, { ok: true, result: { rows: 1 } });
  assert.equal(command.status, COMMAND_STATUS.COMPLETED);
  assert.equal(requeueDispatchedCommand(_store, session, command.commandId), false);
  assert.equal(command.status, COMMAND_STATUS.COMPLETED);
  assert.equal(session.queue.includes(command.commandId), false);
});

test('同一会话两个长轮询只服务一个消费者', async () => {
  const session = freshSession();
  const first = nextRequest(session.sessionId, 1500).then((response) => response.json());
  const second = nextRequest(session.sessionId, 1500).then((response) => response.json());
  await sleep(30);
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A5', values: [[5]] });
  const [a, b] = await Promise.all([first, second]);
  const withCommand = [a, b].filter((body) => body.command);
  assert.equal(withCommand.length, 1, '一条命令只能派给一个等待者');
  assert.equal(withCommand[0].command.commandId, command.commandId);
  const withoutCommand = [a, b].filter((body) => !body.command);
  assert.equal(withoutCommand.length, 1);
  assert.equal(withoutCommand[0].waited, true, '另一个等待者应当继续等到超时，而不是被唤醒');
  await postResult(command, { ok: true, result: { rows: 1 } });
});

test('会话有在途命令时立即返回 busy，不挂起等待', async () => {
  const session = freshSession();
  const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A6', values: [[6]] });
  const taken = await (await nextRequest(session.sessionId, 0)).json();
  assert.equal(taken.command.commandId, command.commandId);
  const before = pollMetricsSnapshot(_store);
  const startedAt = Date.now();
  const body = await (await nextRequest(session.sessionId, 3000)).json();
  const elapsed = Date.now() - startedAt;
  assert.deepEqual(body, { ok: true, command: null, busy: true });
  assert.ok(elapsed < 1000, `忙时必须立即返回，实际 ${elapsed}ms`);
  assert.ok(pollMetricsSnapshot(_store).busy > before.busy);
  await post(`/api/commands/${command.commandId}/result`, { ok: true, result: { rows: 1 } });
});

test('轮询测量接口只返回计数与延迟', async () => {
  await handshake();
  const response = await handleConnectorFetch(new Request('http://127.0.0.1/api/metrics/commands', {
    method: 'GET', headers: { 'x-connector-token': token },
  }), { origin });
  const body = await response.json();
  assert.equal(response.status, 200);
  assert.equal(body.ok, true);
  for (const key of ['nextRequests', 'immediateCommand', 'busy', 'waited', 'timedOut', 'aborted', 'requeued', 'wakeCount', 'wakeLatencyMsMax', 'wakeLatencyMsAvg']) {
    assert.equal(typeof body.metrics[key], 'number', `缺少计数 ${key}`);
  }
  assert.equal(JSON.stringify(body).includes('wait-queue-document'), false, '测量接口不得泄露文档标识');
});

test('真实 socket 断开：服务端不把命令派给已经死掉的连接', async () => {
  const port = 46000 + Math.floor(Math.random() * 900);
  const close = await listenFixedPort(port, '127.0.0.1');
  try {
    const base = `http://127.0.0.1:${port}`;
    const handshakeResponse = await fetch(`${base}/api/handshake`);
    const localToken = (await handshakeResponse.json()).token;
    const session = freshSession();
    const controller = new AbortController();
    const pending = fetch(`${base}/api/sessions/${session.sessionId}/commands/next?waitMs=3000`, {
      headers: { 'x-connector-token': localToken },
      signal: controller.signal,
    }).catch((error) => ({ aborted: true, name: error?.name }));
    await sleep(60);
    controller.abort();
    await pending;
    await sleep(60);

    const command = enqueueCommand(_store, session, 'et.write_range', { address: 'A7', values: [[7]] });
    assert.equal(command.status, COMMAND_STATUS.QUEUED, '断开的连接不能带走命令');
    const fresh = await (await fetch(`${base}/api/sessions/${session.sessionId}/commands/next`, {
      headers: { 'x-connector-token': localToken },
    })).json();
    assert.equal(fresh.command.commandId, command.commandId);
    await fetch(`${base}/api/commands/${command.commandId}/result`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'x-connector-token': localToken },
      body: JSON.stringify({ ok: true, result: { rows: 1 } }),
    });
  } finally {
    await close();
  }
});

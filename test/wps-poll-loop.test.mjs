import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');

// 整文件装进 vm：只替换请求与命令执行，计时器换成可控假实现，
// 这样"挂起的长轮询""调度延迟"都能在测试里确定性地断言。
function harness(options = {}) {
  const host = options.host || 'et';
  const items = options.items || [{ Name: 'one' }];
  const collection = { get Count() { return items.length; }, Item(i) { return items[i - 1]; } };
  const app = host === 'et'
    ? { Workbooks: collection, get ActiveWorkbook() { return items[0] || null; } }
    : { Documents: collection, get ActiveDocument() { return items[0] || null; } };
  const calls = [];
  const timers = [];
  const errors = [];
  let seq = 0;
  const context = vm.createContext({
    location: { origin: 'http://localhost:40260' },
    console: { error: (...args) => { errors.push(args.map(String).join(' ')); } },
    setTimeout: (fn, ms) => { const id = ++seq; timers.push({ id, fn, ms: Number(ms) || 0, cancelled: false, ran: false }); return id; },
    clearTimeout: (id) => { const timer = timers.find(t => t.id === id); if (timer) timer.cancelled = true; },
    setInterval: (fn, ms) => { const id = ++seq; timers.push({ id, fn, ms: Number(ms) || 0, cancelled: false, ran: false }); return id; },
    clearInterval: (id) => { const timer = timers.find(t => t.id === id); if (timer) timer.cancelled = true; },
    crypto: { randomUUID: (() => { let n = 0; return () => `uuid-${++n}`; })() },
  });
  vm.runInContext(source, context);
  context.window = {};
  context.Application = app;
  context.mockNext = options.next || (async () => ({ command: null }));
  context.mockRequest = async (path, requestOptions = {}) => {
    const body = requestOptions.body ? JSON.parse(requestOptions.body) : null;
    calls.push({ path, options: requestOptions || {}, body });
    if (path.endsWith('/reconcile')) return { sessions: (body?.documents || []).map(d => ({ ...d, host })) };
    if (path.endsWith('/register')) return { session: { ...body } };
    if (path.endsWith('/heartbeat')) return { session: {} };
    if (path.includes('/commands/next')) return context.mockNext(path, requestOptions || {});
    if (path.includes('/result')) return { ok: true };
    return { ok: true };
  };
  vm.runInContext('wpsConnectorRequest = mockRequest', context);
  vm.runInContext('wpsConnectorActivateCommandTarget = () => {}', context);
  vm.runInContext('wpsConnectorExecute = async (command) => ({ echo: command.toolName })', context);
  const exec = (code) => vm.runInContext(code, context);
  const pendingTimers = () => timers.filter(t => !t.cancelled && !t.ran);
  const nextCalls = () => calls.filter(c => c.path.includes('/commands/next'));
  return { context, calls, timers, errors, exec, pendingTimers, nextCalls };
}

async function ready(h) {
  await h.exec('wpsConnectorRegister({background:true})');
  await h.exec('wpsConnectorReconcile()');
  assert.equal(h.calls.find(c => c.path.endsWith('/register')).body.commandProtocol, 'execution-id-v1');
  assert.equal(h.calls.find(c => c.path.endsWith('/reconcile')).body.commandProtocol, 'execution-id-v1');
  h.calls.length = 0;
}

test('后台轮询带 waitMs，且请求超时大于 waitMs（否则客户端会自己掐断等待）', async () => {
  const h = harness({ items: [{ Name: 'one' }], next: async () => ({ command: null, waited: true }) });
  await ready(h);
  h.exec('wpsConnectorSchedulePoll(0)');
  await h.pendingTimers().at(-1).fn();
  const next = h.nextCalls();
  assert.equal(next.length, 1);
  assert.equal(next[0].path.endsWith('?waitMs=20000'), true);
  assert.equal(next[0].options.timeoutMs, 25000);
});

test('显式调用不带 waitMs，并等待本轮轮询完成后返回布尔值', async () => {
  const h = harness({ items: [{ Name: 'one' }], next: async () => ({ command: null, waited: true }) });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce()'), false);
  const next = h.nextCalls();
  assert.equal(next.length, 1);
  assert.equal(next[0].path.includes('?waitMs='), false);
  assert.equal(next[0].options.timeoutMs, undefined);
});

test('同一会话同一时刻只挂一个 next 请求（单会话单消费者）', async () => {
  let release;
  const gate = new Promise((resolve) => { release = resolve; });
  const h = harness({ items: [{ Name: 'one' }], next: async () => { await gate; return { command: null, waited: true }; } });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce({background:true})'), true);
  assert.equal(h.nextCalls().length, 1);
  // 会话仍在等待时再次发起：不应再发第二个 next
  assert.equal(await h.exec('wpsConnectorPollOnce({background:true})'), false);
  assert.equal(h.nextCalls().length, 1);
  assert.equal(h.exec('wpsConnectorPollStatsSnapshot()').skippedInFlight, 1);
  release();
});

test('后台轮询没有跨会话屏障：慢会话不会拖住本轮返回', async () => {
  let slowResolved = false;
  let release;
  const gate = new Promise((resolve) => { release = resolve; });
  let n = 0;
  const h = harness({
    items: [{ Name: 'one' }, { Name: 'two' }],
    next: async () => {
      n += 1;
      if (n === 1) return { command: null, waited: true };
      await gate;
      slowResolved = true;
      return { command: null, waited: true };
    },
  });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce({background:true})'), true);
  assert.equal(h.nextCalls().length, 2);
  assert.equal(slowResolved, false);
  release();
});

test('处理完命令立刻再挂一次 next，并回写结果', async () => {
  let n = 0;
  const h = harness({
    items: [{ Name: 'one' }],
    next: async () => {
      n += 1;
      if (n === 1) return { command: { commandId: 'c1', executionId: 'e1', toolName: 'et.read_selection', input: { __wpsConnectorTarget: { documentKey: '/tmp/one.xlsx' } } } };
      return { command: null, waited: true };
    },
  });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce()'), true);
  assert.equal(h.nextCalls().length, 2);
  const result = h.calls.find(c => c.path.includes('/result'));
  assert.equal(result.body.ok, true);
  assert.equal(result.body.executionId, 'e1');
  assert.equal(result.body.documentKey, '/tmp/one.xlsx');
  assert.deepEqual(result.body.result, { echo: 'et.read_selection' });
  const stats = h.exec('wpsConnectorPollStatsSnapshot()');
  assert.equal(stats.commandsHandled, 1);
  assert.equal(stats.wakeCount, 1);
});

test('忙时立即返回 busy，不重复轮询也不补睡', async () => {
  const h = harness({ items: [{ Name: 'one' }], next: async () => ({ command: null, busy: true }) });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce()'), false);
  assert.equal(h.nextCalls().length, 1);
  assert.equal(h.exec('wpsConnectorPollStatsSnapshot()').busyReturns, 1);
});

test('长轮询超时返回 waited，计入 waitedReturns 且不再补一次 next', async () => {
  const h = harness({ items: [{ Name: 'one' }], next: async () => ({ command: null, waited: true }) });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce({background:true})'), true);
  await new Promise((resolve) => setTimeout(resolve, 0));
  assert.equal(h.nextCalls().length, 1);
  assert.equal(h.exec('wpsConnectorPollStatsSnapshot()').waitedReturns, 1);
});

test('会话不存在不抛错，只记一次错误并按无命令处理', async () => {
  const h = harness({
    items: [{ Name: 'one' }],
    next: async () => { const error = new Error('gone'); error.code = 'SESSION_NOT_FOUND'; throw error; },
  });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce()'), false);
  assert.equal(h.exec('wpsConnectorPollStatsSnapshot()').errors, 1);
});

test('命令到达延迟计入唤醒延迟统计', async () => {
  let n = 0;
  const h = harness({
    items: [{ Name: 'one' }],
    next: async () => {
      n += 1;
      if (n === 1) {
        await new Promise((resolve) => setTimeout(resolve, 30));
        return { command: { commandId: 'c1', executionId: 'e1', toolName: 'et.read_selection', input: { __wpsConnectorTarget: { documentKey: '/tmp/one.xlsx' } } } };
      }
      return { command: null, waited: true };
    },
  });
  await ready(h);
  assert.equal(await h.exec('wpsConnectorPollOnce()'), true);
  const stats = h.exec('wpsConnectorPollStatsSnapshot()');
  assert.equal(stats.wakeCount, 1);
  assert.ok(stats.wakeLatencyMsMax >= 25, `wakeLatencyMsMax=${stats.wakeLatencyMsMax}`);
  assert.ok(stats.wakeLatencyMsAvg >= 25, `wakeLatencyMsAvg=${stats.wakeLatencyMsAvg}`);
});

test('轮询统计只含计数与延迟，不含命令内容', async () => {
  const h = harness({ items: [{ Name: 'one' }] });
  await ready(h);
  const stats = h.exec('wpsConnectorPollStatsSnapshot()');
  assert.deepEqual(Object.keys(stats).sort(), [
    'busyReturns', 'commandsHandled', 'errors', 'immediateReturns', 'nextRequests',
    'skippedInFlight', 'waitedReturns', 'wakeCount', 'wakeLatencyMsAvg', 'wakeLatencyMsMax', 'wakeLatencyMsSum',
  ].sort());
  assert.equal(JSON.stringify(stats).includes('toolName'), false);
});

test('调度延迟：常规轮询不早于 250ms，显式唤醒用 50ms 下限', async () => {
  const h = harness({ items: [{ Name: 'one' }] });
  await ready(h);
  h.exec('wpsConnectorSchedulePoll(0)');
  assert.equal(h.pendingTimers().at(-1).ms, 750);
  h.exec('wpsConnectorSchedulePoll(10)');
  assert.equal(h.pendingTimers().at(-1).ms, 250);
  h.exec('wpsConnectorSchedulePoll(10, { explicit: true })');
  assert.equal(h.pendingTimers().at(-1).ms, 50);
});

test('一轮调度结束后按当前间隔重排，且不早于最小间隔', async () => {
  const h = harness({ items: [{ Name: 'one' }], next: async () => ({ command: null, waited: true }) });
  await ready(h);
  h.exec('wpsConnectorSchedulePoll(0)');
  await h.pendingTimers().at(-1).fn();
  const rescheduled = h.pendingTimers().at(-1);
  assert.ok(rescheduled, '应重新排一轮');
  assert.ok(rescheduled.ms >= 250 && rescheduled.ms <= 750, `rescheduled=${rescheduled.ms}`);
});

test('timeoutMs 只作用于本次请求，不转发给 fetch', async () => {
  const timers = [];
  const calls = [];
  let seq = 0;
  const context = vm.createContext({
    location: { origin: 'http://localhost:40260' },
    console: { error() {} },
    setTimeout: (fn, ms) => { timers.push(Number(ms) || 0); return ++seq; },
    clearTimeout: () => {},
    crypto: { randomUUID: () => 'id' },
    fetch: async (url, options) => {
      calls.push({ url, options });
      return {
        ok: true,
        status: 200,
        json: async () => (url.endsWith('/api/health') ? { name: 'connector-suite-dsh' } : url.endsWith('/api/handshake') ? { token: 't' } : { ok: true }),
      };
    },
  });
  vm.runInContext(source, context);
  await vm.runInContext("wpsConnectorRequest('/api/sessions/register', { timeoutMs: 1234, method: 'POST', body: '{}' })", context);
  const register = calls.find(c => c.url.endsWith('/api/sessions/register'));
  assert.equal('timeoutMs' in register.options, false);
  assert.equal(register.options.method, 'POST');
  assert.ok(timers.includes(1234), `timers=${JSON.stringify(timers)}`);
  assert.equal(timers.includes(5000), false);
});

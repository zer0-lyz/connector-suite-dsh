import { incrementalCapabilities } from "./capabilities.js";
// 登记一个状态查询工具，可以直接在 DSH 对话里检查插件是否正常。
// tools 服务用可选方式获取（ctx.get），拿不到就跳过，不影响插件其它部分。
import { BRIDGES } from './legacyBridge.js';
// 版本号和面板显示的是同一个值：都来自 routes.js 从 package.json 读出的 PRODUCT_VERSION。
import { PRODUCT_VERSION, _store as store, ensureLoaded } from './routes.js';
import { resolveThreadIdentity, lineageHintOf } from './deepseekCatalog.js';
import { agentCommands } from './toolRunner.js';
import { deepseekBindingStatus, documentLockSnapshot } from './bindingStore.js';
import { commandPumpStatus } from './sessionStore.js';

export function buildCommandChannel(store, identity) {
  // 当前进程内的文档写锁快照：持有人（grants）、区域/整文档模式（mode）和等待者（waiters），
  // 空闲时是空数组。主对话用它排查"谁在写、谁在等"。
  const documentLocks = documentLockSnapshot(store) || [];
  const commands = agentCommands(store, identity);
  const unknown = [];
  let queuedCount = 0;
  let dispatchedCount = 0;
  const bySession = new Map();
  for (const command of commands) {
    if (command.status === 'queued') queuedCount += 1;
    else if (command.status === 'dispatched') dispatchedCount += 1;
    else if (command.status === 'unknown' && !command.reconciled) unknown.push(command);

    let stats = bySession.get(command.sessionId);
    if (!stats) {
      stats = { locked: null, timeoutCount: 0, lateReceiptCount: 0 };
      bySession.set(command.sessionId, stats);
    }
    if (!stats.locked && (command.status === 'dispatched' || command.status === 'unknown') && !command.reconciled) {
      stats.locked = command;
    }
    if (command.timedOutAt) stats.timeoutCount += 1;
    stats.lateReceiptCount += command.lateReceipts?.length || 0;
  }
  const sessions = [];
  for (const session of store.sessions.values()) {
    if (deepseekBindingStatus(store, session, identity) !== 'this-thread') continue;
    const stats = bySession.get(session.sessionId);
    const locked = stats?.locked || null;
    sessions.push({
      sessionId: session.sessionId, host: session.host, status: session.status, capabilities: incrementalCapabilities(session, commandPumpStatus(store,session)),
      lastSeenAt: session.lastSeenAt || null, commandPumpStatus: commandPumpStatus(store, session),
      inFlight: locked ? { commandId: locked.commandId, toolName: locked.toolName, status: locked.status,
        dispatchedAt: locked.deliveredAt || null,
        ...(locked.progress ? { progress:{...locked.progress} } : {}),
        lockAgeMs: locked.deliveredAt ? Math.max(0, Date.now() - Date.parse(locked.deliveredAt)) : null } : null,
      timeoutCount: stats?.timeoutCount || 0,
      lateReceiptCount: stats?.lateReceiptCount || 0,
    });
  }
  return {
    available: true, sessions, commandCount: commands.length,
    documentLocks,
    queuedCount,
    dispatchedCount,
    unknownCount: unknown.length,
    unknown: unknown.slice(0, 20).map((item) => ({
      commandId: item.commandId, sessionId: item.sessionId, toolName: item.toolName,
      status: item.status, lateReceipts: (item.lateReceipts || []).map((receipt) => ({ digest: receipt.digest, ok: receipt.ok, at: receipt.at })),
    })),
    truncated: unknown.length > 20,
  };
}

export function registerStatusTool(ctx, state, {backend=null}={}) {
  let tools = null;
  try { tools = typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { tools = null; }
  if (!tools || typeof tools.register !== 'function') return () => {};

  const off = tools.register({
    name: 'connector_suite_status',
    isConcurrencySafe: () => true,
    description: '查看 Connector Suite 实际插件版本、当前已绑定宿主实际 clientVersion/clientBuild、工具族/能力门禁、命令通道与异常回执。仅身份/能力未知或连接失败需要诊断时使用，不要反复查状态或源码。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result) }] },
    async execute(_args, exec) {
      // 端口是插件自己开的，就绪与否 index.js 说了算，这里只读不探测：
      // 探测要发一次网络请求，插件没起来时既慢又会把"端口被占"和"进程没跑"混成一件事。
      if(backend){
        const identity=exec?.agent?.session?.id?await resolveThreadIdentity(ctx,String(exec.agent.session.id),undefined,lineageHintOf(exec)):null;
        return backend.status(identity);
      }
      const httpPort = state.fixedPort ?? null;
      const httpsPort = state.httpsPort ?? null;
      const ports = { wps: httpPort, office: httpsPort };
      const portErrors = { wps: state.fixedPortError ?? null, office: state.httpsPortError ?? null };
      const bridges = BRIDGES.map((bridge) => {
        const port = ports[bridge.id] ?? null;
        const error = portErrors[bridge.id] ?? null;
        return { id: bridge.id, label: bridge.label, url: port ? `${bridge.scheme}://${bridge.host}:${port}` : '', reachable: Boolean(port) && !error, error };
      });
      let commandChannel = { available: false, reason: '无法确认当前对话身份。' };
      if (exec?.agent?.session?.id) {
        try {
          await ensureLoaded();
          const identity = await resolveThreadIdentity(ctx, String(exec.agent.session.id), undefined, lineageHintOf(exec));
          if (identity?.threadId && identity?.projectId) {
            commandChannel = buildCommandChannel(store, identity);
            if (identity.inherited) {
              commandChannel.inherited = {
                actingThreadId: identity.actingThreadId,
                rootThreadId: identity.rootThreadId,
                delegationDepth: identity.delegationDepth,
              };
            }
            // 最近由子智能体发起的写入，供排查"是谁改的文档"。
            const subagentWrites = (store.writeAudit || []).filter((entry) => entry.inherited).slice(-20);
            if (subagentWrites.length) commandChannel.subagentWrites = subagentWrites;
          }
        } catch { commandChannel = { available: false, reason: '当前对话命令诊断不可用。' }; }
      }
      return {
        plugin: 'connector-suite-dsh',
        version: PRODUCT_VERSION,
        running: true,
        startedAt: state.startedAt,
        dshOrigin: state.dshOrigin ?? '（未取得）',
        fixedPort: httpPort,
        fixedPortError: state.fixedPortError ?? null,
        httpsPort,
        httpsPortError: state.httpsPortError ?? null,
        bridges,
        commandChannel,
        documentToolCount: state.documentToolCount ?? 0,
        documentTools: state.documentTools ?? [],
        documentToolsIndependent: state.documentToolsIndependent ?? [],
        documentToolIndependentCount: state.documentToolsIndependent?.length ?? 0,
        documentToolsAliases: state.documentToolsAliases ?? [],
        documentToolAliasCount: state.documentToolsAliases?.length ?? 0,
        documentToolsSkipped: state.documentToolsSkipped ?? [],
        documentToolsFailed: state.documentToolsFailed ?? [],
        documentToolsMissingSchemas: state.documentToolsMissingSchemas ?? [],
        note: '文档读写走插件自己的会话库，端口是插件自己开的（bridges）。某个端口 reachable 为 false 时，对应一侧的加载项连不上。',
      };
    },
  });
  return off;
}

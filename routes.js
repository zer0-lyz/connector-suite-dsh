// bridge 的文档读写接口。路径、字段、错误码都照原版写，
// 这样加载项不改一行代码就能切过来，旧后台和新插件可以并存。
//
// 两条宿主通道共用同一套处理逻辑：
//   - DSH 自己的端口：/api/connector/<接口>（精确路径，逐条登记）
//   - 固定端口：直接用原版路径 /api/<接口>，加载项不用改
import { createServer } from 'node:http';
import { randomBytes, timingSafeEqual } from 'node:crypto';

import {
  createStore, nowIso, queryBool, normalizeHost, documentKeyFor, publicSession,
  registerSession, heartbeatSession, takeNextCommand, completeCommand,
  listSessions, commandDebugSummary, pruneOfflineSessions,
} from './sessionStore.js';
import {
  loadBindings, persistBindings, removeBinding,
  findBindingForSession, upsertBinding, savedAgentThread,
} from './bindingStore.js';
import {
  statusForError, selectSession, dispatchToSession, deepseekSessions, deepseekTool,
} from './toolRunner.js';
import { readSystemClipboard, writeSystemClipboard } from './clipboard.js';

// connection.fetch 只接受 /api 下的精确路径，所以新接口统一挂在这个前缀下。
// 固定端口上同时提供原版路径（/api/sessions/...），加载项不用改。
export const ROUTE_PREFIX = '/api/connector';

// 原版 bridge 的面板地址。面板发请求时带的 origin 就是它。
const ADDIN_ORIGIN = 'http://127.0.0.1:3891';

// 每次启动生成一个随机标识。加载项先从固定端口取到它，再带着它访问。
// 只做基本防护，不替代系统权限。
let processToken = randomBytes(24).toString('hex');
export function resetToken() { processToken = randomBytes(24).toString('hex'); }

const CORS_HEADERS = {
  'access-control-allow-origin': '*',
  'access-control-allow-methods': 'GET,POST,DELETE,OPTIONS',
  'access-control-allow-headers': 'content-type, x-connector-token',
};

const json = (status, body) => new Response(JSON.stringify(body, null, 2), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...CORS_HEADERS },
});

const sendError = (error) => json(statusForError(error), {
  ok: false,
  error: { code: error?.code || 'INTERNAL_ERROR', message: error?.message || String(error), details: error?.details || {} },
});

const notFound = (method, path) => json(404, { ok: false, error: { code: 'NOT_FOUND', message: `Route not found: ${method} ${path}`, details: {} } });

function tokenMatches(sent) {
  const a = Buffer.from(String(sent || ''));
  const b = Buffer.from(processToken);
  return a.length === b.length && timingSafeEqual(a, b);
}

const unauthorized = () => json(401, { ok: false, error: { code: 'UNAUTHORIZED', message: '访问标识缺失或不正确，请先调用 handshake', details: {} } });

/** 读请求体；空体返回空对象，坏 JSON 抛 400。 */
async function readJson(request) {
  const text = await request.text();
  if (!text.trim()) return {};
  try { return JSON.parse(text); } catch { throw { code: 'BAD_JSON', status: 400, message: '请求内容不是合法的 JSON' }; }
}

/** 面板来源检查：只在带 origin 时比对，和原版一致（不带 origin 直接放行）。 */
function assertAgentOrigin(request) {
  const origin = String(request.headers.get('origin') || '');
  if (!origin) return;
  if (origin !== new URL(ADDIN_ORIGIN).origin) {
    throw { code: 'AGENT_ORIGIN_REFUSED', message: '该接口只允许 WPS Connector 面板访问。', details: { origin, expected: ADDIN_ORIGIN } };
  }
}

/** 把 DSH 路径 /api/connector/xxx 归一成原版路径 /api/xxx。 */
function normalizePath(path) {
  return path.startsWith(`${ROUTE_PREFIX}/`) ? `/api/${path.slice(ROUTE_PREFIX.length + 1)}` : path;
}

// ── 状态 ────────────────────────────────────────────────────────────────
const store = createStore();
let loaded = null;

/** 启动时把磁盘上的绑定和对话状态读进内存。只会跑一次。 */
export function ensureLoaded() {
  if (!loaded) loaded = loadBindings(store).catch((error) => {
    loaded = null;
    throw error;
  });
  return loaded;
}

export function getStore() { return store; }

/** 工具清单：直接复用原版的定义，加载项和 DSH 看到的是同一份。 */
let toolCache = null;
export async function loadTools() {
  if (toolCache) return toolCache;
  const candidates = [
    process.env.CONNECTOR_SUITE_TOOLS,
    // 随插件打包的那份，装插件后就能用，不依赖本机有没有装旧版
    new URL('./assets/shared/toolSchemas.js', import.meta.url).href,
  ].filter(Boolean);
  for (const spec of candidates) {
    try {
      const mod = await import(spec);
      if (Array.isArray(mod.tools)) { toolCache = mod.tools; return toolCache; }
    } catch { /* 试下一个 */ }
  }
  toolCache = [];
  return toolCache;
}

/** 工具清单不可用时退化成"按名字放行"，不阻塞文档读写。 */
const FALLBACK_TOOL_PATTERN = /^(wps|et|wpp)\.[a-z_]+$/;
async function toolExists(name) {
  const tools = await loadTools();
  if (!tools.length) return FALLBACK_TOOL_PATTERN.test(name);
  return tools.some((tool) => tool.name === name);
}

function requireSession(sessionId) {
  pruneOfflineSessions(store);
  const session = store.sessions.get(sessionId);
  if (!session) throw { code: 'SESSION_NOT_FOUND', message: `Session not found: ${sessionId}` };
  return session;
}

// ── 面板视图：面板当前停在哪个页签，只存在内存里 ────────────────────────
const paneViews = new Map();

/** 把面板传来的页签名归一成四个合法值，其余一律回到"连接器"。 */
function normalizePaneView(view) {
  const requested = String(view || '').trim().toLowerCase();
  if (requested === 'agent') return 'agent';
  if (requested === 'sync' || requested === 'table-sync') return 'sync';
  if (['table-format', 'table-format-template', '格式模板', '表格格式'].includes(requested)) return 'table-format';
  return 'connector';
}

function getPaneView(sessionId) {
  requireSession(sessionId);
  return paneViews.get(sessionId) || { view: 'connector', updatedAt: '' };
}

function setPaneView(sessionId, view) {
  requireSession(sessionId);
  const state = { view: normalizePaneView(view), updatedAt: nowIso() };
  paneViews.set(sessionId, state);
  return state;
}

/**
 * 处理一个请求。
 * @param opts.admit  可选。DSH 环境下传入 ctx.connection.requestRejection，沿用 DSH 的安全检查。
 * @param opts.origin 可选。当前 DSH 的访问地址，用于告诉加载项。
 */
export async function handleConnectorFetch(request, { admit, origin } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const rawPath = url.pathname;
  const path = normalizePath(rawPath);
  const method = (request.method || 'GET').toUpperCase();

  // 浏览器跨站请求一律拒绝（放在最前面，不给任何接口开口子）
  if (request.headers.get('sec-fetch-site') === 'cross-site') {
    return json(403, { ok: false, error: { code: 'FORBIDDEN', message: '不接受跨站请求', details: {} } });
  }
  if (method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS_HEADERS });

  // 健康检查和握手：不需要标识，任何本机程序都能用
  if (path === '/api/health' && method === 'GET') {
    return json(200, { ok: true, name: 'connector-suite-dsh', time: nowIso(), origin: origin ?? null });
  }
  if (path === '/api/handshake' && method === 'GET') {
    return json(200, { token: processToken, origin: origin ?? null });
  }

  // 宿主自己的安全检查（DSH 环境下会拒绝非本机访问）
  if (admit) {
    const rejection = admit({ method, url: rawPath + url.search, headers: Object.fromEntries(request.headers) });
    if (rejection !== undefined && rejection !== null) {
      return json(rejection, { ok: false, error: { code: rejection === 401 ? 'UNAUTHORIZED' : 'FORBIDDEN', message: 'rejected by host', details: {} } });
    }
  }
  if (!tokenMatches(request.headers.get('x-connector-token'))) return unauthorized();

  // 演示用的两条接口保留，方便以后排查连通性
  if (path === '/api/ping' && method === 'GET') {
    return json(200, { ok: true, pong: true, via: origin ? 'dsh' : 'fixed-port' });
  }
  if (path === '/api/echo' && method === 'POST') {
    return json(200, { ok: true, echo: await readJson(request) });
  }

  try {
    await ensureLoaded();
    return await dispatch(request, url, path, method);
  } catch (error) {
    return sendError(error);
  }
}

/** 真正的路由分发表。 */
async function dispatch(request, url, path, method) {
  // ── 通用转发：DSH 端口上没法登记带会话号/命令号的路径，用这一条代转 ──
  // 用法：POST /api/connector/call  {"method":"POST","path":"/api/sessions/S1/heartbeat","body":{}}
  if (path === '/api/call' && method === 'POST') {
    const input = await readJson(request);
    const targetMethod = String(input.method || 'GET').toUpperCase();
    const targetPath = normalizePath(String(input.path || ''));
    if (!targetPath.startsWith('/api/') || targetPath === '/api/call') {
      throw { code: 'INVALID_ARGUMENT', status: 400, message: 'call 只能转发 /api 下的其他接口', details: { path: targetPath } };
    }
    if (!['GET', 'POST', 'DELETE'].includes(targetMethod)) {
      throw { code: 'INVALID_ARGUMENT', status: 400, message: '不支持的请求方法', details: { method: targetMethod } };
    }
    const forwardUrl = new URL(targetPath, 'http://127.0.0.1');
    if (input.query && typeof input.query === 'object') {
      for (const [key, value] of Object.entries(input.query)) {
        if (value !== undefined && value !== null) forwardUrl.searchParams.set(key, String(value));
      }
    }
    const forwardHeaders = new Headers();
    for (const name of ['origin', 'sec-fetch-site', 'content-type']) {
      const value = request.headers.get(name);
      if (value) forwardHeaders.set(name, value);
    }
    forwardHeaders.set('x-connector-token', processToken);
    const forwardBody = targetMethod === 'GET' || input.body === undefined ? undefined : JSON.stringify(input.body);
    const forwardRequest = new Request(forwardUrl, { method: targetMethod, headers: forwardHeaders, body: forwardBody });
    return dispatch(forwardRequest, forwardUrl, targetPath, targetMethod);
  }

  // ── 辅助接口 ──
  if (path === '/api/tools/schema' && method === 'GET') {
    return json(200, { ok: true, tools: await loadTools() });
  }
  if (path === '/api/debug/commands' && method === 'GET') {
    return json(200, { ok: true, ...commandDebugSummary(store) });
  }
  if (path === '/api/clipboard' && method === 'GET') {
    assertAgentOrigin(request);
    return json(200, { ok: true, text: await readSystemClipboard() });
  }
  if (path === '/api/clipboard' && method === 'POST') {
    assertAgentOrigin(request);
    const input = await readJson(request);
    await writeSystemClipboard(input.text);
    return json(200, { ok: true });
  }

  // ── 会话列表与注册 ──
  if (path === '/api/sessions' && method === 'GET') {
    const input = Object.fromEntries(url.searchParams.entries());
    const sessions = listSessions(store, input);
    return json(200, {
      ok: true, sessions, count: sessions.length,
      filters: {
        onlyOnline: queryBool(input.onlyOnline, false),
        includeOffline: queryBool(input.includeOffline, false),
        host: input.host ? normalizeHost(input.host) : '',
        onlyBound: queryBool(input.onlyBound, false),
      },
    });
  }
  if (path === '/api/sessions/register' && method === 'POST') {
    const body = await readJson(request);
    const session = registerSession(store, body);
    session.binding = findBindingForSession(store, session) || null;
    return json(200, { ok: true, session: publicSession(store, session) });
  }

  // ── 会话级接口（带会话号）──
  const binding = /^\/api\/sessions\/([^/]+)\/binding$/.exec(path);
  if (binding) {
    const session = requireSession(binding[1]);
    if (method === 'GET') {
      session.binding = findBindingForSession(store, session) || null;
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), binding: session.binding });
    }
    if (method === 'POST') {
      const body = await readJson(request);
      if (body.documentIdentity || body.documentName || body.documentPath || body.host) {
        session.documentIdentity = body.documentIdentity || session.documentIdentity;
        session.documentName = body.documentName || session.documentName;
        session.host = normalizeHost(body.host || session.host);
        session.documentKey = documentKeyFor(session);
      }
      // upsertBinding 在解除绑定时返回的是"是否删掉了"的布尔值，不是绑定本身。
      // 统一从会话上取，取不到就是 null。
      const saved = await upsertBinding(store, session, body.binding || body);
      await persistBindings(store);
      return json(200, { ok: true, session: publicSession(store, session), binding: session.binding || null, cleared: saved === false || saved === true ? saved : false });
    }
    if (method === 'DELETE') {
      // 原版 WPS bridge 没有这条；Office 版有。补上，让面板的"解除绑定"能工作。
      const cleared = await removeBinding(store, session);
      return json(200, { ok: true, session: publicSession(store, session), binding: null, cleared });
    }
  }

  const paneView = /^\/api\/sessions\/([^/]+)\/pane-view$/.exec(path);
  if (paneView && method === 'GET') {
    return json(200, { ok: true, sessionId: paneView[1], ...getPaneView(paneView[1]) });
  }
  if (paneView && method === 'POST') {
    const body = await readJson(request);
    return json(200, { ok: true, sessionId: paneView[1], ...setPaneView(paneView[1], body.view) });
  }

  const scope = /^\/api\/sessions\/([^/]+)\/operation-scope$/.exec(path);
  if (scope && method === 'POST') {
    const session = requireSession(scope[1]);
    const body = await readJson(request);
    const mode = body.mode === 'selection' ? 'selection' : 'document';
    session.operationScope = mode === 'selection'
      ? { mode, confirmedAt: nowIso(), context: body.context || session.activeContext || {} }
      : { mode: 'document', confirmedAt: nowIso() };
    session.lastSeenAt = nowIso();
    return json(200, { ok: true, session: publicSession(store, session), operationScope: session.operationScope });
  }

  const refresh = /^\/api\/sessions\/([^/]+)\/active-context\/refresh$/.exec(path);
  if (refresh && method === 'POST') {
    const session = requireSession(refresh[1]);
    if (session.status !== 'online') throw { code: 'SESSION_OFFLINE', message: 'Session is offline.', details: { sessionId: session.sessionId } };
    const host = String(session.host || '');
    const tool = host.startsWith('et') ? 'et.read_selection' : host.startsWith('wpp') ? 'wpp.read_selection' : '';
    if (!tool) throw { code: 'HOST_UNSUPPORTED', message: 'Active context refresh is only supported for WPS ET/WPP sessions.', details: { host: session.host } };
    const body = await readJson(request).catch(() => ({}));
    const force = body.force === true;
    const lastMs = Number(session.lastActiveContextRefreshMs || 0);
    const elapsed = Date.now() - lastMs;
    const minInterval = 5000;
    if (!force && session.activeContext && elapsed >= 0 && elapsed < minInterval) {
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), activeContext: session.activeContext, cached: true, nextRefreshAfterMs: minInterval - elapsed });
    }
    try {
      const result = await dispatchToSession(store, tool, { sessionId: session.sessionId }, { requireBinding: false });
      session.activeContext = result.result || session.activeContext;
      session.lastActiveContextRefreshMs = Date.now();
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), activeContext: session.activeContext, commandId: result.commandId, cached: false });
    } catch (error) {
      throw { code: error?.code || 'ACTIVE_CONTEXT_REFRESH_FAILED', message: error?.message || String(error), details: error?.details || {} };
    }
  }

  const heartbeat = /^\/api\/sessions\/([^/]+)\/heartbeat$/.exec(path);
  if (heartbeat && method === 'POST') {
    const session = requireSession(heartbeat[1]);
    const body = await readJson(request);
    heartbeatSession(store, session, body);
    session.binding = findBindingForSession(store, session) || session.binding || null;
    return json(200, { ok: true, session: publicSession(store, session) });
  }

  const nextCommand = /^\/api\/sessions\/([^/]+)\/commands\/next$/.exec(path);
  if (nextCommand && method === 'GET') {
    const session = requireSession(nextCommand[1]);
    const taken = takeNextCommand(store, session);
    if (taken.busy) return json(200, { ok: true, command: null, busy: true });
    if (!taken.command) return json(200, { ok: true, command: null });
    return json(200, { ok: true, command: taken.command });
  }

  const commandResult = /^\/api\/commands\/([^/]+)\/result$/.exec(path);
  if (commandResult && method === 'POST') {
    const command = store.commands.get(commandResult[1]);
    if (!command) throw { code: 'COMMAND_NOT_FOUND', message: `Command not found: ${commandResult[1]}` };
    const body = await readJson(request);
    const status = completeCommand(store, command, body);
    return json(200, { ok: true, commandId: command.commandId, status });
  }

  // ── 工具调用 ──
  const toolCall = /^\/api\/tools\/([^/]+)\/([^/]+)$/.exec(path);
  if (toolCall && method === 'POST') {
    const toolName = `${toolCall[1]}.${toolCall[2]}`;
    if (!(await toolExists(toolName))) throw { code: 'TOOL_NOT_FOUND', message: `Unknown tool: ${toolName}` };
    const input = await readJson(request);
    const result = await dispatchToSession(store, toolName, input);
    return json(200, { ok: true, ...result });
  }

  // ── DSH 对话入口 ──
  if (path === '/api/deepseek/sessions' && method === 'POST') {
    const body = await readJson(request);
    const sessions = deepseekSessions(store, String(body.threadId || ''));
    return json(200, { ok: true, sessions, count: sessions.length });
  }
  if (path === '/api/deepseek/tool' && method === 'POST') {
    const result = await deepseekTool(store, await readJson(request));
    return json(200, { ok: true, ...result });
  }

  return notFound(method, path);
}

/** 供插件内部直接调用工具（不经过 HTTP），跳过来源和标识检查。 */
export async function runTool(toolName, input = {}) {
  await ensureLoaded();
  if (!(await toolExists(toolName))) throw { code: 'TOOL_NOT_FOUND', message: `Unknown tool: ${toolName}` };
  return dispatchToSession(store, toolName, input);
}

/**
 * 在固定端口上开监听，把请求交给同一套处理逻辑。
 * 加载项永远访问这个固定端口，不需要知道 DSH 这次用的是哪个端口。
 * @returns 关闭函数
 */
export async function listenFixedPort(port, host = '127.0.0.1') {
  const server = createServer(async (req, res) => {
    try {
      const url = new URL(req.url || '/', `http://${host}:${port}`);
      const headers = new Headers();
      for (const [key, value] of Object.entries(req.headers)) {
        if (value === undefined) continue;
        if (Array.isArray(value)) for (const v of value) headers.append(key, v);
        else headers.set(key, value);
      }
      const hasBody = req.method !== 'GET' && req.method !== 'HEAD';
      const request = new Request(url, { method: req.method, headers, body: hasBody ? req : undefined, duplex: 'half' });
      const response = await handleConnectorFetch(request, { origin: null });
      res.writeHead(response.status, Object.fromEntries(response.headers));
      res.end(Buffer.from(await response.arrayBuffer()));
    } catch (error) {
      if (!res.headersSent) res.writeHead(500, { 'content-type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: { code: 'INTERNAL_ERROR', message: String(error?.message || error), details: {} } }));
    }
  });
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(port, host, resolve); });
  return () => new Promise((resolve) => { server.close(() => resolve()); server.closeAllConnections?.(); });
}

// 导出给离线测试用
export { store as _store, selectSession, savedAgentThread };

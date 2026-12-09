// 原版后台适配层：让插件通过 HTTP 调用已经在跑的 WPS / Office 后台。
//
// 为什么需要它：WPS 和 Office 的加载项把后台地址写死了（40215 / 40115），
// 插件自己另开端口它们连不上。所以插件不去抢加载项的连接，而是把
// "列出文档 / 绑定对话 / 调用工具"这些动作转发给原版后台。
//
// 好处是数据只有一份：绑定和文档状态都在原版后台的内存里，
// 插件写进去之后，原版面板、加载项、对话三边立刻一致。
//
// 原版后台对来源的校验是"有 Origin 头才比对"，不带 Origin 头直接放行，
// 所以这里全部不带 Origin。

const DEFAULT_TIMEOUT_MS = 15000;
// 单个工具的上限。WPS Mac 上有些工具要逐个跨进程访问文档对象（列样式、读格式
// 之类），正常也要十几秒，所以不能压太短。
//
// 必须低于调用通道自己的 60 秒限制：外层设得比 60 秒长没有意义，通道会先掐断，
// 那时报出来的是一句笼统的"命令超时"，看不出是哪个工具。所以这里给 55 秒，
// 让插件自己先超时，才能报出工具名和调整办法。
//
// 工具内部的时间预算（budgetMs 之类）上限要再低一档（45 秒），保证它总能
// 在外层超时之前自己停下来、把已经取到的部分结果交回来，而不是被外层掐断后
// 什么都不剩。
const TOOL_TIMEOUT_MS = 55000;

/** 原版后台地址。可以用环境变量覆盖，方便测试或改端口。 */
export const BRIDGES = [
  { id: 'wps', label: 'WPS', base: process.env.WPS_CONNECTOR_BRIDGE_URL || 'http://127.0.0.1:40215' },
  { id: 'office', label: 'Office', base: process.env.OFFICE_CONNECTOR_BRIDGE_URL || 'http://127.0.0.1:40115' },
];

function bridgeById(id) {
  return BRIDGES.find((bridge) => bridge.id === id) || null;
}

/** 原版后台的 host 取值：WPS 用 et/wpp，Office 用 Excel/Word。 */
export function bridgeIdForHost(host) {
  const text = String(host || '').toLowerCase();
  if (text === 'excel' || text === 'word' || text.startsWith('excel') || text.startsWith('word')) return 'office';
  return 'wps';
}

function describeError(payload, fallback) {
  const error = payload?.error;
  if (!error) return fallback;
  const message = error.message || fallback;
  const code = error.code ? `（${error.code}）` : '';
  return `${message}${code}`;
}

/**
 * 调一次原版后台。
 * @returns 解析后的 JSON；后台不可达或返回非 JSON 时抛出带中文说明的错误。
 */
export async function callBridge(bridgeId, path, { method = 'GET', body, timeoutMs = DEFAULT_TIMEOUT_MS } = {}) {
  const bridge = bridgeById(bridgeId);
  if (!bridge) throw new Error(`未知的后台：${bridgeId}`);

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  let response;
  try {
    response = await fetch(`${bridge.base}${path}`, {
      method,
      headers: body ? { 'Content-Type': 'application/json' } : undefined,
      body: body ? JSON.stringify(body) : undefined,
      signal: controller.signal,
    });
  } catch (error) {
    const reason = error?.name === 'AbortError' ? '响应超时' : (error?.message || '连接失败');
    // 超时要说清楚是哪个工具、给了多久、怎么调，避免只看到一句"未响应"。
    if (error?.name === 'AbortError' && path === '/api/deepseek/tool') {
      const tool = body?.tool || '未知工具';
      throw new Error(
        `${bridge.label} 后台在 ${timeoutMs / 1000} 秒内没有返回 ${tool} 的结果。` +
        `如果这个工具本来就很慢（列样式、读格式之类），可以调大它的 budgetMs 参数；` +
        `如果它应该很快，多半是 ${bridge.label} 那边卡住了，打开文档点一下再试。`,
      );
    }
    throw new Error(`${bridge.label} 后台未响应（${reason}）。请确认它正在运行。`);
  } finally {
    clearTimeout(timer);
  }

  let payload = null;
  try {
    payload = await response.json();
  } catch {
    throw new Error(`${bridge.label} 后台返回了无法解析的内容（HTTP ${response.status}）。`);
  }
  if (!response.ok || payload?.ok === false) {
    const error = new Error(describeError(payload, `${bridge.label} 后台拒绝了请求（HTTP ${response.status}）。`));
    error.code = payload?.error?.code || `HTTP_${response.status}`;
    error.details = payload?.error?.details || {};
    throw error;
  }
  return payload;
}

/** 某个后台是否在线。不抛错，返回布尔值。 */
export async function probeBridge(bridgeId) {
  try {
    await callBridge(bridgeId, '/api/sessions', { timeoutMs: 3000 });
    return true;
  } catch {
    return false;
  }
}

/** 后台心跳过期时间：超过这么久没心跳的会话不算在线（与原版工具入口一致）。 */
const STALE_MS = 60000;

function isFresh(session) {
  const seen = Date.parse(session?.lastSeenAt || '');
  if (!Number.isFinite(seen)) return true; // 没有心跳时间就按在线处理
  return Date.now() - seen < STALE_MS;
}

function toBrief(session, bridgeId) {
  return {
    sessionId: session.sessionId,
    bridge: bridgeId,
    host: session.host,
    documentName: session.documentName || '（未命名）',
    documentKey: session.documentKey || '',
    status: session.status,
    boundToThisThread: false,
  };
}

/**
 * 列出两个后台上所有在线文档。
 * 某个后台没开就跳过，不影响另一个。
 */
export async function listOnlineDocuments() {
  const results = await Promise.all(BRIDGES.map(async (bridge) => {
    try {
      const payload = await callBridge(bridge.id, '/api/sessions');
      const sessions = Array.isArray(payload?.sessions) ? payload.sessions : [];
      return sessions
        .filter((session) => session?.status === 'online' && isFresh(session))
        .map((session) => toBrief(session, bridge.id));
    } catch {
      return [];
    }
  }));
  return results.flat();
}

/** 列出已经绑定到某个对话的在线文档（原版后台自己筛，不用插件猜）。 */
export async function listBoundDocuments(threadId) {
  const results = await Promise.all(BRIDGES.map(async (bridge) => {
    try {
      const payload = await callBridge(bridge.id, '/api/deepseek/sessions', {
        method: 'POST',
        body: { threadId },
      });
      const sessions = Array.isArray(payload?.sessions) ? payload.sessions : [];
      return sessions.map((session) => toBrief(session, bridge.id));
    } catch {
      return [];
    }
  }));
  return results.flat();
}

/**
 * 把一个文档绑定到某个对话。
 * 走原版后台的 provider-binding：它会同时更新内存和落盘文件，
 * 所以原版面板马上能看到，不用重启后台。
 */
export async function bindSessionToThread(bridgeId, sessionId, threadId, threadTitle = '') {
  const payload = await callBridge(bridgeId, `/api/agent/${encodeURIComponent(sessionId)}/provider-binding`, {
    method: 'POST',
    body: {
      provider: 'deepseek',
      binding: { threadId: String(threadId), threadTitle: String(threadTitle || '') },
    },
  });
  return payload?.binding || null;
}

/** 解除一个文档上的对话绑定（传空 binding，原版后台会删掉这条记录）。 */
export async function unbindSession(bridgeId, sessionId) {
  const payload = await callBridge(bridgeId, `/api/agent/${encodeURIComponent(sessionId)}/provider-binding`, {
    method: 'POST',
    body: { provider: 'deepseek', binding: {} },
  });
  return payload?.binding ?? null;
}

/** 通过原版后台执行一个文档工具。 */
export async function callDocumentTool(bridgeId, toolName, input, threadId) {
  const payload = await callBridge(bridgeId, '/api/deepseek/tool', {
    method: 'POST',
    body: { threadId: String(threadId), tool: toolName, input: input || {} },
    timeoutMs: TOOL_TIMEOUT_MS,
  });
  return payload?.result ?? payload;
}

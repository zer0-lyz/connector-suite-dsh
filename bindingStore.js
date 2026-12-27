// 文档绑定：记录"哪个文档属于哪个项目 / 哪个对话"。
// 默认使用插件独立目录，避免与旧 bridge 并行写入时覆盖其绑定。
import { readFile, writeFile, mkdir, rename, unlink } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { homedir } from 'node:os';
import { randomUUID } from 'node:crypto';
import { canonicalDocumentKey, documentKeyFor, normalizeHost, normalizeText } from './sessionStore.js';
import { setDocumentLockProvider } from './sessionStore.js';

// 默认目录：macOS / Linux 沿用 ~/.local/share；Windows 用 %LOCALAPPDATA%，
// 环境变量缺失时回退到 <homedir>/AppData/Local。WPS_CONNECTOR_RUNTIME_ROOT 优先级最高。
function defaultRuntimeRoot() {
  if (process.platform === 'win32') {
    const localAppData = process.env.LOCALAPPDATA;
    if (localAppData) return join(localAppData, 'connector-suite-dsh', 'runtime');
    return join(homedir(), 'AppData', 'Local', 'connector-suite-dsh', 'runtime');
  }
  return join(homedir(), '.local/share/connector-suite-dsh/runtime');
}

const runtimeRoot = process.env.WPS_CONNECTOR_RUNTIME_ROOT || defaultRuntimeRoot();
export const bindingsPath = process.env.WPS_CONNECTOR_BINDINGS_PATH || join(runtimeRoot, 'project-bindings.local.json');
const agentProviderStatePath = process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH || join(runtimeRoot, 'agent-provider-state.local.json');

// 绑定里允许出现的字段。存文件时只留这些，避免把杂项写进去。
const bindingKeys = ['projectName', 'projectPath', 'projectId', 'threadId', 'threadTitle', 'threadCwd', 'conversationId', 'documentRole', 'bindingId', 'documentKey', 'host', 'documentName', 'createdAt', 'updatedAt'];
// 调用工具时用来定位绑定的字段。
const selectorBindingKeys = ['projectName', 'projectPath', 'projectId', 'threadId', 'conversationId', 'documentRole', 'bindingId', 'documentKey', 'host', 'documentName'];

/** 项目级回退（请求带项目路径/编号且与绑定一致时放行）默认开启，可用环境变量关掉。 */
export function projectFallbackEnabled() {
  return !/^(0|false|no|off)$/i.test(String(process.env.WPS_CONNECTOR_ALLOW_PROJECT_FALLBACK ?? '1').trim());
}

export function normalizeBinding(binding) {
  if (!binding || typeof binding !== 'object') return null;
  const out = {};
  for (const key of bindingKeys) {
    if (Object.prototype.hasOwnProperty.call(binding, key)) out[key] = String(binding[key] ?? '');
  }
  if (binding.documentIdentity && typeof binding.documentIdentity === 'object') out.documentIdentity = binding.documentIdentity;
  return Object.keys(out).length ? out : null;
}

export function hasProjectBinding(binding) {
  return Boolean(binding?.projectId || binding?.projectPath || binding?.projectName);
}

export function hasBindingSelector(binding) {
  return Boolean(binding?.bindingId || binding?.projectId || binding?.projectPath || binding?.projectName || binding?.threadId || binding?.conversationId);
}

/** 从工具参数里读出"想找哪个绑定"。支持直接传字段，也支持嵌在 binding 对象里。 */
export function requestedBinding(input = {}) {
  const nested = normalizeBinding(input.binding) || {};
  const direct = {};
  for (const key of selectorBindingKeys) {
    if (Object.prototype.hasOwnProperty.call(input, key)) direct[key] = String(input[key] ?? '');
  }
  const requested = { ...nested, ...direct };
  for (const key of Object.keys(requested)) {
    if (requested[key] === '' || key === 'createdAt' || key === 'updatedAt') delete requested[key];
  }
  return Object.keys(requested).length ? requested : null;
}

function threadOnlyBindingRequested(requested) {
  return Boolean(requested)
    && Object.keys(requested).length > 0
    && Object.keys(requested).every((key) => key === 'threadId' || key === 'conversationId');
}

function bindingProjectFallbackMatches(session, requested) {
  return Boolean(
    (requested.projectPath && String(requested.projectPath) === String(session.binding?.projectPath || ''))
    || (requested.projectId && String(requested.projectId) === String(session.binding?.projectId || '')),
  );
}

/**
 * 允许跨对话访问的两种情况：
 * ① 请求带项目路径/编号且与绑定一致；② 明确指定了会话号、且只按对话号筛选。
 */
export function crossThreadSessionAccessAllowed(session, requested, explicitSessionId) {
  if (!projectFallbackEnabled()) return false;
  if (bindingProjectFallbackMatches(session, requested)) return true;
  const actualThreadId = String(session?.binding?.threadId || session?.binding?.conversationId || '');
  return Boolean(explicitSessionId && actualThreadId && threadOnlyBindingRequested(requested));
}

/** 请求的绑定是否对得上这个会话。 */
export function bindingMatches(store, session, requested) {
  if (!requested) return true;
  const deepseek = savedAgentThread(store, session, 'deepseek');
  if (deepseek?.threadId && requested.threadId === deepseek.threadId
    && Object.keys(requested).every((key) => key === 'threadId')) {
    return true;
  }
  if (!session?.binding) return false;
  if (!hasBindingSelector(requested)) return false;
  const actualThreadId = String(session.binding.threadId || session.binding.conversationId || '');
  const requestedThreadId = String(requested.threadId || requested.conversationId || '');
  if (!hasProjectBinding(session.binding)) {
    return Boolean(
      (requested.bindingId && String(requested.bindingId) === String(session.binding.bindingId || ''))
      || (actualThreadId && requestedThreadId && actualThreadId === requestedThreadId),
    );
  }
  const projectFallback = projectFallbackEnabled() && bindingProjectFallbackMatches(session, requested);
  return Object.entries(requested).every(([key, value]) => {
    const actual = String(session.binding?.[key] ?? '');
    if (key === 'threadId' || key === 'conversationId') {
      if (value) {
        return !actual || actual === String(value)
          || String(value) === String(session.binding?.agentProvider || '') || projectFallback;
      }
      return !actual;
    }
    return actual === String(value);
  });
}

/** 找出这个会话对应的绑定。只按文档键匹配（与旧 bridge 一致），宿主不参与。 */
export function findBindingForSession(store, session) {
  const key = canonicalDocumentKey(documentKeyFor(session));
  return store.bindings.bindings.find((binding) => canonicalDocumentKey(binding.documentKey) === key) || null;
}

// DeepSeek 权限绑定必须落在可验证的文档身份与精确宿主上，不使用文档名或会话号回退。
//
// 加载项给未保存文档生成的键带宿主前缀，而且可能出现两层：
// main.js 的 wpsConnectorRuntimeDocumentKey 先返回 "wpp::runtime-<uuid>"，
// wpsConnectorDocumentKey 又拼一次宿主，得到 "wpp::wpp::runtime-<uuid>"。
// 所以这里必须把两种形态都剥干净再比较，否则未保存文档永远绑不上。
const HOST_PREFIX = /^(?:et|wpp|excel|word)::/i;
function stripHostPrefix(value) {
  let text = String(value || '').trim();
  while (HOST_PREFIX.test(text)) text = text.slice(text.indexOf('::') + 2);
  return text;
}

export function trustedDocumentIdentity(session) {
  const host = normalizeHost(session?.host);
  if (!['et', 'wpp', 'excel', 'word'].includes(host) || !session?.sessionId) return null;
  const key = stripHostPrefix(session.documentKey);
  const runtime = stripHostPrefix(session.documentIdentity?.runtimeKey);
  const isPath = /^(?:\/|[A-Za-z]:[\\/]|\\\\)/.test(key);
  const isUrl = /^(?:https?|file):\/\//i.test(key);
  const isRuntime = /^runtime-[A-Za-z0-9-]+$/.test(key) && key === runtime;
  if (!key || !(isPath || isUrl || isRuntime)) return null;
  return { host, documentKey: key, sessionId: String(session.sessionId) };
}

export function agentStateKey(session, provider) {
  if (normalizeAgentProvider(provider) === 'deepseek') {
    const identity = trustedDocumentIdentity(session);
    return identity ? `deepseek:v2::${JSON.stringify([identity.host, identity.documentKey])}` : '';
  }
  return `${normalizeAgentProvider(provider)}::${canonicalDocumentKey(documentKeyFor(session))}`;
}

export function normalizeAgentProvider(provider) {
  const text = String(provider || '').toLowerCase();
  if (text === 'zcode') return 'zcode';
  if (text === 'deepseek') return 'deepseek';
  return 'codex';
}

/** 某个文档在某个对话提供方下记住的对话。 */
export function savedAgentThread(store, session, provider) {
  const key = agentStateKey(session, provider);
  if (!key) return null;
  const saved = store.agentProviderState.threads[key] || null;
  if (normalizeAgentProvider(provider) === 'deepseek') {
    const identity = trustedDocumentIdentity(session);
    if (!identity || saved?.sessionId !== identity.sessionId || saved?.host !== identity.host || saved?.documentKey !== identity.documentKey) return null;
  }
  return saved;
}

// Legacy or stale records are occupancy, never implicit authorization.
export function deepseekBindingStatus(store, session, identity) {
  const key = agentStateKey(session, 'deepseek');
  if (!key) return 'invalid-document';
  const raw = store.agentProviderState.threads[key];
  const legacyKey = `deepseek::${canonicalDocumentKey(documentKeyFor(session))}`;
  if (!raw) return store.agentProviderState.threads[legacyKey] || findBindingForSession(store, session) ? 'legacy' : 'unbound';
  const saved = savedAgentThread(store, session, 'deepseek');
  if (!saved || !saved.projectId || !saved.threadId) return 'legacy';
  return identity && saved.threadId === identity.threadId && saved.projectId === identity.projectId ? 'this-thread' : 'other-thread';
}

/** 写入某个文档在某个提供方下的对话绑定。 */
export function saveAgentThread(store, session, provider, value = {}) {
  const normalized = normalizeAgentProvider(provider);
  const key = agentStateKey(session, normalized);
  if (!key) throw { code: 'DOCUMENT_IDENTITY_REQUIRED', status: 409, message: '文档身份不可靠，无法安全绑定；请先保存文档或重新打开加载项。' };
  const previous = store.agentProviderState.threads[key] || {};
  const now = new Date().toISOString();
  const identity = normalized === 'deepseek' ? trustedDocumentIdentity(session) : {};
  store.agentProviderState.threads[key] = {
    ...previous, ...value, ...identity, agentProvider: normalized,
    createdAt: previous.createdAt || now, updatedAt: now,
  };
  return store.agentProviderState.threads[key];
}

export function deleteAgentThread(store, session, provider) {
  delete store.agentProviderState.threads[agentStateKey(session, provider)];
}

// ── 文档互斥锁 ──────────────────────────────────────────────────────────
// 同一根对话下的多个子智能体并发写同一个文档时，命令通道本身不排队：两条写命令会先后
// 送达加载项，后一条可能覆盖前一条刚写的内容。写命令进入前按文档键加锁，持有者用
// 发起写入的会话号（子智能体是它自己的号）；读命令不加锁。
// 锁只在本进程内存里，带 TTL：持有者异常退出没释放时，到期自动失效，不会把文档锁死。
const DEFAULT_DOCUMENT_LOCK_TTL_MS = 30000;
const WRITE_AUDIT_LIMIT = 500;

/** 锁的默认保持时长（毫秒）。WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS 可改。 */
export function documentLockTtlMs() {
  const configured = Number(process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS);
  return Number.isFinite(configured) && configured > 0 ? configured : DEFAULT_DOCUMENT_LOCK_TTL_MS;
}

function documentLocks(store) {
  if (!(store.documentLocks instanceof Map)) store.documentLocks = new Map();
  return store.documentLocks;
}

function lockKeyFor(session) {
  // 既接受文档会话，也接受已规范化的文档键（命令结算时只有命令上的目标键）。
  return canonicalDocumentKey(typeof session === 'string' ? session : documentKeyFor(session));
}

/** 这个文档当前的写锁；没有或已过期返回 null。 */
export function readDocumentLock(store, session) {
  const key = lockKeyFor(session);
  const lock = documentLocks(store).get(key);
  if (!lock) return null;
  if (lock.expiresAt <= Date.now()) {
    documentLocks(store).delete(key);
    return null;
  }
  return {
    documentKey: key,
    holderThreadId: lock.holderThreadId,
    rootThreadId: lock.rootThreadId || '',
    delegationDepth: lock.delegationDepth || 0,
    acquiredAt: lock.acquiredAt,
    expiresAt: new Date(lock.expiresAt).toISOString(),
    ttlMs: lock.ttlMs,
  };
}

/**
 * 不清理、只查看文档当前的写锁，供命令出队层判断能不能派发。
 * 返回 { lock, stale }：没有锁时两者都为空；stale 表示锁在但已过 TTL（查看方自行决定是否越过）。
 */
export function peekDocumentLock(store, session) {
  const key = lockKeyFor(session);
  const lock = documentLocks(store).get(key);
  if (!lock) return { lock: null, stale: false };
  const stale = lock.expiresAt <= Date.now();
  if (stale) documentLocks(store).delete(key);
  const view = {
    documentKey: key,
    holderThreadId: lock.holderThreadId,
    rootThreadId: lock.rootThreadId || '',
    delegationDepth: lock.delegationDepth || 0,
    acquiredAt: lock.acquiredAt,
    expiresAt: new Date(lock.expiresAt).toISOString(),
    ttlMs: lock.ttlMs,
  };
  return { lock: stale ? null : view, stale };
}

/** 续期自己持有的锁：命令真正被加载项领走时延长到完整 TTL，避免长命令执行途中锁先到期。 */
export function renewDocumentLock(store, session, holderThreadId) {
  const key = lockKeyFor(session);
  const lock = documentLocks(store).get(key);
  if (!lock || (holderThreadId && lock.holderThreadId !== String(holderThreadId))) return false;
  if (lock.expiresAt <= Date.now()) return false;
  lock.expiresAt = Date.now() + lock.ttlMs;
  return true;
}

/**
 * 给文档加写锁。actor = { actingThreadId, rootThreadId, delegationDepth }。
 * 同一个持有者重复进入只续期（同一会话的连续写不算冲突）；别人持有时抛 DOCUMENT_BUSY，
 * 不排队也不覆盖。返回加锁后的记录。
 */
export function acquireDocumentLock(store, session, actor = {}) {
  const holderThreadId = String(actor.actingThreadId || actor.rootThreadId || '');
  const current = readDocumentLock(store, session);
  if (current && current.holderThreadId !== holderThreadId) {
    throw {
      code: 'DOCUMENT_BUSY',
      status: 409,
      message: `这个文档正在被另一个对话或子智能体写入（持有者 ${current.holderThreadId || '未知'}），本次没有执行，请等它完成后再试。`,
      details: { ...current, replay: true },
    };
  }
  const ttlMs = documentLockTtlMs();
  const lock = {
    holderThreadId,
    rootThreadId: String(actor.rootThreadId || ''),
    delegationDepth: Number(actor.delegationDepth) || 0,
    acquiredAt: current?.acquiredAt || new Date().toISOString(),
    expiresAt: Date.now() + ttlMs,
    ttlMs,
  };
  documentLocks(store).set(lockKeyFor(session), lock);
  return lock;
}

/** 释放自己持有的写锁；持有者不是自己时不动（过期后由 TTL 收回）。 */
export function releaseDocumentLock(store, session, holderThreadId) {
  const key = lockKeyFor(session);
  const lock = documentLocks(store).get(key);
  if (!lock || (holderThreadId && lock.holderThreadId !== String(holderThreadId))) return false;
  return documentLocks(store).delete(key);
}

// 命令出队层（sessionStore）通过这个口子查锁和放锁，避免两个模块互相 import。
setDocumentLockProvider({
  peek: peekDocumentLock,
  release: releaseDocumentLock,
  renew: renewDocumentLock,
  // takeNextCommand 越过过期锁重新派发时，给写命令补一把自己的锁。
  acquire: acquireDocumentLock,
});

/**
 * 写命令审计：谁（actingThreadId）、替哪个根对话（rootThreadId）、第几层子智能体（delegationDepth）
 * 对哪个文档写了什么。只在内存里留最近 WRITE_AUDIT_LIMIT 条，供状态工具和排查用。
 */
export function recordDocumentWriteAudit(store, entry) {
  if (!Array.isArray(store.writeAudit)) store.writeAudit = [];
  store.writeAudit.push({ ...entry, at: new Date().toISOString() });
  if (store.writeAudit.length > WRITE_AUDIT_LIMIT) store.writeAudit.splice(0, store.writeAudit.length - WRITE_AUDIT_LIMIT);
  return store.writeAudit[store.writeAudit.length - 1];
}

// 旧规则下的 DSH 记录按文档路径存，键是 deepseek::<文档键>。它没有项目编号，认不出属于哪个对话；
// 用当前对话重新绑定或解绑时一起清掉，否则面板会一直显示「旧绑定」。
export function clearLegacyDeepseekRecord(store, session) {
  const key = `deepseek::${canonicalDocumentKey(documentKeyFor(session))}`;
  const had = Boolean(store.agentProviderState.threads[key]);
  delete store.agentProviderState.threads[key];
  return had;
}

// ── 持久化 ──────────────────────────────────────────────────────────────
async function atomicWriteJson(filePath, value) {
  const dir = dirname(filePath);
  await mkdir(dir, { recursive: true });
  const text = JSON.stringify(value, null, 2);
  const temp = `${filePath}.${process.pid}.${randomUUID().slice(0, 8)}.tmp`;
  try {
    await writeFile(temp, text, { encoding: 'utf8', flag: 'wx', mode: 0o600 });
    if (process.platform === 'win32') {
      let lastError;
      for (let attempt = 0; attempt < 4; attempt += 1) {
        try { await rename(temp, filePath); return; }
        catch (error) {
          lastError = error;
          if (error.code !== 'EPERM' && error.code !== 'EBUSY' && error.code !== 'EACCES') throw error;
          await new Promise((r) => setTimeout(r, 50 * (attempt + 1)));
        }
      }
      throw lastError;
    }
    await rename(temp, filePath);
  } finally {
    await unlink(temp).catch(() => {});
  }
}

export async function loadBindings(store) {
  const [bindingsRes, agentRes] = await Promise.allSettled([
    readFile(bindingsPath, 'utf8'),
    readFile(agentProviderStatePath, 'utf8'),
  ]);
  if (bindingsRes.status === 'fulfilled') {
    try {
      const json = JSON.parse(bindingsRes.value);
      store.bindings = { bindings: Array.isArray(json.bindings) ? json.bindings : [] };
    } catch {
      store.bindings = { bindings: [] };
    }
  } else {
    store.bindings = { bindings: [] };
  }
  if (agentRes.status === 'fulfilled') {
    try {
      const json = JSON.parse(agentRes.value);
      store.agentProviderState = {
        version: 1,
        threads: json?.threads && typeof json.threads === 'object' ? json.threads : {},
      };
    } catch {
      store.agentProviderState = { version: 1, threads: {} };
    }
  } else {
    store.agentProviderState = { version: 1, threads: {} };
  }
  return store;
}

export async function persistBindings(store) {
  await atomicWriteJson(bindingsPath, store.bindings);
}

export async function persistAgentProviderState(store) {
  await atomicWriteJson(agentProviderStatePath, store.agentProviderState);
}

// ── 增删改 ──────────────────────────────────────────────────────────────
/**
 * 保存绑定：同一个文档键只留一条，重复保存等于更新。
 * 传空值等于解除绑定。
 */
export async function upsertBinding(store, session, inputBinding) {
  const binding = normalizeBinding(inputBinding);
  if (!binding) return removeBinding(store, session);
  if (!hasProjectBinding(binding) && !binding.threadId) {
    throw {
      code: 'BINDING_TARGET_REQUIRED',
      message: '至少需要选择一个项目，或允许首次发送时创建新的 Codex 对话。',
      details: { sessionId: session.sessionId },
    };
  }
  const now = new Date().toISOString();
  const previous = findBindingForSession(store, session);
  const documentKey = documentKeyFor(session);
  const requestedBindingId = binding.bindingId || '';
  // 请求里带的绑定编号如果属于别的文档，不能拿来用，否则两个文档会串成同一条。
  const requestedIdBelongsToAnotherDocument = Boolean(requestedBindingId) && store.bindings.bindings.some(
    (item) => item.bindingId === requestedBindingId
      && canonicalDocumentKey(item.documentKey) !== canonicalDocumentKey(documentKey),
  );
  const bindingId = previous?.bindingId
    || (!requestedIdBelongsToAnotherDocument && requestedBindingId)
    || randomUUID();
  const next = {
    ...previous, ...binding, bindingId,
    documentKey,
    host: session.host,
    documentName: session.documentName,
    documentIdentity: session.documentIdentity || null,
    createdAt: previous?.createdAt || now,
    updatedAt: now,
  };
  const index = store.bindings.bindings.findIndex(
    (item) => canonicalDocumentKey(item.documentKey) === canonicalDocumentKey(next.documentKey),
  );
  if (index >= 0) store.bindings.bindings[index] = next;
  else store.bindings.bindings.push(next);
  await persistBindings(store);
  session.binding = next;
  return next;
}

/** 解除绑定：按文档键删，同时清掉会话上记着的绑定编号对应的条目。 */
export async function removeBinding(store, session, { persist = true } = {}) {
  const key = canonicalDocumentKey(documentKeyFor(session));
  const before = store.bindings.bindings.length;
  store.bindings.bindings = store.bindings.bindings.filter(
    (binding) => canonicalDocumentKey(binding.documentKey) !== key && binding.bindingId !== session.binding?.bindingId,
  );
  const removed = store.bindings.bindings.length !== before;
  if (removed && persist) await persistBindings(store);
  session.binding = null;
  return removed;
}

export { normalizeText };

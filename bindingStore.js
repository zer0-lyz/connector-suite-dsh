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
export const agentProviderStatePath = process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH || join(runtimeRoot, 'agent-provider-state.local.json');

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

function isUngroupedScope(projectId) {
  return String(projectId || '').startsWith('dsh-ungrouped:');
}

function bindingProjectFallbackMatches(session, requested) {
  if (isUngroupedScope(session?.binding?.projectId) || isUngroupedScope(requested?.projectId)) return false;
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
  if (isUngroupedScope(session?.binding?.projectId) || isUngroupedScope(requested?.projectId)) return false;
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
  if (isUngroupedScope(session.binding.projectId)) {
    const exactThread = Boolean(actualThreadId && requestedThreadId === actualThreadId);
    const exactBinding = Boolean(requested.bindingId && String(requested.bindingId) === String(session.binding.bindingId || ''));
    if ((!exactThread && !exactBinding) || (requestedThreadId && !exactThread)) return false;
  }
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

// ── 文档互斥锁（多持有者、区域级） ───────────────────────────────────────
// 同一根对话下的多个子智能体并发写同一个文档时，命令通道本身不排队：两条写命令会先后
// 送达加载项，后一条可能覆盖前一条刚写的内容。写命令进入前按文档键加锁，持有者用
// 发起写入的会话号（子智能体是它自己的号）；读命令不加锁。
// 锁支持两种粒度：整文档（document，同时最多一把）与区域（area，同一文档上多个互不
// 冲突的区域可以并行持有，每个持有者最多一把授权；同一持有者再次请求时合并扩大）。
// 冲突判断由 lockPolicy.demandsConflict 提供，本文件只管授权、排队（FIFO）和过期。
// 锁只在本进程内存里，带 TTL：持有者异常退出没释放时，到期自动失效，不会把文档锁死；
// 过期授权在被触碰时惰性丢弃，等待者对"阻塞授权即将到期"另设检查定时器，到期即触发
// 一次排队授权，不必等下一次外部触碰。
let demandsConflict = null;
let demandSummary = null;
let documentLockWaitMs = null;
try {
  ({ demandsConflict, demandSummary, documentLockWaitMs } = await import('./lockPolicy.js'));
} catch {
  // lockPolicy.js 由另一个 agent 并行创建；它尚未落地时用保守降级：所有写需求视为互斥
  // （整文档语义），等待上限 20 秒。lockPolicy 到位后下一次进程启动即恢复区域级并行。
  demandsConflict = () => true;
  demandSummary = (demand) => {
    try { return JSON.stringify(demand ?? { kind: 'document' }); } catch { return 'demand'; }
  };
  documentLockWaitMs = () => {
    const configured = Number(process.env.WPS_CONNECTOR_DOCUMENT_LOCK_WAIT_MS);
    return Number.isFinite(configured) && configured >= 0 ? configured : 20000;
  };
}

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

/** 一个文档的锁状态：grants 是当前授权集（空 / 一把 document / N 把互不冲突的 area），waiters 是 FIFO 等待队列。 */
function lockEntry(store, key) {
  let entry = documentLocks(store).get(key);
  if (!entry || !Array.isArray(entry.grants)) {
    entry = { sessionId: '', documentName: '', host: '', grants: [], waiters: [] };
    documentLocks(store).set(key, entry);
  }
  if (!Array.isArray(entry.waiters)) entry.waiters = [];
  return entry;
}

/** 从会话对象里补充快照展示用的元信息（只在首次留空时填充）。 */
function entryMeta(entry, session) {
  if (!session || typeof session !== 'object') return;
  if (!entry.host && session.host) entry.host = String(session.host);
  const name = session.documentName || session.binding?.documentName || '';
  if (!entry.documentName && name) entry.documentName = String(name);
  if (!entry.sessionId && session.sessionId) entry.sessionId = String(session.sessionId);
}

function normalizeDemand(demand) {
  if (!demand || typeof demand !== 'object') return { kind: 'document', areas: [], reason: 'unaddressed' };
  const kind = demand.kind === 'area' ? 'area' : 'document';
  const areas = Array.isArray(demand.areas)
    ? demand.areas.filter((area) => area && typeof area === 'object').map((area) => ({ ...area }))
    : [];
  return { kind, areas, reason: String(demand.reason || 'unaddressed') };
}

/** 同一持有者的两次请求合并：任一是整文档 → 升级为整文档；否则区域取并集。 */
function mergeDemands(existing, incoming) {
  const a = normalizeDemand(existing);
  const b = normalizeDemand(incoming);
  if (a.kind === 'document' || b.kind === 'document') {
    return { kind: 'document', areas: [], reason: a.reason || b.reason };
  }
  const seen = new Set();
  const areas = [];
  for (const area of [...a.areas, ...b.areas]) {
    const signature = `${area.sheetName || ''}|${area.range || ''}|${area.r1 ?? ''},${area.c1 ?? ''},${area.r2 ?? ''},${area.c2 ?? ''}`;
    if (seen.has(signature)) continue;
    seen.add(signature);
    areas.push(area);
  }
  return { kind: 'area', areas, reason: a.reason || b.reason };
}

/** 给持有者落一把授权；已有授权时合并扩大并续期（同一持有者重复进入不算冲突）。 */
function makeGrant(store, key, actor, demand) {
  const entry = lockEntry(store, key);
  const holderThreadId = String(actor?.actingThreadId || actor?.rootThreadId || '');
  const now = Date.now();
  const ttlMs = documentLockTtlMs();
  const existing = entry.grants.find((grant) => grant.holderThreadId === holderThreadId && grant.expiresAt > now);
  if (existing) {
    existing.demand = mergeDemands(existing.demand, demand);
    existing.expiresAt = now + ttlMs;
    existing.ttlMs = ttlMs;
    return existing;
  }
  const grant = {
    holderThreadId,
    rootThreadId: String(actor?.rootThreadId || ''),
    delegationDepth: Number(actor?.delegationDepth) || 0,
    demand: normalizeDemand(demand),
    acquiredAt: new Date().toISOString(),
    expiresAt: now + ttlMs,
    ttlMs,
  };
  entry.grants.push(grant);
  return grant;
}

/** 授权的对外视图（带 documentKey 与需求摘要，兼容旧的单把锁形状）。 */
function grantView(grant, key) {
  return {
    documentKey: key,
    holderThreadId: grant.holderThreadId,
    rootThreadId: grant.rootThreadId || '',
    delegationDepth: grant.delegationDepth || 0,
    demand: grant.demand,
    demandSummary: demandSummary(grant.demand),
    acquiredAt: grant.acquiredAt,
    expiresAt: new Date(grant.expiresAt).toISOString(),
    ttlMs: grant.ttlMs,
  };
}

/** 主授权：整文档授权优先，否则第一把区域授权。 */
function pickPrimaryGrant(grants) {
  return grants.find((grant) => grant.demand.kind === 'document') || grants[0] || null;
}

/** 惰性清过期：过期的授权视同不存在。返回是否丢掉了授权。 */
function dropExpiredGrants(entry) {
  const now = Date.now();
  const before = entry.grants.length;
  entry.grants = entry.grants.filter((grant) => grant.expiresAt > now);
  return entry.grants.length !== before;
}

/** 锁空（无授权无等待者）时把条目从 Map 里收走，避免快照越积越多。 */
function cleanupIfEmpty(store, key) {
  const entry = documentLocks(store).get(key);
  if (entry && !entry.grants.length && !entry.waiters.length) documentLocks(store).delete(key);
}

/**
 * 排队授权：按 FIFO 扫等待队列，逐个判断与当前授权集是否冲突；冲突的跳过（继续排队），
 * 兼容的立即授权——保证先来的兼容等待者不会被后来者插队。
 * 有整文档授权存在时不授权任何人；授权过期清理后顺带跑一次。
 */
function runGrantPass(store, key) {
  const entry = lockEntry(store, key);
  let changed = dropExpiredGrants(entry);
  const docGrant = entry.grants.find((grant) => grant.demand.kind === 'document');
  if (docGrant) {
    cleanupIfEmpty(store, key);
    return changed;
  }
  let index = 0;
  while (index < entry.waiters.length) {
    const waiter = entry.waiters[index];
    const blocked = entry.grants.some((grant) => demandsConflict(grant.demand, waiter.demand));
    if (blocked) {
      index += 1;
      continue;
    }
    entry.waiters.splice(index, 1);
    grantWaiter(store, key, waiter);
    changed = true;
    // 授权加入后 grants 变了；留在同一 index 继续判断后续等待者（FIFO、跳过不兼容者）。
  }
  cleanupIfEmpty(store, key);
  return changed;
}

function grantWaiter(store, key, waiter) {
  if (waiter.timer) {
    clearTimeout(waiter.timer);
    waiter.timer = null;
  }
  if (waiter.expiryTimer) {
    clearTimeout(waiter.expiryTimer);
    waiter.expiryTimer = null;
  }
  const grant = makeGrant(store, key, waiter.actor, waiter.demand);
  waiter.resolve(grant);
}

/** DOCUMENT_BUSY 错误：带主阻塞授权、重放标记和队列信息（等待时长 / 队列位置 / 等待者数）。 */
function busyError(store, key, demand, holderThreadId, { waitedMs = 0, position = 0 } = {}) {
  const entry = lockEntry(store, key);
  dropExpiredGrants(entry);
  const blocker = entry.grants.find((grant) => grant.holderThreadId !== holderThreadId && demandsConflict(grant.demand, demand));
  const primaryBlocker = blocker ? grantView(blocker, key) : null;
  const holderLabel = primaryBlocker?.holderThreadId || '未知';
  const message = `这个文档正在被另一个对话或子智能体写入（持有者 ${holderLabel}），已等待 ${waitedMs}ms 仍未获得写权限，本次没有执行，请稍后重试。`;
  return {
    code: 'DOCUMENT_BUSY',
    status: 409,
    message,
    details: {
      ...(primaryBlocker || {}),
      documentKey: key,
      demandSummary: demandSummary(demand),
      replay: true,
      queue: { timedOut: true, waitedMs, position, waiters: entry.waiters.length },
    },
  };
}

/**
 * 加锁核心：返回 { granted }（已授权）或 { enqueue }（需要排队）；
 * waitMs <= 0 且被阻塞时直接抛 DOCUMENT_BUSY。
 */
function acquireCore(store, session, actor = {}, demand, waitMs) {
  const key = lockKeyFor(session);
  const entry = lockEntry(store, key);
  entryMeta(entry, session);
  const holderThreadId = String(actor?.actingThreadId || actor?.rootThreadId || '');
  const effDemand = normalizeDemand(demand);
  // 惰性清过期：过期授权视同不存在；清掉后顺带触发一次排队授权。
  if (dropExpiredGrants(entry)) runGrantPass(store, key);

  // 同一持有者重复请求：合并扩大（区域并集或升级整文档），绝不自冲突、不自死锁。
  const own = entry.grants.find((grant) => grant.holderThreadId === holderThreadId);
  if (own) {
    const merged = mergeDemands(own.demand, effDemand);
    const conflictsOther = entry.grants.some((grant) => grant !== own && demandsConflict(grant.demand, merged));
    if (!conflictsOther) {
      own.demand = merged;
      own.expiresAt = Date.now() + own.ttlMs;
      return { granted: own };
    }
    // 合并后会与别人的授权冲突：按普通冲突需求走等待/拒绝，不动现有授权。
  }

  const blocked = entry.grants.find((grant) => grant.holderThreadId !== holderThreadId && demandsConflict(grant.demand, effDemand));
  // 不插队：队列里已有等待者、而新到者与其中某个等待者冲突时，即使与当前授权兼容也要排队。
  const barges = entry.waiters.some((waiter) => demandsConflict(waiter.demand, effDemand));
  if (!blocked && !barges) {
    return { granted: makeGrant(store, key, actor, effDemand) };
  }

  const waitMsEff = Math.max(0, Number(waitMs) || 0);
  if (waitMsEff <= 0) {
    const position = entry.waiters.length;
    const error = busyError(store, key, effDemand, holderThreadId, { waitedMs: 0, position });
    cleanupIfEmpty(store, key);
    throw error;
  }
  return {
    enqueue: {
      key,
      holderThreadId,
      actor: {
        actingThreadId: holderThreadId,
        rootThreadId: String(actor?.rootThreadId || ''),
        delegationDepth: Number(actor?.delegationDepth) || 0,
      },
      demand: effDemand,
      waitMs: waitMsEff,
    },
  };
}

/**
 * 给文档加写锁（可等待版）。actor = { actingThreadId, rootThreadId, delegationDepth }。
 * demand = { kind: 'document'|'area', areas: [...], reason }；与现有授权兼容（或同一持有者
 * 可合并）时立即授权；否则 waitMs > 0 时排队等待（FIFO），等到授权时 resolve 授权对象；
 * 超时或 waitMs === 0 时 reject DOCUMENT_BUSY（details.queue 带等待信息）。
 */
export async function acquireDocumentLock(store, session, actor = {}, demand = { kind: 'document', areas: [], reason: 'unaddressed' }, { waitMs = documentLockWaitMs() } = {}) {
  const plan = acquireCore(store, session, actor, demand, waitMs);
  if (plan.granted) return plan.granted;
  const { key, holderThreadId, actor: actorFields, demand: effDemand, waitMs: waitMsEff } = plan.enqueue;
  return await new Promise((resolve, reject) => {
    const entry = lockEntry(store, key);
    const waiter = { actingThreadId: holderThreadId, demand: effDemand, resolve, reject, timer: null, expiryTimer: null, enqueuedAt: Date.now(), actor: actorFields };
    // 等待超时：出队、报错（带实际等待时长与队列位置）。
    waiter.timer = setTimeout(() => {
      const index = entry.waiters.indexOf(waiter);
      const position = index >= 0 ? index : entry.waiters.length;
      if (index >= 0) entry.waiters.splice(index, 1);
      if (waiter.expiryTimer) clearTimeout(waiter.expiryTimer);
      waiter.expiryTimer = null;
      reject(busyError(store, key, effDemand, holderThreadId, { waitedMs: Date.now() - waiter.enqueuedAt, position }));
      cleanupIfEmpty(store, key);
    }, waitMsEff);
    // A pending lock request is active work: keep the event loop alive until it settles.
    // 阻塞授权到期检查：TTL 收回持有者的锁时应立刻把排队的等待者放进来，而不是干等下一次触碰。
    const scheduleExpiryCheck = () => {
      const current = lockEntry(store, key);
      const blocking = current.grants.filter((grant) => grant.holderThreadId !== holderThreadId && demandsConflict(grant.demand, effDemand));
      if (!blocking.length) return;
      const soonest = Math.min(...blocking.map((grant) => grant.expiresAt));
      waiter.expiryTimer = setTimeout(() => {
        waiter.expiryTimer = null;
        if (!lockEntry(store, key).waiters.includes(waiter)) return;
        runGrantPass(store, key);
        if (entry.waiters.includes(waiter)) scheduleExpiryCheck();
      }, Math.max(soonest - Date.now() + 2, 1));
      // Expiry can grant an active waiter even when no other I/O is pending.
    };
    scheduleExpiryCheck();
    entry.waiters.push(waiter);
    // 入队后立刻跑一次授权：入队与授权判定之间可能发生过放锁 / 过期，别让等待者白等一轮。
    runGrantPass(store, key);
  });
}

/** 非等待版加锁：语义等同 waitMs: 0，被阻塞时同步抛 DOCUMENT_BUSY。供命令出队层补锁用。 */
export function acquireDocumentLockSync(store, session, actor = {}, demand = { kind: 'document', areas: [], reason: 'unaddressed' }) {
  const plan = acquireCore(store, session, actor, demand, 0);
  return plan.granted;
}

/**
 * 续期自己持有的全部授权：命令真正被加载项领走时延长到完整 TTL，避免长命令执行途中
 * 锁先到期。持有者号缺省时续期该文档的全部有效授权（与旧单锁行为一致）。
 */
export function renewDocumentLock(store, session, holderThreadId) {
  const key = lockKeyFor(session);
  const entry = documentLocks(store).get(key);
  if (!entry) return false;
  const now = Date.now();
  const holder = holderThreadId === undefined || holderThreadId === null || holderThreadId === '' ? '' : String(holderThreadId);
  let renewed = false;
  for (const grant of entry.grants) {
    if (grant.expiresAt <= now) continue;
    if (holder === '' || grant.holderThreadId === holder) {
      grant.expiresAt = now + grant.ttlMs;
      renewed = true;
    }
  }
  return renewed;
}

/**
 * 读取文档当前的锁状态：顶层字段保留旧的单锁形状（主授权 = 整文档授权，否则第一把
 * 区域授权），另带 grants / waiters / mode 供多持有者视图使用。
 */
export function readDocumentLock(store, session) {
  const key = lockKeyFor(session);
  const entry = documentLocks(store).get(key);
  if (!entry) return null;
  if (dropExpiredGrants(entry)) runGrantPass(store, key);
  const now = Date.now();
  const live = entry.grants.filter((grant) => grant.expiresAt > now);
  const primary = pickPrimaryGrant(live);
  if (!primary && !entry.waiters.length) return null;
  return {
    documentKey: key,
    ...(primary ? {
      holderThreadId: primary.holderThreadId,
      rootThreadId: primary.rootThreadId || '',
      delegationDepth: primary.delegationDepth || 0,
      acquiredAt: primary.acquiredAt,
      expiresAt: new Date(primary.expiresAt).toISOString(),
      ttlMs: primary.ttlMs,
    } : {}),
    mode: primary?.demand.kind === 'document' ? 'document' : live.length ? 'area' : 'none',
    grants: live.map((grant) => grantView(grant, key)),
    waiters: entry.waiters.map((waiter) => ({
      actingThreadId: waiter.actingThreadId,
      demandSummary: demandSummary(waiter.demand),
      enqueuedAt: new Date(waiter.enqueuedAt).toISOString(),
      waitingMs: now - waiter.enqueuedAt,
    })),
  };
}

/**
 * 不清理语义的查看：供命令出队层判断能不能派发。
 * 不带持有者号：与旧单锁行为一致，返回主授权（lock）或 stale（锁在但已过 TTL）。
 * 带持有者号（可再带需求）：返回挡住这个持有者的授权——别人的整文档授权，或与其需求
 * 重叠的区域授权；自己持有任何有效授权时视为可重入，不算被挡。
 */
export function peekDocumentLock(store, session, holderThreadId, demand) {
  const key = lockKeyFor(session);
  const entry = documentLocks(store).get(key);
  if (!entry) return { lock: null, stale: false };
  const now = Date.now();
  const hadGrant = entry.grants.length > 0;
  if (entry.grants.some((grant) => grant.expiresAt <= now)) runGrantPass(store, key);
  const live = entry.grants.filter((grant) => grant.expiresAt > now);
  const stale = hadGrant && !live.length;
  if (holderThreadId === undefined || holderThreadId === null || holderThreadId === '') {
    const primary = pickPrimaryGrant(live);
    return { lock: primary ? grantView(primary, key) : null, stale: stale && !primary };
  }
  const holder = String(holderThreadId);
  if (live.some((grant) => grant.holderThreadId === holder)) return { lock: null, stale: false };
  const effDemand = demand ? normalizeDemand(demand) : null;
  const blocker = live.find((grant) => grant.holderThreadId !== holder && (!effDemand || demandsConflict(grant.demand, effDemand))) || null;
  return { lock: blocker ? grantView(blocker, key) : null, stale: stale && !blocker };
}

/** 全进程锁快照：给状态工具排查"谁在写、谁在等"。只在有授权或有等待者时列出。 */
export function documentLockSnapshot(store) {
  const map = documentLocks(store);
  const now = Date.now();
  const out = [];
  for (const [key, entry] of map.entries()) {
    if (!entry || !Array.isArray(entry.grants)) continue;
    if (entry.grants.some((grant) => grant.expiresAt <= now)) runGrantPass(store, key);
    const live = entry.grants.filter((grant) => grant.expiresAt > now);
    const waiters = Array.isArray(entry.waiters) ? entry.waiters : [];
    if (!live.length && !waiters.length) {
      map.delete(key);
      continue;
    }
    const primary = pickPrimaryGrant(live);
    out.push({
      sessionId: entry.sessionId || key,
      documentKey: key,
      documentName: entry.documentName || '',
      host: entry.host || '',
      mode: primary?.demand.kind === 'document' ? 'document' : live.length ? 'area' : 'none',
      grants: live.map((grant) => ({
        holderThreadId: grant.holderThreadId,
        demandSummary: demandSummary(grant.demand),
        expiresAt: new Date(grant.expiresAt).toISOString(),
      })),
      waiters: waiters.map((waiter) => ({
        actingThreadId: waiter.actingThreadId,
        demandSummary: demandSummary(waiter.demand),
        waitingMs: now - waiter.enqueuedAt,
      })),
    });
  }
  return out;
}

/**
 * 释放自己持有的全部授权；持有者不是自己时不动（过期后由 TTL 收回）。放锁后按 FIFO
 * 跑一次排队授权，把兼容的等待者放进来。
 */
export function releaseDocumentLock(store, session, holderThreadId) {
  const key = lockKeyFor(session);
  const entry = documentLocks(store).get(key);
  if (!entry) return false;
  const holder = holderThreadId === undefined || holderThreadId === null || holderThreadId === '' ? '' : String(holderThreadId);
  const before = entry.grants.length;
  entry.grants = holder === '' ? [] : entry.grants.filter((grant) => grant.holderThreadId !== holder);
  const released = entry.grants.length !== before;
  runGrantPass(store, key);
  return released;
}

// 命令出队层（sessionStore）通过这个口子查锁和放锁，避免两个模块互相 import。
setDocumentLockProvider({
  peek: peekDocumentLock,
  release: releaseDocumentLock,
  renew: renewDocumentLock,
  // takeNextCommand 越过过期锁重新派发时，给写命令补一把自己的锁。出队层不等待，
  // 所以 provider 的 acquire 用非等待版本。
  acquire: acquireDocumentLockSync,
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

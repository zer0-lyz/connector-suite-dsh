import { realpath, stat } from 'node:fs/promises';
import { isAbsolute } from 'node:path';

// 短期缓存与并发去重：面板每 8 秒轮询 /pane/documents + /pane/bindings，
// 两个接口各自会调用 resolveThreadIdentity 和 readDeepseekCatalog；没有短期缓存时
// 一轮轮询会触发 4 次完整的 sessionController.list() 跨层查询。
// 按 sessionController 实例建 WeakMap 隔离，2 秒内复用同一份会话列表与目录快照。
const SESSION_LIST_CACHE_TTL_MS = 2000;
const sessionListCache = new WeakMap();
const catalogSnapshotCache = new WeakMap();

export function invalidateDeepseekCatalogCache(ctx) {
  const controller = ctx?.sessionController;
  if (controller && typeof controller === 'object') {
    sessionListCache.delete(controller);
    catalogSnapshotCache.delete(controller);
  }
}

function createAbortError() {
  const error = new Error('The operation was aborted.');
  error.name = 'AbortError';
  return error;
}

function raceWithSignal(promise, signal) {
  if (!signal) return promise;
  if (signal.aborted) return Promise.reject(createAbortError());
  return new Promise((resolve, reject) => {
    const onAbort = () => reject(createAbortError());
    signal.addEventListener('abort', onAbort, { once: true });
    promise.then(
      (value) => { signal.removeEventListener('abort', onAbort); resolve(value); },
      (error) => { signal.removeEventListener('abort', onAbort); reject(error); },
    );
  });
}

function workspacesFingerprint(workspaces, archived) {
  let out = `arch:${archived.size};`;
  for (let i = 0; i < workspaces.length; i += 1) {
    const w = workspaces[i];
    out += `${w.id}|${w.title}|${w.defaultEnvironmentId || ''}|${Array.isArray(w.sessionIds) ? w.sessionIds.join(',') : ''};`;
  }
  return out;
}

async function readControllerItems(controller, signal) {
  if (signal?.aborted) throw createAbortError();
  const now = Date.now();
  let entry = sessionListCache.get(controller);
  if (entry?.value && now - entry.at < SESSION_LIST_CACHE_TTL_MS) {
    return entry.value;
  }
  if (entry?.inFlight) {
    return raceWithSignal(entry.inFlight, signal);
  }
  const listSignal = new AbortController().signal;
  const promise = Promise.resolve()
    .then(() => controller.list({}, listSignal))
    .then((result) => {
      const items = Array.isArray(result?.items) ? result.items : [];
      const byId = new Map();
      for (let i = 0; i < items.length; i += 1) {
        const row = items[i];
        if (row && row.sessionId !== undefined && row.sessionId !== null) {
          byId.set(String(row.sessionId), row);
        }
      }
      const snapshot = { items, byId };
      // 仅在当前 inFlight 仍是本次请求时写回缓存，避免覆盖失效后的新请求。
      const current = sessionListCache.get(controller);
      if (current?.inFlight === promise) {
        sessionListCache.set(controller, { value: snapshot, at: Date.now(), inFlight: null });
      }
      return snapshot;
    })
    .catch((error) => {
      const current = sessionListCache.get(controller);
      if (current?.inFlight === promise) {
        sessionListCache.set(controller, { value: current.value || null, at: current.at || 0, inFlight: null });
      }
      throw error;
    });
  sessionListCache.set(controller, { value: entry?.value || null, at: entry?.at || 0, inFlight: promise });
  return raceWithSignal(promise, signal);
}

/**
 * 取工作区主目录。DSH 0.4.0-rc.1 把工作区登记从 schema v2 升到 v3：v2 记录直接带 path，
 * v3 把目录挪进 environments 表，记录只留 defaultEnvironmentId，Workspace 实体不再暴露 path。
 * 两种结构都要认：优先 v3 的 environments.mainDirectory()，其次 v2 的 path 字段。
 */
function workspaceDirectory(registry, workspace) {
  const environments = registry?.environments;
  const environmentId = workspace?.defaultEnvironmentId;
  if (environments && environmentId && typeof environments.mainDirectory === 'function') {
    try {
      const directory = environments.mainDirectory(environmentId);
      if (typeof directory === 'string' && directory) return directory;
    } catch { /* 环境记录缺失时退回 v2 字段 */ }
  }
  const legacy = typeof workspace?.path === 'string' ? workspace.path : '';
  return legacy;
}

/** 真实路径；解析不了（目录不存在、不是绝对路径）返回 null，不抛错。 */
async function canonicalPath(path) {
  try { return await realpath(String(path)); } catch { return null; }
}

/**
 * 宿主的活动成员名单按「会话 cwd 的真实路径 == 工作区登记路径」过滤。工作区目录后来变成
 * 符号链接时，登记路径不再是真实路径，这个工作区名下的会话会被活动名单整体滤掉。
 * 只在活动名单里没有任何归属时用宿主同一套真实路径口径补判一次：要求恰好一个工作区的
 * 真实路径等于这个会话 cwd 的真实路径；多个匹配仍拒绝。没有归属时，仅对宿主列出的非归档根对话建立独立未分组绑定域。
 */
async function resolveOwnerByCanonicalCwd(registry, workspaces, item) {
  const cwd = typeof item?.cwd === 'string' ? item.cwd : '';
  const canonicalCwd = cwd ? await canonicalPath(cwd) : null;
  if (!canonicalCwd) return { owner: null, ungroupedCwd: null };
  const checked = await Promise.all(
    workspaces.map(async (workspace) => ({ workspace, path: await canonicalPath(workspaceDirectory(registry, workspace)) })),
  );
  const matches = checked.filter(entry => entry.path === canonicalCwd);
  if (matches.length === 1) return { owner: matches[0].workspace, ungroupedCwd: null };
  // A conflicting or unreadable workspace directory is not proof of non-membership.
  if (matches.length > 1 || checked.some(entry => !entry.path) || !isAbsolute(cwd)) {
    return { owner: null, ungroupedCwd: null };
  }
  try {
    if (!(await stat(canonicalCwd)).isDirectory()) return { owner: null, ungroupedCwd: null };
  } catch { return { owner: null, ungroupedCwd: null }; }
  return { owner: null, ungroupedCwd: canonicalCwd };
}

// DSH's ungrouped root conversations have no Workspace record. Give each
// host-listed root its own private binding scope; never assign the default
// workspace or authorize another thread merely because the cwd matches.
function ungroupedIdentity(registry, workspaces, wanted, item, cwd) {
  if (!cwd || !item || String(item.sessionId) !== wanted || item.origin === 'subagent' || item.parentSessionId) return null;
  if ((registry.archivedSessionIds || []).map(String).includes(wanted)) return null;
  const projectId = 'dsh-ungrouped:' + wanted;
  if (workspaces.some(workspace => String(workspace.id) === projectId)) return null;
  return { ...identityOf(registry, wanted, { id: projectId, title: '未分组', path: cwd }, item), ungrouped: true };
}

function identityOf(registry, wanted, workspace, item) {
  const projectPath = workspaceDirectory(registry, workspace);
  if (!workspace.id || !projectPath) throw { code: 'THREAD_IDENTITY_UNAVAILABLE', status: 503, message: '对话所属项目身份不完整。' };
  // DSH titleProjectionDefinition wire view is string | null, not a snapshot object.
  const projectedTitle = item?.projections?.values?.title;
  const threadTitle = typeof projectedTitle === 'string' && projectedTitle.trim() ? projectedTitle : wanted;
  return {
    threadId: wanted,
    threadTitle,
    projectId: String(workspace.id),
    projectName: String(workspace.title),
    projectPath,
    threadCwd: projectPath,
  };
}

// ── 子智能体血缘 ────────────────────────────────────────────────────────
// DSH 派出的子智能体是独立会话（header.origin='subagent'，header.parentSession=父会话），
// 会话号与父对话不同。绑定记在根对话上，所以子智能体要沿父链上溯，用根对话的身份说话。
// 链条过长或成环时在 MAX_LINEAGE_DEPTH 内截断，宁可少继承也不死循环。
const MAX_LINEAGE_DEPTH = 16;

/**
 * 沿 parentSessionId 上溯到第一个不是子智能体的会话。
 *
 * sessionsById 是 sessionController.list() 的条目（带 origin / parentSessionId）；
 * hint 是调用方手里那个会话自己的 header（工具执行上下文直接给出），只在目录里
 * 查不到该会话时用于第一跳。返回 depth=0 表示这个会话本身就是根对话。
 */
export function resolveRootSession(sessionsById, sessionId, hint = undefined) {
  const byId = sessionsById instanceof Map ? sessionsById : new Map();
  let current = String(sessionId || '').trim();
  const seen = new Set([current]);
  const chain = [];
  let directParentId = '';
  for (let depth = 0; depth < MAX_LINEAGE_DEPTH; depth += 1) {
    const listed = byId.get(current);
    const source = (listed && (listed.origin !== undefined || listed.parentSessionId !== undefined))
      ? listed
      : (depth === 0 && hint && typeof hint === 'object' ? hint : {});
    const isSubagent = source.origin === 'subagent';
    const parent = source.parentSessionId;
    if (!isSubagent || parent === undefined || parent === null || String(parent) === '') break;
    const parentKey = String(parent);
    if (seen.has(parentKey)) break;
    chain.push(current);
    if (chain.length === 1) directParentId = parentKey;
    current = parentKey;
    seen.add(current);
  }
  // 停下来时当前会话仍是子智能体：血缘成环或超过上限，找不到根对话。
  const stuck = Boolean(byId.get(current)?.origin === 'subagent');
  return { rootId: current, depth: chain.length, parentSessionId: directParentId, stuck };
}

/** 工具执行上下文里当前会话的 header 血缘字段，作为目录查不到时的第一跳依据。 */
export function lineageHintOf(exec) {
  const header = exec?.agent?.session?.header;
  if (!header || typeof header !== 'object') return undefined;
  return { origin: header.origin, parentSessionId: header.parentSession };
}

// DSH Host-owned directory; never infer workspace membership from a path.
export async function readDeepseekCatalog(ctx, signal) {
  const registry = ctx?.workspaceRegistry;
  const controller = ctx?.sessionController;
  if (!registry || !controller || typeof registry.list !== 'function' || typeof controller.list !== 'function') {
    throw { code: 'DEEPSEEK_CATALOG_UNAVAILABLE', status: 503, message: 'DSH 工作区或会话目录服务不可用。' };
  }
  const workspaces = registry.list();
  const archived = new Set((registry.archivedSessionIds || []).map(String));
  const fingerprint = workspacesFingerprint(workspaces, archived);
  const now = Date.now();
  const cachedCatalog = catalogSnapshotCache.get(controller);
  if (cachedCatalog && cachedCatalog.fingerprint === fingerprint && now - cachedCatalog.at < SESSION_LIST_CACHE_TTL_MS) {
    return cachedCatalog.value;
  }
  const { byId: sessions } = await readControllerItems(controller, signal);
  const projects = [];
  const threads = [];
  for (const workspace of workspaces) {
    const projectId = String(workspace.id);
    const path = workspaceDirectory(registry, workspace);
    const projectName = String(workspace.title);
    projects.push({ projectId, projectName, label: projectName, projectPath: path, path });
    for (const id of workspace.sessionIds) {
      const threadId = String(id);
      const item = sessions.get(threadId);
      if (!item || archived.has(threadId) || item.origin === 'subagent' || item.parentSessionId || item.blank) continue;
      // DSH titleProjectionDefinition wire view is string | null, not a snapshot object.
      const projectedTitle = item.projections?.values?.title;
      const title = typeof projectedTitle === 'string' && projectedTitle.trim() ? projectedTitle : threadId;
      threads.push({ threadId, id: threadId, title, threadTitle: title, projectId, projectName, projectPath: path, cwd: path, updatedAt: item.updatedAt });
    }
  }
  // 子智能体会话也列出来：它继承根对话的绑定，面板需要显示"继承自哪个对话"。
  // 根对话本身不在清单里（空白、已归档）时，子会话没有可继承的对象，不列。
  const rootThreads = new Map(threads.map((thread) => [thread.threadId, thread]));
  for (const item of sessions.values()) {
    if (!item?.sessionId || item.origin !== 'subagent' || item.blank) continue;
    const lineage = resolveRootSession(sessions, String(item.sessionId));
    const root = lineage.depth ? rootThreads.get(lineage.rootId) : null;
    if (!root) continue;
    const threadId = String(item.sessionId);
    const title = `${root.title} · 子智能体`;
    threads.push({
      ...root,
      threadId, id: threadId, title, threadTitle: title, updatedAt: item.updatedAt,
      subagent: true,
      parentSessionId: lineage.parentSessionId,
      rootThreadId: root.threadId,
      delegationDepth: lineage.depth,
    });
  }
  const value = { projects, threads, updatedAt: new Date().toISOString(), source: 'dsh-workspace-registry + session-controller' };
  catalogSnapshotCache.set(controller, { fingerprint, value, at: Date.now() });
  return value;
}

/**
 * 把一个对话号解析成「哪个项目里的哪个对话」。
 *
 * 绑定必须落在项目+对话这一对上，只记对话号不够：面板发来的 threadId 是请求体里的字段，
 * 不校验就等于谁都能声称自己是某个对话。目录只验证归属，不认证调用者；
 * 只有宿主工具执行上下文给出的对话号才可用于授权。
 *
 * 和 readDeepseekCatalog 的区别：那里是给面板下拉框看的清单，会过滤掉空白、已归档的
 * 对话；这里是给绑定做身份校验，当前打开的对话即使是空白新对话也必须能解析出来，
 * 否则用户在新对话里就绑不了文档。所以只按「这个对话号属于哪个工作区」判断。
 *
 * 子智能体会话（origin='subagent'）返回根对话的身份，另带 actingThreadId（子会话自己的号）、
 * rootThreadId、delegationDepth、inherited=true。绑定校验、命令可见性都用根对话身份，
 * 所以子智能体不必重新绑定；actingThreadId 留给互斥锁和审计日志区分是哪个子智能体在动。
 */
export async function resolveThreadIdentity(ctx, threadId, signal, session = undefined) {
  const registry = ctx?.workspaceRegistry;
  const controller = ctx?.sessionController;
  if (!registry || typeof registry.list !== 'function') {
    throw { code: 'THREAD_IDENTITY_UNAVAILABLE', status: 503, message: 'DSH 工作区或会话目录服务不可用，无法确认当前对话属于哪个项目。' };
  }
  const wanted = String(threadId || '').trim();
  if (!wanted) {
    throw { code: 'NO_THREAD', status: 400, message: '当前没有打开的对话。请先打开或新建一个对话，再绑定文档。', details: {} };
  }
  let hint = session && typeof session === 'object' ? session : lineageHintOf(session);
  if (hint?.origin !== 'subagent' && typeof controller?.list === 'function') {
    // 调用方没带会话 header（面板路由）时，以宿主目录里的 origin 为准。
    try {
      const listed = (await readControllerItems(controller, signal)).byId.get(wanted);
      if (listed?.origin === 'subagent') hint = listed;
    } catch (error) {
      if (error?.name === 'AbortError') throw error;
    }
  }
  if (hint?.origin === 'subagent') {
    // 血缘只信宿主目录或宿主执行上下文，两者都拿不到时按普通对话处理（不继承）。
    let listed = null;
    if (typeof controller?.list === 'function') {
      try {
        listed = (await readControllerItems(controller, signal)).byId;
      } catch (error) {
        if (error?.name === 'AbortError') throw error;
      }
    }
    const lineage = resolveRootSession(listed, wanted, hint);
    if (lineage.stuck) {
      // 成环时不能再去解析 rootId：它还是子智能体，会无限递归。
      throw {
        code: 'SUBAGENT_ROOT_THREAD_NOT_FOUND',
        status: 409,
        message: '无法确认子智能体的父对话身份（会话血缘不成链），暂不能操作文档。请回到主对话重试。',
        details: { actingThreadId: wanted, rootThreadId: lineage.rootId, delegationDepth: lineage.depth },
      };
    }
    if (lineage.depth > 0) {
      let rootIdentity;
      try {
        rootIdentity = await resolveThreadIdentity(ctx, lineage.rootId, signal);
      } catch (error) {
        if (error?.code !== 'THREAD_NOT_FOUND') throw error;
        throw {
          code: 'SUBAGENT_ROOT_THREAD_NOT_FOUND',
          status: 409,
          message: '无法确认子智能体的父对话身份，暂不能操作文档。请回到主对话重试。',
          details: { actingThreadId: wanted, rootThreadId: lineage.rootId, delegationDepth: lineage.depth },
        };
      }
      return {
        ...rootIdentity,
        actingThreadId: wanted,
        rootThreadId: rootIdentity.threadId,
        parentSessionId: lineage.parentSessionId,
        delegationDepth: lineage.depth,
        inherited: true,
      };
    }
  }
  const workspaces = registry.list();
  const owners = workspaces.filter(workspace => (workspace.sessionIds || []).some(id => String(id) === wanted));
  if (owners.length > 1) {
    throw { code: 'THREAD_IDENTITY_AMBIGUOUS', status: 409, message: '无法唯一确认对话及其所属项目。' };
  }
  // 会话目录只用来取标题，以及在活动名单没有归属时补判（见 resolveOwnerByCanonicalCwd）。
  let item;
  const needItem = owners.length === 0;
  const canList = typeof controller?.list === 'function';
  if (needItem && !canList) {
    throw { code: 'THREAD_NOT_FOUND', status: 409, message: '无法唯一确认对话及其所属项目。', details: { threadId: wanted, workspaceCount: workspaces.length, sessionListed: false } };
  }
  if (needItem || canList) {
    try {
      const snapshot = await readControllerItems(controller, signal);
      item = snapshot.byId.get(wanted);
    } catch (error) {
      if (needItem) throw error;
      if (error?.name === 'AbortError') throw error;
    }
  }
  if (owners.length === 1) return identityOf(registry, wanted, owners[0], item);
  const fallback = await resolveOwnerByCanonicalCwd(registry, workspaces, item);
  if (fallback.owner) return identityOf(registry, wanted, fallback.owner, item);
  const ungrouped = ungroupedIdentity(registry, workspaces, wanted, item, fallback.ungroupedCwd);
  if (ungrouped) return ungrouped;
  throw {
    code: 'THREAD_NOT_FOUND',
    status: 409,
    message: '无法唯一确认对话及其所属项目。',
    details: { threadId: wanted, workspaceCount: workspaces.length, sessionListed: Boolean(item) },
  };
}

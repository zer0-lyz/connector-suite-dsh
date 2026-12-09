// 对话侧绑定：让用户不用回到 WPS/Office 面板，直接在 DSH 对话里选文档并绑定。
//
// 原版要求"先在面板里点保存项目绑定"，对新人是一道看不见的门槛。
// 这里把绑定搬到对话里：列出正在打开的文档 → 选一个 → 存成"这个对话绑了这个文档"。
//
// 数据存在原版后台里（走它的 provider-binding 接口），所以：
//   · 原版面板、加载项、对话三边看到的是同一份绑定
//   · 插件不用自己维护会话状态，也不会和原版后台各写一份而打架
import {
  listOnlineDocuments, listBoundDocuments,
  bindSessionToThread, unbindSession, bridgeIdForHost,
} from './legacyBridge.js';

const HOST_LABEL = { et: 'WPS 表格', wpp: 'WPS 文字', excel: 'Excel', word: 'Word' };

function hostLabel(host) {
  const key = String(host || '').split('.')[0].toLowerCase();
  return HOST_LABEL[key] || String(host || '未知');
}

function withLabel(document) {
  return { ...document, hostLabel: hostLabel(document.host) };
}

function getTools(ctx) {
  try { return typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { return null; }
}

function threadIdOf(exec) {
  const id = exec?.agent?.session?.id;
  if (!id) throw new Error('无法确认当前 DeepSeek 对话身份');
  return String(id);
}

/** 列出当前在线、且可绑定的文档，并标出哪些已绑定到本对话。 */
export async function listDocuments({ threadId }) {
  const [online, bound] = await Promise.all([
    listOnlineDocuments(),
    listBoundDocuments(threadId),
  ]);
  const boundIds = new Set(bound.map((item) => item.sessionId));
  const documents = online.map((document) => withLabel({
    ...document,
    boundToThisThread: boundIds.has(document.sessionId),
  }));
  return { ok: true, threadId, documents, count: documents.length };
}

/** 把指定文档绑定到当前对话。sessionId 省略时要求当前只开着一个文档。 */
export async function bindDocument({ threadId, sessionId, threadTitle }) {
  const online = await listOnlineDocuments();

  let target = null;
  if (sessionId) {
    target = online.find((item) => item.sessionId === sessionId) || null;
    if (!target) {
      throw {
        code: 'SESSION_NOT_ONLINE',
        message: `没有找到在线的会话 ${sessionId}，请重新列出文档后再选。`,
        details: { sessionId, onlineCount: online.length },
      };
    }
  } else {
    if (online.length === 0) {
      throw {
        code: 'NO_DOCUMENT_OPEN',
        message: '现在没有检测到打开的 WPS 或 Office 文档。请先打开一个表格或文档，再回来绑定。',
        details: { onlineCount: 0 },
      };
    }
    if (online.length > 1) {
      throw {
        code: 'AMBIGUOUS_DOCUMENT',
        message: `检测到 ${online.length} 个打开的文档，请指定要绑定哪一个。`,
        details: { onlineCount: online.length, documents: online.map(withLabel) },
      };
    }
    target = online[0];
  }

  // 同一个对话只绑一个文档：先清掉这个对话在其它文档上的绑定。
  const cleared = [];
  for (const other of await listBoundDocuments(threadId)) {
    if (other.sessionId === target.sessionId) continue;
    try {
      await unbindSession(other.bridge, other.sessionId);
      cleared.push(other.documentName || other.sessionId);
    } catch {
      // 别的文档解绑失败不影响本次绑定，下一次绑定时还会再清一次。
    }
  }

  const binding = await bindSessionToThread(target.bridge, target.sessionId, threadId, threadTitle);

  return {
    ok: true,
    sessionId: target.sessionId,
    bridge: target.bridge,
    host: target.host,
    hostLabel: hostLabel(target.host),
    documentName: target.documentName || '（未命名）',
    threadId,
    boundAt: binding?.updatedAt || new Date().toISOString(),
    clearedFrom: cleared,
  };
}

/** 解除当前对话的文档绑定。 */
export async function unbindDocument({ threadId }) {
  const bound = await listBoundDocuments(threadId);
  const cleared = [];
  for (const session of bound) {
    try {
      await unbindSession(session.bridge, session.sessionId);
      cleared.push({ sessionId: session.sessionId, documentName: session.documentName || '' });
    } catch {
      // 单个解绑失败不影响其它文档。
    }
  }
  return { ok: true, threadId, cleared, count: cleared.length };
}

/**
 * 登记三个绑定相关工具。
 * @param ctx   DSH 上下文
 * @param state 插件运行状态（与状态工具共用）
 */
export function registerBindTools(ctx, state = {}) {
  const tools = getTools(ctx);
  if (!tools || typeof tools.register !== 'function') return () => {};

  const offs = [];

  // 单个工具登记失败不能连累其它工具，所以逐个包起来。
  const add = (definition) => {
    try {
      offs.push(tools.register(definition));
    } catch (error) {
      ctx.logger?.warn?.(`connector-suite: 登记工具 ${definition.name} 失败：${error?.message || error}`);
    }
  };

  add({
    name: 'connector_suite_list_documents',
    isConcurrencySafe: () => true,
    description: '列出当前打开着的 WPS / Office 文档，并标出哪些已经绑定到本对话。用户想绑定文档、操作文档、或问"现在打开了什么"时先用它。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(_args, exec) {
      const result = await listDocuments({ threadId: threadIdOf(exec) });
      if (!result.count) {
        result.hint = '没有检测到打开的文档。请先在 WPS 或 Office 里打开一个表格或文档，再回来绑定。';
      } else {
        result.hint = '用 connector_suite_bind_document 绑定其中一个；sessionId 省略时，只有恰好一个文档在开着才会自动选中。';
      }
      return result;
    },
  });

  add({
    name: 'connector_suite_bind_document',
    isConcurrencySafe: () => false,
    description: '把一个打开着的 WPS / Office 文档绑定到当前对话。绑定后本对话就可以直接读写这个文档，不需要再回 WPS 面板里点保存绑定。同一个对话只绑一个文档，重复绑定会自动换绑。',
    parameters: {
      type: 'object',
      properties: {
        sessionId: { type: 'string', description: '要绑定的文档会话号，来自 connector_suite_list_documents。省略时若只有一个文档开着则自动选中。' },
        threadTitle: { type: 'string', description: '可选，对话标题，仅用于在面板里显示。' },
      },
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args, exec) {
      const result = await bindDocument({
        threadId: threadIdOf(exec),
        sessionId: args?.sessionId,
        threadTitle: args?.threadTitle,
      });
      state.lastBindAt = result.boundAt;
      state.lastBindDocument = result.documentName;
      result.next = '绑定完成，现在可以直接读写这个文档，例如"读一下 A1 到 B10"。';
      return result;
    },
  });

  add({
    name: 'connector_suite_unbind_document',
    isConcurrencySafe: () => false,
    description: '解除当前对话与 WPS / Office 文档的绑定。解除后本对话不再能操作那个文档。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(_args, exec) {
      return unbindDocument({ threadId: threadIdOf(exec) });
    },
  });

  return () => { for (const off of offs) { try { off(); } catch {} } };
}

export { hostLabel, bridgeIdForHost };

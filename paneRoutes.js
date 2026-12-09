// 侧边栏面板用的接口。
//
// 面板跑在 DSH 页面里，和接口同源，所以不需要加载项那套「先握手拿标识」的流程；
// 安全检查交给 DSH 自己的 requestRejection（本机 + 同源），和插件其它 DSH 路由一致。
//
// 面板做的事只有三件：列出打开着的文档、绑定到当前对话、解除绑定。
// 真正的读写仍然走原版后台（legacyBridge），所以原版面板、加载项、对话三边看到的是同一份绑定。
import { listDocuments, bindDocument, unbindDocument } from './bindTools.js';
import { BRIDGES, probeBridge } from './legacyBridge.js';

const json = (status, body) => new Response(JSON.stringify(body), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' },
});

const fail = (status, code, message, details = {}) => json(status, {
  ok: false,
  error: { code, message, details },
});

/** 面板要登记到 DSH 端口上的精确路径（不含前缀）。 */
export const PANE_ROUTES = [
  ['pane/status', ['GET']],
  ['pane/documents', ['POST']],
  ['pane/bind', ['POST']],
  ['pane/unbind', ['POST']],
];

async function readJson(request) {
  try { return await request.json(); } catch { return {}; }
}

// bindTools 抛的是带 code 的普通对象，没有 status。面板要给出正确的 HTTP 状态码，
// 所以在这里把已知的业务错误码映射过去；没列到的按 500。
const STATUS_BY_CODE = {
  NO_THREAD: 400,
  SESSION_NOT_ONLINE: 404,
  NO_DOCUMENT_OPEN: 409,
  AMBIGUOUS_DOCUMENT: 409,
};

function statusOf(error) {
  if (error?.status) return error.status;
  return STATUS_BY_CODE[error?.code] || 500;
}

/** 状态里没有线程号就说明面板没挂在任何对话上，绑定无从谈起。 */
function requireThreadId(body) {
  const threadId = String(body?.threadId || '').trim();
  if (!threadId) {
    throw {
      code: 'NO_THREAD',
      status: 400,
      message: '当前没有打开的对话。请先打开或新建一个对话，再绑定文档。',
      details: {},
    };
  }
  return threadId;
}

/**
 * 处理面板请求。
 * @param request 标准 Request
 * @param opts.admit  DSH 的安全检查（ctx.connection.requestRejection）
 * @param opts.state  插件运行状态，用来回报固定端口等信息
 */
export async function handlePaneFetch(request, { admit, state = {} } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const path = url.pathname.replace(/^\/api\/connector/, '');
  const method = (request.method || 'GET').toUpperCase();

  if (admit) {
    const rejection = admit({
      method,
      url: url.pathname + url.search,
      headers: Object.fromEntries(request.headers),
    });
    if (rejection !== undefined && rejection !== null) {
      return fail(rejection, rejection === 401 ? 'UNAUTHORIZED' : 'FORBIDDEN', 'rejected by host');
    }
  }

  try {
    if (path === '/pane/status' && method === 'GET') {
      const bridges = await Promise.all(BRIDGES.map(async (bridge) => ({
        id: bridge.id,
        label: bridge.label,
        url: bridge.base,
        reachable: await probeBridge(bridge.id),
      })));
      return json(200, {
        ok: true,
        plugin: 'connector-suite-dsh',
        startedAt: state.startedAt ?? null,
        fixedPort: state.fixedPort ?? null,
        fixedPortError: state.fixedPortError ?? null,
        documentToolCount: state.documentToolCount ?? 0,
        lastBindAt: state.lastBindAt ?? null,
        lastBindDocument: state.lastBindDocument ?? null,
        bridges,
      });
    }

    if (path === '/pane/documents' && method === 'POST') {
      const threadId = requireThreadId(await readJson(request));
      const result = await listDocuments({ threadId });
      return json(200, result);
    }

    if (path === '/pane/bind' && method === 'POST') {
      const body = await readJson(request);
      const threadId = requireThreadId(body);
      const result = await bindDocument({
        threadId,
        sessionId: body?.sessionId ? String(body.sessionId) : undefined,
        threadTitle: body?.threadTitle ? String(body.threadTitle) : '',
      });
      state.lastBindAt = result.boundAt;
      state.lastBindDocument = result.documentName;
      return json(200, result);
    }

    if (path === '/pane/unbind' && method === 'POST') {
      const threadId = requireThreadId(await readJson(request));
      return json(200, await unbindDocument({ threadId }));
    }

    return fail(404, 'NOT_FOUND', `面板接口不存在：${method} ${path}`);
  } catch (error) {
    return fail(
      statusOf(error),
      error?.code || 'INTERNAL_ERROR',
      error?.message || String(error),
      error?.details || {},
    );
  }
}

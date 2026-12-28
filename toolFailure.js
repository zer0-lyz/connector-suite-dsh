// 子智能体/文档锁相关错误的结构化出口。
//
// 背景：bindTools / documentTools 的工具在子会话上被拒绝时，错误一路抛到 DSH 的
// 工具执行层，模型侧只收到 `Error: <message>`，`code` 字段丢了——模型只能从中文
// 句子里猜发生了什么，也无法程序化地区分"该回主对话"和"该等一会儿重试"。
//
// 这里把四个明确的结构化错误码转成模型可直接消费的失败对象：
//   { ok:false, code, message, actingThreadId, rootThreadId, delegationDepth, retryable }
//   DOCUMENT_BUSY 额外带 holder（锁持有者信息）且 retryable:true。
// 其余错误码一律返回 null，由调用方按原样抛出/包装，不扩大范围。
//
// 判断逻辑只写这一份；bindTools.js 的 add() 和 documentTools.js 的 callTool 都从这里取。

/** 命中这些码的错误会被转成结构化失败对象；其余错误保持原行为。 */
const STRUCTURED_CODES = new Set([
  'SUBAGENT_BIND_NOT_ALLOWED',
  'SUBAGENT_RECONCILE_NOT_ALLOWED',
  'SUBAGENT_ROOT_THREAD_NOT_FOUND',
  'DOCUMENT_BUSY',
]);

function firstDefined(...values) {
  for (const value of values) {
    if (value !== undefined && value !== null) return value;
  }
  return undefined;
}

/**
 * 身份字段取值顺序：identity 对象上的字段 → 错误对象 details 里的同名字段 →
 * 错误对象自身的同名属性 → 空串。identity 是工具 execute 里 resolveThreadIdentity
 * 解析出的当前身份（可能为 null，例如解析身份本身失败时）。
 */
function resolveText(error, identity, field) {
  const value = firstDefined(identity?.[field], error?.details?.[field], error?.[field]);
  return value === undefined || value === null ? '' : String(value);
}

function resolveDepth(error, identity) {
  const value = Number(firstDefined(identity?.delegationDepth, error?.details?.delegationDepth, error?.delegationDepth));
  return Number.isFinite(value) ? value : 0;
}

/**
 * 命中四个结构化错误码时返回失败对象，否则返回 null。
 * @param error   抛出的错误（普通对象或 Error，带 code / message / details）
 * @param identity resolveThreadIdentity 的结果；解析失败时可为 null
 */
export function structuredToolFailure(error, identity = null) {
  const code = String(error?.code || '');
  if (!STRUCTURED_CODES.has(code)) return null;
  const failure = {
    ok: false,
    code,
    message: String(error?.message || '工具执行失败'),
    actingThreadId: resolveText(error, identity, 'actingThreadId'),
    rootThreadId: resolveText(error, identity, 'rootThreadId'),
    delegationDepth: resolveDepth(error, identity),
    retryable: false,
  };
  if (code === 'DOCUMENT_BUSY') {
    // 锁冲突可重试：把持有者信息一并带回，模型才知道该等多久、等多久之后谁会让出。
    const details = error?.details || {};
    failure.retryable = true;
    failure.holder = {
      // 持有者字段只描述持有者：details 里缺了就留空，不能拿调用者的身份顶上——
      // 持有者可能是完全另一个对话，根对话号未必和被拒的调用者相同。
      actingThreadId: String(firstDefined(details.holderThreadId, details.actingThreadId) ?? ''),
      rootThreadId: String(details.rootThreadId ?? ''),
      // 持有者的深度在锁记录里，不能用调用者的 identity 覆盖它。
      delegationDepth: resolveDepth({ details }, null),
      expiresAt: firstDefined(details.expiresAt, error?.expiresAt) ?? '',
    };
  }
  return failure;
}

/**
 * 给工具 execute 用的包装：命中四个码时把抛出的错误转成结构化失败对象返回（不再抛出），
 * 其余错误按原样重新抛出。execute 通过第三个参数 call 把解析出的 identity 暂存
 * （call.identity = ...），包装器用它补齐 details 里缺失的身份字段。
 */
export function withStructuredFailure(execute) {
  return async function executeWithStructuredFailure(args, exec, call = {}) {
    try {
      return await execute(args, exec, call);
    } catch (error) {
      const failure = structuredToolFailure(error, call.identity || null);
      if (failure) return failure;
      throw error;
    }
  };
}

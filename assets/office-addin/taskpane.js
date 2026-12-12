const OFFICE_CONNECTOR_CLIENT_VERSION = "0.2.3";
const OFFICE_CONNECTOR_CLIENT_BUILD = "2026.11.19-deepseek.1";
const bridgeInput = document.getElementById("bridgeUrl");
const saveBridgeButton = document.getElementById("saveBridge");
const hostNode = document.getElementById("host");
const sessionNode = document.getElementById("session");
const statusNode = document.getElementById("status");
const logNode = document.getElementById("log");
const selectionAddressNode = document.getElementById("selectionAddress");
const selectionSizeNode = document.getElementById("selectionSize");
const autoHideCheckbox = document.getElementById("autoHide");
const bindingStatusNode = document.getElementById("bindingStatus");
const projectSelect = document.getElementById("projectSelect");
const projectPickerButton = document.getElementById("projectPickerButton");
const projectPickerMenu = document.getElementById("projectPickerMenu");
const projectPickerList = document.getElementById("projectPickerList");
const projectFilterInput = document.getElementById("projectFilter");
const refreshProjectsButton = document.getElementById("refreshProjects");
const threadSelect = document.getElementById("threadSelect");
const threadPickerButton = document.getElementById("threadPickerButton");
const threadPickerMenu = document.getElementById("threadPickerMenu");
const threadPickerList = document.getElementById("threadPickerList");
const threadFilterInput = document.getElementById("threadFilter");
const refreshThreadsButton = document.getElementById("refreshThreads");
const projectNameInput = document.getElementById("projectName");
const projectPathInput = document.getElementById("projectPath");
const threadIdInput = document.getElementById("threadId");
const documentRoleInput = document.getElementById("documentRole");
const saveBindingButton = document.getElementById("saveBinding");
const clearBindingButton = document.getElementById("clearBinding");
const agentProviderButton = document.getElementById("agentProviderButton");
const agentProviderMenu = document.getElementById("agentProviderMenu");
const agentProviderList = document.getElementById("agentProviderList");
const agentProviderHint = document.getElementById("agentProviderHint");
const projectPickerLabel = document.getElementById("projectPickerLabel");
const bindingFeedbackNode = document.getElementById("bindingFeedback");
const agentInput = document.getElementById("agentInput");
const agentSendButton = document.getElementById("agentAction");
const agentMessages = document.getElementById("agentMessages");
const agentStatusNode = document.getElementById("agentStatus");
const agentBadgeNode = document.getElementById("agentBadge");
const agentBadgeTextNode = document.getElementById("agentBadgeText");
const agentSyncHintNode = document.getElementById("agentSyncHint");
const agentSelectionNode = document.getElementById("agentSelectionValue");
const agentScopeNode = document.getElementById("agentScopeValue");
const agentHintNode = document.getElementById("agentThreadTitle");
const agentRecoveryNode = document.getElementById("agentRecovery");
const agentRecoveryTitleNode = document.getElementById("agentRecoveryTitle");
const agentRecoveryTextNode = document.getElementById("agentRecoveryText");
const agentRebindCurrentButton = document.getElementById("agentRebindCurrent");
const agentRebindNewButton = document.getElementById("agentRebindNew");
const agentConfirmScopeButton = document.getElementById("agentConfirmScope");
const agentClearScopeButton = document.getElementById("agentClearScope");
const bindingScopeNode = document.getElementById("bindingScopeValue");
const bindingConfirmScopeButton = document.getElementById("bindingConfirmScope");
const bindingClearScopeButton = document.getElementById("bindingClearScope");
const openTableSyncButton = document.getElementById("openTableSync");
const openTableFormatButton = document.getElementById("openTableFormat");
const refreshSyncSessionsButton = document.getElementById("refreshSyncSessions");
const syncTitleNode = document.getElementById("syncTitle");
const syncSubtitleNode = document.getElementById("syncSubtitle");
const excelSourceManager = document.getElementById("excelSourceManager");
const wordSyncManager = document.getElementById("wordSyncManager");
const excelSourceNameInput = document.getElementById("excelSourceName");
const excelCurrentSelectionNode = document.getElementById("excelCurrentSelection");
const saveExcelDataSourceButton = document.getElementById("saveExcelDataSource");
const pendingExcelSourcesNode = document.getElementById("pendingExcelSources");
const boundExcelSourcesNode = document.getElementById("boundExcelSources");
const pendingSourceCountNode = document.getElementById("pendingSourceCount");
const boundSourceCountNode = document.getElementById("boundSourceCount");
const syncExcelSessionSelect = document.getElementById("syncExcelSession");
const syncSheetNameInput = document.getElementById("syncSheetName");
const syncAddressInput = document.getElementById("syncAddress");
const syncExcelHintNode = document.getElementById("syncExcelHint");
const syncWordSessionSelect = document.getElementById("syncWordSession");
const syncDataSourceSelect = document.getElementById("syncDataSource");
const syncDataSourceHintNode = document.getElementById("syncDataSourceHint");
const syncWordTableSelect = document.getElementById("syncWordTable");
const syncWordHintNode = document.getElementById("syncWordHint");
const wordTableListNode = document.getElementById("wordTableList");
const syncAllTablesButton = document.getElementById("syncAllTables");
const wordHiddenTablesNode = document.getElementById("wordHiddenTables");
const wordPendingSourcesNode = document.getElementById("wordPendingSources");
const wordSourceDocumentSelect = document.getElementById("wordSourceDocument");
const wordSourceDocumentHintNode = document.getElementById("wordSourceDocumentHint");
const syncProgressNode = document.getElementById("syncProgress");
const syncProgressBarNode = document.getElementById("syncProgressBar");
const syncProgressTextNode = document.getElementById("syncProgressText");
const syncNameInput = document.getElementById("syncName");
const syncHeaderRowsInput = document.getElementById("syncHeaderRows");
const syncAllowRowsCheckbox = document.getElementById("syncAllowRows");
const syncHeaderCheckbox = document.getElementById("syncHeader");
const syncColumnMappingInput = document.getElementById("syncColumnMapping");
const syncSortColumnInput = document.getElementById("syncSortColumn");
const syncSortDirectionSelect = document.getElementById("syncSortDirection");
const syncOtherItemsBottomCheckbox = document.getElementById("syncOtherItemsBottom");
const saveTableSyncButton = document.getElementById("saveTableSync");
const previewTableSyncButton = document.getElementById("previewTableSync");
const runTableSyncButton = document.getElementById("runTableSync");
const savedTableSyncsSelect = document.getElementById("savedTableSyncs");
const syncResultNode = document.getElementById("syncResult");
const updateStatusNode = document.getElementById("updateStatus");
const updateMetaNode = document.getElementById("updateMeta");
const checkUpdateButton = document.getElementById("checkUpdate");
const applyUpdateButton = document.getElementById("applyUpdate");
const skipUpdateButton = document.getElementById("skipUpdate");
const tabPanels = Array.from(document.querySelectorAll(".tab-panel"));

// 加载项页面本身由插件的固定端口提供，所以接口地址直接取当前页面的 origin：
// https 页面调 https、http 页面调 http，既不会混内容，也不必在代码里记端口号。
// 排查问题时仍可用 localStorage（键名沿用原版，保持向后兼容）或 window 上的覆盖值临时改指向。
const ADDON_FALLBACK_ORIGIN = "https://localhost:40261";
function resolveAddonBaseUrl(storageKey, windowKey) {
  const manual = String(localStorage.getItem(storageKey) || window[windowKey] || "").trim();
  if (manual) return manual.replace(/\/$/, "");
  // file:// 之类的环境里 location.origin 是字符串 "null"，拿不到可用地址，只能退回兜底值。
  const origin = String(location.origin || "");
  const usable = /^https?:\/\//.test(origin) ? origin : ADDON_FALLBACK_ORIGIN;
  return usable.replace(/\/$/, "");
}

let bridgeUrl = resolveAddonBaseUrl("officeConnectorBridgeUrl", "__officeConnectorBridgeUrl");
// 产品版本查询也走插件自己的接口，不再指向本机另装的 Connector Platform。
// 插件形态没有独立后台，"检查更新"面板只是显示版本号，所以和文档读写用同一个地址。
// 实际取值在 productRequest 里按当时的 bridgeUrl 算（用户可以在设置里改接口地址），
// 显式设置过 connectorSuiteProductUrl 时以它为准。
let sessionId = localStorage.getItem("officeConnectorSessionId") || crypto.randomUUID();
let token = localStorage.getItem("officeConnectorSessionToken") || "";
let host = "";
let activeContext = null;
let currentBinding = null;
let pendingAgentInstructionIds = new Set();
let displayedAgentReplyIds = new Set();
let agentHistoryMessages = [];
let agentRun = null;
let agentSync = null;
let agentPendingText = "";
let agentHistoryLoading = false;
let agentLastHistoryAt = 0;
let agentLastRunSignature = "";
let operationScope = { mode: "document", context: null, updatedAt: "" };
let agentRecoveryState = null;
let agentRecoveryRetryTimer = null;
let agentRecoveryRetryUntil = 0;
let updateState = null;
let commandLoopStarted = false;
let projectOptions = [];
let threadOptions = [];
const bindingDraftState = { projectExplicit: false, threadExplicit: false };
let agentProviders = [];
let selectedAgentProviderId = localStorage.getItem("officeConnectorAgentProvider") || "codex";
let providerBindings = {};
let providerCatalogs = {};
let syncSessions = [];
let syncWordTables = [];
let excelDataSources = [];
let savedTableSyncs = [];
let lastSyncPreviewId = "";
let excelSourceNameEditedByUser = false;
let lastAutoExcelSourceName = "";
const excelDataValidationCache = new Map();
const wordTableOoxmlResults = new WeakMap();
localStorage.removeItem("officeConnectorHideAfterRegister");
let hideAfterRegister = localStorage.getItem("officeConnectorAutoHideEnabled") === "true";
let tableFormatPanelController = null;

bridgeInput.value = bridgeUrl;
autoHideCheckbox.checked = hideAfterRegister;

function setActiveTab(tabName, { persist = true } = {}) {
  const sharedView = globalThis.ConnectorSuiteUI?.resolveView(tabName, "Office") || "agent";
  const nextTab = sharedView === "connector" ? "binding" : sharedView;
  if (persist) localStorage.setItem("officeConnectorActiveTab", nextTab);
  for (const panel of tabPanels) {
    const active = panel.dataset.panel === nextTab;
    panel.classList.toggle("active", active);
    panel.hidden = !active;
  }
  document.body.classList.toggle("agent-pane-mode", nextTab === "agent");
  const pageTitle = document.querySelector("header h1");
  if (pageTitle) pageTitle.textContent = nextTab === "agent" ? "Agent 对话" : nextTab === "sync" ? "表格同步" : nextTab === "table-format" ? "表格格式" : "Connector Suite DSH";
  if (nextTab === "sync" && token && host) loadTableSyncPanel().catch((error) => log("sync panel load failed", { message: error.message }));
  if (nextTab === "table-format" && token && host) {
    tableFormatPanelController?.configure?.();
    void Promise.resolve(tableFormatPanelController?.refresh?.()).catch((error) => log("table format panel load failed", { message: error.message }));
  }
}

const urlTab = new URLSearchParams(window.location.search).get("tab");
setActiveTab(urlTab || localStorage.getItem("officeConnectorActiveTab") || "agent", { persist: !urlTab });

function log(message, payload) {
  const line = `[${new Date().toLocaleTimeString()}] ${message}`;
  logNode.textContent = `${line}${payload ? `\n${JSON.stringify(payload, null, 2)}` : ""}\n${logNode.textContent}`;
}

function setStatus(value) {
  statusNode.textContent = value;
}

function setBindingFeedback(value) {
  if (bindingFeedbackNode) bindingFeedbackNode.textContent = value || "";
}

function setAgentStatus(value, state = "idle") {
  agentStatusNode.textContent = value;
  agentStatusNode.dataset.state = state;
  if (agentBadgeNode) agentBadgeNode.className = `agent-badge ${state === "busy" ? "running" : state === "ok" ? "ready" : state === "error" ? "error" : "warn"}`;
  if (agentBadgeTextNode) agentBadgeTextNode.textContent = value;
}

function showAgentRecovery(error) {
  const syncRequired = error?.code === "AGENT_DESKTOP_SYNC_REQUIRED";
  agentRecoveryState = {
    code: error?.code || "AGENT_THREAD_NOT_FOUND",
    threadId: error?.details?.threadId || currentBinding?.threadId || "",
    syncRequired,
  };
  if (agentRecoveryTitleNode) agentRecoveryTitleNode.textContent = syncRequired ? "等待 Codex Desktop 通道刷新" : "绑定的 Codex 对话无法恢复";
  if (agentRecoveryTextNode) {
    const threadSuffix = agentRecoveryState.threadId ? `（Thread ID：${agentRecoveryState.threadId}）` : "";
    agentRecoveryTextNode.textContent = syncRequired
      ? `当前文档绑定仍然有效，Codex Desktop 通道正在重新连接，暂时无法读取历史记录${threadSuffix}。页面会自动重试，不要重新绑定。`
      : `当前文档仍保留原绑定，但该对话已不在 Codex 可用会话中${threadSuffix}。请选择重新绑定当前对话，或新建对话并自动绑定。`;
  }
  if (agentRebindCurrentButton) agentRebindCurrentButton.hidden = syncRequired;
  if (agentRebindNewButton) agentRebindNewButton.hidden = syncRequired;
  if (agentRecoveryNode) agentRecoveryNode.hidden = false;
  renderAgentMessages();
  updateAgentActionState();
  if (syncRequired) scheduleAgentRecoveryRetry();
}

function clearAgentRecovery() {
  if (agentRecoveryRetryTimer) {
    clearTimeout(agentRecoveryRetryTimer);
    agentRecoveryRetryTimer = null;
  }
  agentRecoveryRetryUntil = 0;
  agentRecoveryState = null;
  if (agentRecoveryNode) agentRecoveryNode.hidden = true;
  if (agentRebindCurrentButton) agentRebindCurrentButton.hidden = false;
  if (agentRebindNewButton) agentRebindNewButton.hidden = false;
  updateAgentActionState();
}

function scheduleAgentRecoveryRetry() {
  if (agentRecoveryRetryTimer || !sessionId) return;
  if (!agentRecoveryRetryUntil || agentRecoveryRetryUntil < Date.now()) {
    agentRecoveryRetryUntil = Date.now() + 60000;
  }
  let attempts = 0;
  const retry = async () => {
    agentRecoveryRetryTimer = null;
    if (!agentRecoveryState?.syncRequired || !sessionId) return;
    attempts += 1;
    await fetchAgentHistory();
    if (agentRecoveryState?.syncRequired && attempts < 60 && Date.now() < agentRecoveryRetryUntil) {
      agentRecoveryRetryTimer = setTimeout(retry, 1000);
    }
  };
  agentRecoveryRetryTimer = setTimeout(retry, 500);
}

function formatMessageParagraphs(text) {
  const raw = String(text || "").trim();
  if (!raw) return "";
  return raw
    .split(/\n{2,}|\n(?=\s*(?:[-*•]|\d+[.)、]|[一二三四五六七八九十]+[、.]))/)
    .map((part) => part.trim())
    .filter(Boolean)
    .map((part) => `<p>${escapeHtml(part).replace(/\n/g, "<br>")}</p>`)
    .join("");
}

function appendAgentMessage(role, text, meta = "") {
  const message = document.createElement("article");
  message.className = `agent-message ${role}`;
  const body = formatMessageParagraphs(text) || "<p>-</p>";
  const metaHtml = meta ? `<span class="agent-message-meta">${escapeHtml(meta)}</span>` : "";
  message.innerHTML = `${body}${metaHtml}`;
  agentMessages.append(message);
  agentMessages.scrollTop = agentMessages.scrollHeight;
}

function agentRunActive() {
  return ["starting", "running"].includes(agentRun?.status);
}

function agentPhaseLabel(phase) {
  if (phase === "final_answer") return "最终答复";
  if (phase === "commentary") return "执行动态";
  return phase || "回复";
}

function renderAgentMessages() {
  const rows = [...agentHistoryMessages];
  if (agentPendingText) {
    rows.push({ id: "pending-user", role: "user", text: agentPendingText, pending: true });
  }
  if (agentRunActive() && agentRun?.delta) {
    rows.push({ id: `run-${agentRun.runId || "active"}`, role: "assistant", text: agentRun.delta, phase: "streaming", streaming: true });
  } else if (agentRun?.status === "failed" && agentRun?.error) {
    rows.push({ id: `run-error-${agentRun.runId || "active"}`, role: "system", text: `Agent 运行失败：${agentRun.error}` });
  }
  if (!rows.length) {
    const emptyText = agentRecoveryState
      ? agentRecoveryState.syncRequired
        ? "历史记录同步已暂停，请重启 Codex Desktop；当前绑定未失效。"
        : "历史记录同步已暂停，请先在上方恢复对话绑定。"
      : currentBinding?.threadId
        ? "正在同步绑定 Codex 对话记录。"
        : "首次发送消息时将创建新的 Codex 对话并自动绑定到当前文档。";
    agentMessages.innerHTML = `<article class="agent-message system"><p>${emptyText}</p></article>`;
    return;
  }
  agentMessages.innerHTML = rows.map((item) => {
    const role = item.role === "assistant" ? "assistant" : item.role === "user" ? "user" : "system";
    const classes = [`agent-message`, role, item.pending ? "pending" : "", item.streaming ? "streaming" : ""].filter(Boolean).join(" ");
    const metaText = item.sourceMeta || (item.phase ? agentPhaseLabel(item.phase) : "");
    const phase = metaText ? `<span class="agent-message-meta">${escapeHtml(metaText)}</span>` : "";
    return `<article class="${classes}">${formatMessageParagraphs(item.text) || "<p>-</p>"}${phase}</article>`;
  }).join("");
  agentMessages.scrollTop = agentMessages.scrollHeight;
}

function updateAgentActionState() {
  const active = agentRunActive();
  agentSendButton.disabled = active
    ? !currentBinding?.threadId
    : (!sessionId || !agentInput.value.trim() || agentHistoryLoading || Boolean(agentRecoveryState));
  agentSendButton.classList.toggle("stop", active);
  agentSendButton.setAttribute("aria-label", active ? "停止" : "发送");
  agentSendButton.innerHTML = active ? `<span aria-hidden="true">■</span>` : `<span aria-hidden="true">↑</span>`;
}

function updateAgentInputSize() {
  agentInput.style.height = "auto";
  agentInput.style.height = `${Math.min(220, Math.max(120, agentInput.scrollHeight))}px`;
}

function summarizeActiveContext(context) {
  if (!context) return "-";
  if (context.host === "Excel") return `${context.address || "未读取到地址"} · ${context.rowCount || 0} 行 x ${context.columnCount || 0} 列`;
  if (context.host === "Word") return context.length ? `选中文本 ${context.length} 字` : "无选中文本";
  return context.host || "-";
}

function renderAgentContext() {
  agentSelectionNode.textContent = summarizeActiveContext(activeContext);
  const target = currentBinding?.threadId || currentBinding?.projectName || currentBinding?.projectPath || "首次发送时创建新对话";
  agentHintNode.textContent = currentBinding?.threadTitle || target;
  renderOperationScope();
}

function operationScopeView() {
  return globalThis.ConnectorSuiteUI?.operationScopeView?.({
    sessionId,
    host,
    operationScope,
  }) || {
    mode: operationScope?.mode === "selection" ? "selection" : "document",
    limited: operationScope?.mode === "selection",
    scopeLabel: operationScope?.mode === "selection" ? "当前确认选区" : "整个文档/表格",
    confirmLabel: operationScope?.mode === "selection" ? "更新选区" : "读取并确认",
    clearLabel: "取消限定",
    clearHidden: operationScope?.mode !== "selection",
    confirmDisabled: !sessionId,
    confirmTitle: "",
    clearTitle: "",
  };
}

function renderOperationScope() {
  const model = operationScopeView();
  for (const node of [agentScopeNode, bindingScopeNode]) {
    if (node) node.textContent = model.scopeLabel;
  }
  for (const button of [agentConfirmScopeButton, bindingConfirmScopeButton]) {
    if (!button) continue;
    button.textContent = model.confirmLabel;
    button.disabled = model.confirmDisabled;
    button.title = model.confirmTitle;
    button.classList.toggle("active", model.limited);
  }
  for (const button of [agentClearScopeButton, bindingClearScopeButton]) {
    if (!button) continue;
    button.textContent = model.clearLabel;
    button.hidden = model.clearHidden;
    button.disabled = !sessionId;
    button.title = model.clearTitle;
  }
}

function skippedUpdateVersion() {
  return localStorage.getItem("connectorSuiteSkippedUpdateVersion") || "";
}

function setSkippedUpdateVersion(value) {
  try {
    if (value) localStorage.setItem("connectorSuiteSkippedUpdateVersion", value);
    else localStorage.removeItem("connectorSuiteSkippedUpdateVersion");
  } catch {
    // localStorage is best-effort in host webviews.
  }
}

function renderUpdatePanel() {
  const view = globalThis.ConnectorSuiteUI?.updateView?.(updateState || {}, { skippedVersion: skippedUpdateVersion() }) || {
    status: "产品版本检查不可用",
    meta: "请重新部署 Connector Platform 后重试。",
    applyHidden: true,
    skipHidden: true,
    skipLabel: "跳过该版本",
  };
  updateStatusNode.textContent = view.status;
  updateMetaNode.textContent = view.meta;
  applyUpdateButton.hidden = view.applyHidden;
  skipUpdateButton.hidden = view.skipHidden;
  skipUpdateButton.textContent = view.skipLabel;
}

async function productRequest(path, options = {}) {
  // 跟随当前 bridgeUrl：用户在设置里改过接口地址后，"检查更新"也要跟着走，
  // 否则会打到旧地址上。显式设置过 connectorSuiteProductUrl 时以它为准。
  const base = localStorage.getItem("connectorSuiteProductUrl") || window.__connectorSuiteProductUrl || bridgeUrl;
  const res = await fetch(`${String(base).replace(/\/$/, "")}${path}`, {
    ...options,
    headers: { "content-type": "application/json", ...(options.headers || {}) },
  });
  const json = await res.json();
  if (!res.ok || json.ok === false) {
    const error = new Error(json.error?.message || `HTTP ${res.status}`);
    error.code = json.error?.code || `HTTP_${res.status}`;
    throw error;
  }
  return json;
}

async function loadUpdateStatus(remote = false) {
  const query = remote ? "refresh=true" : "skipRemote=true";
  const json = await productRequest(`/api/update/check?${query}&ts=${Date.now()}`);
  updateState = json;
  renderUpdatePanel();
  return json;
}

async function checkUpdate(button) {
  const original = button.textContent;
  button.disabled = true;
  button.textContent = "检查中...";
  setStatus("正在检查 Connector Suite 产品版本");
  try {
    const json = await loadUpdateStatus(true);
    const current = json.current?.version || "-";
    const latest = json.latest?.version || "-";
    const message = json.updateAvailable
      ? `发现新版本：${current} -> ${latest}`
      : json.versionState === "local_ahead"
        ? `本机版本较新：${current}，远端：${latest}`
        : json.warning
          ? `远程检查失败：${json.warning.message}`
          : `当前与远端一致：${current}`;
    setStatus(message);
    return json;
  } finally {
    button.disabled = false;
    button.textContent = original;
  }
}

async function applyUpdate(button) {
  const original = button.textContent;
  button.disabled = true;
  button.textContent = "安装中...";
  setStatus("正在启动统一更新");
  try {
    const json = await productRequest("/api/update/apply", { method: "POST" });
    const message = json.message || "更新安装已开始。安装完成后请重启 Office 使新版本生效。";
    setStatus("更新安装中，重启 Office 后生效");
    updateStatusNode.textContent = "更新安装中，重启 Office 后生效";
    updateMetaNode.textContent = message;
    return json;
  } finally {
    button.disabled = false;
    button.textContent = original;
  }
}

function skipUpdate(button) {
  const latest = updateState?.latest?.version || "";
  if (!latest) {
    setStatus("没有可跳过的新版本。");
    return;
  }
  const skipped = latest === skippedUpdateVersion();
  setSkippedUpdateVersion(skipped ? "" : latest);
  renderUpdatePanel();
  setStatus(skipped ? `已取消跳过 v${latest}` : `已跳过 v${latest}`);
}

async function setOperationScope(mode) {
  if (!token || !sessionId) return;
  const nextMode = mode === "selection" ? "selection" : "document";
  const scopeButtons = [
    agentConfirmScopeButton,
    agentClearScopeButton,
    bindingConfirmScopeButton,
    bindingClearScopeButton,
  ].filter(Boolean);
  scopeButtons.forEach((button) => { button.disabled = true; });
  try {
    const context = nextMode === "selection" ? await refreshActiveContext() : null;
    if (nextMode === "selection" && (
      !context
      || (host === "Word" && !(Number(context.length) > 0))
      || (host === "Excel" && !context.address)
    )) {
      throw new Error(host === "Word"
        ? "当前没有可确认的文字选区，请先在文档中选择文字"
        : "当前没有可确认的表格选区");
    }
    const json = await request(`/api/sessions/${sessionId}/operation-scope`, {
      method: "POST",
      body: JSON.stringify({ mode: nextMode, context }),
    });
    operationScope = json.operationScope || json.session?.operationScope || { mode: "document", context: null, updatedAt: "" };
    setAgentStatus(nextMode === "selection" ? "已限定" : "已取消", "ok");
    renderAgentContext();
    log("operation scope updated", operationScope);
  } catch (error) {
    setAgentStatus(nextMode === "selection" ? "限定失败" : "取消失败", "error");
    log("operation scope failed", { message: error.message });
  } finally {
    renderOperationScope();
  }
}

function renderBinding(binding, { keepCodexBinding = false, silent = false } = {}) {
  const provider = activeAgentProviderId();
  if (keepCodexBinding && provider !== "codex") {
    // Non-Codex provider view: keep the Codex binding store untouched and
    // render the provider's own document binding in the shared controls.
    const providerBinding = binding || null;
    bindingStatusNode.textContent = providerBinding?.threadTitle || providerBinding?.projectName || providerBinding?.projectPath || (providerBinding?.threadId ? "已绑定" : "未绑定");
    projectSelect.value = providerBinding?.projectId || providerBinding?.projectPath || "";
    threadSelect.value = providerBinding?.threadId || "";
    projectNameInput.value = providerBinding?.projectName || "";
    projectPathInput.value = providerBinding?.projectPath || providerBinding?.projectId || "";
    threadIdInput.value = providerBinding?.threadId || "";
    documentRoleInput.value = "";
    updateProjectPickerButton();
    updateThreadPickerButton();
    renderAgentContext();
    return;
  }
  const previousThreadId = currentBinding?.threadId || "";
  currentBinding = binding || null;
  if (previousThreadId && previousThreadId !== (currentBinding?.threadId || "")) clearAgentRecovery();
  bindingDraftState.projectExplicit = false;
  bindingDraftState.threadExplicit = false;
  if (!binding) {
    clearAgentRecovery();
    bindingStatusNode.textContent = "未绑定";
    projectSelect.value = "";
    threadSelect.value = "";
    updateProjectPickerButton();
    updateThreadPickerButton();
    renderAgentContext();
    return;
  }
  bindingStatusNode.textContent = binding.projectName || binding.projectPath || "已绑定";
  projectSelect.value = binding.projectId || "";
  threadSelect.value = binding.threadId || "";
  projectNameInput.value = binding.projectName || "";
  projectPathInput.value = binding.projectPath || "";
  threadIdInput.value = binding.threadId || "";
  documentRoleInput.value = binding.documentRole || "";
  updateProjectPickerButton();
  updateThreadPickerButton();
  renderAgentContext();
  updateAgentActionState();
}

function bindingWithThreadMetadata(binding, catalogThread = null, agentThread = null) {
  if (!binding) return null;
  const threadId = binding.threadId || catalogThread?.threadId || agentThread?.id || "";
  if (!threadId) return { ...binding };
  const threadTitle = String(agentThread?.name || agentThread?.title || catalogThread?.title || binding.threadTitle || "").trim();
  return {
    ...binding,
    threadId,
    threadTitle: threadTitle || binding.threadTitle || "",
    projectId: binding.projectId || catalogThread?.projectId || "",
    projectName: binding.projectName || catalogThread?.projectName || "",
    projectPath: binding.projectPath || catalogThread?.projectPath || "",
    threadCwd: binding.threadCwd || catalogThread?.projectPath || "",
  };
}

function catalogThreadForBinding(binding) {
  if (!binding?.threadId) return null;
  return threadOptions.find((thread) => thread.threadId === binding.threadId) || null;
}

function compactPath(path) {
  const text = String(path || "");
  if (!text) return "";
  const parts = text.split("/").filter(Boolean);
  if (parts.length <= 4) return text;
  return `.../${parts.slice(-3).join("/")}`;
}

function optionLabel(primary, secondary) {
  const first = String(primary || "").trim();
  const second = String(secondary || "").trim();
  return second ? `${first || "未命名"} - ${compactPath(second)}` : first || "未命名";
}

function pickerButtonHtml(title, meta) {
  const safeTitle = escapeHtml(title || "未命名");
  const safeMeta = escapeHtml(meta || "");
  return `<span class="picker-button-title">${safeTitle}</span>${safeMeta ? `<span class="picker-button-meta">${safeMeta}</span>` : ""}`;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function syncSessionLabel(session) {
  const binding = session.binding?.projectName ? ` · ${session.binding.projectName}` : "";
  return `${session.documentName || session.documentKey || session.sessionId}${binding}`;
}

function setSelectOptions(select, items, { placeholder, selectedValue, label, value }) {
  const previous = selectedValue ?? select.value;
  select.innerHTML = "";
  const empty = document.createElement("option");
  empty.value = "";
  empty.textContent = placeholder;
  select.append(empty);
  for (const item of items) {
    const option = document.createElement("option");
    option.value = value(item);
    option.textContent = label(item);
    select.append(option);
  }
  select.value = items.some((item) => value(item) === previous) ? previous : "";
}

function sourceAddressLabel(source) {
  const shape = source.rowCount || source.columnCount ? ` · ${source.rowCount || 0} 行 x ${source.columnCount || 0} 列` : "";
  return `${source.excelDocumentName || "Excel"} · ${source.sheetName || ""}!${localSourceAddress(source.sheetName, source.address)}${shape}`;
}

function localSourceAddress(sheetName, address) {
  const raw = String(address || "").trim();
  const bangIndex = raw.lastIndexOf("!");
  if (bangIndex < 0) return raw;
  const prefix = raw.slice(0, bangIndex).replace(/^'|'$/g, "");
  const expectedSheet = String(sheetName || "").replace(/^'|'$/g, "").trim();
  return !expectedSheet || prefix === expectedSheet || prefix.endsWith(`]${expectedSheet}`)
    ? raw.slice(bangIndex + 1)
    : raw;
}

function normalizeExcelDocumentKey(value) {
  return String(value || "").trim().replace(/^Excel::/i, "");
}

function excelSourceDocumentKey(source) {
  const key = normalizeExcelDocumentKey(source?.excelDocumentKey || source?.documentKey);
  if (key) return key;
  const name = String(source?.excelDocumentName || source?.documentName || "").trim();
  return name ? `name:${name}` : `source:${source?.sourceId || "unknown"}`;
}

function excelSourceDocumentName(source) {
  return String(source?.excelDocumentName || source?.documentName || "未命名源文件").trim() || "未命名源文件";
}

function excelSourceDocuments() {
  const grouped = new Map();
  for (const source of excelDataSources) {
    const key = excelSourceDocumentKey(source);
    if (!grouped.has(key)) grouped.set(key, { key, name: excelSourceDocumentName(source), count: 0 });
    grouped.get(key).count += 1;
  }
  return [...grouped.values()].sort((left, right) => left.name.localeCompare(right.name, "zh-CN") || left.key.localeCompare(right.key));
}

function wordSourceDocumentStorageKey() {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect?.value);
  return `officeConnectorWordSourceDocument:${normalizeExcelDocumentKey(wordSession?.documentKey || wordSession?.sessionId || "current")}`;
}

function selectedWordSourceDocumentKey() {
  const documents = excelSourceDocuments();
  const saved = String(localStorage.getItem(wordSourceDocumentStorageKey()) || "");
  if (saved && documents.some((documentInfo) => documentInfo.key === saved)) return saved;
  if (saved) localStorage.removeItem(wordSourceDocumentStorageKey());
  return "";
}

function excelSourcesForSelectedWordDocument() {
  const selected = selectedWordSourceDocumentKey();
  return selected ? excelDataSources.filter((source) => excelSourceDocumentKey(source) === selected) : [];
}

function renderWordSourceDocumentPicker() {
  if (!wordSourceDocumentSelect) return;
  const documents = excelSourceDocuments();
  const selected = selectedWordSourceDocumentKey();
  setSelectOptions(wordSourceDocumentSelect, documents, {
    placeholder: documents.length ? "请选择源文件" : "暂无已登记源文件",
    selectedValue: selected,
    value: (documentInfo) => documentInfo.key,
    label: (documentInfo) => `${documentInfo.name} · ${documentInfo.count} 个数据源`,
  });
  if (wordSourceDocumentHintNode) {
    wordSourceDocumentHintNode.textContent = !documents.length
      ? "请先在 Excel 中框选区域并加入同步数据源清单。"
      : !selected
        ? "请选择源文件，再选择要插入或绑定的数据源。"
        : `已选择 ${documents.find((documentInfo) => documentInfo.key === selected)?.name || "源文件"}，下方仅显示该文件的数据源。`;
  }
}

function setSyncProgress(text, current = 0, total = 1, { done = false } = {}) {
  if (!syncProgressNode || !syncProgressBarNode || !syncProgressTextNode) return;
  const safeTotal = Math.max(1, Number(total) || 1);
  const safeCurrent = Math.max(0, Math.min(safeTotal, Number(current) || 0));
  syncProgressNode.hidden = false;
  syncProgressTextNode.textContent = text;
  syncProgressBarNode.style.width = `${Math.round((safeCurrent / safeTotal) * 100)}%`;
  if (done) {
    window.setTimeout(() => {
      syncProgressNode.hidden = true;
    }, 2200);
  }
}

async function jumpToExcelSource(source) {
  const excelSession = syncSessions.find((session) => session.host === "Excel" && session.documentKey === source.excelDocumentKey)
    || selectedSyncSession("Excel", syncExcelSessionSelect?.value);
  if (!excelSession) {
    renderSyncResult("源 Excel 文档未在线，无法跳转。");
    setStatus("Excel 未在线");
    return;
  }
  try {
    await request("/api/tools/excel/select_range", {
      method: "POST",
      body: JSON.stringify({
        sessionId: excelSession.sessionId,
        sheetName: source.sheetName,
        address: localSourceAddress(source.sheetName, source.address),
      }),
    });
    setStatus(`已跳转到 ${source.sheetName}!${localSourceAddress(source.sheetName, source.address)}`);
  } catch (error) {
    renderSyncResult(`跳转 Excel 失败：${error.message}`);
  }
}

async function jumpToWordTable(tableIndex) {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect?.value);
  if (!wordSession) {
    renderSyncResult("当前 Word 文档未在线，无法跳转。");
    return;
  }
  try {
    await request("/api/tools/word/select_table", {
      method: "POST",
      body: JSON.stringify({ sessionId: wordSession.sessionId, tableIndex }),
    });
    setStatus(`已跳转到第 ${tableIndex + 1} 表`);
  } catch (error) {
    renderSyncResult(`跳转 Word 表格失败：${error.message}`);
  }
}

function sourceBindingStatusLabel(source) {
  const count = Number(source?.boundSyncs?.length || source?.bindingCount || 0);
  return count > 0 ? `已绑定 ${count} 处` : "未绑定";
}

function renderSourceCards(node, sources, emptyText) {
  if (!node) return;
  node.innerHTML = "";
  node.classList.toggle("empty", !sources.length);
  if (!sources.length) {
    node.textContent = emptyText;
    return;
  }
  for (const source of sources) {
    const card = document.createElement("article");
    card.className = "source-card";
    const title = document.createElement("strong");
    title.textContent = source.name || "未命名数据源";
    const meta = document.createElement("span");
    meta.textContent = sourceAddressLabel(source);
    const status = document.createElement("span");
    status.className = `source-status ${source.status || "pending"}`;
    status.textContent = sourceBindingStatusLabel(source);
    card.append(title, status, meta);
    const cardActions = document.createElement("div");
    cardActions.className = "source-card-actions";
    const jumpButton = document.createElement("button");
    jumpButton.type = "button";
    jumpButton.className = "source-action secondary";
    jumpButton.textContent = "跳转";
    jumpButton.addEventListener("click", () => jumpToExcelSource(source));
    cardActions.append(jumpButton);
    if (source.boundSyncs?.length) {
      for (const relationItem of source.boundSyncs) {
        const relation = document.createElement("div");
        relation.className = "source-relation";
        const relationText = document.createElement("small");
        relationText.textContent = `${relationItem.wordDocumentName || "Word"} · 第 ${(relationItem.wordTableIndex ?? 0) + 1} 表`;
        const unbindButton = document.createElement("button");
        unbindButton.type = "button";
        unbindButton.className = "source-action secondary";
        unbindButton.textContent = "解除绑定";
        unbindButton.addEventListener("click", () => unbindExcelDataSource(source.sourceId, relationItem.syncId));
        relation.append(relationText, unbindButton);
        card.append(relation);
      }
    } else {
      const deleteButton = document.createElement("button");
      deleteButton.type = "button";
      deleteButton.className = "source-action secondary";
      deleteButton.textContent = "删除表格";
      deleteButton.addEventListener("click", () => deleteExcelDataSource(source.sourceId));
      cardActions.append(deleteButton);
    }
    card.append(cardActions);
    node.append(card);
  }
}

async function unbindExcelDataSource(sourceId, syncId) {
  try {
    await request("/api/tools/office/unbind_excel_word_data_source", {
      method: "POST",
      body: JSON.stringify({ sourceId, syncId }),
    });
    await Promise.all([loadExcelDataSources(), loadSavedTableSyncs(), loadSyncWordTables()]);
    renderSyncResult("已解除 Word 绑定，Excel 同步数据源仍保留，可再次绑定其他表格。");
    setStatus("已解除表格绑定");
  } catch (error) {
    renderSyncResult(`解除绑定失败：${error.message}`);
    setStatus("解除绑定失败");
  }
}

async function deleteExcelDataSource(sourceId) {
  try {
    await request("/api/tools/office/delete_excel_word_data_source", {
      method: "POST",
      body: JSON.stringify({ sourceId }),
    });
    await loadExcelDataSources();
    renderSyncResult("已从 Excel 数据源清单删除。");
    setStatus("已删除数据源");
  } catch (error) {
    renderSyncResult(`删除数据源失败：${error.message}`);
    setStatus("删除数据源失败");
  }
}

function renderExcelDataSources(selectedId = syncDataSourceSelect?.value || "") {
  const pending = excelDataSources.filter((source) => source.status !== "bound");
  const bound = excelDataSources.filter((source) => source.status === "bound");
  if (pendingSourceCountNode) pendingSourceCountNode.textContent = String(pending.length);
  if (boundSourceCountNode) boundSourceCountNode.textContent = String(bound.length);
  renderSourceCards(pendingExcelSourcesNode, pending, "暂无未绑定同步数据源");
  renderSourceCards(boundExcelSourcesNode, bound, "暂无已绑定表格");
  renderWordSourceDocumentPicker();
  const selectableSources = host === "Word" ? excelSourcesForSelectedWordDocument() : excelDataSources;
  if (syncDataSourceSelect) {
    setSelectOptions(syncDataSourceSelect, selectableSources, {
      placeholder: host === "Word" && !selectedWordSourceDocumentKey()
        ? "请先选择源文件"
        : selectableSources.length ? "选择一个 Excel 数据源" : "所选文件暂无数据源",
      selectedValue: selectedId,
      value: (source) => source.sourceId,
      label: (source) => `${source.name || "未命名"} · ${source.sheetName}!${localSourceAddress(source.sheetName, source.address)} · ${sourceBindingStatusLabel(source)}`,
    });
  }
  renderWordPendingSources();
}

function renderWordPendingSources() {
  if (!wordPendingSourcesNode) return;
  const selectedDocument = selectedWordSourceDocumentKey();
  const available = excelSourcesForSelectedWordDocument();
  wordPendingSourcesNode.innerHTML = "";
  wordPendingSourcesNode.classList.toggle("empty", !available.length);
  if (!available.length) {
    wordPendingSourcesNode.textContent = selectedDocument
      ? "所选源文件暂无可用数据源，请返回 Excel 重新加入清单。"
      : "请先选择源文件，再选择要插入或绑定的数据源。";
    return;
  }
  for (const source of available) {
    const card = document.createElement("article");
    card.className = "source-card";
    const title = document.createElement("strong");
    title.textContent = source.name || "未命名数据源";
    const status = document.createElement("span");
    status.className = `source-status ${source.status || "pending"}`;
    status.textContent = sourceBindingStatusLabel(source);
    const meta = document.createElement("span");
    meta.textContent = sourceAddressLabel(source);
    const insertButton = document.createElement("button");
    insertButton.type = "button";
    insertButton.className = "source-action";
    insertButton.textContent = "插入表格并绑定";
    insertButton.addEventListener("click", () => insertExcelDataSourceIntoWord(source.sourceId));
    const actions = document.createElement("div");
    actions.className = "source-card-actions";
    const jumpButton = document.createElement("button");
    jumpButton.type = "button";
    jumpButton.className = "source-action secondary";
    jumpButton.textContent = "查看 Excel";
    jumpButton.addEventListener("click", () => jumpToExcelSource(source));
    actions.append(jumpButton, insertButton);
    card.append(title, status, meta, actions);
    wordPendingSourcesNode.append(card);
  }
}

async function insertExcelDataSourceIntoWord(sourceId) {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect.value);
  if (!wordSession) {
    renderSyncResult("当前 Word session 未在线，请重新打开 Connector 面板。");
    setStatus("Word 未在线");
    return;
  }
  try {
    setSyncProgress("正在读取 Excel 表格...", 1, 4);
    renderSyncResult("正在把 Excel 表格插入当前 Word 位置并建立绑定...");
    setStatus("正在插入并绑定");
    const json = await request("/api/tools/office/insert_excel_word_data_source", {
      method: "POST",
      body: JSON.stringify({
        sourceId,
        wordSessionId: wordSession.sessionId,
        titleMode: "ignore",
        headerRowOffset: 0,
        insertLocation: "Replace",
        formatPreset: "none",
        headerRowCount: 1,
        syncHeader: true,
      }),
    });
    setSyncProgress("正在刷新绑定关系...", 3, 4);
    await Promise.all([loadExcelDataSources(), loadSavedTableSyncs(), loadSyncWordTables()]);
    setSyncProgress("已插入并绑定", 4, 4, { done: true });
    renderSyncResult({
      status: "已插入并绑定（后续同步只更新数据）",
      insertedTableIndex: json.copy?.insertedTableIndex,
      binding: json.binding?.mapping,
    });
    setStatus("已插入并绑定，Word 表格样式由文档保留");
  } catch (error) {
    setSyncProgress("插入并绑定失败", 4, 4, { done: true });
    renderSyncResult(`插入并绑定失败：${error.message}${error.details ? `\n${JSON.stringify(error.details, null, 2)}` : ""}`);
    setStatus("插入并绑定失败");
  }
}

async function loadExcelDataSources(selectedId = syncDataSourceSelect?.value || "") {
  const excelSession = selectedSyncSession("Excel", syncExcelSessionSelect?.value);
  const json = await request("/api/tools/office/list_excel_word_data_sources", {
    method: "POST",
    body: JSON.stringify(host === "Excel" && excelSession ? { excelDocumentKey: excelSession.documentKey } : {}),
  });
  excelDataSources = json.sources || [];
  renderExcelDataSources(selectedId);
  if (host === "Excel") applyExcelSourceFromSession();
  if (syncDataSourceHintNode) {
    syncDataSourceHintNode.textContent = host === "Word" && !selectedWordSourceDocumentKey()
      ? "请先选择源文件，再选择要绑定的数据源。"
      : excelDataSources.length
        ? "选择同步数据源后，可绑定当前 Word 表格；同一数据源可绑定多个目标。"
      : "请先在 Excel 中登记一个表格区域。";
  }
}

function configureSyncHostPanel() {
  const isExcel = host === "Excel";
  if (excelSourceManager) excelSourceManager.hidden = !isExcel;
  if (wordSyncManager) wordSyncManager.hidden = isExcel;
  if (syncTitleNode) syncTitleNode.textContent = isExcel ? "Excel 数据源" : "Word 表格同步";
  if (syncSubtitleNode) syncSubtitleNode.textContent = isExcel
    ? "登记可复用的表格区域，Word 端再完成绑定。"
    : "选择 Excel 数据源，绑定当前 Word 表格并执行同步。";
}

function selectedSyncSession(hostName, value) {
  return syncSessions.find((session) => session.host === hostName && session.sessionId === value) || null;
}

function defaultExcelSourceName(context) {
  const usedNumbers = excelDataSources
    .map((source) => String(source.name || "").match(/^表\s*(\d+)-/))
    .filter(Boolean)
    .map((match) => Number(match[1]))
    .filter((value) => Number.isInteger(value) && value > 0);
  const nextNumber = usedNumbers.length ? Math.max(...usedNumbers) + 1 : 1;
  const sheetName = context?.sheetName || "Sheet";
  const fullAddress = String(context?.address || "").trim();
  const prefix = `${sheetName}!`;
  const address = fullAddress.startsWith(prefix) ? fullAddress.slice(prefix.length) : fullAddress;
  return `表 ${nextNumber}-${sheetName}：${address || "当前选区"}`;
}

function shouldAutoUpdateExcelSourceName() {
  if (!excelSourceNameInput) return false;
  const current = excelSourceNameInput.value.trim();
  return !excelSourceNameEditedByUser || !current || current === lastAutoExcelSourceName;
}

function setAutoExcelSourceName(context, { force = false } = {}) {
  if (!excelSourceNameInput || !context?.sheetName || !context?.address) return "";
  const nextName = defaultExcelSourceName(context);
  if (force || shouldAutoUpdateExcelSourceName()) {
    excelSourceNameInput.value = nextName;
    excelSourceNameEditedByUser = false;
  }
  lastAutoExcelSourceName = nextName;
  return nextName;
}

function currentExcelSourceNameForSave() {
  const session = selectedSyncSession("Excel", syncExcelSessionSelect.value);
  const context = session?.sessionId === sessionId && host === "Excel" ? activeContext : session?.activeContext;
  if (!excelSourceNameEditedByUser && context?.sheetName && context?.address) {
    return setAutoExcelSourceName(context, { force: true });
  }
  return excelSourceNameInput.value.trim();
}

function applyExcelSourceFromSession() {
  const session = selectedSyncSession("Excel", syncExcelSessionSelect.value);
  const context = session?.sessionId === sessionId && host === "Excel" ? activeContext : session?.activeContext;
  if (!context || context.host !== "Excel") {
    syncExcelHintNode.textContent = "请在目标 Excel 中选择完整区域后点击刷新。";
    if (excelCurrentSelectionNode) excelCurrentSelectionNode.textContent = "尚未读取 Excel 选区";
    return;
  }
  syncSheetNameInput.value = context.sheetName || "";
  syncAddressInput.value = context.address || "";
  syncExcelHintNode.textContent = `${session.documentName || "Excel"} · ${context.address || "未读取到地址"} · ${context.rowCount || 0} 行 x ${context.columnCount || 0} 列`;
  if (excelCurrentSelectionNode) {
    excelCurrentSelectionNode.textContent = `${session.documentName || "Excel"} · ${context.address || "未读取到地址"} · ${context.rowCount || 0} 行 x ${context.columnCount || 0} 列`;
  }
  if (host === "Excel") {
    setAutoExcelSourceName(context);
  }
  if (host === "Word" && !syncNameInput.value.trim() && context.sheetName && context.address) {
    syncNameInput.value = `${context.sheetName}-${context.address.replace(/[^A-Za-z0-9]/g, "")}`;
  }
}

function applySelectedDataSource(sourceId = syncDataSourceSelect?.value || "") {
  const source = excelDataSources.find((item) => item.sourceId === sourceId);
  if (!source) {
    syncSheetNameInput.value = "";
    syncAddressInput.value = "";
    if (syncDataSourceHintNode) syncDataSourceHintNode.textContent = "请选择一个 Excel 数据源。";
    updateSyncActionState();
    return;
  }
  const session = syncSessions.find((item) => item.host === "Excel" && item.documentKey === source.excelDocumentKey);
  syncExcelSessionSelect.value = session?.sessionId || "";
  syncSheetNameInput.value = source.sheetName || "";
  syncAddressInput.value = source.address || "";
  if (!syncNameInput.value.trim()) syncNameInput.value = source.name || "";
  if (syncDataSourceHintNode) {
    syncDataSourceHintNode.textContent = `${sourceAddressLabel(source)}${session ? "" : " · Excel 当前未在线"}`;
  }
  updateSyncActionState();
}

function parseColumnMapping(value) {
  const raw = String(value || "").trim();
  if (!raw) return [];
  const columns = raw.split(/[，,\s]+/).filter(Boolean).map((item) => Number(item));
  if (columns.some((item) => !Number.isInteger(item) || item <= 0)) {
    throw new Error("列映射应使用正整数，例如 1,6,7,8。");
  }
  return columns;
}

function renderSyncResult(value) {
  syncResultNode.textContent = typeof value === "string" ? value : JSON.stringify(value, null, 2);
}

function renderSavedTableSyncs(selectedId = savedTableSyncsSelect.value) {
  setSelectOptions(savedTableSyncsSelect, savedTableSyncs, {
    placeholder: savedTableSyncs.length ? "选择已保存映射" : "尚未保存映射",
    selectedValue: selectedId,
    value: (sync) => sync.syncId,
    label: (sync) => {
      const source = `${sync.excelDocumentName || "Excel"}:${sync.sheetName || ""}!${sync.address || ""}`;
      const target = `${sync.wordDocumentName || "Word"} · ${sync.targetAnchorTag || `表格 ${Number(sync.wordTableIndex ?? 0) + 1}`}`;
      return `${sync.name || "未命名映射"} · ${source} -> ${target}`;
    },
  });
  updateSyncActionState();
}

function currentWordDocumentSyncs() {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect.value);
  if (!wordSession) return [];
  return savedTableSyncs.filter((sync) => sync.wordDocumentKey === wordSession.documentKey);
}

function hiddenWordTableStorageKey() {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect.value);
  return `officeConnectorHiddenWordTables:${wordSession?.documentKey || "current"}`;
}

function getHiddenWordTables() {
  try {
    const parsed = JSON.parse(localStorage.getItem(hiddenWordTableStorageKey()) || "[]");
    return new Set(Array.isArray(parsed) ? parsed.map((value) => Number(value)) : []);
  } catch {
    return new Set();
  }
}

function saveHiddenWordTables(hidden) {
  localStorage.setItem(hiddenWordTableStorageKey(), JSON.stringify([...hidden].filter((value) => Number.isInteger(value))));
}

function hideWordTable(tableIndex) {
  const hidden = getHiddenWordTables();
  hidden.add(tableIndex);
  saveHiddenWordTables(hidden);
  renderWordTableList();
  renderSyncResult(`已隐藏第 ${tableIndex + 1} 表。可在“已隐藏表格”中恢复。`);
}

function restoreWordTable(tableIndex) {
  const hidden = getHiddenWordTables();
  hidden.delete(tableIndex);
  saveHiddenWordTables(hidden);
  renderWordTableList();
  renderSyncResult(`已恢复第 ${tableIndex + 1} 表。`);
}

function createWordTableSettings(mapping, tableIndex) {
  const config = mapping.config || {};
  const sort = config.sort || {};
  const details = document.createElement("details");
  details.className = "word-table-settings";
  const summary = document.createElement("summary");
  summary.textContent = `第 ${tableIndex + 1} 表同步设置`;
  const grid = document.createElement("div");
  grid.className = "word-table-settings-grid";
  const note = document.createElement("div");
  note.className = "word-table-settings-note";
  note.textContent = "仅对本表生效；默认按第 1 列内容智能匹配行，保留 Word 中手工新增的非 Excel 行。";

  const headerLabel = document.createElement("label");
  headerLabel.textContent = "表头行数";
  const headerInput = document.createElement("input");
  headerInput.type = "number";
  headerInput.min = "0";
  headerInput.value = String(config.headerRowCount ?? 1);

  const syncHeaderLabel = document.createElement("label");
  syncHeaderLabel.className = "check";
  const syncHeaderInput = document.createElement("input");
  syncHeaderInput.type = "checkbox";
  syncHeaderInput.checked = Boolean(config.syncHeader);
  syncHeaderLabel.append(syncHeaderInput, document.createTextNode("同步 Excel 表头文字"));

  const mappingLabel = document.createElement("label");
  mappingLabel.textContent = "Word 列对应 Excel 列";
  const mappingInput = document.createElement("input");
  mappingInput.placeholder = "例如：1,2,3";
  mappingInput.value = Array.isArray(config.columnMapping) ? config.columnMapping.join(",") : "";

  const sortLabel = document.createElement("label");
  sortLabel.textContent = "排序列";
  const sortInput = document.createElement("input");
  sortInput.type = "number";
  sortInput.min = "1";
  sortInput.placeholder = "留空不排序";
  sortInput.value = sort.enabled && sort.column ? String(sort.column) : "";

  const directionLabel = document.createElement("label");
  directionLabel.textContent = "排序方向";
  const directionSelect = document.createElement("select");
  for (const [value, label] of [["desc", "降序"], ["asc", "升序"]]) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = label;
    directionSelect.append(option);
  }
  directionSelect.value = sort.direction === "asc" ? "asc" : "desc";

  const otherLabel = document.createElement("label");
  otherLabel.className = "check";
  const otherInput = document.createElement("input");
  otherInput.type = "checkbox";
  otherInput.checked = Boolean(sort.otherItemsBottom);
  otherLabel.append(otherInput, document.createTextNode("“其他”项目置底"));

  const saveButton = document.createElement("button");
  saveButton.type = "button";
  saveButton.className = "secondary word-table-action";
  saveButton.textContent = "保存本表设置";

  const read = () => ({
    allowStructuralChanges: true,
    headerRowCount: Math.max(0, Number(headerInput.value || 0)),
    syncHeader: syncHeaderInput.checked,
    columnMapping: parseColumnMapping(mappingInput.value),
    sortColumn: sortInput.value ? Number(sortInput.value) : undefined,
    sortDirection: directionSelect.value,
    otherItemsBottom: otherInput.checked,
  });

  saveButton.addEventListener("click", async () => {
    try {
      saveButton.disabled = true;
      const saved = await saveWordTableSettings(mapping, read());
      await loadSavedTableSyncs();
      renderSyncResult({ status: `第 ${tableIndex + 1} 表设置已保存`, config: saved.mapping?.config });
      setStatus(`第 ${tableIndex + 1} 表同步设置已保存`);
    } catch (error) {
      renderSyncResult(`保存第 ${tableIndex + 1} 表设置失败：${error.message}`);
      setStatus("保存本表设置失败");
    } finally {
      saveButton.disabled = false;
    }
  });

  grid.append(
    note,
    headerLabel,
    headerInput,
    syncHeaderLabel,
    mappingLabel,
    mappingInput,
    sortLabel,
    sortInput,
    directionLabel,
    directionSelect,
    otherLabel,
    saveButton,
  );
  details.append(summary, grid);
  return { element: details, read };
}

async function saveWordTableSettings(mapping, settings) {
  const excelSession = syncSessions.find((session) => session.host === "Excel" && session.documentKey === mapping.excelDocumentKey);
  const wordSession = syncSessions.find((session) => session.host === "Word" && session.documentKey === mapping.wordDocumentKey);
  if (!excelSession || !wordSession) throw new Error("请保持绑定的 Excel 和 Word 文档在线。");
  return request("/api/tools/office/create_excel_word_table_sync", {
    method: "POST",
    body: JSON.stringify({
      syncId: mapping.syncId,
      sourceId: mapping.sourceId,
      name: mapping.name,
      excelSessionId: excelSession.sessionId,
      wordSessionId: wordSession.sessionId,
      sheetName: mapping.sheetName,
      address: localSourceAddress(mapping.sheetName, mapping.address),
      wordTableIndex: mapping.wordTableIndex,
      ...settings,
    }),
  });
}

function createWordTableActions() {
  const actions = document.createElement("div");
  actions.className = "word-table-actions";
  return actions;
}

function createWordTableButton(label, className, handler) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = className;
  button.textContent = label;
  button.addEventListener("click", handler);
  return button;
}

function wordTableShape(table) {
  const rowCount = Number(table?.rowCount || 0) || (Array.isArray(table?.preview) ? table.preview.length : 0);
  const columnCount = Number(table?.columnCount || 0) || Math.max(0, ...(table?.preview || []).map((row) => (Array.isArray(row) ? row.length : 0)));
  return { rowCount, columnCount };
}

function sourceNameForMapping(mapping) {
  const source = excelDataSources.find((item) => item.sourceId === mapping.sourceId);
  return source?.name || mapping.name || "Excel 数据源";
}

function sourceLabelForMapping(mapping) {
  return `${mapping.excelDocumentName || "Excel"} · ${mapping.sheetName || ""}!${localSourceAddress(mapping.sheetName, mapping.address)}`;
}

function renderWordTableList() {
  if (!wordTableListNode) return;
  const mappings = currentWordDocumentSyncs();
  const selectableSources = excelSourcesForSelectedWordDocument();
  const selectedSourceDocument = selectedWordSourceDocumentKey();
  const hidden = getHiddenWordTables();
  const tableByIndex = new Map(syncWordTables.map((table) => [Number(table.tableIndex ?? table.index), table]));
  const latestByTable = new Map();
  for (const mapping of mappings) {
    const tableIndex = Number(mapping.wordTableIndex ?? -1);
    if (tableIndex < 0) continue;
    const previous = latestByTable.get(tableIndex);
    if (!previous || String(mapping.updatedAt || "").localeCompare(String(previous.updatedAt || "")) > 0) {
      latestByTable.set(tableIndex, mapping);
    }
  }

  wordTableListNode.innerHTML = "";
  const visibleTables = syncWordTables.filter((table) => !hidden.has(Number(table.tableIndex ?? table.index)));
  const visibleBoundMappings = [...latestByTable.entries()]
    .filter(([tableIndex]) => !hidden.has(tableIndex))
    .sort(([left], [right]) => left - right);
  const unboundTables = visibleTables.filter((table) => !latestByTable.has(Number(table.tableIndex ?? table.index)));
  const hasContent = visibleBoundMappings.length || unboundTables.length;

  wordTableListNode.classList.toggle("empty", !hasContent);
  if (!hasContent) {
    wordTableListNode.textContent = syncWordTables.length ? "当前没有可见的 Word 表格。" : "当前 Word 文档未读取到表格。";
  } else {
    const relationSection = document.createElement("section");
    relationSection.className = "word-relation-section";
    const relationHead = document.createElement("div");
    relationHead.className = "word-relation-head";
    relationHead.innerHTML = `<strong>已绑定关系</strong><span>${visibleBoundMappings.length}</span>`;
    relationSection.append(relationHead);

    if (!visibleBoundMappings.length) {
      const empty = document.createElement("div");
      empty.className = "word-sublist-empty";
      empty.textContent = "暂无已绑定关系。可从上方 Excel 表格点击“插入表格并绑定”，或在下方 Word 表格中选择数据源后确认绑定。";
      relationSection.append(empty);
    } else {
      for (const [tableIndex, mapping] of visibleBoundMappings) {
        const table = tableByIndex.get(tableIndex);
        const { rowCount, columnCount } = wordTableShape(table);
        const card = document.createElement("article");
        card.className = "word-table-card bound-relation";
        const heading = document.createElement("strong");
        heading.textContent = `${sourceNameForMapping(mapping)} → Word 第 ${tableIndex + 1} 表`;
        const status = document.createElement("span");
        status.className = "source-status bound";
        status.textContent = "已绑定";
        const meta = document.createElement("small");
        const shape = rowCount || columnCount ? ` · Word ${rowCount} 行 x ${columnCount} 列` : "";
        meta.textContent = `${sourceLabelForMapping(mapping)}${shape}`;
        const tableSettings = createWordTableSettings(mapping, tableIndex);
        const actions = createWordTableActions();
        actions.append(
          createWordTableButton("查看 Word", "word-table-action secondary", () => jumpToWordTable(tableIndex)),
          createWordTableButton("查看 Excel", "word-table-action secondary", () => jumpToExcelSource(mapping)),
          createWordTableButton("单表同步", "word-table-action", () => syncSingleWordTable(mapping.syncId, tableSettings.read())),
          createWordTableButton("解除绑定", "word-table-action secondary", () => unbindExcelDataSource(mapping.sourceId, mapping.syncId)),
          createWordTableButton("隐藏", "word-table-action secondary", () => hideWordTable(tableIndex)),
        );
        card.append(heading, status, meta, tableSettings.element, actions);
        relationSection.append(card);
      }
    }
    wordTableListNode.append(relationSection);

    const unboundSection = document.createElement("section");
    unboundSection.className = "word-relation-section";
    const unboundHead = document.createElement("div");
    unboundHead.className = "word-relation-head";
    unboundHead.innerHTML = `<strong>未绑定 Word 表格</strong><span>${unboundTables.length}</span>`;
    unboundSection.append(unboundHead);

    if (!unboundTables.length) {
      const empty = document.createElement("div");
      empty.className = "word-sublist-empty";
      empty.textContent = "没有未绑定的可见 Word 表格。";
      unboundSection.append(empty);
    } else {
      for (const table of unboundTables) {
        const tableIndex = Number(table.tableIndex ?? table.index);
        const { rowCount, columnCount } = wordTableShape(table);
        const card = document.createElement("article");
        card.className = "word-table-card unbound-relation";
        const heading = document.createElement("strong");
        heading.textContent = `Word 第 ${tableIndex + 1} 表 · ${rowCount} 行 x ${columnCount} 列`;
        const status = document.createElement("span");
        status.className = "source-status pending";
        status.textContent = "未绑定";
        const meta = document.createElement("small");
        meta.textContent = selectedSourceDocument
          ? "已有 Word 表格可从所选源文件中选择数据源建立同步关系。"
          : "请先在上方选择源文件，再为已有 Word 表格选择数据源。";
        const sourceSelect = document.createElement("select");
        sourceSelect.className = "word-table-source-select";
        setSelectOptions(sourceSelect, selectableSources, {
          placeholder: !selectedSourceDocument
            ? "请先选择源文件"
            : selectableSources.length ? "选择 Excel 数据源" : "所选文件暂无数据源",
          value: (source) => source.sourceId,
          label: (source) => `${source.name || "未命名"} · ${source.sheetName}!${localSourceAddress(source.sheetName, source.address)} · ${sourceBindingStatusLabel(source)}`,
        });
        const actions = createWordTableActions();
        actions.append(
          createWordTableButton("查看 Word", "word-table-action secondary", () => jumpToWordTable(tableIndex)),
          createWordTableButton("确认绑定", "word-table-action", () => bindWordTableInline(tableIndex, sourceSelect.value)),
          createWordTableButton("隐藏", "word-table-action secondary", () => hideWordTable(tableIndex)),
        );
        card.append(heading, status, meta, sourceSelect, actions);
        unboundSection.append(card);
      }
    }
    wordTableListNode.append(unboundSection);
  }

  if (wordHiddenTablesNode) {
    wordHiddenTablesNode.innerHTML = "";
    const hiddenTables = syncWordTables.filter((table) => hidden.has(Number(table.tableIndex ?? table.index)));
    if (hiddenTables.length) {
      const title = document.createElement("div");
      title.className = "hidden-table-title";
      title.textContent = `已隐藏 ${hiddenTables.length} 张表格`;
      wordHiddenTablesNode.append(title);
      for (const table of hiddenTables) {
        const tableIndex = Number(table.tableIndex ?? table.index);
        const button = document.createElement("button");
        button.type = "button";
        button.className = "secondary hidden-table-button";
        button.textContent = `恢复第 ${tableIndex + 1} 表`;
        button.addEventListener("click", () => restoreWordTable(tableIndex));
        wordHiddenTablesNode.append(button);
      }
    }
  }
  if (syncAllTablesButton) syncAllTablesButton.disabled = !visibleBoundMappings.length;
}

async function bindWordTableInline(tableIndex, sourceId) {
  if (!sourceId) {
    renderSyncResult("请先选择 Excel 数据源，再点击“确认绑定”。");
    setStatus("尚未选择 Excel 数据源");
    return;
  }
  syncWordTableSelect.value = String(tableIndex);
  syncDataSourceSelect.value = sourceId;
  syncNameInput.value = excelDataSources.find((source) => source.sourceId === sourceId)?.name || "";
  savedTableSyncsSelect.value = "";
  lastSyncPreviewId = "";
  try {
    const saved = await saveTableSync();
    if (!saved) return;
    await Promise.all([loadSavedTableSyncs(), loadExcelDataSources(sourceId), loadSyncWordTables()]);
    renderSyncResult(`第 ${tableIndex + 1} 表已绑定，可直接点击“单表同步”。`);
    setStatus(`第 ${tableIndex + 1} 表已绑定`);
  } catch (error) {
    renderSyncResult(`绑定失败：${error.message}`);
    setStatus("绑定失败");
  }
}

async function syncSingleWordTable(syncId, tableSettings = null) {
  let mapping = savedTableSyncs.find((item) => item.syncId === syncId);
  if (!mapping) return;
  try {
    if (tableSettings) {
      setSyncProgress("正在保存本表设置...", 0, 3);
      const saved = await saveWordTableSettings(mapping, tableSettings);
      mapping = saved.mapping || mapping;
    }
    savedTableSyncsSelect.value = syncId;
    applySavedTableSync(syncId);
    renderSyncResult("正在校验并同步当前 Word 表格...");
    setSyncProgress("正在校验表格结构...", 1, 3);
    setStatus("正在同步当前 Word 表格");
    let allowStructuralChanges = Boolean(mapping.allowStructuralChanges);
    const preview = await request("/api/tools/office/sync_excel_word_table", {
      method: "POST",
      body: JSON.stringify({ syncId, allowStructuralChanges }),
    });
    if (!preview.preview?.columnsMatch) throw new Error("Excel 数据源与 Word 表格列数不一致。");
    if (preview.preview?.structuralChangeRequired && preview.preview?.columnsMatch) {
      allowStructuralChanges = true;
    }
    const result = await request("/api/tools/office/sync_excel_word_table", {
      method: "POST",
      body: JSON.stringify({ syncId, previewOnly: false, allowStructuralChanges }),
    });
    setSyncProgress("单表同步完成", 3, 3, { done: true });
    await Promise.all([loadSavedTableSyncs(), loadSyncWordTables()]);
    renderSyncResult({ status: "单表同步完成", summary: result.mapping?.lastSyncSummary });
    setStatus("当前 Word 表格已同步");
  } catch (error) {
    setSyncProgress("单表同步失败", 3, 3, { done: true });
    renderSyncResult(`单表同步失败：${error.message}${error.details ? `\n${JSON.stringify(error.details, null, 2)}` : ""}`);
    setStatus("单表同步失败");
  } finally {
    renderWordTableList();
  }
}

async function syncAllWordTables() {
  const mappings = currentWordDocumentSyncs();
  const hidden = getHiddenWordTables();
  const latestByTable = new Map();
  for (const mapping of mappings) {
    const tableIndex = Number(mapping.wordTableIndex ?? -1);
    if (tableIndex < 0) continue;
    if (hidden.has(tableIndex)) continue;
    const previous = latestByTable.get(tableIndex);
    if (!previous || String(mapping.updatedAt || "").localeCompare(String(previous.updatedAt || "")) > 0) {
      latestByTable.set(tableIndex, mapping);
    }
  }
  const results = [];
  let processed = 0;
  syncAllTablesButton.disabled = true;
  renderSyncResult(`正在同步 ${latestByTable.size} 张已绑定表格...`);
  setSyncProgress(`准备同步 0/${latestByTable.size}`, 0, latestByTable.size);
  for (const mapping of latestByTable.values()) {
    try {
      let allowStructuralChanges = Boolean(mapping.allowStructuralChanges);
      const preview = await request("/api/tools/office/sync_excel_word_table", {
        method: "POST",
        body: JSON.stringify({ syncId: mapping.syncId, allowStructuralChanges }),
      });
      if (!preview.preview?.columnsMatch) {
        results.push({ table: Number(mapping.wordTableIndex) + 1, status: "跳过", reason: "列数不一致" });
        continue;
      }
      if (preview.preview?.structuralChangeRequired && preview.preview?.columnsMatch) {
        allowStructuralChanges = true;
      }
      await request("/api/tools/office/sync_excel_word_table", {
        method: "POST",
        body: JSON.stringify({ syncId: mapping.syncId, previewOnly: false, allowStructuralChanges }),
      });
      results.push({ table: Number(mapping.wordTableIndex) + 1, status: "已同步" });
    } catch (error) {
      results.push({ table: Number(mapping.wordTableIndex) + 1, status: "失败", reason: error.message });
    }
    processed += 1;
    setSyncProgress(`正在同步 ${processed}/${latestByTable.size}`, processed, latestByTable.size);
  }
  await Promise.all([loadSavedTableSyncs(), loadSyncWordTables()]);
  renderSyncResult({ status: "全部同步处理完成", results });
  setStatus("全部表格同步处理完成");
  setSyncProgress(`全部同步完成 ${processed}/${latestByTable.size}`, processed, latestByTable.size, { done: true });
  renderWordTableList();
}

function applySavedTableSync(syncId = savedTableSyncsSelect.value) {
  const sync = savedTableSyncs.find((item) => item.syncId === syncId);
  if (!sync) return;
  if (syncDataSourceSelect && sync.sourceId) {
    syncDataSourceSelect.value = sync.sourceId;
    applySelectedDataSource(sync.sourceId);
  }
  syncExcelSessionSelect.value = syncSessions.find((session) => session.host === "Excel" && session.documentKey === sync.excelDocumentKey)?.sessionId || "";
  syncWordSessionSelect.value = syncSessions.find((session) => session.host === "Word" && session.documentKey === sync.wordDocumentKey)?.sessionId || "";
  syncSheetNameInput.value = sync.sheetName || "";
  syncAddressInput.value = sync.address || "";
  syncNameInput.value = sync.name || "";
  syncAllowRowsCheckbox.checked = Boolean(sync.allowStructuralChanges);
  syncHeaderRowsInput.value = String(sync.config?.headerRowCount ?? 1);
  syncHeaderCheckbox.checked = Boolean(sync.config?.syncHeader);
  syncColumnMappingInput.value = Array.isArray(sync.config?.columnMapping) ? sync.config.columnMapping.join(",") : "";
  syncSortColumnInput.value = sync.config?.sort?.column || "";
  syncSortDirectionSelect.value = sync.config?.sort?.direction || "desc";
  syncOtherItemsBottomCheckbox.checked = Boolean(sync.config?.sort?.otherItemsBottom);
  applyExcelSourceFromSession();
  loadSyncWordTables().catch((error) => renderSyncResult(`读取 Word 表格失败：${error.message}`));
  updateSyncActionState();
}

function updateSyncActionState() {
  const hasSource = host === "Word"
    ? Boolean(syncDataSourceSelect?.value && syncExcelSessionSelect.value && syncSheetNameInput.value.trim() && syncAddressInput.value.trim())
    : Boolean(syncExcelSessionSelect.value && syncSheetNameInput.value.trim() && syncAddressInput.value.trim());
  const hasTarget = Boolean(syncWordSessionSelect.value && syncWordTableSelect.value !== "");
  saveTableSyncButton.disabled = !(hasSource && hasTarget);
  previewTableSyncButton.disabled = !savedTableSyncsSelect.value;
  runTableSyncButton.disabled = !savedTableSyncsSelect.value || lastSyncPreviewId !== savedTableSyncsSelect.value;
  if (saveExcelDataSourceButton) {
    saveExcelDataSourceButton.disabled = !(host === "Excel" && syncExcelSessionSelect.value && syncSheetNameInput.value.trim() && syncAddressInput.value.trim() && excelSourceNameInput.value.trim());
  }
}

async function loadSyncWordTables() {
  const wordSession = selectedSyncSession("Word", syncWordSessionSelect.value);
  if (!wordSession) {
    syncWordTables = [];
    setSelectOptions(syncWordTableSelect, [], { placeholder: "先选择在线 Word 文档", value: () => "", label: () => "" });
    syncWordHintNode.textContent = "请打开目标 Word 文档，并在 Connector 中保持在线。";
    updateSyncActionState();
    return;
  }
  syncWordHintNode.textContent = "正在读取 Word 表格...";
  const json = await request("/api/tools/word/read_tables", {
    method: "POST",
    body: JSON.stringify({ sessionId: wordSession.sessionId, maxTables: 200, maxRows: 1, maxColumns: 3 }),
  });
  // Tool responses are wrapped in `result`; keep the direct form for older bridge builds.
  syncWordTables = json.result?.tables || json.tables || [];
  setSelectOptions(syncWordTableSelect, syncWordTables, {
    placeholder: syncWordTables.length ? "选择目标 Word 表格" : "该文档未找到表格",
    value: (table) => String(table.tableIndex ?? table.index),
    label: (table) => {
      const preview = Array.isArray(table.preview?.[0]) ? table.preview[0].filter(Boolean).join(" | ") : "";
      const rowCount = Number(table.rowCount || 0) || (Array.isArray(table.preview) ? table.preview.length : 0);
      const columnCount = Number(table.columnCount || 0) || Math.max(0, ...(table.preview || []).map((row) => (Array.isArray(row) ? row.length : 0)));
      return `第 ${Number(table.tableIndex ?? table.index) + 1} 表 · ${rowCount} 行 x ${columnCount} 列${preview ? ` · ${preview}` : ""}`;
    },
  });
  syncWordHintNode.textContent = `已读取 ${syncWordTables.length} 张表。目标表按当前 Word 文档顺序显示。`;
  renderWordTableList();
  updateSyncActionState();
}

async function loadSavedTableSyncs() {
  const json = await request("/api/tools/office/list_excel_word_table_syncs", {
    method: "POST",
    body: JSON.stringify({}),
  });
  savedTableSyncs = json.syncs || [];
  renderSavedTableSyncs();
  renderWordTableList();
}

async function loadTableSyncPanel() {
  configureSyncHostPanel();
  const json = await request("/api/sessions");
  syncSessions = (json.sessions || []).filter((session) => session.status === "online");
  const excelSessions = syncSessions.filter((session) => session.host === "Excel");
  const wordSessions = syncSessions.filter((session) => session.host === "Word");
  setSelectOptions(syncExcelSessionSelect, excelSessions, {
    placeholder: excelSessions.length ? "选择 Excel 数据源" : "未找到在线 Excel 文档",
    selectedValue: syncExcelSessionSelect.value || (host === "Excel" ? sessionId : ""),
    value: (session) => session.sessionId,
    label: syncSessionLabel,
  });
  setSelectOptions(syncWordSessionSelect, wordSessions, {
    placeholder: wordSessions.length ? "选择 Word 目标文档" : "未找到在线 Word 文档",
    selectedValue: syncWordSessionSelect.value || (host === "Word" ? sessionId : ""),
    value: (session) => session.sessionId,
    label: syncSessionLabel,
  });
  applyExcelSourceFromSession();
  if (host === "Excel") {
    await loadExcelDataSources();
  } else {
    await Promise.all([loadExcelDataSources(), loadSyncWordTables(), loadSavedTableSyncs()]);
    applySelectedDataSource();
  }
  updateSyncActionState();
}

function buildTableSyncPayload() {
  const tableIndex = Number(syncWordTableSelect.value);
  if (!Number.isInteger(tableIndex) || tableIndex < 0) throw new Error("请选择目标 Word 表格。");
  if (!syncDataSourceSelect?.value) throw new Error("请选择 Excel 数据源。");
  return {
    syncId: savedTableSyncsSelect.value || undefined,
    sourceId: syncDataSourceSelect.value,
    name: syncNameInput.value.trim(),
    excelSessionId: syncExcelSessionSelect.value,
    wordSessionId: syncWordSessionSelect.value,
    sheetName: syncSheetNameInput.value.trim(),
    address: syncAddressInput.value.trim(),
    wordTableIndex: tableIndex,
    allowStructuralChanges: syncAllowRowsCheckbox.checked,
    headerRowCount: Number(syncHeaderRowsInput.value || 1),
    syncHeader: syncHeaderCheckbox.checked,
    columnMapping: parseColumnMapping(syncColumnMappingInput.value),
    sortColumn: syncSortColumnInput.value ? Number(syncSortColumnInput.value) : undefined,
    sortDirection: syncSortDirectionSelect.value,
    otherItemsBottom: syncOtherItemsBottomCheckbox.checked,
  };
}

async function saveExcelDataSource() {
  try {
    saveExcelDataSourceButton.disabled = true;
    const json = await request("/api/tools/office/create_excel_word_data_source", {
      method: "POST",
      body: JSON.stringify({
        name: currentExcelSourceNameForSave(),
        excelSessionId: syncExcelSessionSelect.value,
        sheetName: syncSheetNameInput.value.trim(),
        address: syncAddressInput.value.trim(),
      }),
    });
    await loadExcelDataSources(json.source?.sourceId || "");
    renderSyncResult({
      status: json.created ? "已加入同步数据源清单" : "同步数据源已更新",
      source: json.source,
    });
    setStatus("Excel 数据源已登记");
    excelSourceNameInput.value = "";
    excelSourceNameEditedByUser = false;
    lastAutoExcelSourceName = "";
    applyExcelSourceFromSession();
  } catch (error) {
    renderSyncResult(`登记数据源失败：${error.message}`);
    setStatus("Excel 数据源登记失败");
  } finally {
    updateSyncActionState();
  }
}

async function saveTableSync() {
  try {
    saveTableSyncButton.disabled = true;
    const json = await request("/api/tools/office/create_excel_word_table_sync", {
      method: "POST",
      body: JSON.stringify(buildTableSyncPayload()),
    });
    await Promise.all([loadSavedTableSyncs(), loadExcelDataSources(syncDataSourceSelect.value)]);
    savedTableSyncsSelect.value = json.mapping.syncId;
    lastSyncPreviewId = "";
    renderSavedTableSyncs(json.mapping.syncId);
    renderSyncResult({ status: json.created ? "映射已保存" : "映射已更新", mapping: json.mapping, sourceAnchor: json.sourceAnchor, targetAnchor: json.targetAnchor });
    setStatus("表格同步映射已保存，请先预览差异");
    return json;
  } catch (error) {
    renderSyncResult(`保存映射失败：${error.message}`);
    setStatus("保存同步映射失败");
    return null;
  } finally {
    updateSyncActionState();
  }
}

async function previewTableSync() {
  try {
    const syncId = savedTableSyncsSelect.value;
    const json = await request("/api/tools/office/sync_excel_word_table", {
      method: "POST",
      body: JSON.stringify({ syncId, allowStructuralChanges: syncAllowRowsCheckbox.checked }),
    });
    lastSyncPreviewId = syncId;
    renderSyncResult({ status: "预览完成，尚未写入 Word", preview: json.preview });
    setStatus("同步预览完成");
  } catch (error) {
    lastSyncPreviewId = "";
    renderSyncResult(`预览失败：${error.message}${error.details ? `\n${JSON.stringify(error.details, null, 2)}` : ""}`);
    setStatus("同步预览失败");
  } finally {
    updateSyncActionState();
  }
}

async function runTableSync() {
  const syncId = savedTableSyncsSelect.value;
  if (!syncId) {
    renderSyncResult("请先选择已保存映射。");
    setStatus("请先选择已保存映射");
    return;
  }
  if (lastSyncPreviewId !== syncId) {
    renderSyncResult("请先点击“预览同步”，确认差异后再执行同步。");
    setStatus("请先完成同步预览");
    return;
  }
  try {
    runTableSyncButton.disabled = true;
    renderSyncResult("正在按最近一次预览写入 Word，请稍候...");
    setStatus("正在同步 Word 表格");
    const json = await request("/api/tools/office/sync_excel_word_table", {
      method: "POST",
      body: JSON.stringify({ syncId, previewOnly: false, allowStructuralChanges: syncAllowRowsCheckbox.checked }),
    });
    lastSyncPreviewId = "";
    await loadSavedTableSyncs();
    renderSyncResult({ status: "同步完成，已回读验证", update: json.update, summary: json.mapping?.lastSyncSummary });
    setStatus("Word 表格已同步");
  } catch (error) {
    renderSyncResult(`同步失败：${error.message}${error.details ? `\n${JSON.stringify(error.details, null, 2)}` : ""}`);
    setStatus("Word 表格同步失败");
  } finally {
    updateSyncActionState();
  }
}

function matchesFilter(option, filterText) {
  const needle = String(filterText || "").trim().toLowerCase();
  if (!needle) return true;
  return [
    option.projectName,
    option.projectId,
    option.projectPath,
    option.path,
    option.cwd,
    option.title,
    option.threadId,
  ]
    .filter(Boolean)
    .some((value) => String(value).toLowerCase().includes(needle));
}

function summarizeProjectDiagnostics(diagnostics) {
  if (!diagnostics) return "";
  const sourceParts = (diagnostics.sources || [])
    .map((source) => {
      if (source.source === "codex-local") return `本机Codex ${source.projectCount || 0}`;
      if (source.source === "codex-sqlite-catalog") return `标题库 ${source.scannedItems || 0}`;
      if (source.source === "codex-sqlite-threads") return `线程库 ${source.scannedItems || 0}`;
      if (source.source === "codex-sessions") return `会话 ${source.scannedFiles || 0}`;
      if (source.source === "codex-processes") return `进程 ${source.scannedItems || 0}`;
      if (source.source === "connector-platform") return `共享目录 ${source.projectCount || 0}`;
      if (source.source === "registry") return `注册表 ${source.projectCount || 0}`;
      if (source.source === "projectRoots") return `项目根 ${source.projectCount || 0}`;
      return source.source || "";
    })
    .filter(Boolean);
  const warnings = (diagnostics.warnings || []).map((warning) => warning.code || warning.message).filter(Boolean);
  const text = sourceParts.length ? `来源：${sourceParts.join("，")}` : "";
  return warnings.length ? `${text}${text ? "；" : ""}提示：${warnings.join("，")}` : text;
}

function summarizeThreadDiagnostics(diagnostics) {
  if (!diagnostics) return "";
  const sourceParts = (diagnostics.sources || [])
    .map((source) => {
      if (source.source === "codex-local") return `本机Codex ${source.threadCount || 0}`;
      if (source.source === "codex-sqlite-catalog") return `标题库 ${source.scannedItems || 0}`;
      if (source.source === "codex-sqlite-threads") return `线程库 ${source.scannedItems || 0}`;
      if (source.source === "codex-sessions") return `会话 ${source.scannedFiles || 0}`;
      if (source.source === "codex-processes") return `进程 ${source.scannedItems || 0}`;
      if (source.source === "connector-platform") return `共享目录 ${source.threadCount || 0}`;
      if (source.source === "registry") return `注册表 ${source.threadCount || 0}`;
      return source.source || "";
    })
    .filter(Boolean);
  const warnings = (diagnostics.warnings || []).map((warning) => warning.code || warning.message).filter(Boolean);
  const text = sourceParts.length ? `来源：${sourceParts.join("，")}` : "";
  return warnings.length ? `${text}${text ? "；" : ""}提示：${warnings.join("，")}` : text;
}

function renderProjectOptions() {
  const catalog = providerCatalogData();
  const options = catalog.projects;
  const selectedValue = projectSelect.value || "";
  const filterText = projectFilterInput.value;
  const providerLabel = agentProviderLabel();
  projectPickerList.innerHTML = "";
  projectPickerList.append(createPickerOption({
    selected: !selectedValue,
    title: options.length ? "不指定项目" : "未配置项目列表",
    meta: options.length ? "仅绑定当前文档" : "请先刷新项目列表",
    onClick: () => {
      const draft = providerDraft();
      draft.projectExplicit = true;
      draft.threadExplicit = true;
      projectSelect.value = "";
      projectNameInput.value = "";
      projectPathInput.value = "";
      threadSelect.value = "";
      threadIdInput.value = "";
      updateProjectPickerButton();
      renderThreadOptions();
      closePicker(projectPickerMenu);
    },
  }));
  for (const project of options.filter((item) => matchesFilter(item, filterText))) {
    projectPickerList.append(createPickerOption({
      selected: (project.projectId || project.path) === selectedValue,
      title: project.projectName || project.projectId,
      meta: compactPath(project.projectPath || project.path),
      titleText: project.projectPath || project.projectName || project.projectId || "",
      onClick: () => {
        const draft = providerDraft();
        draft.projectExplicit = true;
        draft.threadExplicit = true;
        projectSelect.value = project.projectId || project.path || "";
        if (activeAgentProviderId() === "codex") applySelectedProject();
        else { projectNameInput.value = project.projectName || ""; projectPathInput.value = project.path || ""; }
        threadSelect.value = "";
        threadIdInput.value = "";
        updateProjectPickerButton();
        renderThreadOptions();
        closePicker(projectPickerMenu);
      },
    }));
  }
  projectSelect.value = selectedValue;
  if (selectedValue && !options.some((project) => (project.projectId || project.path) === selectedValue)) projectSelect.value = "";
  void providerLabel;
  updateProjectPickerButton();
}

function renderThreadOptions() {
  const catalog = providerCatalogData();
  const allThreads = catalog.threads;
  const selectedValue = threadSelect.value || "";
  const filterText = threadFilterInput.value;
  threadPickerList.innerHTML = "";
  const selectedProject = allThreads.length || catalog.projects.length
    ? (catalog.projects || projectOptions).find((project) => (project.projectId || project.path) === projectSelect.value)
    : null;
  const filteredThreads = selectedProject
    ? allThreads.filter((thread) => {
        if (thread.projectId && selectedProject.projectId) return thread.projectId === selectedProject.projectId;
        const threadPath = thread.cwd || thread.projectPath;
        if (threadPath && selectedProject.projectPath) return threadPath === selectedProject.projectPath;
        return Boolean(thread.projectName && thread.projectName === selectedProject.projectName);
      })
    : allThreads;
  threadPickerList.append(createPickerOption({
    selected: !selectedValue,
    title: "不指定对话",
    meta: activeAgentProviderId() === "deepseek"
      ? "请选择具体的 DeepSeek 对话"
      : selectedProject ? "保存项目绑定；首次发送时自动创建新对话" : "首次发送时自动创建新对话",
    onClick: () => {
      const draft = providerDraft();
      draft.threadExplicit = true;
      threadSelect.value = "";
      threadIdInput.value = "";
      updateThreadPickerButton();
      closePicker(threadPickerMenu);
    },
  }));
  for (const thread of filteredThreads.filter((item) => matchesFilter(item, filterText))) {
    const unavailable = thread.availability === "unavailable";
    threadPickerList.append(createPickerOption({
      selected: thread.threadId === selectedValue,
      title: thread.title || thread.threadId,
      meta: `${thread.projectName || compactPath(thread.cwd || thread.projectPath)}${unavailable ? " · 当前不可读取，仍可手动绑定" : ""}`,
      titleText: `${thread.title || thread.threadId || ""}\n${thread.cwd || thread.projectPath || ""}`,
      onClick: () => {
        const draft = providerDraft();
        draft.threadExplicit = true;
        threadSelect.value = thread.threadId || "";
        threadIdInput.value = thread.threadId || "";
        if (activeAgentProviderId() === "codex") applySelectedThread();
        updateProjectPickerButton();
        updateThreadPickerButton();
        renderThreadOptions();
        closePicker(threadPickerMenu);
      },
    }));
  }
  threadSelect.value = selectedValue;
  if (selectedValue && !filteredThreads.some((thread) => thread.threadId === selectedValue)) threadSelect.value = "";
  updateThreadPickerButton();
}

function createPickerOption({ selected, title, meta, titleText, onClick, disabled = false }) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = `picker-option${selected ? " selected" : ""}`;
  button.title = titleText || [title, meta].filter(Boolean).join("\n");
  button.disabled = disabled;
  button.innerHTML = `<span class="picker-option-content"><span class="picker-option-title">${escapeHtml(title || "未命名")}</span>${meta ? `<span class="picker-option-meta">${escapeHtml(meta)}</span>` : ""}</span>`;
  button.addEventListener("click", onClick);
  return button;
}

function updateProjectPickerButton() {
  const catalog = providerCatalogData();
  const options = catalog.projects;
  const project = options.find((item) => (item.projectId || item.path) === projectSelect.value);
  if (!projectSelect.value) {
    projectPickerButton.innerHTML = pickerButtonHtml(options.length ? "不指定项目" : "加载项目列表...", options.length ? `点击选择本机 ${agentProviderLabel()} 项目` : "");
    return;
  }
  projectPickerButton.innerHTML = pickerButtonHtml(project?.projectName || projectSelect.value, compactPath(project?.projectPath || project?.path));
}

function updateThreadPickerButton() {
  const catalog = providerCatalogData();
  const options = catalog.threads;
  const thread = options.find((item) => item.threadId === threadSelect.value);
  if (!threadSelect.value) {
    threadPickerButton.innerHTML = pickerButtonHtml(options.length ? "不指定对话" : "加载对话列表...", options.length ? "点击选择对话" : "");
    return;
  }
  threadPickerButton.innerHTML = pickerButtonHtml(thread?.title || threadSelect.value, thread?.projectName || compactPath(thread?.cwd || thread?.projectPath));
}

function togglePicker(menu, input) {
  const willOpen = menu.hidden;
  closePicker(projectPickerMenu);
  closePicker(threadPickerMenu);
  if (menu !== agentProviderMenu) closePicker(agentProviderMenu);
  if (!willOpen) return;
  menu.hidden = false;
  menu.closest(".picker")?.classList.add("open");
  setTimeout(() => input?.focus(), 0);
}

function closePicker(menu) {
  menu.hidden = true;
  menu.closest(".picker")?.classList.remove("open");
}

// ---- Unified agent provider picker (WPS-parity binding page) ----
function activeAgentProviderId() {
  return agentProviders.some((item) => item.id === selectedAgentProviderId && item.available !== false)
    ? selectedAgentProviderId
    : agentProviders.find((item) => item.available !== false)?.id || "codex";
}

function agentProviderLabel(providerId = activeAgentProviderId()) {
  return agentProviders.find((item) => item.id === providerId)?.label || providerId;
}

function providerSessionKey() {
  return `${sessionId}::${activeAgentProviderId()}`;
}

function providerDraft() {
  bindingDraftState.byProvider = bindingDraftState.byProvider || {};
  if (!bindingDraftState.byProvider[providerSessionKey()]) bindingDraftState.byProvider[providerSessionKey()] = {};
  return bindingDraftState.byProvider[providerSessionKey()];
}

async function loadAgentProviders() {
  const json = await request("/api/agent/providers");
  agentProviders = Array.isArray(json.providers) ? json.providers : [{ id: "codex", label: "Codex", available: true, description: "使用当前 Codex Desktop 对话" }];
  if (!agentProviders.some((item) => item.id === selectedAgentProviderId && item.available !== false)) {
    selectedAgentProviderId = agentProviders.find((item) => item.available !== false)?.id || "codex";
    localStorage.setItem("officeConnectorAgentProvider", selectedAgentProviderId);
  }
  renderAgentProviderOptions();
}

function renderAgentProviderOptions() {
  const providerId = activeAgentProviderId();
  const current = agentProviders.find((item) => item.id === providerId) || agentProviders[0] || {};
  agentProviderButton.innerHTML = `<span class="picker-button-title">${escapeHtml(current.label || providerId)}</span><span class="picker-button-meta">${escapeHtml(current.description || "仅影响 Agent 对话调用；项目和文档绑定不变")}</span>`;
  agentProviderList.innerHTML = "";
  for (const item of agentProviders) {
    agentProviderList.append(createPickerOption({
      selected: item.id === providerId,
      disabled: item.available === false,
      title: `${item.label || item.id}${item.available === false ? "（未配置）" : ""}`,
      meta: item.description || "",
      onClick: () => {
        setAgentProvider(item.id);
        closePicker(agentProviderMenu);
      },
    }));
  }
  agentProviderHint.textContent = current.description || "仅影响 Agent 对话调用；项目和文档绑定不变";
  if (projectPickerLabel) projectPickerLabel.textContent = `选择 ${agentProviderLabel()} 项目`;
}

function setAgentProvider(providerId) {
  const provider = String(providerId || "codex").toLowerCase();
  if (!agentProviders.some((item) => item.id === provider && item.available !== false)) return;
  selectedAgentProviderId = provider;
  localStorage.setItem("officeConnectorAgentProvider", provider);
  bindingDraftState.projectExplicit = false;
  bindingDraftState.threadExplicit = false;
  renderAgentProviderOptions();
  void refreshProviderBinding({ silent: true });
  void loadProviderCatalog().then(() => {
    if (activeAgentProviderId() === provider) {
      renderProjectOptions();
      renderThreadOptions();
    }
  }).catch((error) => {
    if (activeAgentProviderId() === provider) setStatus(`${agentProviderLabel()}目录加载失败：${error?.message || error}`);
  });
}

async function loadProviderCatalog() {
  const provider = activeAgentProviderId();
  const json = await request(`/api/agent/catalog?provider=${encodeURIComponent(provider)}`);
  providerCatalogs[provider] = { projects: json.projects || [], threads: json.threads || [] };
  return providerCatalogs[provider];
}

async function loadProviderBinding({ silent = false } = {}) {
  const provider = activeAgentProviderId();
  if (!sessionId) return null;
  if (provider === "codex") return currentBinding;
  const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/provider-binding?provider=${encodeURIComponent(provider)}`);
  providerBindings[providerSessionKey()] = json.binding || null;
  return providerBindings[providerSessionKey()];
}

async function refreshProviderBinding({ silent = false } = {}) {
  const binding = await loadProviderBinding({ silent });
  renderBinding(binding, { keepCodexBinding: true, silent });
}

function providerCatalogData() {
  const provider = activeAgentProviderId();
  if (provider !== "codex") return providerCatalogs[provider] || { projects: [], threads: [] };
  return { projects: projectOptions, threads: threadOptions };
}

function activeProviderBinding() {
  const provider = activeAgentProviderId();
  if (provider === "codex") return currentBinding;
  return providerBindings[providerSessionKey()] || null;
}

async function refreshCurrentSessionState() {
  if (!sessionId || !token) return;
  const json = await request(`/api/sessions/${encodeURIComponent(sessionId)}`, { method: "GET" });
  const session = json.session || null;
  if (session) {
    operationScope = session.operationScope || operationScope;
    const binding = bindingWithThreadMetadata(session.binding, catalogThreadForBinding(session.binding));
    renderBinding(binding);
  }
  await fetchAgentHistory({ force: true });
}

async function loadBindingOptions({ reloadProjects = false, reloadThreads = false, refreshAgent = false } = {}) {
  try {
    const provider = activeAgentProviderId();
    if (provider !== "codex") {
      const catalog = await loadProviderCatalog();
      providerCatalogs[provider] = catalog;
      await refreshProviderBinding({ silent: true });
      renderProjectOptions();
      renderThreadOptions();
      if (reloadProjects || reloadThreads) setStatus(`${agentProviderLabel()}目录已刷新：${catalog.projects.length} 个项目 / ${catalog.threads.length} 个对话`);
      return;
    }
    const projectsRequest = reloadProjects ? request("/api/projects/reload", { method: "POST" }) : request("/api/projects");
    const threadsRequest = reloadThreads ? request("/api/threads/reload", { method: "POST" }) : request("/api/threads");
    const [projectsJson, threadsJson] = await Promise.all([projectsRequest, threadsRequest]);
    projectOptions = projectsJson.projects || [];
    threadOptions = threadsJson.threads || [];
    renderProjectOptions();
    renderThreadOptions();
    const projectDiagnostics = summarizeProjectDiagnostics(projectsJson.diagnostics);
    const threadDiagnostics = summarizeThreadDiagnostics(threadsJson.diagnostics);
    if (reloadProjects) {
      setStatus(projectOptions.length ? `项目列表已刷新：${projectOptions.length} 个${projectDiagnostics ? `（${projectDiagnostics}）` : ""}` : `未发现本机 Codex 项目${projectDiagnostics ? `（${projectDiagnostics}）` : ""}`);
    }
    if (reloadThreads) setStatus(threadOptions.length ? `对话列表已刷新：${threadOptions.length} 个${threadDiagnostics ? `（${threadDiagnostics}）` : ""}` : `未发现本机 Codex 对话${threadDiagnostics ? `（${threadDiagnostics}）` : ""}`);
    log("binding options loaded", { projects: projectOptions.length, threads: threadOptions.length, projectDiagnostics: projectsJson.diagnostics, threadDiagnostics: threadsJson.diagnostics });
    if (refreshAgent && token && sessionId) {
      try {
        await refreshCurrentSessionState();
        setStatus(threadOptions.length ? `对话列表和当前绑定已刷新：${threadOptions.length} 个` : "对话列表已刷新");
      } catch (error) {
        setStatus(`对话列表已刷新，但当前对话同步失败：${error.message}`);
        log("current agent state refresh failed", { code: error.code || "", message: error.message, details: error.details || null });
      }
    }
  } catch (error) {
    projectPickerList.innerHTML = "";
    threadPickerList.innerHTML = "";
    updateProjectPickerButton();
    updateThreadPickerButton();
    setStatus(`项目/对话列表加载失败：${error.message}`);
    log("binding options failed", { message: error.message });
  }
}

function applySelectedProject() {
  const project = projectOptions.find((item) => item.projectId === projectSelect.value);
  if (!project) return;
  projectNameInput.value = project.projectName || "";
  projectPathInput.value = project.projectPath || "";
}

function applySelectedThread() {
  const thread = threadOptions.find((item) => item.threadId === threadSelect.value);
  if (!thread) {
    threadIdInput.value = "";
    return;
  }
  threadIdInput.value = thread.threadId || "";
  if (thread.projectId) projectSelect.value = thread.projectId;
  if (thread.projectName) projectNameInput.value = thread.projectName;
  if (thread.projectPath) projectPathInput.value = thread.projectPath;
}

function currentBindingPayload() {
  const project = projectOptions.find((item) => item.projectId === projectSelect.value);
  const thread = threadOptions.find((item) => item.threadId === threadSelect.value);
  return {
    projectId: bindingDraftState.projectExplicit ? projectSelect.value : projectSelect.value || currentBinding?.projectId || "",
    projectName: project?.projectName || thread?.projectName || currentBinding?.projectName || "",
    projectPath: project?.projectPath || thread?.projectPath || currentBinding?.projectPath || "",
    documentRole: currentBinding?.documentRole || "",
  };
}

async function enableStartupAndHide() {
  const sharedRuntimeSupported = Office.context.requirements.isSetSupported("SharedRuntime", "1.1");
  log("shared runtime support checked", { supported: sharedRuntimeSupported });

  try {
    if (Office.addin?.setStartupBehavior) {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
      log("startup behavior enabled");
    }
  } catch (error) {
    log("startup behavior unavailable", { message: error.message });
  }

  if (!hideAfterRegister) return;
  scheduleHideTaskpane();
}

function timeout(ms) {
  return new Promise((_, reject) => {
    setTimeout(() => reject(new Error(`timed out after ${ms}ms`)), ms);
  });
}

async function hideTaskpane(reason) {
  if (!Office.addin?.hide) {
    log("hide unavailable", { reason });
    return false;
  }
  log("hide requested", { reason });
  await Promise.race([Office.addin.hide(), timeout(2500)]);
  log("hide completed", { reason });
  return true;
}

function scheduleHideTaskpane() {
  const delays = [400, 1200, 3000];
  for (const delay of delays) {
    setTimeout(async () => {
      try {
        await hideTaskpane(`auto after ${delay}ms`);
      } catch (error) {
        log("hide failed", { delay, message: error.message });
      }
    }, delay);
  }
}

async function registerVisibilityHandler() {
  try {
    if (!Office.addin?.onVisibilityModeChanged) return;
    await Office.addin.onVisibilityModeChanged((args) => {
      log("visibility changed", { visibilityMode: args.visibilityMode });
      if (hideAfterRegister && args.visibilityMode === Office.VisibilityMode.taskpane) {
        setTimeout(() => hideTaskpane("visible event").catch((error) => log("hide failed", { message: error.message })), 250);
      }
    });
    log("visibility handler registered");
  } catch (error) {
    log("visibility handler unavailable", { message: error.message });
  }
}

async function manualHide() {
  try {
    await hideTaskpane("manual button");
  } catch (error) {
    log("hide failed", { message: error.message });
  }
}

document.getElementById("hideTaskpane").addEventListener("click", () => {
  manualHide();
});

autoHideCheckbox.addEventListener("change", () => {
  hideAfterRegister = autoHideCheckbox.checked;
  localStorage.setItem("officeConnectorAutoHideEnabled", String(hideAfterRegister));
  log("auto hide updated", { enabled: hideAfterRegister });
});

async function executeOfficeCommand(command) {
  if (command.toolName === "office.hide_taskpane") {
    try {
      return { hidden: await hideTaskpane("tool command") };
    } catch (error) {
      return { hidden: false, error: error.message };
    }
  }
  return null;
}

// 插件版后台对 /api/* 强制校验访问标识（handshake 换 token）。
// 握手本身不带 token，其余请求都要带；拿到过就复用，401 时重握一次再重试。
let handshakePromise = null;
async function handshake() {
  if (handshakePromise) return handshakePromise;
  handshakePromise = (async () => {
    try {
      const res = await fetch(`${bridgeUrl}/api/handshake`, { headers: { "content-type": "application/json" } });
      const json = await res.json();
      if (json && json.token) {
        token = String(json.token);
        localStorage.setItem("officeConnectorSessionToken", token);
      }
      return token;
    } catch {
      return token;
    } finally {
      handshakePromise = null;
    }
  })();
  return handshakePromise;
}

async function request(path, options = {}) {
  const send = async (bearer) => {
    const headers = { "content-type": "application/json", ...(options.headers || {}) };
    if (bearer) headers.authorization = `Bearer ${bearer}`;
    return fetch(`${bridgeUrl}${path}`, { ...options, headers });
  };
  if (!token && !path.startsWith("/api/handshake")) await handshake();
  let res = await send(token);
  // 插件重启会换 token，旧 token 立刻失效。重握一次再试，避免整个注册链路卡死。
  if (res.status === 401 && !path.startsWith("/api/handshake")) {
    token = "";
    await handshake();
    res = await send(token);
  }
  const json = await res.json();
  if (!res.ok || json.ok === false) {
    const error = new Error(json.error?.message || `HTTP ${res.status}`);
    error.code = json.error?.code || `HTTP_${res.status}`;
    error.details = json.error?.details || null;
    // 记下真实状态码：聊天类接口在插件侧会返回 501，调用方要靠它换成引导文案而不是抛看不懂的报错。
    error.httpStatus = res.status;
    throw error;
  }
  return json;
}

// 插件不提供加载项内聊天，这几个接口固定 501。给用户一句能照做的提示，别把 HTTP 501 原样甩出来。
const CHAT_UNAVAILABLE_HINT = "此功能由 DSH 对话提供，请在对话里直接说";
function isChatUnavailable(error) {
  return Number(error?.httpStatus) === 501;
}

function isRecoverableSessionError(error) {
  return ["SESSION_NOT_FOUND", "INVALID_SESSION_TOKEN"].includes(error?.code);
}

async function getDocumentName() {
  if (host === "Excel") {
    return Excel.run(async (context) => {
      const workbook = context.workbook;
      workbook.load("name");
      await context.sync();
      return workbook.name || "Excel Workbook";
    });
  }
  if (host === "Word") {
    return Word.run(async (context) => {
      const properties = context.document.properties;
      properties.load("title");
      await context.sync();
      return properties.title || "Word Document";
    });
  }
  return "Office Document";
}

async function readDocumentIdentity() {
  if (host === "Excel") {
    return Excel.run(async (context) => {
      const workbook = context.workbook;
      workbook.load("name");
      await context.sync();
      const name = workbook.name || "Excel Workbook";
      const url = Office.context?.document?.url || "";
      return { host: "Excel", name, title: name, url, fullPath: url, windowTitle: document.title || name };
    });
  }
  if (host === "Word") {
    return Word.run(async (context) => {
      const properties = context.document.properties;
      properties.load("title");
      await context.sync();
      const title = properties.title || "";
      const url = Office.context?.document?.url || "";
      const nameFromUrl = url ? decodeURIComponent(url.split(/[\\/]/).pop() || "") : "";
      const name = nameFromUrl || title || document.title || "Word Document";
      return { host: "Word", name, title, url, fullPath: url, windowTitle: document.title || name };
    });
  }
  return { host, name: "Office Document", title: "", url: "", fullPath: "", windowTitle: document.title || "" };
}

function capabilitiesForHost() {
  if (host === "Excel") {
    return [
      "office.hide_taskpane",
      "excel.read_selection",
      "excel.select_range",
      "excel.list_worksheets",
      "excel.add_worksheet",
      "excel.rename_worksheet",
      "excel.delete_worksheet",
      "excel.read_range",
      "excel.ensure_named_range_anchor",
      "excel.read_named_range",
      "excel.write_range",
      "excel.format_range",
      "excel.get_column_widths",
      "excel.autofit_columns",
      "excel.apply_report_table_preset",
      "excel.list_tables",
      "excel.add_table",
      "excel.format_table",
      "excel.delete_table",
      "excel.add_comment",
      "excel.add_image",
      "excel.format_image",
      "excel.delete_image",
      "excel.clear_range",
      "excel.insert_range",
      "excel.delete_range",
      "excel.set_data_validation",
      "excel.get_data_validation",
      "excel.list_comments",
      "excel.read_used_range",
      "excel.find_cells",
      "excel.write_blocks",
    ];
  }
  if (host === "Word") {
    return [
      "office.hide_taskpane",
      "word.read_selection",
      "word.read_document_identity",
      "word.insert_text",
      "word.add_comment",
      "word.add_comment_to_range",
      "word.find_text",
      "word.replace_text_tracked",
      "word.read_comments",
      "word.read_revisions",
      "word.read_tables",
      "word.select_table",
      "word.read_table_style",
      "word.apply_table_settings",
      "word.capture_table_format",
      "word.save_table_format_template",
      "word.list_table_format_templates",
      "word.apply_table_format_template",
      "word.delete_table_format_template",
      "word.format_tables",
      "word.copy_table_style",
      "word.read_document_structure",
      "word.insert_table",
      "word.replace_table_values",
      "word.ensure_table_sync_anchor",
      "word.resolve_table_sync_anchor",
      "word.insert_image",
      "word.format_image",
      "word.delete_image",
      "word.format_table",
      "word.set_paragraph",
      "word.format_paragraphs",
      "word.apply_document_preset",
      "word.format_news_article",
      "word.apply_style",
      "word.format_selection",
    ];
  }
  return [];
}

async function registerSession() {
  const documentIdentity = await readDocumentIdentity().catch(async () => ({ name: await getDocumentName().catch(() => "") }));
  const documentName = documentIdentity.name || await getDocumentName().catch(() => "");
  const json = await request("/api/sessions/register", {
    method: "POST",
    body: JSON.stringify({
      sessionId,
      token: token || undefined,
      host,
      documentName,
      documentIdentity,
      capabilities: capabilitiesForHost(),
      clientVersion: OFFICE_CONNECTOR_CLIENT_VERSION,
      clientBuild: OFFICE_CONNECTOR_CLIENT_BUILD,
    }),
  });
  token = json.token;
  sessionId = json.session.sessionId;
  localStorage.setItem("officeConnectorSessionId", sessionId);
  localStorage.setItem("officeConnectorSessionToken", token);
  sessionNode.textContent = sessionId;
  operationScope = json.session.operationScope || operationScope;
  renderBinding(json.session.binding);
  fetchAgentHistory().catch((error) => log("agent initial history failed", { message: error.message }));
  renderProjectOptions();
  renderThreadOptions();
  setStatus("已注册，等待命令");
  log("session registered", json.session);
  await enableStartupAndHide();
}

async function excelReadSelection() {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
  });
}

async function excelSelectRange(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.activate();
    range.select();
    await context.sync();
    return {
      host: "Excel",
      selected: true,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
    };
  });
}

async function excelListWorksheets() {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    sheets.load("items/name,items/position,items/visibility");
    activeSheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      activeSheetName: activeSheet.name,
      worksheetCount: sheets.items.length,
      worksheets: sheets.items.map((sheet) => ({
        name: sheet.name,
        position: sheet.position,
        visibility: sheet.visibility,
        active: sheet.name === activeSheet.name,
      })),
    };
  });
}

async function excelAddWorksheet(input) {
  return Excel.run(async (context) => {
    const requestedName = String(input.name || input.sheetName || "").trim();
    const sheet = requestedName
      ? context.workbook.worksheets.add(requestedName)
      : context.workbook.worksheets.add();
    if (input.activate) sheet.activate();
    sheet.load(["name", "position", "visibility"]);
    await context.sync();
    return {
      host: "Excel",
      added: true,
      sheetName: sheet.name,
      requestedName,
      position: sheet.position,
      visibility: sheet.visibility,
      activated: Boolean(input.activate),
    };
  });
}

async function excelRenameWorksheet(input) {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(input.oldName);
    sheet.name = input.newName;
    if (input.activate) sheet.activate();
    sheet.load(["name", "position", "visibility"]);
    await context.sync();
    return {
      host: "Excel",
      renamed: true,
      oldName: input.oldName,
      sheetName: sheet.name,
      position: sheet.position,
      visibility: sheet.visibility,
      activated: Boolean(input.activate),
    };
  });
}

async function excelDeleteWorksheet(input) {
  return Excel.run(async (context) => {
    const sheetName = String(input.sheetName || "").trim();
    if (!sheetName) throw new Error("sheetName is required.");
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const existing = sheets.items.find((sheet) => sheet.name === sheetName);
    if (!existing) {
      const error = new Error(`Worksheet not found: ${sheetName}`);
      error.code = "WORKSHEET_NOT_FOUND";
      error.details = { sheetName, worksheetCount: sheets.items.length };
      throw error;
    }
    if (sheets.items.length <= 1) {
      const error = new Error("Cannot delete the last worksheet in a workbook.");
      error.code = "CANNOT_DELETE_LAST_WORKSHEET";
      error.details = { sheetName, remainingWorksheetCount: sheets.items.length };
      throw error;
    }
    existing.delete();
    sheets.load("items/name");
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      sheetName,
      remainingWorksheetCount: sheets.items.length,
      worksheets: sheets.items.map((sheet) => sheet.name),
    };
  });
}

async function readActiveContext() {
  if (host === "Excel") {
    const selection = await excelReadSelection();
    return {
      host: "Excel",
      sheetName: selection.sheetName,
      address: selection.address,
      rowCount: selection.rowCount,
      columnCount: selection.columnCount,
      previewText: selection.text?.slice(0, 5) || [],
    };
  }
  if (host === "Word") {
    const selection = await wordReadSelection();
    return {
      host: "Word",
      length: selection.length,
      previewText: selection.text.slice(0, 200),
    };
  }
  return { host };
}

function renderActiveContext(context) {
  if (!context) return;
  if (context.host === "Excel") {
    selectionAddressNode.textContent = context.address || "-";
    selectionSizeNode.textContent = `${context.rowCount || 0} 行 x ${context.columnCount || 0} 列`;
  } else if (context.host === "Word") {
    selectionAddressNode.textContent = context.length ? `选中文本 ${context.length} 字` : "无选中文本";
    selectionSizeNode.textContent = context.previewText || "-";
  } else {
    selectionAddressNode.textContent = "-";
    selectionSizeNode.textContent = "-";
  }
  renderAgentContext();
}

async function pushActiveContext(context) {
  if (!token || !context) return;
  const documentIdentity = await readDocumentIdentity().catch(() => null);
  const json = await request(`/api/sessions/${sessionId}/context`, {
    method: "POST",
    body: JSON.stringify({ activeContext: context, documentIdentity }),
  });
  operationScope = json.session?.operationScope || operationScope;
}

async function refreshActiveContext() {
  try {
    const nextContext = await readActiveContext();
    const previous = JSON.stringify(activeContext);
    const current = JSON.stringify(nextContext);
    activeContext = nextContext;
    renderActiveContext(activeContext);
    if (host === "Excel" && syncExcelSessionSelect.value === sessionId) {
      applyExcelSourceFromSession();
      updateSyncActionState();
    }
    if (previous !== current) {
      await pushActiveContext(activeContext);
    }
    return activeContext;
  } catch (error) {
    selectionAddressNode.textContent = "读取失败";
    selectionSizeNode.textContent = error.message;
    return null;
  }
}

async function saveBinding() {
  const provider = activeAgentProviderId();
  if (provider !== "codex") return saveProviderBindingAction();
  if (!projectSelect.value && !threadSelect.value && !currentBinding?.projectId && !currentBinding?.threadId) {
    setStatus("请先选择 Codex 项目，或直接在 Agent 对话中首次发送以创建新对话");
    setBindingFeedback("请选择项目或对话后再保存。");
    return;
  }
  try {
    const json = await request(`/api/sessions/${sessionId}/binding`, {
      method: "POST",
      body: JSON.stringify({
        ...currentBindingPayload(),
        threadId: bindingDraftState.threadExplicit
          ? threadSelect.value
          : threadSelect.value || currentBinding?.threadId || "",
      }),
    });
    renderBinding(json.binding);
    setStatus("项目绑定已保存");
    setBindingFeedback("已保存项目和对话绑定。");
    log("project binding saved", json.binding);
    await fetchAgentHistory();
  } catch (error) {
    setStatus(`绑定保存失败: ${error.message}`);
    setBindingFeedback(`保存失败：${error.message}`);
    log("project binding failed", { message: error.message });
  }
}

async function saveProviderBindingAction() {
  const provider = activeAgentProviderId();
  const thread = providerCatalogData().threads.find((item) => item.threadId === threadSelect.value);
  const project = providerCatalogData().projects.find((item) => (item.projectId || item.path) === projectSelect.value);
  try {
    if (provider === "deepseek" && !threadSelect.value) throw new Error("请选择具体的 DeepSeek 对话后再保存绑定");
    const comparable = (value) => String(value || "").replace(/\/+$/, "");
    if (provider === "deepseek" && thread && project?.path && thread.cwd && comparable(project.path) !== comparable(thread.cwd)) throw new Error("所选对话不属于当前工作目录，请重新选择对话");
    const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/provider-binding`, {
      method: "POST",
      body: JSON.stringify({
        provider,
        binding: {
          projectName: project?.projectName || thread?.projectName || "",
          projectPath: project?.path || project?.projectPath || thread?.cwd || "",
          projectId: project?.projectId || project?.path || "",
          threadId: threadSelect.value || thread?.threadId || "",
          threadTitle: thread?.title || "",
          threadCwd: thread?.cwd || "",
        },
      }),
    });
    providerBindings[providerSessionKey()] = json.binding || null;
    renderBinding(json.binding, { keepCodexBinding: true });
    setStatus(`${agentProviderLabel()}绑定已保存`);
    setBindingFeedback("已保存项目和对话绑定。");
  } catch (error) {
    setStatus(`${agentProviderLabel()}绑定保存失败: ${error.message}`);
    setBindingFeedback(`保存失败：${error.message}`);
  }
}

saveBindingButton.addEventListener("click", () => {
  saveBinding();
});

async function clearBinding() {
  const provider = activeAgentProviderId();
  if (provider !== "codex") {
    try {
      await request(`/api/agent/${encodeURIComponent(sessionId)}/provider-binding`, {
        method: "POST",
        body: JSON.stringify({ provider, binding: {} }),
      });
      providerBindings[providerSessionKey()] = null;
      renderBinding(null, { keepCodexBinding: true });
      setStatus(`${agentProviderLabel()}绑定已清除`);
      setBindingFeedback("已清除项目和对话绑定。");
    } catch (error) {
      setStatus(`绑定清除失败: ${error.message}`);
      setBindingFeedback(`清除失败：${error.message}`);
    }
    return;
  }
  try {
    const json = await request(`/api/sessions/${sessionId}/binding`, { method: "DELETE" });
    renderBinding(null);
    setStatus(json.cleared ? "项目绑定已清除" : "当前文件未绑定项目");
    setBindingFeedback(json.cleared ? "已清除项目和对话绑定。" : "当前文件没有绑定。");
    log("project binding cleared", { documentKey: json.documentKey, cleared: json.cleared });
  } catch (error) {
    setStatus(`绑定清除失败: ${error.message}`);
    setBindingFeedback(`清除失败：${error.message}`);
    log("project binding clear failed", { message: error.message });
  }
}

clearBindingButton.classList.add("secondary");
clearBindingButton.addEventListener("click", () => {
  clearBinding();
});

async function fetchAgentHistory({ force = false } = {}) {
  if (!sessionId || agentHistoryLoading) return;
  agentHistoryLoading = true;
  updateAgentActionState();
  try {
    const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/history?limit=80&ts=${Date.now()}`, { method: "GET" });
    if (Object.prototype.hasOwnProperty.call(json, "binding")) {
      const binding = bindingWithThreadMetadata(json.binding, catalogThreadForBinding(json.binding), json.thread);
      renderBinding(binding);
    }
    agentHistoryMessages = json.messages || [];
    agentRun = json.run || agentRun;
    agentSync = json.sync || agentSync;
    clearAgentRecovery();
    agentPendingText = "";
    agentLastHistoryAt = Date.now();
    agentLastRunSignature = runSignature(agentRun);
    if (agentRunActive()) setAgentStatus("运行中", "busy");
    else if (json.sync?.configurationRequired) setAgentStatus("通道未配置", "error");
    else if (json.sync?.restartRequired) setAgentStatus("需重启一次", "error");
    else if (json.sync?.desktopSyncRequired && !json.sync?.ready) setAgentStatus("同步未就绪", "error");
    else setAgentStatus("已同步", "ok");
    renderAgentMessages();
  } catch (error) {
    if (isChatUnavailable(error)) {
      // 插件侧不提供加载项内聊天：把 501 换成引导文案，并清掉可能残留的旧消息避免误以为历史还在。
      agentHistoryMessages = [];
      agentPendingText = "";
      setAgentStatus("请在对话里操作", "error");
      renderAgentMessages();
      appendAgentMessage("system", CHAT_UNAVAILABLE_HINT);
    } else if (error.code === "AGENT_THREAD_BINDING_REQUIRED") {
      setAgentStatus("未绑定对话", "error");
    } else if (error.code === "AGENT_DESKTOP_SYNC_REQUIRED") {
      agentHistoryMessages = [];
      agentPendingText = "";
      setAgentStatus("桌面通道需刷新", "error");
      showAgentRecovery(error);
    } else if (error.code === "AGENT_THREAD_NOT_FOUND") {
      agentHistoryMessages = [];
      agentPendingText = "";
      setAgentStatus("需重新绑定", "error");
      showAgentRecovery(error);
      loadBindingOptions().catch(() => {});
    } else {
      setAgentStatus("同步失败", "error");
    }
    log("agent history sync failed", { code: error.code, message: error.message, details: error.details || null });
  } finally {
    agentHistoryLoading = false;
    updateAgentActionState();
  }
}

async function rebindAgentConversation(mode) {
  const buttons = [agentRebindCurrentButton, agentRebindNewButton].filter(Boolean);
  buttons.forEach((button) => { button.disabled = true; });
  try {
    let json;
    if (mode === "current") {
      const target = currentBindingPayload();
      if (!target.projectId && !target.projectPath && !target.projectName) {
        throw new Error("当前绑定缺少项目路径，请先在连接绑定中选择 Codex 项目。");
      }
      json = await request(`/api/sessions/${sessionId}/binding/current-thread`, {
        method: "POST",
        body: JSON.stringify(target),
      });
    } else {
      json = await request(`/api/agent/${encodeURIComponent(sessionId)}/rebind`, {
        method: "POST",
        body: JSON.stringify({ mode: "new" }),
      });
    }
    if (json.binding) renderBinding(json.binding);
    agentHistoryMessages = [];
    agentRun = null;
    agentPendingText = "";
    clearAgentRecovery();
    setAgentStatus(mode === "current" ? "已重新绑定" : "已新建并绑定", "ok");
    renderAgentMessages();
    await fetchAgentHistory();
    log("agent conversation recovered", { mode, threadId: json.binding?.threadId || json.thread?.id || "" });
  } catch (error) {
    if (error.code === "CURRENT_THREAD_NOT_AVAILABLE" || error.code === "CURRENT_THREAD_NOT_FOUND") {
      setAgentStatus("请新建并绑定", "error");
      appendAgentMessage("system", `${error.message} 当前绑定保持不变。`);
      loadBindingOptions().catch(() => {});
    } else {
      setAgentStatus("恢复失败", "error");
      appendAgentMessage("system", `对话恢复失败：${error.message}`);
    }
    log("agent conversation recovery failed", { mode, code: error.code, message: error.message, details: error.details || null });
  } finally {
    buttons.forEach((button) => { button.disabled = false; });
    updateAgentActionState();
  }
}

function runSignature(run) {
  if (!run) return "";
  return [run.status || "", run.updatedAt || "", run.turnId || "", String(run.delta || "").length, String(run.finalText || "").length, run.error || ""].join("|");
}

function agentPollCadenceMs() {
  if (document.hidden) return agentRunActive() ? 2500 : 12000;
  if (agentRunActive()) return 1000;
  return 6000;
}

async function fetchAgentStatus() {
  if (!sessionId || !currentBinding?.threadId) return null;
  const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/status?ts=${Date.now()}`, { method: "GET" });
  agentRun = json.run || agentRun;
  agentSync = json.sync || agentSync;
  const signature = runSignature(agentRun);
  if (signature !== agentLastRunSignature) {
    agentLastRunSignature = signature;
    if (agentRunActive()) setAgentStatus(agentRun?.status === "starting" ? "启动中" : "运行中", "busy");
    renderAgentMessages();
  }
  return json;
}

async function sendAgentInstruction() {
  const text = agentInput.value.trim();
  if (!text || agentRunActive()) return;
  setAgentStatus("发送中", "busy");
  agentPendingText = text;
  agentInput.value = "";
  renderAgentMessages();
  updateAgentActionState();
  try {
    const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/message`, {
      method: "POST",
      body: JSON.stringify({ text }),
    });
    if (json.binding) renderBinding(json.binding);
    agentRun = json.run || null;
    agentSync = json.sync || agentSync;
    agentLastRunSignature = runSignature(agentRun);
    setAgentStatus("运行中", "busy");
    renderAgentMessages();
    log("agent message sent", { threadId: json.threadId, created: Boolean(json.binding?.threadId), run: json.run });
  } catch (error) {
    agentPendingText = "";
    if (isChatUnavailable(error)) {
      // 501 表示插件不提供加载项内聊天：别把"发送失败：HTTP 501"甩给用户，给一句能照做的引导。
      setAgentStatus("请在对话里操作", "error");
      renderAgentMessages();
      appendAgentMessage("system", CHAT_UNAVAILABLE_HINT);
    } else {
      if (error.code === "AGENT_THREAD_NOT_FOUND") {
        setAgentStatus("需重新绑定", "error");
        showAgentRecovery(error);
      } else {
        setAgentStatus("发送失败", "error");
      }
      appendAgentMessage("system", `发送失败：${error.message}`);
    }
    log("agent message failed", { code: error.code, message: error.message, details: error.details || null });
  } finally {
    updateAgentActionState();
  }
}

async function stopAgent() {
  if (!sessionId || !agentRunActive()) return;
  setAgentStatus("停止中", "busy");
  try {
    const json = await request(`/api/agent/${encodeURIComponent(sessionId)}/interrupt`, { method: "POST", body: JSON.stringify({}) });
    agentRun = json.run || agentRun;
    setAgentStatus("已停止", "idle");
    await fetchAgentHistory();
  } catch (error) {
    if (isChatUnavailable(error)) {
      setAgentStatus("请在对话里操作", "error");
      appendAgentMessage("system", CHAT_UNAVAILABLE_HINT);
    } else {
      setAgentStatus("停止失败", "error");
    }
    log("agent stop failed", { code: error.code, message: error.message });
  } finally {
    updateAgentActionState();
  }
}

async function pollAgentReplies({ force = false } = {}) {
  if (!sessionId || !currentBinding?.threadId) return;
  if (agentHistoryLoading && !force) return;

  const now = Date.now();
  const elapsed = now - agentLastHistoryAt;
  const cadence = agentPollCadenceMs();

  if (agentRunActive()) {
    const beforeActive = agentRunActive();
    await fetchAgentStatus().catch(async (error) => {
      log("agent status poll failed", { code: error.code, message: error.message });
      if (elapsed > 5000 || force) await fetchAgentHistory();
      return null;
    });
    const afterActive = agentRunActive();
    if ((beforeActive && !afterActive) || elapsed > 6000 || force) {
      await fetchAgentHistory();
    }
    return;
  }

  if (force || elapsed > cadence) {
    await fetchAgentHistory();
  }
}

agentSendButton.addEventListener("click", () => {
  agentRunActive() ? stopAgent() : sendAgentInstruction();
});

agentRebindCurrentButton?.addEventListener("click", () => rebindAgentConversation("current"));
agentRebindNewButton?.addEventListener("click", () => rebindAgentConversation("new"));

agentInput.addEventListener("keydown", (event) => {
  if (event.isComposing) return;
  const enterToSend = event.key === "Enter" && !event.shiftKey;
  const shortcutSend = (event.metaKey || event.ctrlKey) && event.key === "Enter";
  if (enterToSend || shortcutSend) {
    event.preventDefault();
    agentRunActive() ? stopAgent() : sendAgentInstruction();
  }
});

agentInput.addEventListener("input", () => {
  updateAgentInputSize();
  updateAgentActionState();
});

agentConfirmScopeButton?.addEventListener("click", () => setOperationScope("selection"));
agentClearScopeButton?.addEventListener("click", () => setOperationScope("document"));
bindingConfirmScopeButton?.addEventListener("click", () => setOperationScope("selection"));
bindingClearScopeButton?.addEventListener("click", () => setOperationScope("document"));

async function refreshBindingOptions(button, options, label) {
  if (button.disabled) return;
  const originalLabel = button.textContent;
  button.disabled = true;
  button.textContent = "刷新中...";
  try {
    await loadBindingOptions(options);
  } finally {
    button.disabled = false;
    button.textContent = originalLabel || label;
  }
}

refreshProjectsButton.classList.add("secondary");
refreshProjectsButton.addEventListener("click", () => {
  void refreshBindingOptions(refreshProjectsButton, { reloadProjects: true }, "刷新项目");
});

refreshThreadsButton.classList.add("secondary");
refreshThreadsButton.addEventListener("click", () => {
  void refreshBindingOptions(refreshThreadsButton, { reloadThreads: true, refreshAgent: true }, "刷新对话");
});

agentProviderButton.addEventListener("click", () => {
  togglePicker(agentProviderMenu, null);
});

projectPickerButton.addEventListener("click", () => {
  togglePicker(projectPickerMenu, projectFilterInput);
});

threadPickerButton.addEventListener("click", () => {
  togglePicker(threadPickerMenu, threadFilterInput);
});

document.addEventListener("click", (event) => {
  if (!document.getElementById("projectPicker")?.contains(event.target)) closePicker(projectPickerMenu);
  if (!document.getElementById("threadPicker")?.contains(event.target)) closePicker(threadPickerMenu);
  if (!document.getElementById("agentProviderPicker")?.contains(event.target)) closePicker(agentProviderMenu);
});

document.addEventListener("keydown", (event) => {
  if (event.key !== "Escape") return;
  closePicker(projectPickerMenu);
  closePicker(threadPickerMenu);
  closePicker(agentProviderMenu);
});

projectFilterInput.addEventListener("input", () => {
  renderProjectOptions();
  renderThreadOptions();
});

threadFilterInput.addEventListener("input", () => {
  renderThreadOptions();
});

projectSelect.addEventListener("change", () => {
  applySelectedProject();
  renderThreadOptions();
});

threadSelect.addEventListener("change", () => {
  applySelectedThread();
});

openTableSyncButton.addEventListener("click", () => {
  setActiveTab("sync");
});

openTableFormatButton?.addEventListener("click", () => {
  setActiveTab("table-format");
});

refreshSyncSessionsButton.addEventListener("click", () => {
  loadTableSyncPanel().catch((error) => renderSyncResult(`刷新同步会话失败：${error.message}`));
});

syncExcelSessionSelect.addEventListener("change", () => {
  applyExcelSourceFromSession();
  updateSyncActionState();
});

syncWordSessionSelect.addEventListener("change", () => {
  lastSyncPreviewId = "";
  renderExcelDataSources();
  loadSyncWordTables().catch((error) => renderSyncResult(`读取 Word 表格失败：${error.message}`));
});

syncWordTableSelect.addEventListener("change", () => {
  lastSyncPreviewId = "";
  if (savedTableSyncsSelect) savedTableSyncsSelect.value = "";
  updateSyncActionState();
});

[syncSheetNameInput, syncAddressInput, syncNameInput, syncHeaderRowsInput, syncColumnMappingInput, syncSortColumnInput].forEach((input) => {
  input.addEventListener("input", () => {
    lastSyncPreviewId = "";
    updateSyncActionState();
  });
});

[syncAllowRowsCheckbox, syncHeaderCheckbox, syncSortDirectionSelect, syncOtherItemsBottomCheckbox].forEach((input) => {
  input.addEventListener("change", () => {
    lastSyncPreviewId = "";
    updateSyncActionState();
  });
});

[excelSourceNameInput].filter(Boolean).forEach((input) => {
  input.addEventListener("input", () => {
    excelSourceNameEditedByUser = input.value.trim() !== lastAutoExcelSourceName;
    updateSyncActionState();
  });
});

wordSourceDocumentSelect?.addEventListener("change", () => {
  const key = wordSourceDocumentSelect.value;
  if (key) localStorage.setItem(wordSourceDocumentStorageKey(), key);
  else localStorage.removeItem(wordSourceDocumentStorageKey());
  if (syncDataSourceSelect) syncDataSourceSelect.value = "";
  if (syncNameInput) syncNameInput.value = "";
  lastSyncPreviewId = "";
  renderExcelDataSources();
  renderWordTableList();
  applySelectedDataSource();
  renderSyncResult(key ? "已加载所选源文件的数据源。" : "请先选择源文件。");
});

syncDataSourceSelect?.addEventListener("change", () => {
  lastSyncPreviewId = "";
  if (savedTableSyncsSelect) savedTableSyncsSelect.value = "";
  syncNameInput.value = "";
  applySelectedDataSource();
});

syncAllTablesButton?.addEventListener("click", () => {
  syncAllWordTables();
});

savedTableSyncsSelect.addEventListener("change", () => {
  lastSyncPreviewId = "";
  applySavedTableSync();
});

saveExcelDataSourceButton?.addEventListener("click", () => {
  saveExcelDataSource();
});

saveTableSyncButton.addEventListener("click", () => {
  saveTableSync();
});

previewTableSyncButton.addEventListener("click", () => {
  previewTableSync();
});

runTableSyncButton.addEventListener("click", () => {
  runTableSync();
});

async function excelReadRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const formatWarnings = [];
    let loadedBorders = {};
    if (input.includeFormats) {
      loadedBorders = loadRangeFormats(range, formatWarnings);
    }
    sheet.load("name");
    await context.sync();
    const output = {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
    if (input.includeFormats) {
      output.formats = readRangeFormats(range, loadedBorders, formatWarnings);
      output.format = output.formats;
      if (formatWarnings.length) output.formatWarnings = formatWarnings;
    }
    return output;
  });
}

function normalizeSyncAnchorName(value = "") {
  const cleaned = String(value || "").trim().replace(/[^A-Za-z0-9_]/g, "_");
  const suffix = cleaned.replace(/^OCSYNC_/i, "").slice(0, 48) || crypto.randomUUID().replaceAll("-", "").slice(0, 18);
  return `OCSYNC_${suffix}`;
}

async function excelEnsureNamedRangeAnchor(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.load("name");
    await context.sync();

    const anchorName = normalizeSyncAnchorName(input.anchorName);
    const existing = context.workbook.names.getItemOrNullObject(anchorName);
    existing.load(["name", "formula", "visible", "isNullObject"]);
    await context.sync();
    let reused = !existing.isNullObject;
    let namedItem = existing;
    if (existing.isNullObject) {
      namedItem = context.workbook.names.add(anchorName, range, "Connector Suite DSH Excel-Word sync anchor");
      try {
        namedItem.visible = false;
      } catch {
        // Some Excel hosts do not expose hidden workbook names.
      }
      namedItem.load(["name", "formula", "visible"]);
      await context.sync();
      reused = false;
    }
    return {
      host: "Excel",
      anchorName: namedItem.name || anchorName,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      formula: namedItem.formula || "",
      visible: typeof namedItem.visible === "boolean" ? namedItem.visible : null,
      reused,
    };
  });
}

async function excelReadNamedRange(input = {}) {
  return Excel.run(async (context) => {
    const namedItem = context.workbook.names.getItem(input.anchorName);
    namedItem.load(["name", "formula"]);
    const range = namedItem.getRange();
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const sheet = range.worksheet;
    sheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      anchorName: namedItem.name,
      formula: namedItem.formula,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
  });
}

function safeReadProperty(target, property, warnings, label = property) {
  try {
    return target?.[property];
  } catch (error) {
    warnings?.push(`${label}: ${error.message}`);
    return undefined;
  }
}

function readBorder(border, warnings, label = "border") {
  if (!border) return null;
  return {
    style: safeReadProperty(border, "style", warnings, `${label}.style`),
    color: safeReadProperty(border, "color", warnings, `${label}.color`),
    weight: safeReadProperty(border, "weight", warnings, `${label}.weight`),
  };
}

function readRangeFormats(range, loadedBorders, warnings = []) {
  return {
    fillColor: safeReadProperty(range.format.fill, "color", warnings, "fill.color"),
    fontColor: safeReadProperty(range.format.font, "color", warnings, "font.color"),
    bold: safeReadProperty(range.format.font, "bold", warnings, "font.bold"),
    fontName: safeReadProperty(range.format.font, "name", warnings, "font.name"),
    fontSize: safeReadProperty(range.format.font, "size", warnings, "font.size"),
    horizontalAlignment: safeReadProperty(range.format, "horizontalAlignment", warnings, "horizontalAlignment"),
    verticalAlignment: safeReadProperty(range.format, "verticalAlignment", warnings, "verticalAlignment"),
    wrapText: safeReadProperty(range.format, "wrapText", warnings, "wrapText"),
    rowHeight: safeReadProperty(range.format, "rowHeight", warnings, "rowHeight"),
    columnWidth: safeReadProperty(range.format, "columnWidth", warnings, "columnWidth"),
    borders: {
      top: readBorder(loadedBorders[Excel.BorderIndex.edgeTop], warnings, "border.top"),
      bottom: readBorder(loadedBorders[Excel.BorderIndex.edgeBottom], warnings, "border.bottom"),
      left: readBorder(loadedBorders[Excel.BorderIndex.edgeLeft], warnings, "border.left"),
      right: readBorder(loadedBorders[Excel.BorderIndex.edgeRight], warnings, "border.right"),
      insideHorizontal: readBorder(loadedBorders[Excel.BorderIndex.insideHorizontal], warnings, "border.insideHorizontal"),
      insideVertical: readBorder(loadedBorders[Excel.BorderIndex.insideVertical], warnings, "border.insideVertical"),
    },
  };
}

function loadRangeFormats(range, warnings = []) {
  const loadedBorders = {};
  try {
    range.format.load([
      "horizontalAlignment",
      "verticalAlignment",
      "wrapText",
      "columnWidth",
      "rowHeight",
    ]);
  } catch (error) {
    warnings.push(`range.format: ${formatOfficeError(error)}`);
  }
  try {
    range.format.fill.load("color");
  } catch (error) {
    warnings.push(`range.format.fill: ${formatOfficeError(error)}`);
  }
  try {
    range.format.font.load(["color", "bold", "name", "size"]);
  } catch (error) {
    warnings.push(`range.format.font: ${formatOfficeError(error)}`);
  }
  for (const borderId of [
    Excel.BorderIndex.edgeTop,
    Excel.BorderIndex.edgeBottom,
    Excel.BorderIndex.edgeLeft,
    Excel.BorderIndex.edgeRight,
    Excel.BorderIndex.insideHorizontal,
    Excel.BorderIndex.insideVertical,
  ]) {
    try {
      loadedBorders[borderId] = range.format.borders.getItem(borderId);
      loadedBorders[borderId].load(["style", "color", "weight"]);
    } catch (error) {
      warnings.push(`border.${borderId}: ${formatOfficeError(error)}`);
    }
  }
  return loadedBorders;
}

function parseWorksheetAddress(address = "") {
  const text = String(address || "");
  const bangIndex = text.lastIndexOf("!");
  const localAddress = bangIndex >= 0 ? text.slice(bangIndex + 1) : text;
  const cellAddress = localAddress.split(":")[0].replace(/\$/g, "");
  const match = /^([A-Z]+)(\d+)$/i.exec(cellAddress);
  if (!match) return { startColumnIndex: 0, startRowIndex: 0 };
  let column = 0;
  for (const char of match[1].toUpperCase()) {
    column = column * 26 + (char.charCodeAt(0) - 64);
  }
  return { startColumnIndex: column - 1, startRowIndex: Number(match[2]) - 1 };
}

function columnNameFromIndex(index) {
  let n = Number(index) + 1;
  let name = "";
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function cellAddressFromIndexes(rowIndex, columnIndex) {
  return `${columnNameFromIndex(columnIndex)}${rowIndex + 1}`;
}

function sheetNameFromRangeAddress(address) {
  const text = String(address || "");
  const bangIndex = text.lastIndexOf("!");
  if (bangIndex < 0) return "";
  return text.slice(0, bangIndex).replace(/^'|'$/g, "");
}

function classifyExcelAddress(address, rowCount, columnCount) {
  const localAddress = String(address || "").split("!").pop() || "";
  const compact = localAddress.replace(/\$/g, "");
  const isEntireColumn = /^[A-Z]+:[A-Z]+$/i.test(compact);
  const isEntireRow = /^\d+:\d+$/.test(compact);
  return {
    isEntireColumn,
    isEntireRow,
    addressType: isEntireColumn ? "entireColumn" : isEntireRow ? "entireRow" : "range",
    fullGridRowCount: rowCount,
    fullGridColumnCount: columnCount,
  };
}

function normalizeRangeAddressKey(sheetName, address) {
  const rawAddress = String(address || "").replace(/\$/g, "").trim();
  const localAddress = rawAddress.includes("!") ? rawAddress.split("!").pop() : rawAddress;
  return `${String(sheetName || "").replace(/^'|'$/g, "").trim()}!${localAddress}`.toLowerCase();
}

function clonePlain(value) {
  if (value === undefined) return undefined;
  try {
    return JSON.parse(JSON.stringify(value));
  } catch {
    return value;
  }
}

function rememberExcelDataValidation(sheetName, address, input = {}) {
  if (!sheetName || !address) return;
  const key = normalizeRangeAddressKey(sheetName, address);
  if (input.clear) {
    excelDataValidationCache.delete(key);
    return;
  }
  excelDataValidationCache.set(key, {
    rule: clonePlain(input.rule),
    prompt: clonePlain(input.prompt),
    errorAlert: clonePlain(input.errorAlert),
    ignoreBlanks: input.ignoreBlanks,
    cachedAt: new Date().toISOString(),
    source: "office-connector-last-set",
  });
}

function getRememberedExcelDataValidation(sheetName, address) {
  return excelDataValidationCache.get(normalizeRangeAddressKey(sheetName, address))
    || excelDataValidationCache.get(normalizeRangeAddressKey(sheetName, String(address || "").split("!").pop()));
}

function imageBase64FromInput(input = {}) {
  const raw = input.dataUrl || input.base64 || "";
  const text = String(raw || "").trim();
  if (!text) {
    const error = new Error("image base64 or dataUrl is required.");
    error.code = "IMAGE_DATA_REQUIRED";
    throw error;
  }
  const commaIndex = text.indexOf(",");
  const base64 = /^data:image\/[^;]+;base64,/i.test(text) && commaIndex >= 0
    ? text.slice(commaIndex + 1)
    : text;
  if (!base64 || !/^[A-Za-z0-9+/=\s_-]+$/.test(base64)) {
    const error = new Error("image data must be raw base64 or a data:image/*;base64 data URL.");
    error.code = "INVALID_IMAGE_DATA";
    throw error;
  }
  return base64.replace(/\s+/g, "");
}

function applyImageShapeProperties(shape, input = {}, applied = [], unsupported = [], warnings = []) {
  if (typeof input.left === "number") {
    try {
      shape.left = input.left;
      applied.push("left");
    } catch (error) {
      warnings.push(`left: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.top === "number") {
    try {
      shape.top = input.top;
      applied.push("top");
    } catch (error) {
      warnings.push(`top: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.width === "number") {
    try {
      shape.width = input.width;
      applied.push("width");
    } catch (error) {
      warnings.push(`width: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.height === "number") {
    try {
      shape.height = input.height;
      applied.push("height");
    } catch (error) {
      warnings.push(`height: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.lockAspectRatio === "boolean") {
    try {
      shape.lockAspectRatio = input.lockAspectRatio;
      applied.push("lockAspectRatio");
    } catch (error) {
      unsupported.push("lockAspectRatio");
      warnings.push(`lockAspectRatio: ${formatOfficeError(error)}`);
    }
  }
}

function matrixSize(matrix) {
  if (!Array.isArray(matrix)) return null;
  return {
    rows: matrix.length,
    columns: matrix.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
  };
}

function assertMatrixFits(label, matrix, range, input = {}) {
  const size = matrixSize(matrix);
  if (!size) return;
  if (size.rows !== range.rowCount || size.columns !== range.columnCount) {
    const error = new Error(`${label} size ${size.rows}x${size.columns} does not match target range ${range.rowCount}x${range.columnCount}.`);
    error.code = "RANGE_SIZE_MISMATCH";
    error.details = {
      label,
      expectedRows: range.rowCount,
      expectedCols: range.columnCount,
      actualRows: size.rows,
      actualCols: size.columns,
      address: range.address || input.address || "",
      sheetName: input.sheetName || "",
    };
    throw error;
  }
}

function isFilledCell(value, formula, text) {
  return value !== null && value !== undefined && value !== "" || formula !== null && formula !== undefined && formula !== "" || text !== null && text !== undefined && text !== "";
}

function countNonEmptyCells(range) {
  let count = 0;
  for (let rowIndex = 0; rowIndex < range.rowCount; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < range.columnCount; columnIndex += 1) {
      const value = range.values?.[rowIndex]?.[columnIndex];
      const formula = range.formulas?.[rowIndex]?.[columnIndex];
      const text = range.text?.[rowIndex]?.[columnIndex];
      if (isFilledCell(value, formula, text)) count += 1;
    }
  }
  return count;
}

function collectFormulaCells(formulas) {
  const cells = [];
  if (!Array.isArray(formulas)) return cells;
  for (let rowIndex = 0; rowIndex < formulas.length; rowIndex += 1) {
    const row = Array.isArray(formulas[rowIndex]) ? formulas[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
      const formula = row[columnIndex];
      if (typeof formula === "string" && formula.trim() !== "") {
        cells.push({ rowIndex, columnIndex, formula });
      }
    }
  }
  return cells;
}

function writeFormulaCells(range, formulas) {
  const cells = collectFormulaCells(formulas);
  for (const cell of cells) {
    range.getCell(cell.rowIndex, cell.columnIndex).formulas = [[cell.formula]];
  }
  return cells.length;
}

function writeFormulaRanges(sheet, formulaRanges = []) {
  let written = 0;
  for (const item of formulaRanges) {
    if (!item?.address || !Array.isArray(item.formulas)) continue;
    const formulaRange = sheet.getRange(item.address);
    written += writeFormulaCells(formulaRange, item.formulas);
  }
  return written;
}

async function previewWriteRange(range, input) {
  range.load(["address", "values", "formulas", "text", "rowCount", "columnCount"]);
  await range.context.sync();
  if (input.values) assertMatrixFits("values", input.values, range, input);
  if (input.formulas) assertMatrixFits("formulas", input.formulas, range, input);
  const preview = {
    address: range.address,
    rowCount: range.rowCount,
    columnCount: range.columnCount,
    nonEmptyCellCount: countNonEmptyCells(range),
    valuesSize: matrixSize(input.values),
    formulasSize: matrixSize(input.formulas),
    formulaCellCount: collectFormulaCells(input.formulas).length,
    formulaRangeCount: Array.isArray(input.formulaRanges) ? input.formulaRanges.length : 0,
    previewOnly: Boolean(input.previewOnly),
  };
  preview.willOverwrite = preview.nonEmptyCellCount > 0;
  return preview;
}

async function excelWriteRangeConfirmedFast(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (input.values) range.values = input.values;
    if (input.numberFormats) range.numberFormat = input.numberFormats;
    const formulaCellsWritten = writeFormulaCells(range, input.formulas);
    const formulaRangesWritten = writeFormulaRanges(sheet, input.formulaRanges);
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      written: true,
      overwrittenCellCount: null,
      overwriteConfirmed: true,
      formulaCellsWritten,
      formulaRangesWritten,
      fastPath: "confirmed-single-sync",
    };
  });
}

async function excelWriteRange(input) {
  if (!input.previewOnly && input.overwriteConfirmed === true) return excelWriteRangeConfirmedFast(input);
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const preview = await previewWriteRange(range, input);
    if (input.previewOnly) {
      return {
        host: "Excel",
        sheetName: input.sheetName || "active",
        ...preview,
        written: false,
      };
    }
    if (preview.willOverwrite && input.overwriteConfirmed !== true) {
      throw new Error(`Target range contains ${preview.nonEmptyCellCount} non-empty cells. Set overwriteConfirmed=true to write.`);
    }
    if (input.values) range.values = input.values;
    if (input.numberFormats) range.numberFormat = input.numberFormats;
    const formulaCellsWritten = writeFormulaCells(range, input.formulas);
    const formulaRangesWritten = writeFormulaRanges(sheet, input.formulaRanges);
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      written: true,
      overwrittenCellCount: preview.nonEmptyCellCount,
      formulaCellsWritten,
      formulaRangesWritten,
    };
  });
}


function excelUiColumnWidthToOfficeJs(width) {
  if (typeof width !== "number" || !Number.isFinite(width)) return undefined;
  return Math.max(0, width * 7 + 5);
}

function officeJsColumnWidthToExcelUi(width) {
  if (typeof width !== "number" || !Number.isFinite(width)) return undefined;
  return Math.max(0, (width - 5) / 7);
}

function resolveColumnWidth(input = {}) {
  if (typeof input.columnWidth !== "number") return null;
  const unit = input.columnWidthUnit || "excelUi";
  if (unit === "officeJs") return { inputColumnWidth: input.columnWidth, columnWidthUnit: unit, appliedColumnWidth: input.columnWidth };
  if (unit === "auto") return { inputColumnWidth: input.columnWidth, columnWidthUnit: unit, appliedColumnWidth: input.columnWidth };
  return { inputColumnWidth: input.columnWidth, columnWidthUnit: "excelUi", appliedColumnWidth: excelUiColumnWidthToOfficeJs(input.columnWidth) };
}

function rangeLocalAddress(address = "") {
  return String(address || "").split("!").pop().replace(/\$/g, "");
}

function parseColumnName(name = "") {
  let column = 0;
  for (const char of String(name || "").toUpperCase()) {
    if (char < "A" || char > "Z") continue;
    column = column * 26 + (char.charCodeAt(0) - 64);
  }
  return Math.max(0, column - 1);
}

function parseExcelRangeBounds(address = "", rowCount = 1, columnCount = 1) {
  const local = rangeLocalAddress(address);
  const [startRaw, endRaw = startRaw] = local.split(":");
  const startCell = /^([A-Z]+)(\d+)$/i.exec(startRaw || "");
  const endCell = /^([A-Z]+)(\d+)$/i.exec(endRaw || "");
  const startColumnOnly = /^([A-Z]+)$/i.exec(startRaw || "");
  const endColumnOnly = /^([A-Z]+)$/i.exec(endRaw || "");
  const startRowOnly = /^(\d+)$/.exec(startRaw || "");
  const endRowOnly = /^(\d+)$/.exec(endRaw || "");
  if (startCell) {
    const startColumnIndex = parseColumnName(startCell[1]);
    const startRowIndex = Number(startCell[2]) - 1;
    return {
      startColumnIndex,
      endColumnIndex: endCell ? parseColumnName(endCell[1]) : startColumnIndex + columnCount - 1,
      startRowIndex,
      endRowIndex: endCell ? Number(endCell[2]) - 1 : startRowIndex + rowCount - 1,
    };
  }
  if (startColumnOnly) {
    return {
      startColumnIndex: parseColumnName(startColumnOnly[1]),
      endColumnIndex: endColumnOnly ? parseColumnName(endColumnOnly[1]) : parseColumnName(startColumnOnly[1]) + columnCount - 1,
      startRowIndex: 0,
      endRowIndex: Math.max(0, rowCount - 1),
    };
  }
  if (startRowOnly) {
    return {
      startColumnIndex: 0,
      endColumnIndex: Math.max(0, columnCount - 1),
      startRowIndex: Number(startRowOnly[1]) - 1,
      endRowIndex: endRowOnly ? Number(endRowOnly[1]) - 1 : Number(startRowOnly[1]) + rowCount - 2,
    };
  }
  return { startColumnIndex: 0, endColumnIndex: Math.max(0, columnCount - 1), startRowIndex: 0, endRowIndex: Math.max(0, rowCount - 1) };
}

function normalizeColumnToken(token) {
  if (typeof token === "number") return columnNameFromIndex(token);
  return String(token || "").replace(/\$/g, "").trim().toUpperCase();
}

function buildColumnRoleMap(input = {}, bounds = {}) {
  const rules = input.perColumnRules || {};
  const map = new Map();
  const setRole = (columns, role) => {
    const list = Array.isArray(columns) ? columns : typeof columns === "string" ? columns.split(/[,，]/) : [];
    for (const item of list) {
      const col = normalizeColumnToken(item);
      if (col) map.set(col, role);
    }
  };
  setRole(rules.amountColumns || input.amountColumns, "amount");
  setRole(rules.percentColumns || input.percentColumns, "percent");
  setRole(rules.remarkColumns || input.remarkColumns, "remark");
  setRole(rules.textColumns || input.textColumns, "text");
  setRole(rules.projectColumns || rules.itemColumns, "project");
  for (const [key, value] of Object.entries(rules)) {
    if (/^[A-Z]+$/i.test(key) && typeof value === "string") map.set(key.toUpperCase(), value);
  }
  if (!map.size && Number.isFinite(bounds.startColumnIndex)) map.set(columnNameFromIndex(bounds.startColumnIndex), "project");
  return map;
}

function detectColumnRole(columnName, values = [], explicitRole = "") {
  if (explicitRole) return explicitRole;
  const samples = values.map((value) => String(value ?? "").trim()).filter(Boolean);
  const joined = samples.join(" ");
  const numericCount = samples.filter((item) => /^-?[\d,]+(\.\d+)?$/.test(item.replace(/[()]/g, ""))).length;
  if (/备注|说明|注释|原因|调整说明/.test(joined)) return "remark";
  if (/%|比例|率/.test(joined)) return "percent";
  if (/金额|余额|资产|负债|收入|费用|利润|现金|净额|本期|上期|期末|期初/.test(joined) || numericCount >= Math.max(2, samples.length * 0.45)) return "amount";
  if (/项目|科目|名称|类别/.test(joined)) return "project";
  return "text";
}

function textVisualLength(value) {
  const text = String(value ?? "");
  let length = 0;
  for (const char of text) length += /[\u4e00-\u9fff]/.test(char) ? 2 : 1;
  return length;
}

function widthBoundsForRole(role, mode = "report", input = {}) {
  const base = {
    amount: [12, mode === "compact" ? 16 : 18],
    percent: [9, 12],
    remark: [20, mode === "compact" ? 32 : 42],
    project: [18, mode === "compact" ? 30 : 38],
    text: [12, mode === "compact" ? 24 : 32],
  }[role] || [10, 28];
  const min = Number(input.minColumnWidth || base[0]);
  const max = Number(input.maxColumnWidth || base[1]);
  return { minWidth: Math.min(min, max), maxWidth: Math.max(min, max) };
}

function recommendedWidthForColumn(role, maxTextLength, mode = "report", input = {}) {
  const { minWidth, maxWidth } = widthBoundsForRole(role, mode, input);
  const multiplier = role === "amount" ? 1.05 : role === "percent" ? 0.9 : role === "remark" ? 0.82 : 0.9;
  const raw = Math.ceil(maxTextLength * multiplier + 2);
  return Math.max(minWidth, Math.min(maxWidth, raw));
}

function columnValues(matrix, columnIndex, maxRows = 200) {
  const output = [];
  for (let rowIndex = 0; rowIndex < Math.min(matrix.length, maxRows); rowIndex += 1) output.push(matrix[rowIndex]?.[columnIndex]);
  return output;
}

function textMatrixHasHashes(matrix = []) {
  return matrix.some((row) => Array.isArray(row) && row.some((cell) => String(cell || "").includes("###")));
}

function applyExcelBorder(range, style = Excel.BorderLineStyle.continuous, color = "#808080") {
  const borderIds = [
    Excel.BorderIndex.edgeTop,
    Excel.BorderIndex.edgeBottom,
    Excel.BorderIndex.edgeLeft,
    Excel.BorderIndex.edgeRight,
    Excel.BorderIndex.insideHorizontal,
    Excel.BorderIndex.insideVertical,
  ];
  for (const borderId of borderIds) {
    const border = range.format.borders.getItem(borderId);
    border.style = style;
    border.color = color;
  }
}

async function excelFormatRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);

    if (input.fillColor) range.format.fill.color = input.fillColor;
    if (input.fontColor) range.format.font.color = input.fontColor;
    if (input.fontName) range.format.font.name = input.fontName;
    if (typeof input.fontSize === "number") range.format.font.size = input.fontSize;
    if (typeof input.bold === "boolean") range.format.font.bold = input.bold;
    if (input.horizontalAlignment) range.format.horizontalAlignment = input.horizontalAlignment;
    if (input.verticalAlignment) range.format.verticalAlignment = input.verticalAlignment;
    if (typeof input.wrapText === "boolean") range.format.wrapText = input.wrapText;
    if (typeof input.rowHeight === "number") range.format.rowHeight = input.rowHeight;
    const columnWidthInfo = resolveColumnWidth(input);
    if (columnWidthInfo) range.format.columnWidth = columnWidthInfo.appliedColumnWidth;
    if (input.numberFormat) range.numberFormat = input.numberFormat;
    if (input.merge === true) range.merge(false);
    if (input.merge === false || input.unmerge === true) range.unmerge();

    if (input.borderStyle || input.borderColor) {
      const borderIds = [
        Excel.BorderIndex.edgeTop,
        Excel.BorderIndex.edgeBottom,
        Excel.BorderIndex.edgeLeft,
        Excel.BorderIndex.edgeRight,
        Excel.BorderIndex.insideHorizontal,
        Excel.BorderIndex.insideVertical,
      ];
      for (const borderId of borderIds) {
        const border = range.format.borders.getItem(borderId);
        if (input.borderStyle) border.style = input.borderStyle;
        if (input.borderColor) border.color = input.borderColor;
      }
    }

    if (input.autofitColumns) range.format.autofitColumns();
    if (input.autofitRows) range.format.autofitRows();
    if (input.autoFilter) sheet.autoFilter.apply(range);
    if (input.formatAsTable) {
      const table = sheet.tables.add(range, Boolean(input.tableHasHeaders ?? true));
      if (typeof input.tableName === "string" && input.tableName.trim()) table.name = input.tableName.trim();
      if (typeof input.tableStyle === "string" && input.tableStyle.trim()) table.style = input.tableStyle.trim();
    }
    if (Object.prototype.hasOwnProperty.call(input, "freezePanes")) {
      if (input.freezePanes === true) sheet.freezePanes.freezeAt(range);
      else if (input.freezePanes === "none" || input.freezePanes === false) sheet.freezePanes.unfreeze();
    }

    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    const addressInfo = classifyExcelAddress(range.address, range.rowCount, range.columnCount);
    return {
      host: "Excel",
      sheetName: sheetNameFromRangeAddress(range.address) || input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      isEntireColumn: addressInfo.isEntireColumn,
      isEntireRow: addressInfo.isEntireRow,
      addressType: addressInfo.addressType,
      inputColumnWidth: columnWidthInfo?.inputColumnWidth,
      columnWidthUnit: columnWidthInfo?.columnWidthUnit,
      appliedColumnWidth: columnWidthInfo?.appliedColumnWidth,
      formatted: true,
    };
  });
}

function loadTableForSummary(table, warnings = []) {
  try {
    table.load([
      "name",
      "style",
      "showHeaders",
      "showTotals",
      "showBandedRows",
      "showBandedColumns",
      "showFilterButton",
    ]);
  } catch (error) {
    warnings.push(`table.load: ${formatOfficeError(error)}`);
  }
  let range = null;
  try {
    range = table.getRange();
    range.load(["address", "rowCount", "columnCount"]);
  } catch (error) {
    warnings.push(`table.getRange: ${formatOfficeError(error)}`);
  }
  return range;
}

function tableSummary(table, range, sheetName, warnings = []) {
  const rangeAddress = safeReadProperty(range, "address", warnings, "table.range.address");
  const resolvedSheetName = sheetNameFromRangeAddress(rangeAddress) || sheetName || "";
  return {
    name: safeReadProperty(table, "name", warnings, "table.name"),
    sheetName: resolvedSheetName,
    range: rangeAddress,
    rowCount: safeReadProperty(range, "rowCount", warnings, "table.range.rowCount"),
    columnCount: safeReadProperty(range, "columnCount", warnings, "table.range.columnCount"),
    style: safeReadProperty(table, "style", warnings, "table.style"),
    showHeaders: safeReadProperty(table, "showHeaders", warnings, "table.showHeaders"),
    showTotals: safeReadProperty(table, "showTotals", warnings, "table.showTotals"),
    showBandedRows: safeReadProperty(table, "showBandedRows", warnings, "table.showBandedRows"),
    showBandedColumns: safeReadProperty(table, "showBandedColumns", warnings, "table.showBandedColumns"),
    showFilterButton: safeReadProperty(table, "showFilterButton", warnings, "table.showFilterButton"),
  };
}

async function excelListTables(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    activeSheet.load("name");
    const tableEntries = [];
    if (input.sheetName) {
      const sheet = context.workbook.worksheets.getItem(input.sheetName);
      sheet.load("name");
      const tables = sheet.tables;
      tables.load("items");
      await context.sync();
      for (const table of tables.items || []) {
        tableEntries.push({ table, range: loadTableForSummary(table, warnings), sheetName: sheet.name });
      }
      await context.sync();
    } else {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      for (const sheet of sheets.items || []) {
        try {
          sheet.tables.load("items");
        } catch (error) {
          warnings.push(`${sheet.name}.tables: ${formatOfficeError(error)}`);
        }
      }
      await context.sync();
      for (const sheet of sheets.items || []) {
        for (const table of sheet.tables.items || []) {
          tableEntries.push({ table, range: loadTableForSummary(table, warnings), sheetName: sheet.name });
        }
      }
      await context.sync();
    }
    return {
      host: "Excel",
      activeSheetName: activeSheet.name,
      tableCount: tableEntries.length,
      tables: tableEntries.map((entry) => tableSummary(entry.table, entry.range, entry.sheetName, warnings)),
      warnings,
    };
  });
}

async function findExcelTable(context, input, warnings = []) {
  const tableName = String(input.tableName || "").trim();
  if (!tableName) throw new Error("tableName is required.");
  if (input.sheetName) {
    const sheet = context.workbook.worksheets.getItem(input.sheetName);
    sheet.load("name");
    const table = sheet.tables.getItem(tableName);
    return { sheet, table };
  }
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();
  for (const sheet of sheets.items || []) {
    try {
      const maybe = sheet.tables.getItemOrNullObject
        ? sheet.tables.getItemOrNullObject(tableName)
        : sheet.tables.getItem(tableName);
      maybe.load(["name"]);
      await context.sync();
      if (!maybe.isNullObject) return { sheet, table: maybe };
    } catch (error) {
      warnings.push(`${sheet.name}.${tableName}: ${formatOfficeError(error)}`);
    }
  }
  const error = new Error(`Table not found: ${tableName}`);
  error.code = "TABLE_NOT_FOUND";
  error.details = { tableName, sheetName: input.sheetName || "" };
  throw error;
}

async function excelAddTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const table = sheet.tables.add(range, input.hasHeaders !== false);
    if (typeof input.tableName === "string" && input.tableName.trim()) table.name = input.tableName.trim();
    if (typeof input.style === "string" && input.style.trim()) table.style = input.style.trim();
    sheet.load("name");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    return {
      host: "Excel",
      added: true,
      table: tableSummary(table, tableRange, sheet.name, warnings),
      warnings,
    };
  });
}

async function excelFormatTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const { sheet, table } = await findExcelTable(context, input, warnings);
    sheet.load("name");
    trySet(table, "style", input.style, warnings, "table.style");
    trySet(table, "showHeaders", input.showHeaders, warnings, "table.showHeaders");
    trySet(table, "showTotals", input.showTotals, warnings, "table.showTotals");
    trySet(table, "showBandedRows", input.showBandedRows, warnings, "table.showBandedRows");
    trySet(table, "showBandedColumns", input.showBandedColumns, warnings, "table.showBandedColumns");
    trySet(table, "showFilterButton", input.showFilterButton, warnings, "table.showFilterButton");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    return {
      host: "Excel",
      formatted: true,
      table: tableSummary(table, tableRange, sheet.name, warnings),
      warnings,
      applied: Object.keys(input || {}).filter((key) => !["sessionId", "sheetName", "tableName"].includes(key)),
    };
  });
}

async function excelDeleteTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const { sheet, table } = await findExcelTable(context, input, warnings);
    sheet.load("name");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    const before = tableSummary(table, tableRange, sheet.name, warnings);
    if (input.clearData === true) {
      if (tableRange) tableRange.clear(Excel.ClearApplyTo?.all || "All");
      if (typeof table.delete === "function") table.delete();
      else warnings.push("table.delete unavailable after clearing data");
    } else if (typeof table.convertToRange === "function") {
      table.convertToRange();
    } else if (typeof table.delete === "function") {
      table.delete();
      warnings.push("table.convertToRange unavailable; table object deleted through delete(), verify data was preserved by this Office host.");
    } else {
      throw new Error("Excel table delete/convert API is unavailable in this Office host.");
    }
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      tableName: input.tableName,
      sheetName: sheet.name,
      clearData: Boolean(input.clearData),
      preservedData: input.clearData !== true,
      before,
      warnings,
    };
  });
}

function normalizeEnumValue(value, fallback) {
  if (value === undefined || value === null || value === "") return fallback;
  return value;
}

async function excelAddComment(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address).getCell(0, 0);
    sheet.load("name");
    range.load("address");
    await context.sync();
    const targetAddress = range.address || `${sheet.name}!${input.address}`;
    if (!context.workbook.comments || typeof context.workbook.comments.add !== "function") {
      throw new Error("Excel comments API is unavailable in this Office host. Please update Office or use a newer Excel API requirement set.");
    }
    context.workbook.comments.add(targetAddress, input.text || "");
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: targetAddress,
      commented: true,
    };
  });
}

async function excelAddImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes || typeof sheet.shapes.addImage !== "function") {
      return {
        host: "Excel",
        inserted: false,
        unsupported: ["shapes.addImage"],
        warnings: ["Excel image shapes are unavailable in this Office host."],
      };
    }
    const imageBase64 = imageBase64FromInput(input);
    const shape = sheet.shapes.addImage(imageBase64);
    if (typeof input.name === "string" && input.name.trim()) {
      shape.name = input.name.trim();
      applied.push("name");
    }
    if (input.address) {
      try {
        const anchor = sheet.getRange(input.address).getCell(0, 0);
        anchor.load(["left", "top", "address"]);
        await context.sync();
        shape.left = anchor.left;
        shape.top = anchor.top;
        applied.push("address");
      } catch (error) {
        warnings.push(`address anchor: ${formatOfficeError(error)}`);
      }
    }
    applyImageShapeProperties(shape, input, applied, unsupported, warnings);
    if (input.selectInserted && typeof shape.select === "function") {
      try {
        shape.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    return {
      host: "Excel",
      inserted: true,
      image: true,
      sheetName: sheet.name,
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
      selected: Boolean(input.selectInserted),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function excelFormatImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes) {
      return {
        host: "Excel",
        formatted: false,
        unsupported: ["shapes"],
        warnings: ["Excel shapes are unavailable in this Office host."],
      };
    }
    const name = String(input.name || "").trim();
    if (!name) {
      const error = new Error("name is required to format an Excel image.");
      error.code = "IMAGE_NAME_REQUIRED";
      throw error;
    }
    const shape = sheet.shapes.getItem(name);
    applyImageShapeProperties(shape, input, applied, unsupported, warnings);
    if (typeof input.newName === "string" && input.newName.trim()) {
      shape.name = input.newName.trim();
      applied.push("newName");
    }
    if (input.select && typeof shape.select === "function") {
      try {
        shape.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    return {
      host: "Excel",
      formatted: true,
      image: true,
      sheetName: sheet.name,
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
      selected: Boolean(input.select),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function excelDeleteImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes) {
      return {
        host: "Excel",
        deleted: false,
        unsupported: ["shapes"],
        warnings: ["Excel shapes are unavailable in this Office host."],
      };
    }
    const name = String(input.name || "").trim();
    if (!name) {
      const error = new Error("name is required to delete an Excel image.");
      error.code = "IMAGE_NAME_REQUIRED";
      throw error;
    }
    const shape = sheet.shapes.getItem(name);
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    const before = {
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
    };
    if (typeof shape.delete !== "function") {
      return {
        host: "Excel",
        deleted: false,
        sheetName: sheet.name,
        name,
        before,
        unsupported: ["shape.delete"],
        warnings: ["Excel shape.delete is unavailable in this Office host."],
      };
    }
    shape.delete();
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      image: true,
      sheetName: sheet.name,
      name,
      before,
      warnings,
    };
  });
}

async function excelClearRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const applyTo = normalizeEnumValue(input.applyTo, Excel.ClearApplyTo?.all || "All");
    range.clear(applyTo);
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      cleared: true,
      applyTo,
    };
  });
}

async function excelInsertRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const shift = input.shift === "Right"
      ? Excel.InsertShiftDirection?.right || "Right"
      : Excel.InsertShiftDirection?.down || "Down";
    const inserted = range.insert(shift);
    inserted.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: inserted.address,
      rowCount: inserted.rowCount,
      columnCount: inserted.columnCount,
      inserted: true,
      shift: input.shift,
    };
  });
}

async function excelDeleteRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const shift = input.shift === "Left"
      ? Excel.DeleteShiftDirection?.left || "Left"
      : Excel.DeleteShiftDirection?.up || "Up";
    range.delete(shift);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: input.address,
      deleted: true,
      shift: input.shift,
    };
  });
}

async function excelSetDataValidation(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (!range.dataValidation) {
      throw new Error("Excel data validation API is unavailable in this Office host. Please update Office or use a newer Excel API requirement set.");
    }
    if (input.clear) {
      range.dataValidation.clear();
    } else {
      if (input.rule) range.dataValidation.rule = input.rule;
      if (input.prompt) range.dataValidation.prompt = input.prompt;
      if (input.errorAlert) range.dataValidation.errorAlert = input.errorAlert;
      if (typeof input.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = input.ignoreBlanks;
    }
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    rememberExcelDataValidation(sheet.name, range.address, input);
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      dataValidationSet: !input.clear,
      dataValidationCleared: Boolean(input.clear),
      validation: input.clear
        ? null
        : {
            rule: clonePlain(input.rule),
            prompt: clonePlain(input.prompt),
            errorAlert: clonePlain(input.errorAlert),
            ignoreBlanks: input.ignoreBlanks,
            source: "input",
          },
    };
  });
}

async function excelGetDataValidation(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (!range.dataValidation) {
      return {
        host: "Excel",
        sheetName: input.sheetName || "active",
        address: input.address,
        validation: null,
        warnings: ["Excel data validation API is unavailable in this Office host."],
      };
    }
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    try {
      range.dataValidation.load("rule,prompt,errorAlert,ignoreBlanks,valid");
    } catch (error) {
      warnings.push(`dataValidation.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    const hostValidation = {
      rule: safeReadProperty(range.dataValidation, "rule", warnings, "dataValidation.rule"),
      prompt: safeReadProperty(range.dataValidation, "prompt", warnings, "dataValidation.prompt"),
      errorAlert: safeReadProperty(range.dataValidation, "errorAlert", warnings, "dataValidation.errorAlert"),
      ignoreBlanks: safeReadProperty(range.dataValidation, "ignoreBlanks", warnings, "dataValidation.ignoreBlanks"),
      valid: safeReadProperty(range.dataValidation, "valid", warnings, "dataValidation.valid"),
    };
    let jsonValidation = null;
    try {
      if (typeof range.dataValidation.toJSON === "function") {
        jsonValidation = range.dataValidation.toJSON();
      }
    } catch (error) {
      warnings.push(`dataValidation.toJSON: ${formatOfficeError(error)}`);
    }
    const cachedValidation = getRememberedExcelDataValidation(sheet.name, range.address)
      || getRememberedExcelDataValidation(sheet.name, input.address);
    const hasHostRule = hostValidation.rule && Object.keys(hostValidation.rule || {}).length > 0;
    const validation = {
      ...hostValidation,
      ...(jsonValidation || {}),
    };
    if (!hasHostRule && cachedValidation?.rule) {
      validation.rule = clonePlain(cachedValidation.rule);
      validation.prompt = validation.prompt || clonePlain(cachedValidation.prompt);
      validation.errorAlert = validation.errorAlert || clonePlain(cachedValidation.errorAlert);
      if (validation.ignoreBlanks === undefined) validation.ignoreBlanks = cachedValidation.ignoreBlanks;
      validation.cached = true;
      validation.cacheSource = cachedValidation.source;
      warnings.push("dataValidation.rule was not returned by Office.js; using the last rule set by Connector Suite DSH for this range.");
    }
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      validation,
      warnings,
    };
  });
}

function addressMatchesSheet(address, sheetName) {
  if (!sheetName) return true;
  const prefix = String(address || "").split("!")[0].replace(/^'|'$/g, "");
  return prefix === sheetName;
}

function rangeContainsAddress(rangeAddress, cellAddress) {
  if (!rangeAddress) return true;
  const parsed = parseWorksheetAddress(rangeAddress);
  const localRange = String(rangeAddress).split("!").pop().replace(/\$/g, "");
  const [startRaw, endRaw = startRaw] = localRange.split(":");
  const start = parseWorksheetAddress(startRaw);
  const end = parseWorksheetAddress(endRaw);
  const cell = parseWorksheetAddress(String(cellAddress).split("!").pop());
  const minRow = Math.min(start.startRowIndex, end.startRowIndex);
  const maxRow = Math.max(start.startRowIndex, end.startRowIndex);
  const minCol = Math.min(start.startColumnIndex, end.startColumnIndex);
  const maxCol = Math.max(start.startColumnIndex, end.startColumnIndex);
  return cell.startRowIndex >= minRow && cell.startRowIndex <= maxRow && cell.startColumnIndex >= minCol && cell.startColumnIndex <= maxCol;
}

async function excelListComments(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    if (!context.workbook.comments || typeof context.workbook.comments.load !== "function") {
      return { host: "Excel", count: 0, comments: [], warnings: ["Excel comments API is unavailable in this Office host."] };
    }
    const comments = context.workbook.comments;
    comments.load("items");
    await context.sync();
    const items = comments.items || [];
    const locations = new Map();
    for (const comment of items) {
      try {
        comment.load(["content", "authorName", "creationDate"]);
      } catch (error) {
        warnings.push(`comment.load: ${formatOfficeError(error)}`);
      }
      try {
        const location = typeof comment.getLocation === "function" ? comment.getLocation() : null;
        if (location) {
          locations.set(comment, location);
          location.load(["address"]);
        }
      } catch (error) {
        warnings.push(`comment.getLocation: ${formatOfficeError(error)}`);
      }
    }
    await context.sync();
    const commentsOut = [];
    for (let index = 0; index < items.length; index += 1) {
      const comment = items[index];
      const location = locations.get(comment);
      const address = safeReadProperty(location, "address", warnings, `comment ${index}.address`) || "";
      if (!addressMatchesSheet(address, input.sheetName)) continue;
      if (input.address && !rangeContainsAddress(input.address, address)) continue;
      commentsOut.push({
        index,
        address,
        text: safeReadProperty(comment, "content", warnings, `comment ${index}.content`),
        author: safeReadProperty(comment, "authorName", warnings, `comment ${index}.authorName`),
        creationDate: safeReadProperty(comment, "creationDate", warnings, `comment ${index}.creationDate`),
      });
    }
    return {
      host: "Excel",
      sheetName: input.sheetName || "",
      count: commentsOut.length,
      comments: commentsOut,
      warnings,
    };
  });
}

async function excelReadUsedRange(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getUsedRangeOrNullObject
      ? sheet.getUsedRangeOrNullObject()
      : sheet.getUsedRange();
    sheet.load("name");
    range.load(["address", "values", "text", "rowCount", "columnCount"]);
    if (input.includeFormulas) range.load("formulas");
    const loadedBorders = input.includeFormats ? loadRangeFormats(range, warnings) : {};
    await context.sync();
    if (range.isNullObject) {
      return { host: "Excel", sheetName: sheet.name, address: "", rowCount: 0, columnCount: 0, values: [], text: [], formulas: [], warnings };
    }
    const output = {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      text: range.text,
    };
    if (input.includeFormulas) output.formulas = range.formulas;
    if (input.includeFormats) {
      output.formats = readRangeFormats(range, loadedBorders, warnings);
      output.format = output.formats;
    }
    if (warnings.length) output.formatWarnings = warnings;
    return output;
  });
}

function matchCellText(cell, query, options = {}) {
  const haystack = String(cell ?? "");
  const needle = String(query ?? "");
  const source = options.matchCase ? haystack : haystack.toLowerCase();
  const target = options.matchCase ? needle : needle.toLowerCase();
  return options.matchEntireCell ? source === target : source.includes(target);
}

async function excelFindCells(input) {
  return Excel.run(async (context) => {
    const query = String(input.query || "");
    if (!query) throw new Error("query is required.");
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getUsedRangeOrNullObject
      ? sheet.getUsedRangeOrNullObject()
      : sheet.getUsedRange();
    sheet.load("name");
    range.load(["address", "values", "formulas", "text", "rowCount", "columnCount"]);
    await context.sync();
    if (range.isNullObject) {
      return { host: "Excel", sheetName: sheet.name, query, matchedCount: 0, matches: [], warnings: ["Worksheet used range is empty."] };
    }
    const searchIn = input.searchIn || "values";
    const sourceMatrix = searchIn === "formulas" ? range.formulas : searchIn === "text" ? range.text : range.values;
    const origin = parseWorksheetAddress(range.address);
    const maxResults = Math.max(1, Math.floor(input.maxResults || 100));
    const matches = [];
    for (let rowIndex = 0; rowIndex < range.rowCount; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < range.columnCount; columnIndex += 1) {
        const candidate = sourceMatrix?.[rowIndex]?.[columnIndex];
        if (!matchCellText(candidate, query, input)) continue;
        const absoluteRow = origin.startRowIndex + rowIndex;
        const absoluteColumn = origin.startColumnIndex + columnIndex;
        const localAddress = cellAddressFromIndexes(absoluteRow, absoluteColumn);
        matches.push({
          address: `${sheet.name}!${localAddress}`,
          value: range.values?.[rowIndex]?.[columnIndex],
          formula: range.formulas?.[rowIndex]?.[columnIndex],
          text: range.text?.[rowIndex]?.[columnIndex],
          rowIndex: absoluteRow,
          columnIndex: absoluteColumn,
        });
      }
    }
    return {
      host: "Excel",
      sheetName: sheet.name,
      query,
      searchIn,
      matchedCount: matches.length,
      matches: matches.slice(0, maxResults),
      truncated: matches.length > maxResults,
      usedRangeAddress: range.address,
    };
  });
}

function applyExcelFormatToRange(range, sheet, input = {}) {
  if (input.fillColor) range.format.fill.color = input.fillColor;
  if (input.fontColor) range.format.font.color = input.fontColor;
  if (input.fontName) range.format.font.name = input.fontName;
  if (typeof input.fontSize === "number") range.format.font.size = input.fontSize;
  if (typeof input.bold === "boolean") range.format.font.bold = input.bold;
  if (input.horizontalAlignment) range.format.horizontalAlignment = input.horizontalAlignment;
  if (input.verticalAlignment) range.format.verticalAlignment = input.verticalAlignment;
  if (typeof input.wrapText === "boolean") range.format.wrapText = input.wrapText;
  if (typeof input.rowHeight === "number") range.format.rowHeight = input.rowHeight;
  const columnWidthInfo = resolveColumnWidth(input);
  if (columnWidthInfo) range.format.columnWidth = columnWidthInfo.appliedColumnWidth;
  if (input.numberFormat) range.numberFormat = input.numberFormat;
  if (input.merge === true) range.merge(false);
  if (input.merge === false || input.unmerge === true) range.unmerge();
  if (input.borderStyle || input.borderColor) {
    const borderIds = [
      Excel.BorderIndex.edgeTop,
      Excel.BorderIndex.edgeBottom,
      Excel.BorderIndex.edgeLeft,
      Excel.BorderIndex.edgeRight,
      Excel.BorderIndex.insideHorizontal,
      Excel.BorderIndex.insideVertical,
    ];
    for (const borderId of borderIds) {
      const border = range.format.borders.getItem(borderId);
      if (input.borderStyle) border.style = input.borderStyle;
      if (input.borderColor) border.color = input.borderColor;
    }
  }
  if (input.autofitColumns) range.format.autofitColumns();
  if (input.autofitRows) range.format.autofitRows();
  if (input.autoFilter) sheet.autoFilter.apply(range);
  if (Object.prototype.hasOwnProperty.call(input, "freezePanes")) {
    if (input.freezePanes === true) sheet.freezePanes.freezeAt(range);
    else if (input.freezePanes === "none" || input.freezePanes === false) sheet.freezePanes.unfreeze();
  }
}

async function excelGetColumnWidths(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.load("name");
    await context.sync();
    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const columns = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const columnName = columnNameFromIndex(absoluteColumn);
      const columnRange = sheet.getRange(`${columnName}:${columnName}`);
      columnRange.format.load(["columnWidth"]);
      try { columnRange.load(["columnHidden"]); } catch { /* host dependent */ }
      columns.push({ columnName, columnRange });
    }
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      columns: columns.map(({ columnName, columnRange }) => ({
        column: columnName,
        width: columnRange.format.columnWidth,
        excelUiWidth: officeJsColumnWidthToExcelUi(columnRange.format.columnWidth),
        hidden: Boolean(columnRange.columnHidden),
        address: `${sheet.name}!${columnName}:${columnName}`,
      })),
    };
  });
}

async function excelAutofitColumns(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount", "values", "text"]);
    sheet.load("name");
    await context.sync();
    range.format.autofitColumns();
    await context.sync();
    const mode = input.mode || "report";
    const sampleRows = Math.max(1, Math.floor(input.sampleRows || 200));
    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const roleMap = buildColumnRoleMap(input, bounds);
    const summaries = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const column = columnNameFromIndex(absoluteColumn);
      const values = columnValues(range.text || range.values || [], offset, sampleRows);
      const sampledMaxTextLength = values.reduce((max, value) => Math.max(max, textVisualLength(value)), 0);
      const detectedRole = detectColumnRole(column, values, roleMap.get(column));
      const widthRules = widthBoundsForRole(detectedRole, mode, input);
      const recommendedWidth = recommendedWidthForColumn(detectedRole, sampledMaxTextLength, mode, input);
      const columnRange = sheet.getRange(`${column}:${column}`);
      const appliedOfficeWidth = excelUiColumnWidthToOfficeJs(recommendedWidth);
      columnRange.format.columnWidth = appliedOfficeWidth;
      if (detectedRole === "remark" || detectedRole === "project" || detectedRole === "text") columnRange.format.wrapText = true;
      summaries.push({
        column,
        detectedRole,
        sampledMaxTextLength,
        minWidth: widthRules.minWidth,
        maxWidth: widthRules.maxWidth,
        appliedWidth: recommendedWidth,
        appliedOfficeJsWidth: appliedOfficeWidth,
        warnings: [],
      });
    }
    await context.sync();
    range.load(["text"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      mode,
      formatted: true,
      hasHashes: textMatrixHasHashes(range.text || []),
      columns: summaries,
      warnings: textMatrixHasHashes(range.text || []) ? ["Display text still contains ### after autofit; consider increasing maxColumnWidth for amount columns."] : [],
    };
  });
}

function normalizeReportPresetInput(input = {}) {
  return {
    ...input,
    rangeAddress: input.range || input.address,
    style: input.style || "formal",
    tableType: input.tableType || "generic_report_table",
  };
}

function applyReportNumberFormat(range, role) {
  if (role === "amount") range.numberFormat = [["#,##0.00;[Red](#,##0.00);–"]];
  if (role === "percent") range.numberFormat = [["0.00%"]];
}

async function excelApplyReportTablePreset(input = {}) {
  return Excel.run(async (context) => {
    const options = normalizeReportPresetInput(input);
    if (!options.rangeAddress) throw new Error("range is required.");
    const sheet = options.sheetName ? context.workbook.worksheets.getItem(options.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(options.rangeAddress);
    range.load(["address", "rowCount", "columnCount", "values", "text"]);
    sheet.load("name");
    await context.sync();

    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const startRow = bounds.startRowIndex + 1;
    const endRow = bounds.endRowIndex + 1;
    const startCol = columnNameFromIndex(bounds.startColumnIndex);
    const endCol = columnNameFromIndex(bounds.endColumnIndex);
    const headerRow = Number(options.headerRow || startRow + 1);
    const titleRow = Number(options.titleRow || startRow);
    const totalRow = Number(options.totalRow || endRow);
    const bodyStartRow = headerRow + 1;
    const bodyEndRow = Math.max(bodyStartRow, totalRow - 1);
    const warnings = [];

    range.format.font.name = "宋体";
    range.format.font.size = options.style === "compact" ? 9 : 10.5;
    range.format.verticalAlignment = Excel.VerticalAlignment.center;
    applyExcelBorder(range, Excel.BorderLineStyle.continuous, "#808080");

    const titleRange = sheet.getRange(`${startCol}${titleRow}:${endCol}${titleRow}`);
    titleRange.merge(false);
    titleRange.format.font.name = "宋体";
    titleRange.format.font.size = options.style === "compact" ? 12 : 14;
    titleRange.format.font.bold = true;
    titleRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
    titleRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    titleRange.format.rowHeight = 24;

    const headerRange = sheet.getRange(`${startCol}${headerRow}:${endCol}${headerRow}`);
    headerRange.format.fill.color = "#D9EAF7";
    headerRange.format.font.bold = true;
    headerRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
    headerRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    headerRange.format.wrapText = true;
    headerRange.format.rowHeight = 30;

    if (bodyStartRow <= endRow) {
      const bodyRange = sheet.getRange(`${startCol}${bodyStartRow}:${endCol}${endRow}`);
      bodyRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    }

    const totalRange = sheet.getRange(`${startCol}${totalRow}:${endCol}${totalRow}`);
    totalRange.format.font.bold = true;
    totalRange.format.fill.color = "#EAF2F8";

    const roleMap = buildColumnRoleMap(options, bounds);
    const columnSummaries = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const column = columnNameFromIndex(absoluteColumn);
      const values = columnValues(range.text || range.values || [], offset, Number(options.sampleRows || 200));
      const role = detectColumnRole(column, values, roleMap.get(column));
      const columnRange = sheet.getRange(`${column}${bodyStartRow}:${column}${endRow}`);
      if (role === "amount") {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.right;
        columnRange.numberFormat = [["#,##0.00;[Red](#,##0.00);–"]];
      } else if (role === "percent") {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
        columnRange.numberFormat = [["0.00%"]];
      } else {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.left;
      }
      if (["remark", "project", "text"].includes(role)) columnRange.format.wrapText = true;
      columnSummaries.push({ column, detectedRole: role, sampledMaxTextLength: values.reduce((max, value) => Math.max(max, textVisualLength(value)), 0) });
    }

    range.format.autofitColumns();
    await context.sync();

    const widthResult = [];
    for (const summary of columnSummaries) {
      const width = recommendedWidthForColumn(summary.detectedRole, summary.sampledMaxTextLength, options.style === "compact" ? "compact" : "report", options);
      const columnRange = sheet.getRange(`${summary.column}:${summary.column}`);
      columnRange.format.columnWidth = excelUiColumnWidthToOfficeJs(width);
      widthResult.push({ ...summary, appliedWidth: width, appliedOfficeJsWidth: excelUiColumnWidthToOfficeJs(width) });
    }
    range.format.autofitRows();
    await context.sync();
    range.load(["text"]);
    await context.sync();
    const hasHashes = textMatrixHasHashes(range.text || []);
    if (hasHashes) warnings.push("Display text contains ### after report preset; increase maxColumnWidth for amount columns or inspect merged cells.");
    return {
      host: "Excel",
      sheetName: sheet.name,
      presetApplied: true,
      tableType: options.tableType,
      style: options.style,
      usedRange: range.address,
      hasHashes,
      columnsAdjusted: widthResult,
      warnings,
      recommendedManualChecks: [
        "检查打印分页和页边距是否符合报告模板。",
        "检查金额列是否需要隐藏小数或按万元单位展示。",
        "检查长备注是否需要人工换行以适配 Word 粘贴。",
      ],
    };
  });
}

async function verifyExcelWriteRanges(context, verifyRanges = []) {
  const entries = [];
  for (const item of verifyRanges) {
    if (!item?.address) continue;
    const sheet = item.sheetName
      ? context.workbook.worksheets.getItem(item.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(item.address);
    const includeValues = item.includeValues !== false;
    const includeFormulas = item.includeFormulas !== false;
    const fields = ["address", "rowCount", "columnCount"];
    if (includeValues) fields.push("values");
    if (includeFormulas) fields.push("formulas");
    if (item.includeText === true) fields.push("text");
    if (item.includeNumberFormats === true) fields.push("numberFormat");
    range.load(fields);
    sheet.load("name");
    const formatWarnings = [];
    const loadedBorders = item.includeFormats === true ? loadRangeFormats(range, formatWarnings) : {};
    entries.push({ item, sheet, range, includeValues, includeFormulas, formatWarnings, loadedBorders });
  }
  await context.sync();
  return entries.map(({ item, sheet, range, includeValues, includeFormulas, formatWarnings, loadedBorders }) => {
    const output = {
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
    };
    if (includeValues) output.values = range.values;
    if (includeFormulas) output.formulas = range.formulas;
    if (item.includeText === true) output.text = range.text;
    if (item.includeNumberFormats === true) output.numberFormats = range.numberFormat;
    if (item.includeFormats === true) {
      output.formats = readRangeFormats(range, loadedBorders, formatWarnings);
      if (formatWarnings.length) output.formatWarnings = formatWarnings;
    }
    return output;
  });
}

async function excelWriteBlocksConfirmedFast(input = {}) {
  return Excel.run(async (context) => {
    const blocks = Array.isArray(input.blocks) ? input.blocks : [];
    const allConfirmed = blocks.every((block) => block?.overwriteConfirmed === true || input.overwriteConfirmed === true);
    const fastPath = allConfirmed ? "confirmed-batch" : "safe-batch";
    const results = [];
    const entries = [];
    for (let index = 0; index < blocks.length; index += 1) {
      const block = blocks[index] || {};
      const result = {
        index,
        type: "block",
        sheetName: block.sheetName || "active",
        address: block.address || "",
        ok: false,
        written: false,
        formatted: false,
        dataValidationSet: false,
        commented: false,
      };
      try {
        const sheet = block.sheetName
          ? context.workbook.worksheets.getItem(block.sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(block.address);
        sheet.load("name");
        range.load(["address", "rowCount", "columnCount"]);
        const confirmed = block.overwriteConfirmed === true || input.overwriteConfirmed === true;
        if (!confirmed) range.load(["values", "formulas", "text"]);
        entries.push({ block, result, sheet, range, confirmed });
      } catch (error) {
        result.error = { code: error.code || "BLOCK_FAILED", message: formatOfficeError(error), details: error.details || null };
        results.push(result);
        if (input.continueOnError !== true) return { host: "Excel", blockCount: blocks.length, processedBlockCount: results.length, blocksOk: false, fastPath, results };
      }
    }

    try {
      await context.sync();
    } catch (error) {
      const details = { code: error.code || "BATCH_PREPARE_FAILED", message: formatOfficeError(error), details: error.details || null };
      for (const entry of entries) {
        entry.result.error = details;
        results.push(entry.result);
      }
      return { host: "Excel", blockCount: blocks.length, processedBlockCount: results.length, blocksOk: false, fastPath, results };
    }

    for (const entry of entries) {
      const { block, result, sheet, range, confirmed } = entry;
      try {
        if (!confirmed) {
          const nonEmptyCellCount = countNonEmptyCells(range);
          if (nonEmptyCellCount > 0) {
            const error = new Error(`Target range contains ${nonEmptyCellCount} non-empty cells. Set overwriteConfirmed=true to write.`);
            error.code = "TARGET_RANGE_NOT_EMPTY";
            error.details = { sheetName: block.sheetName || "", address: block.address, nonEmptyCellCount };
            throw error;
          }
        }
        if (block.values) {
          assertMatrixFits("values", block.values, range, block);
          range.values = block.values;
          result.written = true;
        }
        if (block.numberFormats) range.numberFormat = block.numberFormats;
        if (block.formulas) assertMatrixFits("formulas", block.formulas, range, block);
        const formulaCellsWritten = writeFormulaCells(range, block.formulas);
        const formulaRangesWritten = writeFormulaRanges(sheet, block.formulaRanges);
        if (formulaCellsWritten || formulaRangesWritten) result.written = true;
        if (block.format) {
          applyExcelFormatToRange(range, sheet, block.format);
          result.formatted = true;
        }
        if (block.autofitColumns === true) {
          range.format.autofitColumns();
          result.autofitColumns = true;
        }
        if (block.autofitRows === true) {
          range.format.autofitRows();
          result.autofitRows = true;
        }
        if (block.dataValidation) {
          if (!range.dataValidation) throw new Error("Excel data validation API is unavailable in this Office host.");
          if (block.dataValidation.clear) {
            range.dataValidation.clear();
          } else {
            if (block.dataValidation.rule) range.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) range.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) range.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
          result.dataValidationSet = !block.dataValidation.clear;
          result.dataValidationCleared = Boolean(block.dataValidation.clear);
          rememberExcelDataValidation(sheet.name, range.address, block.dataValidation);
        }
        if (block.comment) {
          if (!context.workbook.comments || typeof context.workbook.comments.add !== "function") throw new Error("Excel comments API is unavailable in this Office host.");
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(range.address, commentText);
          result.commented = true;
        }
        result.ok = true;
        result.sheetName = sheet.name;
        result.address = range.address;
        result.rowCount = range.rowCount;
        result.columnCount = range.columnCount;
        result.formulaCellsWritten = formulaCellsWritten;
        result.formulaRangesWritten = formulaRangesWritten;
      } catch (error) {
        result.ok = false;
        result.error = { code: error.code || "BLOCK_FAILED", message: formatOfficeError(error), details: error.details || null };
        if (input.continueOnError !== true) {
          results.push(result);
          break;
        }
      }
      results.push(result);
    }

    let verification = null;
    if (results.some((result) => result.ok)) {
      try {
        await context.sync();
      } catch (error) {
        const details = { code: error.code || "BATCH_COMMIT_FAILED", message: formatOfficeError(error), details: error.details || null };
        for (const result of results) {
          if (result.ok) {
            result.ok = false;
            result.error = details;
          }
        }
      }
      if (Array.isArray(input.verifyRanges) && input.verifyRanges.length > 0 && results.some((result) => result.ok)) {
        try {
          verification = { ok: true, ranges: await verifyExcelWriteRanges(context, input.verifyRanges) };
        } catch (error) {
          verification = {
            ok: false,
            ranges: [],
            error: { code: error.code || "VERIFICATION_FAILED", message: formatOfficeError(error), details: error.details || null },
          };
        }
      }
    }
    const blocksOk = results.length === blocks.length
      && results.every((item) => item.ok)
      && verification?.ok !== false;
    return {
      host: "Excel",
      blockCount: blocks.length,
      processedBlockCount: results.length,
      blocksOk,
      fastPath,
      results,
      ...(verification ? { verification } : {}),
    };
  });
}

async function excelWriteBlocks(input = {}) {
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
  if (blocks.length > 0 && blocks.every((block) => block?.address)) return excelWriteBlocksConfirmedFast(input);
  return Excel.run(async (context) => {
    if (blocks.length === 0) throw new Error("blocks is required and must contain at least one block.");
    const results = [];
    for (let index = 0; index < blocks.length; index += 1) {
      const block = blocks[index] || {};
      const result = {
        index,
        type: "block",
        sheetName: block.sheetName || "active",
        address: block.address || "",
        ok: false,
        written: false,
        formatted: false,
        dataValidationSet: false,
        commented: false,
      };
      try {
        if (!block.address) throw new Error("block.address is required.");
        const sheet = block.sheetName
          ? context.workbook.worksheets.getItem(block.sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        sheet.load("name");
        const range = sheet.getRange(block.address);
        const preview = await previewWriteRange(range, {
          ...block,
          sheetName: block.sheetName,
          overwriteConfirmed: block.overwriteConfirmed ?? input.overwriteConfirmed,
        });
        if (preview.willOverwrite && block.overwriteConfirmed !== true && input.overwriteConfirmed !== true) {
          const error = new Error(`Target range contains ${preview.nonEmptyCellCount} non-empty cells. Set overwriteConfirmed=true to write.`);
          error.code = "TARGET_RANGE_NOT_EMPTY";
          error.details = { sheetName: block.sheetName || "", address: block.address, nonEmptyCellCount: preview.nonEmptyCellCount };
          throw error;
        }
        if (block.values) {
          range.values = block.values;
          result.written = true;
        }
        if (block.numberFormats) range.numberFormat = block.numberFormats;
        const formulaCellsWritten = writeFormulaCells(range, block.formulas);
        const formulaRangesWritten = writeFormulaRanges(sheet, block.formulaRanges);
        if (formulaCellsWritten || formulaRangesWritten) result.written = true;
        if (block.format) {
          applyExcelFormatToRange(range, sheet, block.format);
          result.formatted = true;
        }
        if (block.dataValidation) {
          if (!range.dataValidation) throw new Error("Excel data validation API is unavailable in this Office host.");
          if (block.dataValidation.clear) {
            range.dataValidation.clear();
          } else {
            if (block.dataValidation.rule) range.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) range.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) range.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
          result.dataValidationSet = !block.dataValidation.clear;
          result.dataValidationCleared = Boolean(block.dataValidation.clear);
        }
        if (block.comment) {
          if (!context.workbook.comments || typeof context.workbook.comments.add !== "function") {
            throw new Error("Excel comments API is unavailable in this Office host.");
          }
          range.load("address");
          await context.sync();
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(range.address, commentText);
          result.commented = true;
        }
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();
        if (block.dataValidation) rememberExcelDataValidation(sheet.name, range.address, block.dataValidation);
        result.ok = true;
        result.sheetName = sheet.name;
        result.address = range.address;
        result.rowCount = range.rowCount;
        result.columnCount = range.columnCount;
        result.formulaCellsWritten = formulaCellsWritten;
        result.formulaRangesWritten = formulaRangesWritten;
        results.push(result);
      } catch (error) {
        result.ok = false;
        result.error = {
          code: error.code || "BLOCK_FAILED",
          message: formatOfficeError(error),
          details: error.details || null,
        };
        results.push(result);
        if (input.continueOnError !== true) break;
      }
    }
    return {
      host: "Excel",
      blockCount: blocks.length,
      processedBlockCount: results.length,
      blocksOk: results.every((item) => item.ok),
      results,
    };
  });
}

async function wordReadSelection() {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load(["text"]);
    await context.sync();
    return {
      host: "Word",
      text: range.text,
      length: range.text.length,
    };
  });
}

async function wordInsertText(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    const inserted = range.insertText(input.text || "", input.insertLocation || Word.InsertLocation.replace);
    if (input.selectInserted) inserted.select();
    await context.sync();
    return {
      host: "Word",
      inserted: true,
      length: (input.text || "").length,
      insertLocation: input.insertLocation || "Replace",
      selected: Boolean(input.selectInserted),
    };
  });
}

function applyWordInlinePictureProperties(picture, input = {}, applied = [], unsupported = [], warnings = []) {
  if (typeof input.width === "number") {
    try {
      picture.width = input.width;
      applied.push("width");
    } catch (error) {
      warnings.push(`width: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.height === "number") {
    try {
      picture.height = input.height;
      applied.push("height");
    } catch (error) {
      warnings.push(`height: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.lockAspectRatio === "boolean") {
    try {
      picture.lockAspectRatio = input.lockAspectRatio;
      applied.push("lockAspectRatio");
    } catch (error) {
      unsupported.push("lockAspectRatio");
      warnings.push(`lockAspectRatio: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.altTextTitle === "string") {
    try {
      picture.altTextTitle = input.altTextTitle;
      applied.push("altTextTitle");
    } catch (error) {
      unsupported.push("altTextTitle");
      warnings.push(`altTextTitle: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.altTextDescription === "string") {
    try {
      picture.altTextDescription = input.altTextDescription;
      applied.push("altTextDescription");
    } catch (error) {
      unsupported.push("altTextDescription");
      warnings.push(`altTextDescription: ${formatOfficeError(error)}`);
    }
  }
}

async function getWordInlinePictureTarget(context, target = "Selection", warnings = []) {
  if (target === "Selection") {
    const selection = context.document.getSelection();
    if (!selection.inlinePictures) {
      return { picture: null, source: "Selection", reason: "selection.inlinePictures unavailable" };
    }
    const pictures = selection.inlinePictures;
    pictures.load("items");
    try {
      await context.sync();
      if (pictures.items?.length) return { picture: pictures.items[0], source: "Selection", pictureCount: pictures.items.length };
    } catch (error) {
      warnings.push(`selection.inlinePictures: ${formatOfficeError(error)}`);
    }
    return { picture: null, source: "Selection", pictureCount: pictures.items?.length || 0, reason: "no inline picture in selection" };
  }
  const bodyPictures = context.document.body.inlinePictures;
  if (!bodyPictures) return { picture: null, source: "First", reason: "body.inlinePictures unavailable" };
  bodyPictures.load("items");
  try {
    await context.sync();
    if (bodyPictures.items?.length) return { picture: bodyPictures.items[0], source: "First", pictureCount: bodyPictures.items.length };
  } catch (error) {
    warnings.push(`body.inlinePictures: ${formatOfficeError(error)}`);
  }
  return { picture: null, source: "First", pictureCount: bodyPictures.items?.length || 0, reason: "no inline picture in document" };
}

async function wordInsertImage(input) {
  return Word.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const range = context.document.getSelection();
    if (typeof range.insertInlinePictureFromBase64 !== "function") {
      return {
        host: "Word",
        inserted: false,
        unsupported: ["insertInlinePictureFromBase64"],
        warnings: ["Word inline picture insertion is unavailable in this Office host."],
      };
    }
    const imageBase64 = imageBase64FromInput(input);
    const inserted = range.insertInlinePictureFromBase64(imageBase64, input.insertLocation || Word.InsertLocation.replace);
    applyWordInlinePictureProperties(inserted, input, applied, unsupported, warnings);
    if (input.selectInserted && typeof inserted.select === "function") {
      try {
        inserted.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    try {
      inserted.load(["width", "height", "altTextTitle", "altTextDescription"]);
    } catch (error) {
      warnings.push(`inlinePicture.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    return {
      host: "Word",
      inserted: true,
      image: true,
      insertLocation: input.insertLocation || "Replace",
      width: safeReadWordProperty(inserted, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(inserted, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(inserted, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(inserted, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
      selected: Boolean(input.selectInserted),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function wordFormatImage(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const target = input.target || "Selection";
    const resolved = await getWordInlinePictureTarget(context, target, warnings);
    if (!resolved.picture) {
      const error = new Error(`Word image not found for target ${target}.`);
      error.code = "IMAGE_NOT_FOUND";
      error.details = {
        target,
        source: resolved.source,
        pictureCount: resolved.pictureCount || 0,
        reason: resolved.reason || "",
        warnings,
      };
      throw error;
    }
    const picture = resolved.picture;
    applyWordInlinePictureProperties(picture, input, applied, unsupported, warnings);
    if (input.select && typeof picture.select === "function") {
      try {
        picture.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    try {
      picture.load(["width", "height", "altTextTitle", "altTextDescription"]);
    } catch (error) {
      warnings.push(`inlinePicture.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    return {
      host: "Word",
      formatted: true,
      image: true,
      target,
      source: resolved.source,
      width: safeReadWordProperty(picture, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(picture, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(picture, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(picture, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
      selected: Boolean(input.select),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function wordDeleteImage(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = input.target || "Selection";
    const resolved = await getWordInlinePictureTarget(context, target, warnings);
    if (!resolved.picture) {
      const error = new Error(`Word image not found for target ${target}.`);
      error.code = "IMAGE_NOT_FOUND";
      error.details = {
        target,
        source: resolved.source,
        pictureCount: resolved.pictureCount || 0,
        reason: resolved.reason || "",
        warnings,
      };
      throw error;
    }
    const picture = resolved.picture;
    try {
      picture.load(["width", "height", "altTextTitle", "altTextDescription"]);
      await context.sync();
    } catch (error) {
      warnings.push(`inlinePicture.load before delete: ${formatOfficeError(error)}`);
    }
    const before = {
      width: safeReadWordProperty(picture, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(picture, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(picture, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(picture, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
    };
    if (typeof picture.delete !== "function") {
      return {
        host: "Word",
        deleted: false,
        image: true,
        target,
        source: resolved.source,
        before,
        unsupported: ["inlinePicture.delete"],
        warnings: [...warnings, "Word inlinePicture.delete is unavailable in this Office host."],
      };
    }
    picture.delete();
    await context.sync();
    return {
      host: "Word",
      deleted: true,
      image: true,
      target,
      source: resolved.source,
      before,
      warnings,
    };
  });
}

function applyWordRangeFormatting(range, input) {
  if (input.style) range.style = input.style;
  if (input.styleBuiltIn) range.styleBuiltIn = input.styleBuiltIn;
  if (input.fontName) range.font.name = input.fontName;
  if (typeof input.fontSize === "number") range.font.size = input.fontSize;
  if (input.fontColor) range.font.color = input.fontColor;
  if (input.highlightColor) range.font.highlightColor = input.highlightColor;
  if (typeof input.bold === "boolean") range.font.bold = input.bold;
  if (typeof input.italic === "boolean") range.font.italic = input.italic;
  if (Object.prototype.hasOwnProperty.call(input, "underline")) {
    if (typeof input.underline === "boolean") {
      range.font.underline = input.underline
        ? Word.UnderlineType?.single || "Single"
        : Word.UnderlineType?.none || "None";
    } else {
      range.font.underline = input.underline;
    }
  }
}

const WORD_PARAGRAPH_FORMAT_FIELDS = [
  "alignment",
  "leftIndent",
  "rightIndent",
  "firstLineIndent",
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "keepWithNext",
  "keepTogether",
];

function hasWordParagraphFormatting(input = {}) {
  return WORD_PARAGRAPH_FORMAT_FIELDS.some((field) => Object.prototype.hasOwnProperty.call(input, field));
}

function applyWordParagraphProperties(paragraph, input) {
  if (input.alignment) paragraph.alignment = input.alignment;
  if (typeof input.leftIndent === "number") paragraph.leftIndent = input.leftIndent;
  if (typeof input.rightIndent === "number") paragraph.rightIndent = input.rightIndent;
  if (typeof input.firstLineIndent === "number") paragraph.firstLineIndent = input.firstLineIndent;
  if (typeof input.spaceBefore === "number") paragraph.spaceBefore = input.spaceBefore;
  if (typeof input.spaceAfter === "number") paragraph.spaceAfter = input.spaceAfter;
  if (typeof input.lineSpacing === "number") paragraph.lineSpacing = input.lineSpacing;
  if (typeof input.keepWithNext === "boolean") paragraph.keepWithNext = input.keepWithNext;
  if (typeof input.keepTogether === "boolean") paragraph.keepTogether = input.keepTogether;
}

function clearWordParagraphListFormatting(paragraph, warnings = [], index = null) {
  const label = index === null ? "paragraph list" : `paragraph ${index} list`;
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (paragraph.listItem && typeof paragraph.listItem.removeFromList === "function") {
    try {
      paragraph.listItem.removeFromList();
      return "listItem.removeFromList";
    } catch (error) {
      warnings.push(`${label}: ${error.message}`);
    }
  }
  if (range?.listFormat && typeof range.listFormat.removeNumbers === "function") {
    try {
      range.listFormat.removeNumbers();
      return "range.listFormat.removeNumbers";
    } catch (error) {
      warnings.push(`${label}: ${error.message}`);
    }
  }
  if (range?.listFormat && typeof range.listFormat.applyBulletDefault === "function") {
    warnings.push(`${label}: list format API present but no safe remove method found`);
  }
  return null;
}

async function applyWordParagraphFormatting(context, range, input = {}) {
  if (!hasWordParagraphFormatting(input)) return { paragraphCount: 0 };
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph formatting API is unavailable on the current selection. Please update Office or use a newer Word API requirement set.");
  }
  const paragraphs = range.paragraphs;
  paragraphs.load("items");
  await context.sync();
  const items = paragraphs.items || [];
  if (items.length === 0) {
    throw new Error("No paragraphs were found in the current Word selection.");
  }
  const paragraphResults = [];
  const warnings = [];
  for (let index = 0; index < items.length; index += 1) {
    const paragraph = items[index];
    const actions = [];
    try {
      if (input.clearListFormatting === true) {
        const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
        if (listAction) actions.push(listAction);
      }
      applyWordParagraphProperties(paragraph, input);
      actions.push(...WORD_PARAGRAPH_FORMAT_FIELDS.filter((field) => Object.prototype.hasOwnProperty.call(input, field)));
      paragraphResults.push({ index, ok: true, actions });
    } catch (error) {
      paragraphResults.push({ index, ok: false, error: formatOfficeError(error) });
    }
  }
  return { paragraphCount: items.length, paragraphs: paragraphResults, warnings };
}

function nonEmptyText(text) {
  return String(text || "").replace(/\s+/g, "");
}

function isLikelyHeading(text) {
  const trimmed = String(text || "").trim();
  if (!trimmed) return false;
  return /^([一二三四五六七八九十]+|[0-9]+)[、.．]/.test(trimmed)
    || /^（[一二三四五六七八九十0-9]+）/.test(trimmed)
    || /^第[一二三四五六七八九十0-9]+[章节部分]/.test(trimmed)
    || /^#{1,3}\s+/.test(trimmed);
}

function presetParagraphFormats(input = {}) {
  const preset = input.preset || "news_article";
  const fontName = input.fontName || (preset === "report_document" ? "宋体" : "宋体");
  const bodyFontSize = input.bodyFontSize || 12;
  const titleFontSize = input.titleFontSize || (preset === "report_document" ? 18 : 22);
  const subtitleFontSize = input.subtitleFontSize || 12;
  const headingFontSize = input.headingFontSize || 14;
  const bodyFirstLineIndent = typeof input.bodyFirstLineIndent === "number" ? input.bodyFirstLineIndent : 24;
  const bodyLineSpacing = input.bodyLineSpacing || 22;
  const bodySpaceAfter = typeof input.bodySpaceAfter === "number" ? input.bodySpaceAfter : 6;
  return {
    title: {
      fontName,
      fontSize: titleFontSize,
      bold: true,
      alignment: "Centered",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: 8,
      lineSpacing: Math.max(24, titleFontSize + 8),
      keepWithNext: true,
    },
    subtitle: {
      fontName,
      fontSize: subtitleFontSize,
      bold: false,
      fontColor: "#666666",
      alignment: "Centered",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: 12,
      lineSpacing: 18,
      keepWithNext: true,
    },
    lead: {
      fontName,
      fontSize: bodyFontSize,
      bold: false,
      alignment: "Justified",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: bodySpaceAfter,
      lineSpacing: bodyLineSpacing,
    },
    heading: {
      fontName,
      fontSize: headingFontSize,
      bold: true,
      alignment: "Left",
      firstLineIndent: 0,
      spaceBefore: 12,
      spaceAfter: 6,
      lineSpacing: 20,
      keepWithNext: true,
    },
    body: {
      fontName,
      fontSize: bodyFontSize,
      bold: false,
      alignment: "Justified",
      firstLineIndent: bodyFirstLineIndent,
      spaceBefore: 0,
      spaceAfter: bodySpaceAfter,
      lineSpacing: bodyLineSpacing,
    },
  };
}

function classifyPresetParagraph(text, nonEmptyIndex, input = {}) {
  const titleParagraphs = Math.max(0, Math.floor(input.titleParagraphs ?? 1));
  const subtitleParagraphs = Math.max(0, Math.floor(input.subtitleParagraphs ?? 1));
  const leadParagraphs = Math.max(0, Math.floor(input.leadParagraphs ?? 1));
  if (nonEmptyIndex < titleParagraphs) return "title";
  if (nonEmptyIndex < titleParagraphs + subtitleParagraphs) return "subtitle";
  if (input.detectHeadings !== false && isLikelyHeading(text)) return "heading";
  if (nonEmptyIndex < titleParagraphs + subtitleParagraphs + leadParagraphs) return "lead";
  return "body";
}

function applyWordParagraphPreset(paragraph, format, warnings = []) {
  trySet(paragraph, "style", format.style, warnings);
  if (format.styleBuiltIn) warnings.push("styleBuiltIn skipped in preset formatting to avoid host-specific ItemNotFound failures.");
  applyWordParagraphProperties(paragraph, format);
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (range) {
    applyWordRangeFormatting(range, format);
  } else if (format.fontName || format.fontSize || format.fontColor || typeof format.bold === "boolean") {
    warnings.push("paragraph font formatting target unavailable");
  }
}

function formatOfficeError(error) {
  return error?.message || String(error);
}

function previewText(text, maxLength = 80) {
  const normalized = String(text || "").replace(/\s+/g, " ").trim();
  return normalized.length > maxLength ? `${normalized.slice(0, maxLength)}...` : normalized;
}

function safeReadWordProperty(target, property, warnings, label = property) {
  try {
    return target?.[property];
  } catch (error) {
    warnings?.push(`${label}: ${formatOfficeError(error)}`);
    return undefined;
  }
}

function getFirstWordRangeParagraph(range) {
  try {
    return range?.paragraphs?.items?.[0] || null;
  } catch {
    return null;
  }
}

async function loadWordRangeParagraphProperties(context, ranges = [], warnings = []) {
  const paragraphs = [];
  for (const item of ranges) {
    const range = item?.range || item;
    try {
      const collection = range?.paragraphs;
      if (!collection || typeof collection.load !== "function") {
        warnings.push(`${item?.label || "range"}.paragraphs: unavailable`);
        continue;
      }
      collection.load("items");
      paragraphs.push({ label: item?.label || "range", collection });
    } catch (error) {
      warnings.push(`${item?.label || "range"}.paragraphs.load: ${formatOfficeError(error)}`);
    }
  }
  if (!paragraphs.length) return paragraphs;
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`Word paragraph collection sync: ${formatOfficeError(error)}`);
    return paragraphs;
  }
  const properties = [];
  for (const item of paragraphs) {
    for (const paragraph of item.collection.items || []) {
      try {
        paragraph.load(["alignment", "leftIndent", "rightIndent", "firstLineIndent", "spaceBefore", "spaceAfter", "lineSpacing"]);
        properties.push({ label: item.label, paragraph });
      } catch (error) {
        warnings.push(`${item.label}.paragraph.load: ${formatOfficeError(error)}`);
      }
    }
  }
  if (properties.length) {
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`Word paragraph property sync: ${formatOfficeError(error)}`);
    }
  }
  return paragraphs;
}

function safeLoadWordParagraphFormatting(paragraph, index, warnings) {
  try {
    paragraph.load([
      "text",
      "style",
      "styleBuiltIn",
      "alignment",
      "leftIndent",
      "rightIndent",
      "firstLineIndent",
      "spaceBefore",
      "spaceAfter",
      "lineSpacing",
      "keepWithNext",
      "keepTogether",
    ]);
  } catch (error) {
    warnings.push(`paragraph ${index} load paragraph properties: ${formatOfficeError(error)}`);
    paragraph.load("text");
  }
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (range) {
    try {
      range.font.load(["name", "size", "bold", "color"]);
    } catch (error) {
      warnings.push(`paragraph ${index} load font properties: ${formatOfficeError(error)}`);
    }
  }
  return range;
}

function classifyParagraphRole(text, nonEmptyIndex, options = {}) {
  if (!nonEmptyText(text)) return "blank";
  return classifyPresetParagraph(text, nonEmptyIndex, options);
}

function paragraphStructure(paragraph, range, index, role, input, warnings = []) {
  const text = safeReadWordProperty(paragraph, "text", warnings, `paragraph ${index}.text`) || "";
  const item = {
    index,
    previewText: previewText(text, input.maxTextLength || 120),
    role,
    style: safeReadWordProperty(paragraph, "style", warnings, `paragraph ${index}.style`),
    styleBuiltIn: safeReadWordProperty(paragraph, "styleBuiltIn", warnings, `paragraph ${index}.styleBuiltIn`),
    fontName: safeReadWordProperty(range?.font, "name", warnings, `paragraph ${index}.font.name`),
    fontSize: safeReadWordProperty(range?.font, "size", warnings, `paragraph ${index}.font.size`),
    bold: safeReadWordProperty(range?.font, "bold", warnings, `paragraph ${index}.font.bold`),
    fontColor: safeReadWordProperty(range?.font, "color", warnings, `paragraph ${index}.font.color`),
    alignment: safeReadWordProperty(paragraph, "alignment", warnings, `paragraph ${index}.alignment`),
    firstLineIndent: safeReadWordProperty(paragraph, "firstLineIndent", warnings, `paragraph ${index}.firstLineIndent`),
    leftIndent: safeReadWordProperty(paragraph, "leftIndent", warnings, `paragraph ${index}.leftIndent`),
    rightIndent: safeReadWordProperty(paragraph, "rightIndent", warnings, `paragraph ${index}.rightIndent`),
    spaceBefore: safeReadWordProperty(paragraph, "spaceBefore", warnings, `paragraph ${index}.spaceBefore`),
    spaceAfter: safeReadWordProperty(paragraph, "spaceAfter", warnings, `paragraph ${index}.spaceAfter`),
    lineSpacing: safeReadWordProperty(paragraph, "lineSpacing", warnings, `paragraph ${index}.lineSpacing`),
    keepWithNext: safeReadWordProperty(paragraph, "keepWithNext", warnings, `paragraph ${index}.keepWithNext`),
    keepTogether: safeReadWordProperty(paragraph, "keepTogether", warnings, `paragraph ${index}.keepTogether`),
  };
  if (input.includeText) item.text = text;
  return item;
}

async function loadWordParagraphStructures(context, input = {}) {
  const target = input.target || "Document";
  const range = target === "Selection" ? context.document.getSelection() : context.document.body;
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph collection API is unavailable for the selected target.");
  }
  const paragraphs = range.paragraphs;
  paragraphs.load("items");
  await context.sync();
  const items = paragraphs.items || [];
  const warnings = [];
  const ranges = items.map((paragraph, index) => safeLoadWordParagraphFormatting(paragraph, index, warnings));
  await context.sync();
  let nonEmptyIndex = 0;
  const structures = items.map((paragraph, index) => {
    const text = paragraph.text || "";
    const role = classifyParagraphRole(text, nonEmptyIndex, input);
    if (role !== "blank") nonEmptyIndex += 1;
    return paragraphStructure(paragraph, ranges[index], index, role, input, warnings);
  });
  return { items, ranges, structures, warnings };
}

async function wordReadDocumentStructure(input) {
  return Word.run(async (context) => {
    const result = await loadWordParagraphStructures(context, {
      preset: "news_article",
      detectHeadings: true,
      ...(input || {}),
    });
    return {
      host: "Word",
      target: input?.target || "Document",
      paragraphCount: result.structures.length,
      paragraphs: result.structures,
      warnings: result.warnings,
    };
  });
}

async function getWordPresetParagraphs(context, input = {}) {
  const target = input.target || "Document";
  const range = target === "Selection" ? context.document.getSelection() : context.document.body;
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph collection API is unavailable for the selected preset target.");
  }
  const paragraphs = range.paragraphs;
  paragraphs.load("items");
  await context.sync();
  const items = paragraphs.items || [];
  for (const paragraph of items) paragraph.load("text");
  await context.sync();
  return items;
}

async function wordApplyDocumentPreset(input) {
  return Word.run(async (context) => {
    const options = { preset: "news_article", ...(input || {}) };
    const { items: paragraphs, structures: beforeStructures, warnings } = await loadWordParagraphStructures(context, {
      ...options,
      includeText: true,
      detectHeadings: options.detectHeadings !== false,
    });
    const formats = presetParagraphFormats(options);
    const counts = { title: 0, subtitle: 0, lead: 0, heading: 0, body: 0, blank: 0 };
    let nonEmptyIndex = 0;
    const paragraphResults = [];
    for (let index = 0; index < paragraphs.length; index += 1) {
      const paragraph = paragraphs[index];
      const before = beforeStructures[index] || { index, previewText: previewText(paragraph.text) };
      if (!nonEmptyText(paragraph.text)) {
        counts.blank += 1;
        paragraphResults.push({
          index,
          role: "blank",
          previewText: before.previewText,
          actions: [],
          ok: true,
          skipped: true,
          reason: "blank paragraph",
        });
        continue;
      }
      const kind = classifyPresetParagraph(paragraph.text, nonEmptyIndex, options);
      const actions = [];
      try {
        if (options.clearListFormatting === true) {
          const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
          actions.push("clearListFormatting");
          if (listAction) actions.push(listAction);
        }
        applyWordParagraphPreset(paragraph, formats[kind], warnings);
        actions.push("font", "paragraph", "spacing", "lineSpacing");
        if (kind === "title" || kind === "subtitle") actions.push("center");
        if (kind === "heading") actions.push("headingStyleWithoutList");
        paragraphResults.push({
          index,
          role: kind,
          previewText: before.previewText,
          actions,
          ok: true,
        });
      } catch (error) {
        const message = formatOfficeError(error);
        warnings.push(`paragraph ${index}: ${message}`);
        paragraphResults.push({
          index,
          role: kind,
          previewText: before.previewText,
          actions,
          ok: false,
          error: message,
        });
      }
      counts[kind] += 1;
      nonEmptyIndex += 1;
    }
    await context.sync();
    return {
      host: "Word",
      presetApplied: true,
      preset: options.preset,
      target: options.target || "Document",
      paragraphCount: paragraphs.length,
      formattedParagraphCount: nonEmptyIndex,
      counts,
      paragraphs: paragraphResults,
      skippedParagraphs: paragraphResults.filter((item) => item.skipped),
      warnings,
    };
  });
}

async function wordFormatNewsArticle(input) {
  return wordApplyDocumentPreset({ preset: "news_article", ...(input || {}) });
}

function buildParagraphTargetIndexes(structures, input = {}) {
  const selected = new Set();
  const explicitIndexes = Array.isArray(input.indexes)
    ? input.indexes.map((value) => Number(value)).filter((value) => Number.isInteger(value) && value >= 0)
    : [];
  for (const index of explicitIndexes) selected.add(index);

  const containsText = String(input.containsText || "").trim();
  const headingText = String(input.headingText || "").trim();
  for (const item of structures) {
    const text = item.text || "";
    if (input.role && item.role === input.role) selected.add(item.index);
    if (input.style && item.style === input.style) selected.add(item.index);
    if (input.styleBuiltIn && item.styleBuiltIn === input.styleBuiltIn) selected.add(item.index);
    if (containsText && text.includes(containsText)) selected.add(item.index);
    if (headingText && (item.role === "heading" || item.role === "title") && text.includes(headingText)) {
      selected.add(item.index);
      const count = Math.max(0, Math.floor(input.includeFollowingParagraphs || 0));
      for (let offset = 1; offset <= count; offset += 1) {
        const nextIndex = item.index + offset;
        if (nextIndex < structures.length) selected.add(nextIndex);
      }
    }
  }
  return [...selected].sort((a, b) => a - b);
}

function applyWordParagraphEdit(paragraph, range, input = {}, warnings = [], index = 0) {
  const actions = [];
  const ensureNewParagraph = input.ensureNewParagraph !== false;
  const normalizeParagraphText = (text, before = false) => {
    if (!ensureNewParagraph) return text;
    const value = String(text || "");
    if (!value) return value;
    if (before) return value.endsWith("\n") || value.endsWith("\r") ? value : `${value}\n`;
    return value.startsWith("\n") || value.startsWith("\r") ? value : `\n${value}`;
  };
  if (typeof input.replaceText === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("replaceText requires a paragraph range with insertText support.");
    }
    range.insertText(input.replaceText, Word.InsertLocation.replace);
    actions.push("replaceText");
  }
  if (typeof input.insertBefore === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertBefore requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertBefore, true), Word.InsertLocation.before);
    actions.push("insertBefore");
  }
  if (typeof input.insertAfter === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertAfter requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertAfter, false), Word.InsertLocation.after);
    actions.push("insertAfter");
  }
  if (typeof input.insertAfterParagraph === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertAfterParagraph requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertAfterParagraph, false), Word.InsertLocation.after);
    actions.push("insertAfterParagraph");
  }
  const format = input.format || {};
  if (Object.keys(format).length > 0) {
    if (input.clearListFormatting === true || format.clearListFormatting === true) {
      const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
      actions.push("clearListFormatting");
      if (listAction) actions.push(listAction);
    }
    applyWordParagraphProperties(paragraph, format);
    if (range) applyWordRangeFormatting(range, format);
    actions.push(...Object.keys(format));
  }
  return actions;
}

async function wordFormatParagraphs(input) {
  return Word.run(async (context) => {
    const options = { target: "Document", includeText: true, detectHeadings: true, ...(input || {}) };
    const { items, ranges, structures, warnings } = await loadWordParagraphStructures(context, options);
    const targetIndexes = buildParagraphTargetIndexes(structures, options);
    const results = [];
    for (const index of targetIndexes) {
      const paragraph = items[index];
      if (!paragraph) {
        results.push({ index, ok: false, error: "paragraph index out of range", actions: [] });
        continue;
      }
      try {
        const actions = applyWordParagraphEdit(paragraph, ranges[index], options, warnings, index);
        results.push({
          index,
          role: structures[index]?.role,
          previewText: structures[index]?.previewText,
          actions,
          ok: true,
        });
      } catch (error) {
        results.push({
          index,
          role: structures[index]?.role,
          previewText: structures[index]?.previewText,
          actions: [],
          ok: false,
          error: formatOfficeError(error),
        });
      }
    }
    await context.sync();
    return {
      host: "Word",
      target: options.target,
      matchedParagraphCount: targetIndexes.length,
      formattedParagraphCount: results.filter((item) => item.ok).length,
      paragraphs: results,
      warnings,
    };
  });
}

function trySet(target, property, value, warnings, label = property) {
  if (value === undefined || value === null) return;
  if (!target) {
    warnings.push(`${label}: target unavailable`);
    return;
  }
  try {
    target[property] = value;
  } catch (error) {
    warnings.push(`${label}: ${error.message}`);
  }
}

function tryCall(target, method, args, warnings, label = method) {
  if (!target || typeof target[method] !== "function") {
    warnings.push(`${label}: method unavailable`);
    return undefined;
  }
  try {
    return target[method](...(args || []));
  } catch (error) {
    warnings.push(`${label}: ${error.message}`);
    return undefined;
  }
}

function makeTableCapabilityTracker() {
  return {
    applied: [],
    unsupported: [],
    attemptedButUnverified: [],
    borderRequest: null,
    borderAttempt: null,
  };
}

function recordTableCapability(tracker, status, label) {
  if (!tracker || !label) return;
  const key = status === "unsupported" ? "unsupported" : status === "attemptedButUnverified" ? "attemptedButUnverified" : "applied";
  if (!tracker[key].includes(label)) tracker[key].push(label);
}

function trySetTracked(target, property, value, warnings, tracker, label = property, status = "applied") {
  if (value === undefined || value === null) return false;
  if (!target) {
    warnings.push(`${label}: target unavailable`);
    recordTableCapability(tracker, "unsupported", label);
    return false;
  }
  try {
    target[property] = value;
    recordTableCapability(tracker, status, label);
    return true;
  } catch (error) {
    warnings.push(`${label}: ${formatOfficeError(error)}`);
    recordTableCapability(tracker, "unsupported", label);
    return false;
  }
}

function pushTableCapabilities(target, source) {
  if (!target || !source) return target;
  for (const key of ["applied", "unsupported", "attemptedButUnverified"]) {
    for (const value of source[key] || []) {
      if (!target[key].includes(value)) target[key].push(value);
    }
  }
  return target;
}

function normalizeWordTableValues(rowCount, columnCount, values) {
  const rows = [];
  const source = Array.isArray(values) ? values : [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const row = [];
    const sourceRow = Array.isArray(source[rowIndex]) ? source[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      row.push(sourceRow[columnIndex] ?? "");
    }
    rows.push(row);
  }
  return rows;
}

function getTableRows(table, warnings = [], label = "table") {
  try {
    const rows = table?.rows;
    if (rows?.load && typeof rows.load === "function") rows.load("items");
    return rows;
  } catch (error) {
    warnings.push(`${label}.rows: ${formatOfficeError(error)}`);
    return null;
  }
}

function getTableRow(table, rowIndex, warnings = [], label = "table") {
  try {
    if (table?.rows?.getItemAt) return table.rows.getItemAt(rowIndex);
    if (table?.rows?.items) return table.rows.items[rowIndex] || null;
  } catch (error) {
    warnings.push(`${label}.rows[${rowIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getTableRowRange(table, rowIndex, warnings = [], label = "table") {
  const row = getTableRow(table, rowIndex, warnings, label);
  try {
    if (row?.getRange) return row.getRange();
    if (row?.range) return row.range;
  } catch (error) {
    warnings.push(`${label}.rowRange[${rowIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCell(table, rowIndex, columnIndex, warnings = [], label = "cell") {
  try {
    if (typeof table?.getCell === "function") return table.getCell(rowIndex, columnIndex);
  } catch (error) {
    warnings.push(`${label}.getCell(${rowIndex},${columnIndex}): ${formatOfficeError(error)}`);
  }
  try {
    const row = getTableRow(table, rowIndex, warnings, label);
    if (row?.cells?.getItemAt) return row.cells.getItemAt(columnIndex);
    if (row?.cells?.items) return row.cells.items[columnIndex] || null;
  } catch (error) {
    warnings.push(`${label}.cells[${columnIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCellRange(cell, warnings = [], label = "cell") {
  try {
    if (cell?.body?.getRange) return cell.body.getRange();
    if (cell?.getRange) return cell.getRange();
    if (cell?.range) return cell.range;
  } catch (error) {
    warnings.push(`${label}.range: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCellRanges(table, rowIndex, columnCount, warnings = [], label = "row") {
  const ranges = [];
  const cells = [];
  for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
    const cell = getWordTableCell(table, rowIndex, columnIndex, warnings, `${label}.cell ${columnIndex}`);
    const range = getWordTableCellRange(cell, warnings, `${label}.cell ${columnIndex}`);
    if (cell || range) cells.push({ cell, range, columnIndex });
    if (range) ranges.push({ range, cell, columnIndex });
  }
  return { ranges, cells };
}

function setRangeFont(range, input = {}, warnings = [], label = "range", tracker = null) {
  if (!range?.font) {
    warnings.push(`${label}.font: target unavailable`);
    if (input.fontName !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontName`);
    if (input.fontSize !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontSize`);
    if (input.fontColor !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontColor`);
    if (input.bold !== undefined) recordTableCapability(tracker, "unsupported", `${label}.bold`);
    return;
  }
  trySetTracked(range.font, "name", input.fontName, warnings, tracker, `${label}.fontName`);
  trySetTracked(range.font, "size", input.fontSize, warnings, tracker, `${label}.fontSize`);
  trySetTracked(range.font, "color", input.fontColor, warnings, tracker, `${label}.fontColor`);
  trySetTracked(range.font, "bold", input.bold, warnings, tracker, `${label}.bold`);
}

function queueWordParagraphAlignment(range, value, requests, warnings = [], tracker = null, label = "paragraph.alignment") {
  if (value === undefined || value === null) return;
  const paragraphs = range?.paragraphs;
  if (!paragraphs || typeof paragraphs.load !== "function") {
    warnings.push(`${label}: Word.Paragraph collection unavailable`);
    recordTableCapability(tracker, "unsupported", label);
    return;
  }
  try {
    paragraphs.load("items");
    requests.push({ paragraphs, value, label });
  } catch (error) {
    warnings.push(`${label}: ${formatOfficeError(error)}`);
    recordTableCapability(tracker, "unsupported", label);
  }
}

function applyWordTableRowFormatting(table, rowIndex, input = {}, warnings = [], label = "row", tracker = makeTableCapabilityTracker()) {
  const range = getTableRowRange(table, rowIndex, warnings, label);
  const columnCount = Math.max(0, Number(input.columnCount || safeReadWordProperty(table, "columnCount", [], `${label}.columnCount`) || 0));
  const ranges = [];
  const cells = [];
  if (range) {
    ranges.push({ range, cell: null, columnIndex: null });
  } else if (columnCount > 0) {
    const cellResult = getWordTableCellRanges(table, rowIndex, columnCount, warnings, label);
    ranges.push(...cellResult.ranges);
    cells.push(...cellResult.cells);
  }
  if (!ranges.length && !cells.length) {
    warnings.push(`${label}: row range unavailable`);
    for (const key of ["fontName", "fontSize", "fontColor", "bold", "horizontalAlignment", "alignment", "verticalAlignment", "shadingColor"]) {
      if (input[key] !== undefined && input[key] !== null) recordTableCapability(tracker, "unsupported", `${label}.${key}`);
    }
    return tracker;
  }
  for (const item of ranges) {
    setRangeFont(item.range, {
      fontName: input.fontName,
      fontSize: input.fontSize,
      fontColor: input.fontColor,
      bold: input.bold,
    }, warnings, label, tracker);
    trySetTracked(item.range, "alignment", input.horizontalAlignment || input.alignment, warnings, tracker, `${label}.horizontalAlignment`);
    trySetTracked(item.range, "verticalAlignment", input.verticalAlignment, warnings, tracker, `${label}.verticalAlignment`);
    trySetTracked(item.range, "shadingColor", input.shadingColor, warnings, tracker, `${label}.shadingColor`);
  }
  for (const item of cells) {
    trySetTracked(item.cell, "verticalAlignment", input.verticalAlignment, warnings, tracker, `${label}.cell ${item.columnIndex}.verticalAlignment`);
    trySetTracked(item.cell, "shadingColor", input.shadingColor, warnings, tracker, `${label}.cell ${item.columnIndex}.shadingColor`);
  }
  return tracker;
}

function applyWordTableFormatting(table, input, warnings = [], capability = makeTableCapabilityTracker()) {
  if (!table) {
    warnings.push("table: target unavailable");
    recordTableCapability(capability, "unsupported", "table");
    return capability;
  }
  trySetTracked(table, "style", input.style, warnings, capability, "style");
  trySetTracked(table, "styleBuiltIn", input.styleBuiltIn, warnings, capability, "styleBuiltIn");
  trySetTracked(table, "headerRowCount", input.headerRowCount, warnings, capability, "headerRowCount");
  trySetTracked(table, "alignment", input.alignment || input.horizontalAlignment, warnings, capability, "alignment");
  trySetTracked(table, "shadingColor", input.shadingColor, warnings, capability, "shadingColor");
  trySetTracked(table, "width", input.width, warnings, capability, "width");
  trySetTracked(table, "styleBandedRows", input.styleBandedRows, warnings, capability, "styleBandedRows");
  trySetTracked(table, "styleBandedColumns", input.styleBandedColumns, warnings, capability, "styleBandedColumns");
  trySetTracked(table, "styleFirstColumn", input.styleFirstColumn, warnings, capability, "styleFirstColumn");
  trySetTracked(table, "styleLastColumn", input.styleLastColumn, warnings, capability, "styleLastColumn");
  trySetTracked(table, "styleTotalRow", input.styleTotalRow, warnings, capability, "styleTotalRow");
  const repeatHeaderRows = input.repeatHeaderRows ?? input.headerRowRepeatOnNewPage;
  if (typeof repeatHeaderRows === "boolean") {
    trySetTracked(table, "repeatHeaderRows", repeatHeaderRows, warnings, capability, "repeatHeaderRows", "attemptedButUnverified");
    const row = getTableRow(table, 0, warnings, "headerRow");
    trySetTracked(row, "isHeader", repeatHeaderRows, warnings, capability, "headerRow.isHeader", "attemptedButUnverified");
    trySetTracked(row, "repeatHeader", repeatHeaderRows, warnings, capability, "headerRow.repeatHeader", "attemptedButUnverified");
  }
  if (input.autoFit) tryCall(table, "autoFitWindow", [], warnings, "autoFitWindow");
  if (input.distributeColumns) tryCall(table, "distributeColumns", [], warnings);
  if (input.cellPadding) {
    tryCall(table, "setCellPadding", [
      input.cellPadding.top ?? 0,
      input.cellPadding.right ?? 0,
      input.cellPadding.bottom ?? 0,
      input.cellPadding.left ?? 0,
    ], warnings, "setCellPadding");
  }
  if (input.borderColor || input.borderType || typeof input.borderWidth === "number") {
    applyWordTableBordersOoxml(table, input, warnings, capability);
  }
  if (input.verticalAlignment) trySetTracked(table, "verticalAlignment", input.verticalAlignment, warnings, capability, "verticalAlignment");
  if (input.fontName || typeof input.fontSize === "number" || input.fontColor || typeof input.bold === "boolean") {
    try {
      const range = typeof table.getRange === "function" ? table.getRange() : null;
      if (range?.font) {
        setRangeFont(range, input, warnings, "table", capability);
      } else {
        warnings.push("table font range unavailable; table-wide font formatting was skipped");
        recordTableCapability(capability, "unsupported", "table.font");
      }
    } catch (error) {
      warnings.push(`table font formatting: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "unsupported", "table.font");
    }
  }
  const headerRowInput = {
    fontName: input.headerRowFontName,
    fontSize: input.headerRowFontSize,
    fontColor: input.headerRowFontColor,
    bold: input.headerRowBold,
    horizontalAlignment: input.headerRowHorizontalAlignment || input.headerRowAlignment,
    verticalAlignment: input.headerRowVerticalAlignment,
    shadingColor: input.headerRowShadingColor,
  };
  if (Object.values(headerRowInput).some((value) => value !== undefined && value !== null)) {
    headerRowInput.columnCount = input.columnCount;
    applyWordTableRowFormatting(table, 0, headerRowInput, warnings, "headerRow", capability);
  }
  const bodyInput = {
    fontName: input.bodyFontName,
    fontSize: input.bodyFontSize,
    fontColor: input.bodyFontColor,
    bold: input.bodyBold,
    horizontalAlignment: input.bodyHorizontalAlignment,
    verticalAlignment: input.bodyVerticalAlignment,
  };
  if (Object.values(bodyInput).some((value) => value !== undefined && value !== null)) {
    const rowCount = Number(input.rowCount || safeReadWordProperty(table, "rowCount", warnings, "table.rowCount") || 0);
    for (let rowIndex = 1; rowIndex < rowCount; rowIndex += 1) {
      bodyInput.columnCount = input.columnCount;
      applyWordTableRowFormatting(table, rowIndex, bodyInput, warnings, `bodyRow ${rowIndex}`, capability);
    }
  }
  if (Array.isArray(input.columnWidths) && input.columnWidths.length) {
    warnings.push("columnWidths replay is host-dependent and not uniformly supported by Word Office.js; width/style were applied where possible");
    recordTableCapability(capability, "attemptedButUnverified", "columnWidths");
  }
  if (Array.isArray(input.rowHeights) && input.rowHeights.length) {
    warnings.push("rowHeights replay is host-dependent and not uniformly supported by Word Office.js; style was applied where possible");
    recordTableCapability(capability, "attemptedButUnverified", "rowHeights");
  }
  return capability;
}

function wordTableSettingsCellSignature(cell = {}) {
  const copy = { ...(cell || {}) };
  delete copy.row;
  delete copy.column;
  delete copy.col;
  return JSON.stringify(copy);
}

function wordTableSettingsCellSegments(cells = []) {
  const byRow = new Map();
  for (const cell of cells) {
    const row = Number(cell.row);
    const column = Number(cell.column ?? cell.col);
    if (!Number.isInteger(row) || !Number.isInteger(column)) continue;
    if (!byRow.has(row)) byRow.set(row, []);
    byRow.get(row).push({ ...cell, row, column });
  }
  const segments = [];
  for (const [row, rowCells] of byRow.entries()) {
    rowCells.sort((left, right) => left.column - right.column);
    let current = null;
    for (const cell of rowCells) {
      if (!current || cell.column !== current.endColumn + 1) {
        current = { row, startColumn: cell.column, endColumn: cell.column, cells: [cell], format: cell };
        segments.push(current);
      } else {
        current.endColumn = cell.column;
        current.cells.push(cell);
      }
    }
  }
  return segments;
}

function wordTableSettingsComparable(value, field = "") {
  if (value === undefined || value === null) return value;
  if (/alignment/i.test(field)) {
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (text.includes("center") || text.includes("centre")) return "center";
    if (text.includes("right")) return "right";
    if (text.includes("justify")) return "justify";
    if (text.includes("left")) return "left";
    return text;
  }
  if (/heightRule/i.test(field)) {
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (["1", "atleast", "minimum", "min"].includes(text)) return "atleast";
    if (["2", "exactly", "exact"].includes(text)) return "exactly";
    if (["0", "auto", "automatic"].includes(text)) return "auto";
    return text;
  }
  if (/autoFit/i.test(field)) {
    if (typeof value === "boolean") return value ? "window" : "fixed";
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (["2", "window", "autofitwindow", "autofitbehaviorwindow", "wdautofitwindow"].includes(text)) return "window";
    if (["0", "1", "fixed", "fixedcolumnwidth", "autofitcontent"].includes(text)) return "fixed";
    return text;
  }
  if (typeof value === "boolean") return value;
  const numeric = Number(value);
  return Number.isFinite(numeric) && String(value).trim() !== "" ? numeric : String(value).trim().toLowerCase();
}

function wordRowHeightRuleValue(value) {
  const text = String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
  const enumValues = typeof Word !== "undefined" ? (Word.RowHeightRule || {}) : {};
  if (value === 1 || ["1", "atleast", "minimum", "min"].includes(text)) return enumValues.atLeast ?? enumValues.AtLeast ?? "AtLeast";
  if (value === 2 || ["2", "exactly", "exact"].includes(text)) return enumValues.exactly ?? enumValues.Exactly ?? "Exactly";
  if (value === 0 || ["0", "auto", "automatic"].includes(text)) return enumValues.auto ?? enumValues.Auto ?? "Auto";
  return value;
}

function wordTableCellVerticalAlignmentValue(value) {
  const text = String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
  const enumValues = typeof Word !== "undefined" ? (Word.VerticalAlignment || {}) : {};
  if (["center", "middle"].includes(text)) return enumValues.center ?? enumValues.Center ?? "Center";
  if (text === "top") return enumValues.top ?? enumValues.Top ?? "Top";
  if (text === "bottom") return enumValues.bottom ?? enumValues.Bottom ?? "Bottom";
  return value;
}

async function readWordTableSettingsCells(context, table, cells = [], warnings = []) {
  const requests = [];
  for (const item of cells) {
    const row = Math.max(1, Number(item.row) || 1) - 1;
    const column = Math.max(1, Number(item.column ?? item.col) || 1) - 1;
    const cell = getWordTableCell(table, row, column, warnings, `settings cell ${row},${column}`);
    const range = getWordTableCellRange(cell, warnings, `settings cell ${row},${column}`);
    if (!range) continue;
    try {
      // Paragraph alignment is exposed by Word.Paragraph. Word.Range does not
      // consistently accept an alignment load across requirement sets.
      range.load(["text"]);
      range.font?.load?.(["name", "size", "bold"]);
      cell?.load?.(["verticalAlignment"]);
      const paragraphs = range.paragraphs;
      if (paragraphs?.load) {
        paragraphs.load("items");
        requests.push({ row: row + 1, column: column + 1, range, cell, paragraphs });
      } else {
        warnings.push(`settings cell ${row + 1},${column + 1}.paragraphs: unavailable`);
        requests.push({ row: row + 1, column: column + 1, range, cell, paragraphs: null });
      }
    } catch (error) {
      warnings.push(`settings cell ${row + 1},${column + 1}.load: ${formatOfficeError(error)}`);
    }
  }
  if (requests.length) {
    try { await context.sync(); } catch (error) { warnings.push(`settings cell readback sync: ${formatOfficeError(error)}`); }
  }
  const paragraphItems = [];
  for (const item of requests) {
    for (const paragraph of item.paragraphs?.items || []) {
      try {
        paragraph.load(["alignment"]);
        paragraphItems.push(paragraph);
      } catch (error) {
        warnings.push(`settings cell ${item.row},${item.column}.paragraph.load: ${formatOfficeError(error)}`);
      }
    }
  }
  if (paragraphItems.length) {
    try { await context.sync(); } catch (error) { warnings.push(`settings cell paragraph readback sync: ${formatOfficeError(error)}`); }
  }
  return requests.map((item) => ({
    row: item.row,
    column: item.column,
    format: {
      font: {
        name: safeReadWordProperty(item.range.font, "name", warnings, `settings cell ${item.row},${item.column}.font.name`),
        size: safeReadWordProperty(item.range.font, "size", warnings, `settings cell ${item.row},${item.column}.font.size`),
        bold: safeReadWordProperty(item.range.font, "bold", warnings, `settings cell ${item.row},${item.column}.font.bold`),
      },
      paragraph: {
        alignment: safeReadWordProperty(getFirstWordRangeParagraph(item.range), "alignment", warnings, `settings cell ${item.row},${item.column}.paragraph.alignment`),
      },
      verticalAlignment: safeReadWordProperty(item.cell, "verticalAlignment", warnings, `settings cell ${item.row},${item.column}.verticalAlignment`),
    },
  }));
}

function readWordTableSettingsRows(table, rowCount, warnings = []) {
  const rowHeights = [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const row = getTableRow(table, rowIndex, warnings, "settings rows");
    if (!row) continue;
    rowHeights.push({
      row: rowIndex + 1,
      height: safeReadWordProperty(row, "height", warnings, `settings row ${rowIndex + 1}.height`),
      heightRule: safeReadWordProperty(row, "heightRule", warnings, `settings row ${rowIndex + 1}.heightRule`),
    });
  }
  return rowHeights;
}

function uniqueWordTableSettingsCells(cells = []) {
  const seen = new Set();
  const output = [];
  for (const cell of cells || []) {
    const row = Number(cell?.row);
    const column = Number(cell?.column ?? cell?.col);
    if (!Number.isInteger(row) || row < 1 || !Number.isInteger(column) || column < 1) continue;
    const key = `${row}:${column}`;
    if (seen.has(key)) continue;
    seen.add(key);
    output.push({ ...cell, row, column });
  }
  return output;
}

async function applyWordTableSettingsCellsIndividually(context, table, cells = [], warnings = [], capability = makeTableCapabilityTracker()) {
  const retryCells = uniqueWordTableSettingsCells(cells);
  const paragraphRequests = [];
  for (const cell of retryCells) {
    const range = getWordTableCellRange(
      getWordTableCell(table, cell.row - 1, cell.column - 1, warnings, `settings fallback cell ${cell.row},${cell.column}`),
      warnings,
      `settings fallback cell ${cell.row},${cell.column}`,
    );
    if (!range) {
      recordTableCapability(capability, "unsupported", "cells");
      continue;
    }
    setRangeFont(range, {
      fontName: cell.font?.name,
      fontSize: cell.font?.size,
      bold: cell.font?.bold,
    }, warnings, "cells.fallback", capability);
    queueWordParagraphAlignment(range, cell.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.fallback.paragraph.alignment");
    trySetTracked(getWordTableCell(table, cell.row - 1, cell.column - 1, warnings, `settings fallback cell ${cell.row},${cell.column}`), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.fallback.verticalAlignment");
  }
  let writeSyncFailed = false;
  if (retryCells.length) {
    try {
      await context.sync();
    } catch (error) {
      writeSyncFailed = true;
      warnings.push(`table settings fallback write sync: ${formatOfficeError(error)}`);
      for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
    }
  }
  if (!writeSyncFailed) {
    for (const request of paragraphRequests) {
      const items = request.paragraphs.items || [];
      if (!items.length) {
        recordTableCapability(capability, "attemptedButUnverified", request.label);
        continue;
      }
      for (const paragraph of items) trySetTracked(paragraph, "alignment", request.value, warnings, capability, request.label, "applied");
    }
    if (paragraphRequests.some((request) => (request.paragraphs.items || []).length)) {
      try {
        await context.sync();
      } catch (error) {
        writeSyncFailed = true;
        warnings.push(`table settings fallback paragraph sync: ${formatOfficeError(error)}`);
        for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
      }
    }
  }
  return { retryCellCount: retryCells.length, writeSyncFailed };
}

async function retryWordTableSettingsLayout(context, table, format, rowCount, warnings = [], capability = makeTableCapabilityTracker()) {
  const tableFormat = format?.table || {};
  if (tableFormat.autoFit === true || tableFormat.autoFit === "window") {
    if (typeof table.autoFitWindow === "function") {
      try {
        table.autoFitWindow();
        recordTableCapability(capability, "attemptedButUnverified", "table.autoFit");
      } catch (error) {
        recordTableCapability(capability, "unsupported", "table.autoFit");
        warnings.push(`table.autoFit fallback: ${formatOfficeError(error)}`);
      }
    }
  }
  if (typeof tableFormat.repeatHeaderRows === "boolean") {
    const headerRow = getTableRow(table, 0, warnings, "settings fallback header row");
    trySetTracked(headerRow, "isHeader", tableFormat.repeatHeaderRows, warnings, capability, "table.repeatHeaderRows", "attemptedButUnverified");
  }
  for (const item of format?.rowHeights || []) {
    const rowIndex = Math.max(1, Math.floor(Number(item.row ?? item.index) || 1)) - 1;
    const row = getTableRow(table, rowIndex, warnings, "settings fallback row");
    if (!row) {
      recordTableCapability(capability, "unsupported", "rowHeights");
      continue;
    }
    const height = Number(item.height);
    trySetTracked(row, "height", Number.isFinite(height) ? height : item.height, warnings, capability, "rowHeights.height", "attemptedButUnverified");
    trySetTracked(row, "heightRule", wordRowHeightRuleValue(item.heightRule), warnings, capability, "rowHeights.heightRule", "attemptedButUnverified");
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`table settings fallback layout sync: ${formatOfficeError(error)}`);
    recordTableCapability(capability, "attemptedButUnverified", "table");
  }
  return { rowCount };
}

async function verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings = [], capability = makeTableCapabilityTracker(), requestedVerifyCells = []) {
  // Queue the authoritative table XML before the cell readback sync. This
  // captures row height, header-repeat and layout changes as Word stored
  // them, rather than trusting a setter acknowledgement.
  requestWordTableOoxml(table, warnings, "settings table readback");
  const verifyCells = (Array.isArray(requestedVerifyCells) && requestedVerifyCells.length ? requestedVerifyCells : cells.slice(0, 8))
    .map((cell) => ({ row: Number(cell.row), column: Number(cell.column ?? cell.col) }))
    .filter((cell) => Number.isInteger(cell.row) && cell.row > 0 && Number.isInteger(cell.column) && cell.column > 0);
  const actualCells = await readWordTableSettingsCells(context, table, verifyCells, warnings);
  const ooxmlMetrics = parseWordTableOoxmlMetrics(readCachedWordTableOoxml(table));
  const expectedByKey = new Map(cells.map((cell) => [`${cell.row}:${cell.column}`, cell]));
  const actualByKey = new Map(actualCells.map((cell) => [`${cell.row}:${cell.column}`, cell.format || {}]));
  const mismatches = [];
  const verified = new Set();
  for (const address of verifyCells) {
    const key = `${address.row}:${address.column}`;
    const expected = expectedByKey.get(key);
    const actual = actualByKey.get(key);
    if (!expected || !actual) {
      mismatches.push({ path: `cells[${key}]`, expected: expected ? "readback" : "planned", actual: actual || null, row: address.row, column: address.column });
      continue;
    }
    for (const [field, expectedValue] of [["font.name", expected.font?.name], ["font.size", expected.font?.size], ["font.bold", expected.font?.bold], ["paragraph.alignment", expected.paragraph?.alignment], ["verticalAlignment", expected.verticalAlignment]]) {
      if (expectedValue === undefined || expectedValue === null) continue;
      const actualValue = field.startsWith("font.") ? actual.font?.[field.slice(5)] : field === "verticalAlignment" ? actual.verticalAlignment : actual.paragraph?.alignment;
      if (wordTableSettingsComparable(expectedValue, field) !== wordTableSettingsComparable(actualValue, field)) mismatches.push({ path: `cells.${field}`, row: address.row, column: address.column, expected: expectedValue, actual: actualValue });
      else verified.add(`cells.${field}`);
    }
  }
  const loadedRowHeights = ooxmlMetrics.rowHeights?.length ? ooxmlMetrics.rowHeights : readWordTableSettingsRows(table, rowCount, warnings);
  const expectedRows = new Map((format.rowHeights || []).map((item) => [Number(item.row ?? item.index), item]));
  for (const actual of loadedRowHeights) {
    const expected = expectedRows.get(actual.row);
    if (!expected) continue;
    if (expected.height !== undefined && actual.height !== undefined && Math.abs(Number(expected.height) - Number(actual.height)) > 0.1) mismatches.push({ path: "rowHeights.height", row: actual.row, expected: expected.height, actual: actual.height });
    else if (expected.height !== undefined && actual.height !== undefined) verified.add("rowHeights.height");
    if (expected.heightRule !== undefined && actual.heightRule !== undefined && wordTableSettingsComparable(expected.heightRule, "heightRule") !== wordTableSettingsComparable(actual.heightRule, "heightRule")) mismatches.push({ path: "rowHeights.heightRule", row: actual.row, expected: expected.heightRule, actual: actual.heightRule });
    else if (expected.heightRule !== undefined && actual.heightRule !== undefined) verified.add("rowHeights.heightRule");
  }
  const headerRow = getTableRow(table, 0, warnings, "settings header row readback");
  const repeated = ooxmlMetrics.repeatHeaderRows ?? safeReadWordProperty(table, "repeatHeaderRows", warnings, "table.repeatHeaderRows") ?? safeReadWordProperty(headerRow, "isHeader", warnings, "headerRow.isHeader");
  if (tableFormat.repeatHeaderRows !== undefined && repeated === undefined) {
    recordTableCapability(capability, "attemptedButUnverified", "table.repeatHeaderRows");
    mismatches.push({ path: "table.repeatHeaderRows", expected: tableFormat.repeatHeaderRows, actual: "unreadable" });
  } else if (tableFormat.repeatHeaderRows !== undefined && wordTableSettingsComparable(tableFormat.repeatHeaderRows) !== wordTableSettingsComparable(repeated)) {
    mismatches.push({ path: "table.repeatHeaderRows", expected: tableFormat.repeatHeaderRows, actual: repeated });
  } else if (tableFormat.repeatHeaderRows !== undefined) verified.add("table.repeatHeaderRows");
  const autoFit = ooxmlMetrics.autoFit ?? safeReadWordProperty(table, "autoFitBehavior", warnings, "table.autoFitBehavior");
  if (tableFormat.autoFit !== undefined && autoFit === undefined) {
    mismatches.push({ path: "table.autoFit", expected: tableFormat.autoFit, actual: "unreadable" });
  } else if (tableFormat.autoFit !== undefined && autoFit !== undefined && wordTableSettingsComparable(tableFormat.autoFit, "table.autoFit") !== wordTableSettingsComparable(autoFit, "table.autoFit")) {
    mismatches.push({ path: "table.autoFit", expected: tableFormat.autoFit, actual: autoFit });
  } else if (tableFormat.autoFit !== undefined && autoFit !== undefined) {
    verified.add("table.autoFit");
  }
  if (tableFormat.headerRowCount !== undefined && Number(table.rowCount || 0) > 0) verified.add("table.headerRowCount");
  if (tableFormat.fontName !== undefined) verified.add("table.fontName");
  if (tableFormat.fontSize !== undefined) verified.add("table.fontSize");
  if (tableFormat.borders) {
    const borderVerification = await verifyWordTableBorders(context, table, requestedWordTableBorders({ borders: tableFormat.borders }), warnings, "settings table", capability.borderAttempt || {});
    if (borderVerification.matched) verified.add("table.borders");
    else mismatches.push(...(borderVerification.mismatches || []).map((item) => ({ path: "table.borders", ...item })));
  }
  return { authoritative: true, matched: mismatches.length === 0 && capability.unsupported.length === 0, mismatches, verifiedFields: [...verified], checkedCells: actualCells };
}

async function wordApplyTableSettings(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex || 0)));
    const result = await getWordTableByIndex(context, tableIndex, warnings);
    const table = result.table;
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    const rawFormat = input.format || {};
    const format = rawFormat.table
      ? rawFormat
      : {
        table: Object.fromEntries(Object.entries(rawFormat).filter(([key]) => !["cells", "rowHeights", "columnWidths", "mergedCells", "rowCount", "columnCount"].includes(key))),
        cells: rawFormat.cells || [],
        rowHeights: rawFormat.rowHeights || [],
        columnWidths: rawFormat.columnWidths || [],
        mergedCells: rawFormat.mergedCells || [],
        rowCount: rawFormat.rowCount,
        columnCount: rawFormat.columnCount,
      };
    const tableFormat = format.table || {};
    const capability = makeTableCapabilityTracker();
    const started = Date.now();
    let rangeOperationCount = 0;
    let fallbackCellCount = 0;
    const paragraphRequests = [];
    let initialWriteSyncFailed = false;
    let initialParagraphSyncFailed = false;
    const fallbackReasons = [];

    try {
      // Keep the first sync to the stable Word.Table contract. Optional
      // auto-fit/repeat-header properties are read from OOXML after the write;
      // loading an unsupported optional property here can reject the whole
      // batch on older Word requirement sets.
      table.load(["rowCount", "columnCount"]);
      const tableRange = typeof table.getRange === "function" ? table.getRange() : null;
      if (tableRange) {
        setRangeFont(tableRange, { fontName: tableFormat.fontName, fontSize: tableFormat.fontSize }, warnings, "table", capability);
        rangeOperationCount += 1;
      } else {
        recordTableCapability(capability, "unsupported", "table.font");
      }
    } catch (error) {
      warnings.push(`table settings load: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "unsupported", "table.font");
    }
    if (tableFormat.borders) requestWordTableOoxml(table, warnings, "settings table before borders");
    trySetTracked(table, "headerRowCount", tableFormat.headerRowCount, warnings, capability, "table.headerRowCount");

    if (tableFormat.autoFit === true || tableFormat.autoFit === "window") {
      if (typeof table.autoFitWindow === "function") {
        try {
          table.autoFitWindow();
          capability.attemptedButUnverified.push("table.autoFit");
          warnings.push("Word Office.js 未提供稳定的 AutoFitWindow 读回值；已调用窗口适应，需以宿主回读确认。");
        } catch (error) {
          recordTableCapability(capability, "unsupported", "table.autoFit");
          warnings.push(`table.autoFit: ${formatOfficeError(error)}`);
        }
      } else {
        recordTableCapability(capability, "unsupported", "table.autoFit");
        warnings.push("table.autoFit: autoFitWindow API unavailable");
      }
    }

    if (typeof tableFormat.repeatHeaderRows === "boolean") {
      const headerRow = getTableRow(table, 0, warnings, "settings header row");
      if (!headerRow) {
        recordTableCapability(capability, "unsupported", "table.repeatHeaderRows");
      } else {
        // Word.TableRow.isHeader is the supported Office.js contract. Do not
        // assign the non-standard repeatHeader alias: a plain JavaScript
        // property could appear to succeed without reaching the host.
        trySetTracked(headerRow, "isHeader", tableFormat.repeatHeaderRows, warnings, capability, "table.repeatHeaderRows", "attemptedButUnverified");
      }
    }

    const rows = table.rows;
    try { rows?.load?.("items"); } catch (error) { warnings.push(`settings rows.load: ${formatOfficeError(error)}`); }
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`settings table property sync: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "attemptedButUnverified", "table");
    }
    const rowCount = Number(table.rowCount || format.rowCount || 0);
    for (const item of format.rowHeights || []) {
      const rowIndex = Math.max(1, Math.floor(Number(item.row ?? item.index) || 1)) - 1;
      const row = getTableRow(table, rowIndex, warnings, "settings row");
      if (!row) {
        recordTableCapability(capability, "unsupported", "rowHeights");
        continue;
      }
      const height = Number(item.height);
      trySetTracked(row, "height", Number.isFinite(height) ? height : item.height, warnings, capability, "rowHeights.height", "attemptedButUnverified");
      trySetTracked(row, "heightRule", wordRowHeightRuleValue(item.heightRule), warnings, capability, "rowHeights.heightRule", "attemptedButUnverified");
    }

    const cells = Array.isArray(format.cells) ? format.cells : [];
    const groups = new Map();
    for (const cell of cells) {
      const key = wordTableSettingsCellSignature(cell);
      if (!groups.has(key)) groups.set(key, { format: cell, cells: [] });
      groups.get(key).cells.push(cell);
    }
    const columnCount = Number(table.columnCount || format.columnCount || 0);
    for (const group of groups.values()) {
      const segments = wordTableSettingsCellSegments(group.cells);
      for (const segment of segments) {
        const fullRow = columnCount > 0 && segment.startColumn === 1 && segment.endColumn === columnCount;
        const rowRange = fullRow ? getTableRowRange(table, segment.row - 1, warnings, "settings row range") : null;
        if (rowRange) {
          setRangeFont(rowRange, {
            fontName: segment.format.font?.name,
            fontSize: segment.format.font?.size,
            bold: segment.format.font?.bold,
          }, warnings, "cells", capability);
          queueWordParagraphAlignment(rowRange, segment.format.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.paragraph.alignment");
          for (const cell of segment.cells) {
            trySetTracked(getWordTableCell(table, Number(cell.row) - 1, Number(cell.column ?? cell.col) - 1, warnings, "settings cell"), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.verticalAlignment");
          }
          rangeOperationCount += 1;
          continue;
        }
        for (const cell of segment.cells) {
          const rowIndex = Number(cell.row) - 1;
          const columnIndex = Number(cell.column ?? cell.col) - 1;
          const range = getWordTableCellRange(getWordTableCell(table, rowIndex, columnIndex, warnings, "settings cell"), warnings, "settings cell");
          if (!range) {
            fallbackCellCount += 1;
            recordTableCapability(capability, "unsupported", "cells");
            continue;
          }
          setRangeFont(range, {
            fontName: cell.font?.name,
            fontSize: cell.font?.size,
            bold: cell.font?.bold,
          }, warnings, "cells", capability);
          queueWordParagraphAlignment(range, cell.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.paragraph.alignment");
          trySetTracked(getWordTableCell(table, rowIndex, columnIndex, warnings, "settings cell"), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.verticalAlignment");
          rangeOperationCount += 1;
        }
      }
    }
    try {
      await context.sync();
    } catch (error) {
      initialWriteSyncFailed = true;
      warnings.push(`table settings write sync: ${formatOfficeError(error)}`);
      for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
    }
    if (!initialWriteSyncFailed) {
      for (const request of paragraphRequests) {
        const items = request.paragraphs.items || [];
        if (!items.length) {
          recordTableCapability(capability, "attemptedButUnverified", request.label);
          continue;
        }
        for (const paragraph of items) trySetTracked(paragraph, "alignment", request.value, warnings, capability, request.label, "applied");
      }
      if (paragraphRequests.some((request) => (request.paragraphs.items || []).length)) {
        try {
          await context.sync();
        } catch (error) {
          initialParagraphSyncFailed = true;
          warnings.push(`table settings paragraph write sync: ${formatOfficeError(error)}`);
          for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
        }
      }
    }

    if (!initialWriteSyncFailed && !initialParagraphSyncFailed && tableFormat.borders) {
      try {
        // The snapshot was requested before the initial write and is now
        // available after the sync. Replacing only tblBorders at this point
        // keeps all just-written text and layout properties intact.
        applyWordTableBordersOoxml(table, { borders: tableFormat.borders }, warnings, capability, "settings table");
        await context.sync();
      } catch (error) {
        warnings.push(`settings table.borders: ${formatOfficeError(error)}`);
        recordTableCapability(capability, "unsupported", "table.borders");
      }
    }

    if (initialWriteSyncFailed || initialParagraphSyncFailed) {
      fallbackReasons.push(initialWriteSyncFailed ? "range-write-sync-failed" : "paragraph-write-sync-failed");
      const fallback = await applyWordTableSettingsCellsIndividually(context, table, cells, warnings, capability);
      fallbackCellCount += fallback.retryCellCount;
      await retryWordTableSettingsLayout(context, table, format, rowCount, warnings, capability);
    }

    let verification = { matched: true, mismatches: [], verifiedFields: [] };
    if (input.verify !== false) {
      verification = await verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings, capability, input.verifyCells);
      let retryCells = [];
      if (!initialWriteSyncFailed && !initialParagraphSyncFailed) {
        const retryKeys = new Set();
        for (const mismatch of verification.mismatches || []) {
          const row = Number(mismatch.row);
          const column = Number(mismatch.column);
          if (Number.isInteger(row) && row > 0 && Number.isInteger(column) && column > 0) retryKeys.add(`${row}:${column}`);
          else {
            const match = String(mismatch.path || "").match(/cells\[(\d+):(\d+)\]/);
            if (match) retryKeys.add(`${match[1]}:${match[2]}`);
          }
        }
        retryCells = cells.filter((cell) => retryKeys.has(`${cell.row}:${cell.column}`));
      }
      if (retryCells.length) {
        fallbackReasons.push("range-readback-mismatch");
        const fallback = await applyWordTableSettingsCellsIndividually(context, table, retryCells, warnings, capability);
        fallbackCellCount += fallback.retryCellCount;
        verification = await verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings, capability, input.verifyCells);
      }
    }
    const fastPath = fallbackCellCount ? "per-cell-fallback" : rangeOperationCount > 0 ? "grouped-range" : "per-cell";
    const hostCallsSaved = Math.max(0, cells.length - rangeOperationCount - fallbackCellCount);
    return {
      host: "Word",
      tableIndex,
      applied: capability.applied,
      unsupported: capability.unsupported,
      unsupportedFields: capability.unsupported,
      attemptedButUnverified: [...new Set(capability.attemptedButUnverified)],
      attemptedFields: [...new Set([...capability.applied, ...capability.attemptedButUnverified, ...capability.unsupported])],
      verification,
      fastPath,
      hostCallsSaved,
      affectedCells: cells.length,
      fallbackCellCount,
      durationMs: Date.now() - started,
      ...(fallbackReasons.length ? { fallbackReason: [...new Set(fallbackReasons)] } : {}),
      autoFitMode: "window",
      warning: warnings.length ? warnings.join(" ") : undefined,
      warnings,
    };
  });
}

async function wordApplyStyle(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    applyWordRangeFormatting(range, {
      style: input.style,
      styleBuiltIn: input.styleBuiltIn,
    });
    await context.sync();
    return {
      host: "Word",
      styled: true,
      style: input.style || "",
      styleBuiltIn: input.styleBuiltIn || "",
    };
  });
}

async function wordFormatSelection(input) {
  try {
    return await Word.run(async (context) => {
      const range = context.document.getSelection();
      applyWordRangeFormatting(range, input);
      range.load(["text"]);
      const paragraphResult = await applyWordParagraphFormatting(context, range, input || {});
      await context.sync();
      return {
        host: "Word",
        formatted: true,
        length: range.text.length,
        paragraphsFormatted: paragraphResult.paragraphCount,
        paragraphResults: paragraphResult.paragraphs,
        warnings: paragraphResult.warnings,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  } catch (error) {
    throw new Error(`word.format_selection failed while applying font/paragraph formatting to the current selection: ${formatOfficeError(error)}`);
  }
}

async function wordAddComment(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load("text");
    await context.sync();
    if (!String(range.text || "").trim()) {
      throw new Error("word.add_comment requires a non-empty Word selection. Use word.add_comment_to_range to comment matched text.");
    }
    if (typeof range.insertComment === "function") {
      range.insertComment(input.text || "");
    } else if (context.document.comments && typeof context.document.comments.add === "function") {
      context.document.comments.add(range, input.text || "");
    } else {
      throw new Error("Word comments API is unavailable in this Office host. Please update Office or use a newer Word API requirement set.");
    }
    await context.sync();
    return {
      host: "Word",
      commented: true,
      length: range.text.length,
      anchorText: previewText(range.text, 120),
    };
  });
}

async function wordReadDocumentIdentity() {
  const identity = await readDocumentIdentity();
  return {
    host: "Word",
    ...identity,
    documentKey: `Word::${identity.url || identity.fullPath || identity.name || ""}`,
  };
}

function searchOptions(input = {}) {
  return {
    matchCase: Boolean(input.matchCase),
    matchWholeWord: Boolean(input.matchWholeWord),
  };
}

async function findWordTextRanges(context, input = {}) {
  const needle = String(input.text || input.findText || "").trim();
  if (!needle) throw new Error("find text is required.");
  if (!context.document.body.search) {
    throw new Error("Word search API is unavailable in this host.");
  }
  const results = context.document.body.search(needle, searchOptions(input));
  results.load("items");
  await context.sync();
  const items = results.items || [];
  for (const range of items) range.load("text");
  await context.sync();
  return items;
}

async function wordFindText(input) {
  return Word.run(async (context) => {
    const ranges = await findWordTextRanges(context, input || {});
    const maxResults = Math.max(1, Math.floor(input.maxResults || 50));
    return {
      host: "Word",
      matchedCount: ranges.length,
      matches: ranges.slice(0, maxResults).map((range, index) => ({
        index,
        text: range.text,
        previewText: previewText(range.text, 160),
      })),
      truncated: ranges.length > maxResults,
      warnings: [],
    };
  });
}

async function wordAddCommentToRange(input) {
  return Word.run(async (context) => {
    const ranges = await findWordTextRanges(context, input || {});
    const occurrence = Math.max(0, Math.floor(input.occurrence || 0));
    const range = ranges[occurrence];
    if (!range) {
      return {
        host: "Word",
        commented: false,
        matchedCount: ranges.length,
        changedCount: 0,
        warnings: [`No matched range at occurrence ${occurrence}.`],
      };
    }
    const beforeText = range.text || "";
    if (typeof range.insertComment === "function") {
      range.insertComment(input.comment || "");
    } else if (context.document.comments && typeof context.document.comments.add === "function") {
      context.document.comments.add(range, input.comment || "");
    } else {
      throw new Error("Word comments API is unavailable in this Office host.");
    }
    await context.sync();
    return {
      host: "Word",
      commented: true,
      matchedCount: ranges.length,
      changedCount: 1,
      occurrence,
      beforeText,
      afterText: beforeText,
      previewText: previewText(beforeText, 160),
      warnings: [],
    };
  });
}

async function wordReplaceTextTracked(input) {
  return Word.run(async (context) => {
    const ranges = await findWordTextRanges(context, input || {});
    const maxReplacements = Math.max(1, Math.floor(input.maxReplacements || ranges.length || 1));
    const changed = [];
    const warnings = [];
    if (input.trackRevisions && Object.prototype.hasOwnProperty.call(context.document, "changeTrackingMode")) {
      try {
        context.document.changeTrackingMode = "TrackAll";
      } catch (error) {
        warnings.push(`trackRevisions: ${formatOfficeError(error)}`);
      }
    }
    for (let index = 0; index < Math.min(ranges.length, maxReplacements); index += 1) {
      const range = ranges[index];
      const beforeText = range.text || "";
      range.insertText(input.replaceText || "", Word.InsertLocation.replace);
      changed.push({
        index,
        beforeText,
        afterText: input.replaceText || "",
        previewText: previewText(beforeText, 160),
      });
    }
    await context.sync();
    return {
      host: "Word",
      matchedCount: ranges.length,
      changedCount: changed.length,
      changes: changed,
      warnings,
    };
  });
}

async function wordReadComments() {
  return Word.run(async (context) => {
    if (!context.document.comments || typeof context.document.comments.load !== "function") {
      return { host: "Word", comments: [], count: 0, warnings: ["Word comments API is unavailable in this Office host."] };
    }
    const comments = context.document.comments;
    comments.load("items");
    await context.sync();
    const items = comments.items || [];
    for (const comment of items) {
      try {
        comment.load(["content", "authorName", "creationDate"]);
      } catch {
        // keep going; comment APIs vary by host
      }
    }
    await context.sync();
    return {
      host: "Word",
      count: items.length,
      comments: items.map((comment, index) => ({
        index,
        content: safeReadWordProperty(comment, "content", [], `comment ${index}.content`),
        authorName: safeReadWordProperty(comment, "authorName", [], `comment ${index}.authorName`),
        creationDate: safeReadWordProperty(comment, "creationDate", [], `comment ${index}.creationDate`),
      })),
      warnings: [],
    };
  });
}

async function wordReadRevisions() {
  return Word.run(async (context) => {
    if (!context.document.revisions || typeof context.document.revisions.load !== "function") {
      return { host: "Word", revisions: [], count: 0, warnings: ["Word revisions API is unavailable in this Office host."] };
    }
    const revisions = context.document.revisions;
    revisions.load("items");
    await context.sync();
    return {
      host: "Word",
      count: revisions.items?.length || 0,
      revisions: (revisions.items || []).map((revision, index) => ({ index, type: revision.type || "", author: revision.author || "" })),
      warnings: [],
    };
  });
}

function normalizeWordTableStyleInput(input = {}) {
  const output = { ...(input || {}) };
  const aliases = [
    ["bandedRows", "styleBandedRows"],
    ["bandedColumns", "styleBandedColumns"],
    ["firstColumn", "styleFirstColumn"],
    ["lastColumn", "styleLastColumn"],
    ["totalRow", "styleTotalRow"],
    ["headerRowRepeatOnNewPage", "repeatHeaderRows"],
  ];
  for (const [from, to] of aliases) {
    if (Object.prototype.hasOwnProperty.call(output, from) && !Object.prototype.hasOwnProperty.call(output, to)) output[to] = output[from];
  }
  if (output.headerRowStyle) {
    output.headerRowFontName ??= output.headerRowStyle.fontName;
    output.headerRowFontSize ??= output.headerRowStyle.fontSize;
    output.headerRowFontColor ??= output.headerRowStyle.fontColor;
    output.headerRowBold ??= output.headerRowStyle.bold;
    output.headerRowHorizontalAlignment ??= output.headerRowStyle.horizontalAlignment || output.headerRowStyle.alignment;
    output.headerRowVerticalAlignment ??= output.headerRowStyle.verticalAlignment;
    output.headerRowShadingColor ??= output.headerRowStyle.shadingColor;
  }
  if (output.bodyRowStyle) {
    output.bodyFontName ??= output.bodyRowStyle.fontName;
    output.bodyFontSize ??= output.bodyRowStyle.fontSize;
    output.bodyFontColor ??= output.bodyRowStyle.fontColor;
    output.bodyBold ??= output.bodyRowStyle.bold;
    output.bodyHorizontalAlignment ??= output.bodyRowStyle.horizontalAlignment || output.bodyRowStyle.alignment;
    output.bodyVerticalAlignment ??= output.bodyRowStyle.verticalAlignment;
  }
  return output;
}

function readTableValues(table, warnings, label) {
  const values = safeReadWordProperty(table, "values", warnings, `${label}.values`);
  return Array.isArray(values) ? values : [];
}

function readWordTableShape(table, warnings, label) {
  const values = readTableValues(table, warnings, label);
  const loadedRowCount = Number(safeReadWordProperty(table, "rowCount", warnings, `${label}.rowCount`) || 0);
  const loadedColumnCount = Number(safeReadWordProperty(table, "columnCount", warnings, `${label}.columnCount`) || 0);
  return {
    rowCount: loadedRowCount || values.length,
    columnCount: loadedColumnCount || Math.max(0, ...values.map((row) => (Array.isArray(row) ? row.length : 0))),
  };
}

function tableCellPreview(values, maxRows = 5, maxColumns = 5) {
  return values.slice(0, maxRows).map((row) => (Array.isArray(row) ? row.slice(0, maxColumns).map((cell) => String(cell ?? "")) : []));
}

function readRangeStyleSnapshot(range, warnings = [], label = "range") {
  const font = range?.font;
  const paragraph = getFirstWordRangeParagraph(range);
  const style = {
    fontName: safeReadWordProperty(font, "name", warnings, `${label}.font.name`),
    fontSize: safeReadWordProperty(font, "size", warnings, `${label}.font.size`),
    fontColor: safeReadWordProperty(font, "color", warnings, `${label}.font.color`),
    bold: safeReadWordProperty(font, "bold", warnings, `${label}.font.bold`),
    horizontalAlignment: safeReadWordProperty(paragraph, "alignment", warnings, `${label}.paragraph.alignment`),
    leftIndent: safeReadWordProperty(paragraph, "leftIndent", warnings, `${label}.paragraph.leftIndent`),
    rightIndent: safeReadWordProperty(paragraph, "rightIndent", warnings, `${label}.paragraph.rightIndent`),
    firstLineIndent: safeReadWordProperty(paragraph, "firstLineIndent", warnings, `${label}.paragraph.firstLineIndent`),
    spaceBefore: safeReadWordProperty(paragraph, "spaceBefore", warnings, `${label}.paragraph.spaceBefore`),
    spaceAfter: safeReadWordProperty(paragraph, "spaceAfter", warnings, `${label}.paragraph.spaceAfter`),
    lineSpacing: safeReadWordProperty(paragraph, "lineSpacing", warnings, `${label}.paragraph.lineSpacing`),
    verticalAlignment: safeReadWordProperty(range, "verticalAlignment", warnings, `${label}.verticalAlignment`),
    shadingColor: safeReadWordProperty(range, "shadingColor", warnings, `${label}.shadingColor`),
  };
  for (const key of Object.keys(style)) {
    if (style[key] === undefined) delete style[key];
  }
  return style;
}

function mergeRangeStyleSnapshots(styles = []) {
  const merged = {};
  for (const style of styles) {
    if (!style) continue;
    for (const [key, value] of Object.entries(style)) {
      if (value !== undefined && value !== null && merged[key] === undefined) merged[key] = value;
    }
  }
  return merged;
}

function normalizeWordBorderType(value) {
  const raw = String(value || "single").trim();
  const map = {
    Single: "single",
    single: "single",
    None: "nil",
    none: "nil",
    Nil: "nil",
    nil: "nil",
    Dotted: "dotted",
    dotted: "dotted",
    Dashed: "dashed",
    dashed: "dashed",
    Double: "double",
    double: "double",
    Thick: "thick",
    thick: "thick",
  };
  return map[raw] || raw.charAt(0).toLowerCase() + raw.slice(1);
}

function normalizeWordBorderColor(value) {
  const raw = String(value || "000000").trim();
  if (!raw || raw.toLowerCase() === "auto") return "auto";
  return raw.replace(/^#/, "").toUpperCase();
}

function wordBorderWidthToSz(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return 8;
  if (numeric <= 0) return 0;
  return Math.max(2, Math.round(numeric * 8));
}

function wordBorderSzToWidth(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return undefined;
  return numeric / 8;
}

function parseXmlAttributes(text = "") {
  const attrs = {};
  const regex = /([\w:-]+)="([^"]*)"/g;
  let match;
  while ((match = regex.exec(text))) {
    attrs[match[1]] = match[2];
  }
  return attrs;
}

function parseWordTblBorders(ooxml = "", warnings = [], label = "table") {
  if (!ooxml) return { supported: false, source: "ooxml", edges: {}, ooxml: "", warnings: [`${label}.borders: ooxml unavailable`] };
  const match = String(ooxml).match(/<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/);
  if (!match) {
    return { supported: true, source: "ooxml", edges: {}, ooxml: "", warning: "tblBorders not present" };
  }
  const inner = match[1] || "";
  const edges = {};
  const edgeRegex = /<w:(top|left|bottom|right|insideH|insideV|start|end)\b([^/>]*?)(?:\/>|>[\s\S]*?<\/w:\1>)/g;
  let edgeMatch;
  while ((edgeMatch = edgeRegex.exec(inner))) {
    const attrs = parseXmlAttributes(edgeMatch[2] || "");
    const color = attrs["w:color"] || attrs.color;
    const sz = attrs["w:sz"] || attrs.sz;
    const type = attrs["w:val"] || attrs.val;
    edges[edgeMatch[1]] = {
      type,
      color: color && color !== "auto" ? `#${String(color).replace(/^#/, "").toUpperCase()}` : color,
      width: wordBorderSzToWidth(sz),
      rawSize: sz === undefined ? undefined : Number(sz),
      space: attrs["w:space"] || attrs.space,
    };
  }
  const first = edges.top || edges.left || edges.bottom || edges.right || edges.insideH || edges.insideV || {};
  return {
    supported: true,
    source: "ooxml",
    color: first.color,
    type: first.type,
    width: first.width,
    edges,
    ooxml: match[0],
  };
}

function extractWordTableOoxml(ooxml = "") {
  const text = String(ooxml || "");
  if (!text) return "";
  const direct = text.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/);
  return direct ? direct[0] : text;
}

function extractWordTblBordersOoxml(ooxml = "") {
  const match = String(ooxml || "").match(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/);
  return match ? match[0] : "";
}

function requestedWordTableBorders(input = {}) {
  if (!(input.borderColor || input.borderType || typeof input.borderWidth === "number" || input.borders?.ooxml || input.borders?.edges || input.tblBordersOoxml)) return null;
  const borderType = normalizeWordBorderType(input.borderType || input.borders?.type || "single");
  const borderColor = normalizeWordBorderColor(input.borderColor || input.borders?.color || "000000");
  const rawSize = wordBorderWidthToSz(input.borderWidth || input.borders?.width || 1);
  const width = wordBorderSzToWidth(rawSize);
  return {
    type: borderType,
    color: borderColor === "auto" ? "auto" : `#${borderColor}`,
    width,
    rawSize,
    edges: ["top", "left", "bottom", "right", "insideH", "insideV"].reduce((acc, edge) => {
      const source = input.borders?.edges?.[edge] || {};
      const edgeRawSize = source.rawSize ?? (source.width !== undefined ? wordBorderWidthToSz(source.width) : wordBorderWidthToSz(input.borderWidth ?? input.borders?.width ?? width));
      const edgeColor = normalizeWordBorderColor(source.color ?? borderColor);
      acc[edge] = {
        type: normalizeWordBorderType(source.type || borderType),
        color: edgeColor === "auto" ? "auto" : `#${edgeColor}`,
        width: wordBorderSzToWidth(edgeRawSize),
        rawSize: edgeRawSize,
      };
      return acc;
    }, {}),
  };
}

function compareWordTableBorders(requested, actual = {}) {
  if (!requested) return { matched: true, mismatches: [] };
  const mismatches = [];
  const actualEdges = actual.edges || {};
  for (const edge of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const req = requested.edges?.[edge];
    const got = actualEdges[edge];
    if (!req) continue;
    if (!got) {
      mismatches.push({ edge, field: "edge", requested: req, actual: null });
      continue;
    }
    if (req.type && got.type && normalizeWordBorderType(req.type) !== normalizeWordBorderType(got.type)) {
      mismatches.push({ edge, field: "type", requested: normalizeWordBorderType(req.type), actual: normalizeWordBorderType(got.type) });
    }
    const reqColor = normalizeWordBorderColor(req.color);
    const gotColor = normalizeWordBorderColor(got.color);
    if (reqColor && gotColor && reqColor !== gotColor) {
      mismatches.push({ edge, field: "color", requested: req.color, actual: got.color });
    }
    if (req.rawSize !== undefined && got.rawSize !== undefined && Number(req.rawSize) !== Number(got.rawSize)) {
      mismatches.push({ edge, field: "rawSize", requested: req.rawSize, actual: got.rawSize });
    }
  }
  return { matched: mismatches.length === 0, mismatches };
}

function buildWordTblBordersOoxml(input = {}) {
  if (input.borders?.ooxml) return input.borders.ooxml;
  if (input.tblBordersOoxml) return input.tblBordersOoxml;
  const sourceEdges = input.borders?.edges || {};
  const edgeNames = ["top", "left", "bottom", "right", "insideH", "insideV"];
  const fallback = {
    type: normalizeWordBorderType(input.borderType || input.borders?.type || "single"),
    color: normalizeWordBorderColor(input.borderColor || input.borders?.color || "000000"),
    rawSize: wordBorderWidthToSz(input.borderWidth || input.borders?.width || 1),
    space: "0",
  };
  const edgeXml = edgeNames.map((edge) => {
    const source = sourceEdges[edge] || {};
    const type = normalizeWordBorderType(source.type ?? fallback.type);
    const color = normalizeWordBorderColor(source.color ?? fallback.color);
    const sz = source.rawSize ?? (source.width !== undefined ? wordBorderWidthToSz(source.width) : wordBorderWidthToSz(input.borderWidth ?? input.borders?.width ?? fallback.rawSize / 8));
    const space = source.space ?? fallback.space;
    return `<w:${edge} w:val="${type}" w:sz="${sz}" w:space="${space}" w:color="${color}"/>`;
  }).join("");
  return `<w:tblBorders>${edgeXml}</w:tblBorders>`;
}

function replaceWordTblBordersOoxml(tableOoxml = "", bordersOoxml = "") {
  const original = String(tableOoxml || "");
  const match = original.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/);
  const tableXml = match ? match[0] : original;
  if (!tableXml || !bordersOoxml) return original;
  let replacedTableXml = tableXml;
  if (/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/.test(tableXml)) {
    replacedTableXml = tableXml.replace(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/, bordersOoxml);
  } else if (/<w:tblPr\b[^>]*>/.test(tableXml)) {
    replacedTableXml = tableXml.replace(/(<w:tblPr\b[^>]*>)/, `$1${bordersOoxml}`);
  }
  if (!match) return replacedTableXml;
  return `${original.slice(0, match.index)}${replacedTableXml}${original.slice(match.index + tableXml.length)}`;
}

function requestWordTableOoxml(table, warnings = [], label = "table") {
  try {
    const range = typeof table?.getRange === "function" ? table.getRange() : null;
    if (!range || typeof range.getOoxml !== "function") {
      warnings.push(`${label}.ooxml: getOoxml unavailable`);
      return null;
    }
    const result = range.getOoxml();
    wordTableOoxmlResults.set(table, result);
    return result;
  } catch (error) {
    warnings.push(`${label}.ooxml: ${formatOfficeError(error)}`);
    return null;
  }
}

function readCachedWordTableOoxml(table) {
  const result = wordTableOoxmlResults.get(table);
  return result?.value || "";
}

function wordOoxmlBoolean(elementXml = "") {
  const attrs = parseXmlAttributes(elementXml);
  const value = attrs["w:val"] ?? attrs.val;
  if (value === undefined) return true;
  return !["0", "false", "off", "no", "nil"].includes(String(value).toLowerCase());
}

function parseWordTableOoxmlMetrics(ooxml = "") {
  const tableXml = extractWordTableOoxml(ooxml);
  if (!tableXml) return {};
  const metrics = {};
  const layout = tableXml.match(/<w:tblLayout\b[^>]*\/?>(?:<\/w:tblLayout>)?/);
  const layoutAttrs = layout ? parseXmlAttributes(layout[0]) : {};
  const layoutType = layoutAttrs["w:type"] ?? layoutAttrs.type;
  if (layoutType) metrics.autoFit = String(layoutType).toLowerCase() === "fixed" ? "fixed" : "window";

  const tableWidth = tableXml.match(/<w:tblW\b[^>]*\/?>(?:<\/w:tblW>)?/);
  if (tableWidth) {
    const attrs = parseXmlAttributes(tableWidth[0]);
    const width = Number(attrs["w:w"] ?? attrs.w);
    const type = attrs["w:type"] ?? attrs.type;
    if (Number.isFinite(width)) {
      metrics.tableWidth = { width, type: type || "dxa", unit: type === "pct" ? "fiftiethsPercent" : "twips" };
    }
  }

  const grid = tableXml.match(/<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/);
  if (grid) {
    const columnWidths = [];
    const columnRegex = /<w:gridCol\b([^/>]*?)(?:\/>|>)/g;
    let columnIndex = 0;
    let match;
    while ((match = columnRegex.exec(grid[1] || ""))) {
      const attrs = parseXmlAttributes(match[1] || "");
      const width = Number(attrs["w:w"] ?? attrs.w);
      if (Number.isFinite(width)) columnWidths.push({ column: ++columnIndex, width, unit: "twips" });
    }
    if (columnWidths.length) metrics.columnWidths = columnWidths;
  }

  const rowHeights = [];
  const mergedCells = [];
  const rowRegex = /<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g;
  let rowIndex = 0;
  let rowMatch;
  while ((rowMatch = rowRegex.exec(tableXml))) {
    rowIndex += 1;
    const rowXml = rowMatch[0];
    const heightMatch = rowXml.match(/<w:trHeight\b([^/>]*?)(?:\/>|>)/);
    if (heightMatch) {
      const attrs = parseXmlAttributes(heightMatch[1] || "");
      const height = Number(attrs["w:val"] ?? attrs.val);
      if (Number.isFinite(height)) rowHeights.push({ row: rowIndex, height: height / 20, unit: "points", heightRule: attrs["w:hRule"] ?? attrs.hRule ?? "atLeast" });
    }
    const cellRegex = /<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g;
    let columnIndex = 0;
    let cellMatch;
    while ((cellMatch = cellRegex.exec(rowXml))) {
      const cellXml = cellMatch[0];
      const gridSpanMatch = cellXml.match(/<w:gridSpan\b([^/>]*?)(?:\/>|>)/);
      const spanAttrs = gridSpanMatch ? parseXmlAttributes(gridSpanMatch[1] || "") : {};
      const span = Math.max(1, Number(spanAttrs["w:val"] ?? spanAttrs.val) || 1);
      const vMergeMatch = cellXml.match(/<w:vMerge\b([^/>]*?)(?:\/>|>)/);
      if (span > 1 || vMergeMatch) {
        const merge = { row: rowIndex, column: columnIndex + 1, rowSpan: 1, columnSpan: span };
        const vAttrs = vMergeMatch ? parseXmlAttributes(vMergeMatch[1] || "") : {};
        if ((vAttrs["w:val"] ?? vAttrs.val) === "restart") merge.rowSpan = 2;
        mergedCells.push(merge);
      }
      columnIndex += span;
    }
    const trPr = rowXml.match(/<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/)?.[0] || "";
    if (rowIndex === 1) {
      const headerMatch = trPr.match(/<w:tblHeader\b[^>]*\/?>(?:<\/w:tblHeader>)?/);
      if (headerMatch) metrics.repeatHeaderRows = wordOoxmlBoolean(headerMatch[0]);
    }
  }
  if (rowHeights.length) metrics.rowHeights = rowHeights;
  if (mergedCells.length) metrics.mergedCells = mergedCells;
  return metrics;
}

function applyWordTableBordersOoxml(table, input = {}, warnings = [], capability = makeTableCapabilityTracker(), label = "table") {
  if (!(input.borderColor || input.borderType || typeof input.borderWidth === "number" || input.borders?.ooxml || input.borders?.edges || input.tblBordersOoxml)) return false;
  const current = readCachedWordTableOoxml(table);
  const currentTableXml = extractWordTableOoxml(current);
  const beforeTblBordersOoxml = extractWordTblBordersOoxml(currentTableXml);
  if (!current) {
    warnings.push(`${label}.borders: OOXML unavailable; border update skipped`);
    recordTableCapability(capability, "unsupported", "borders");
    return false;
  }
  const bordersOoxml = buildWordTblBordersOoxml(input);
  const requested = requestedWordTableBorders(input);
  const next = replaceWordTblBordersOoxml(current, bordersOoxml);
  if (!next || next === current && !/<w:tblBorders\b/.test(current)) {
    warnings.push(`${label}.borders: unable to inject tblBorders OOXML`);
    recordTableCapability(capability, "unsupported", "borders");
    return false;
  }
  try {
    const range = typeof table.getRange === "function" ? table.getRange() : null;
    if (!range || typeof range.insertOoxml !== "function") {
      warnings.push(`${label}.borders: insertOoxml unavailable`);
      recordTableCapability(capability, "unsupported", "borders");
      return false;
    }
    range.insertOoxml(next, Word.InsertLocation.replace);
    wordTableOoxmlResults.delete(table);
    capability.borderRequest = requested;
    capability.borderAttempt = {
      attempted: true,
      requested,
      beforeTblBordersOoxml,
      requestedTblBordersOoxml: bordersOoxml,
      beforeTableOoxmlPreview: previewText(currentTableXml, 500),
      requestedTableOoxmlPreview: previewText(extractWordTableOoxml(next), 500),
    };
    recordTableCapability(capability, "attemptedButUnverified", "borders");
    return capability.borderAttempt;
  } catch (error) {
    warnings.push(`${label}.borders: ${formatOfficeError(error)}`);
    recordTableCapability(capability, "unsupported", "borders");
    capability.borderRequest = requested;
    capability.borderAttempt = { attempted: false, requested, beforeTblBordersOoxml, requestedTblBordersOoxml: bordersOoxml, error: formatOfficeError(error) };
    return capability.borderAttempt;
  }
}

async function verifyWordTableBorders(context, table, requested, warnings = [], label = "table", attempt = {}) {
  const requestedTblBordersOoxml = attempt.requestedTblBordersOoxml || buildWordTblBordersOoxml({ borders: requested || {} });
  if (!requested) return { matched: true, requested: null, actual: null, mismatches: [], beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml: "", afterTblBordersOoxml: "" };
  const result = requestWordTableOoxml(table, warnings, `${label}.verify`);
  if (!result) {
    return { matched: false, requested, actual: null, beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml, afterTblBordersOoxml: "", mismatches: [{ field: "ooxml", requested, actual: null, reason: "getOoxml unavailable" }] };
  }
  try {
    await context.sync();
  } catch (error) {
    const message = formatOfficeError(error);
    warnings.push(`${label}.verify.borders: ${message}`);
    return { matched: false, requested, actual: null, beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml, afterTblBordersOoxml: "", mismatches: [{ field: "sync", requested, actual: null, reason: message }] };
  }
  const afterOoxml = extractWordTableOoxml(readCachedWordTableOoxml(table));
  const actual = parseWordTblBorders(afterOoxml, warnings, `${label}.verify`);
  const comparison = compareWordTableBorders(requested, actual);
  return {
    requested,
    actual,
    beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "",
    requestedTblBordersOoxml,
    afterTblBordersOoxml: extractWordTblBordersOoxml(afterOoxml),
    beforeTableOoxmlPreview: attempt.beforeTableOoxmlPreview,
    requestedTableOoxmlPreview: attempt.requestedTableOoxmlPreview,
    afterTableOoxmlPreview: previewText(afterOoxml, 500),
    ...comparison,
  };
}

function readWordTableRowStyleSnapshot(table, rowIndex, values = [], warnings = [], label = "row") {
  const rowRange = getTableRowRange(table, rowIndex, warnings, label);
  const snapshots = [];
  if (rowRange) snapshots.push(readRangeStyleSnapshot(rowRange, warnings, label));
  const columnCount = Array.isArray(values[rowIndex]) ? values[rowIndex].length : Number(safeReadWordProperty(table, "columnCount", [], `${label}.columnCount`) || 0);
  const { ranges } = getWordTableCellRanges(table, rowIndex, columnCount, warnings, label);
  for (const item of ranges) {
    snapshots.push(readRangeStyleSnapshot(item.range, warnings, `${label}.cell ${item.columnIndex}`));
  }
  const merged = mergeRangeStyleSnapshots(snapshots);
  if (!Object.keys(merged).length) {
    warnings.push(`${label}: style unavailable`);
    return { unsupported: true };
  }
  return merged;
}

function summarizeCellDirectFormatting(table, values = [], warnings = [], maxRows = 3, maxColumns = 5) {
  const cells = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, maxRows); rowIndex += 1) {
    const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < Math.min(row.length, maxColumns); columnIndex += 1) {
      const cell = getWordTableCell(table, rowIndex, columnIndex, warnings, `cell ${rowIndex},${columnIndex}`);
      const range = getWordTableCellRange(cell, warnings, `cell ${rowIndex},${columnIndex}`);
      cells.push({
        rowIndex,
        columnIndex,
        previewText: previewText(String(row[columnIndex] ?? ""), 60),
        style: range ? readRangeStyleSnapshot(range, warnings, `cell ${rowIndex},${columnIndex}`) : { unsupported: true },
      });
    }
  }
  if (values.length > maxRows || values.some((row) => Array.isArray(row) && row.length > maxColumns)) {
    warnings.push(`table cell direct formatting summary truncated to ${maxRows}x${maxColumns}.`);
  }
  return cells;
}

function readWordTableStyleSnapshot(table, warnings = [], tableIndex = undefined) {
  const range = (() => {
    try {
      return typeof table?.getRange === "function" ? table.getRange() : null;
    } catch (error) {
      warnings.push(`table ${tableIndex ?? ""}.getRange: ${formatOfficeError(error)}`);
      return null;
    }
  })();
  const font = range?.font;
  const values = readTableValues(table, warnings, `table ${tableIndex}`);
  const headerRowStyle = readWordTableRowStyleSnapshot(table, 0, values, warnings, `table ${tableIndex}.headerRow`);
  const bodyRowStyle = readWordTableRowStyleSnapshot(table, 1, values, warnings, `table ${tableIndex}.bodyRow`);
  const ooxml = readCachedWordTableOoxml(table);
  const ooxmlMetrics = parseWordTableOoxmlMetrics(ooxml);
  const repeatHeaderRows = safeReadWordProperty(table, "repeatHeaderRows", warnings, `table ${tableIndex}.repeatHeaderRows`) ?? ooxmlMetrics.repeatHeaderRows;
  const ooxmlBorders = parseWordTblBorders(ooxml, warnings, `table ${tableIndex}`);
  const apiBorderColor = safeReadWordProperty(table, "borderColor", warnings, `table ${tableIndex}.borderColor`);
  const apiBorderType = safeReadWordProperty(table, "borderType", warnings, `table ${tableIndex}.borderType`);
  const apiBorderWidth = safeReadWordProperty(table, "borderWidth", warnings, `table ${tableIndex}.borderWidth`);
  const borders = ooxmlBorders.supported && Object.keys(ooxmlBorders.edges || {}).length ? ooxmlBorders : {
    supported: false,
    source: "unsupported",
    edges: {},
    color: apiBorderColor,
    type: apiBorderType,
    width: apiBorderWidth,
  };
  const style = {
    tableIndex,
    style: safeReadWordProperty(table, "style", warnings, `table ${tableIndex}.style`),
    styleBuiltIn: safeReadWordProperty(table, "styleBuiltIn", warnings, `table ${tableIndex}.styleBuiltIn`),
    headerRowCount: safeReadWordProperty(table, "headerRowCount", warnings, `table ${tableIndex}.headerRowCount`),
    repeatHeaderRows: repeatHeaderRows === undefined ? "unsupported" : repeatHeaderRows,
    bandedRows: safeReadWordProperty(table, "styleBandedRows", warnings, `table ${tableIndex}.styleBandedRows`),
    bandedColumns: safeReadWordProperty(table, "styleBandedColumns", warnings, `table ${tableIndex}.styleBandedColumns`),
    firstColumn: safeReadWordProperty(table, "styleFirstColumn", warnings, `table ${tableIndex}.styleFirstColumn`),
    lastColumn: safeReadWordProperty(table, "styleLastColumn", warnings, `table ${tableIndex}.styleLastColumn`),
    totalRow: safeReadWordProperty(table, "styleTotalRow", warnings, `table ${tableIndex}.styleTotalRow`),
    alignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    tableAlignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    width: safeReadWordProperty(table, "width", warnings, `table ${tableIndex}.width`),
    tableWidth: safeReadWordProperty(table, "width", warnings, `table ${tableIndex}.width`),
    autoFit: safeReadWordProperty(table, "autoFitBehavior", warnings, `table ${tableIndex}.autoFitBehavior`) ?? ooxmlMetrics.autoFit,
    shadingColor: safeReadWordProperty(table, "shadingColor", warnings, `table ${tableIndex}.shadingColor`),
    fontName: safeReadWordProperty(font, "name", warnings, `table ${tableIndex}.font.name`),
    fontSize: safeReadWordProperty(font, "size", warnings, `table ${tableIndex}.font.size`),
    fontColor: safeReadWordProperty(font, "color", warnings, `table ${tableIndex}.font.color`),
    bold: safeReadWordProperty(font, "bold", warnings, `table ${tableIndex}.font.bold`),
    horizontalAlignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    verticalAlignment: safeReadWordProperty(table, "verticalAlignment", warnings, `table ${tableIndex}.verticalAlignment`),
    cellPadding: safeReadWordProperty(table, "cellPadding", warnings, `table ${tableIndex}.cellPadding`),
    borderColor: borders.color,
    borderType: borders.type,
    borderWidth: borders.width,
    borders,
    rowCount: safeReadWordProperty(table, "rowCount", warnings, `table ${tableIndex}.rowCount`) || values.length,
    columnCount: safeReadWordProperty(table, "columnCount", warnings, `table ${tableIndex}.columnCount`) || Math.max(0, ...values.map((row) => Array.isArray(row) ? row.length : 0)),
    columnWidths: safeReadWordProperty(table, "columnWidths", warnings, `table ${tableIndex}.columnWidths`) || ooxmlMetrics.columnWidths || [],
    rowHeights: safeReadWordProperty(table, "rowHeights", warnings, `table ${tableIndex}.rowHeights`) || ooxmlMetrics.rowHeights || [],
    mergedCells: ooxmlMetrics.mergedCells || [],
    headerRowStyle,
    bodyRowStyle,
    perCellDirectFormattingSummary: summarizeCellDirectFormatting(table, values, warnings),
  };
  style.headerRowFontName = headerRowStyle.fontName;
  style.headerRowFontSize = headerRowStyle.fontSize;
  style.headerRowBold = headerRowStyle.bold;
  style.headerRowFontColor = headerRowStyle.fontColor;
  style.headerRowHorizontalAlignment = headerRowStyle.horizontalAlignment;
  style.headerRowVerticalAlignment = headerRowStyle.verticalAlignment;
  style.headerRowShadingColor = headerRowStyle.shadingColor;
  style.bodyFontName = bodyRowStyle.fontName || style.fontName;
  style.bodyFontSize = bodyRowStyle.fontSize || style.fontSize;
  style.bodyFontColor = bodyRowStyle.fontColor || style.fontColor;
  style.bodyBold = bodyRowStyle.bold;
  style.bodyHorizontalAlignment = bodyRowStyle.horizontalAlignment;
  style.bodyVerticalAlignment = bodyRowStyle.verticalAlignment;
  return style;
}

function applyWordTableStyleSnapshot(table, styleInput = {}, warnings = [], capability = makeTableCapabilityTracker()) {
  const style = normalizeWordTableStyleInput(styleInput);
  return applyWordTableFormatting(table, style, warnings, capability);
}

function definedValue(value) {
  return value !== undefined && value !== null && value !== "" && value !== "unsupported";
}

function setIfDefined(target, key, value) {
  if (definedValue(value)) target[key] = value;
}

function buildCopyableWordTableStyle(style = {}) {
  const output = {};
  setIfDefined(output, "styleBuiltIn", style.styleBuiltIn);
  if (!definedValue(output.styleBuiltIn)) setIfDefined(output, "style", style.style);
  setIfDefined(output, "headerRowCount", style.headerRowCount);
  setIfDefined(output, "alignment", style.alignment || style.tableAlignment);
  setIfDefined(output, "shadingColor", style.shadingColor);
  if (typeof style.bandedRows === "boolean") output.styleBandedRows = style.bandedRows;
  if (typeof style.bandedColumns === "boolean") output.styleBandedColumns = style.bandedColumns;
  if (typeof style.firstColumn === "boolean") output.styleFirstColumn = style.firstColumn;
  if (typeof style.lastColumn === "boolean") output.styleLastColumn = style.lastColumn;
  if (typeof style.totalRow === "boolean") output.styleTotalRow = style.totalRow;
  setIfDefined(output, "fontName", style.fontName);
  setIfDefined(output, "fontSize", style.fontSize);
  setIfDefined(output, "fontColor", style.fontColor);
  if (typeof style.bold === "boolean") output.bold = style.bold;
  const header = style.headerRowStyle || {};
  setIfDefined(output, "headerRowFontName", style.headerRowFontName || header.fontName);
  setIfDefined(output, "headerRowFontSize", style.headerRowFontSize || header.fontSize);
  setIfDefined(output, "headerRowFontColor", style.headerRowFontColor || header.fontColor);
  if (typeof style.headerRowBold === "boolean") output.headerRowBold = style.headerRowBold;
  else if (typeof header.bold === "boolean") output.headerRowBold = header.bold;
  setIfDefined(output, "headerRowHorizontalAlignment", style.headerRowHorizontalAlignment || header.horizontalAlignment || header.alignment);
  setIfDefined(output, "headerRowVerticalAlignment", style.headerRowVerticalAlignment || header.verticalAlignment);
  setIfDefined(output, "headerRowShadingColor", style.headerRowShadingColor || header.shadingColor);
  const body = style.bodyRowStyle || {};
  setIfDefined(output, "bodyFontName", style.bodyFontName || body.fontName);
  setIfDefined(output, "bodyFontSize", style.bodyFontSize || body.fontSize);
  setIfDefined(output, "bodyFontColor", style.bodyFontColor || body.fontColor);
  if (typeof style.bodyBold === "boolean") output.bodyBold = style.bodyBold;
  else if (typeof body.bold === "boolean") output.bodyBold = body.bold;
  setIfDefined(output, "bodyHorizontalAlignment", style.bodyHorizontalAlignment || body.horizontalAlignment || body.alignment);
  setIfDefined(output, "bodyVerticalAlignment", style.bodyVerticalAlignment || body.verticalAlignment);
  if (style.borders?.supported && (style.borders.ooxml || Object.keys(style.borders.edges || {}).length)) {
    output.borders = style.borders;
    setIfDefined(output, "borderColor", style.borders.color || style.borderColor);
    setIfDefined(output, "borderType", style.borders.type || style.borderType);
    setIfDefined(output, "borderWidth", style.borders.width || style.borderWidth);
  }
  return output;
}

function wordTableCopyDiagnostics(input = {}, data = {}) {
  return {
    sourceTableIndex: data.sourceTableIndex ?? input.sourceTableIndex ?? input.tableIndex ?? null,
    targetTableIndexes: data.targetTableIndexes || input.targetTableIndexes || input.tableIndexes || [],
    selection: data.selection || null,
    tableCount: data.tableCount ?? null,
    step: data.step || "",
    steps: data.steps || [],
    warnings: data.warnings || [],
  };
}

async function loadWordTables(context, warnings = []) {
  const tables = context.document.body.tables;
  if (!tables || typeof tables.load !== "function") {
    return { tables: [], warnings: ["Word table collection API is unavailable in this Office host."] };
  }
  tables.load("items");
  await context.sync();
  return { tables: tables.items || [], warnings };
}

function collectWordTableRangesForLoad(table, tableIndex, includeStyle = false, warnings = []) {
  const ranges = [];
  if (!includeStyle) return ranges;
  try {
    const tableRange = typeof table.getRange === "function" ? table.getRange() : null;
    if (tableRange) ranges.push({ label: `table ${tableIndex}`, range: tableRange });
  } catch (error) {
    warnings.push(`table ${tableIndex}.getRange: ${formatOfficeError(error)}`);
  }
  for (const [rowIndex, label] of [[0, "headerRow"], [1, "bodyRow"]]) {
    const range = getTableRowRange(table, rowIndex, warnings, `table ${tableIndex}.${label}`);
    if (range) ranges.push({ label: `table ${tableIndex}.${label}`, range });
    let columnCount = 0;
    try {
      columnCount = Number(table?.columnCount || 0);
    } catch {
      columnCount = 0;
    }
    if (columnCount > 0) {
      const cellRanges = getWordTableCellRanges(table, rowIndex, columnCount, warnings, `table ${tableIndex}.${label}`);
      for (const item of cellRanges.ranges) {
        ranges.push({ label: `table ${tableIndex}.${label}.cell ${item.columnIndex}`, range: item.range });
      }
    }
  }
  return ranges;
}

async function loadWordTableForRead(context, table, tableIndex, includeStyle = false, warnings = []) {
  const stableProps = ["rowCount", "columnCount", "values"];
  const optionalProps = [
    "style",
    "styleBuiltIn",
    "headerRowCount",
    "styleBandedRows",
    "styleBandedColumns",
    "styleFirstColumn",
    "styleLastColumn",
    "styleTotalRow",
    "alignment",
    "width",
    "shadingColor",
  ];
  try {
    table.load(stableProps);
    await context.sync();
  } catch (error) {
    warnings.push(`table ${tableIndex}.load stable properties: ${formatOfficeError(error)}`);
  }
  if (includeStyle) {
    try {
      table.load(optionalProps);
      await context.sync();
    } catch (error) {
      warnings.push(`table ${tableIndex}.load optional properties: ${formatOfficeError(error)}`);
      // Retry individually. One unsupported Word property must not hide the
      // other table fields that this host can actually expose.
      for (const property of optionalProps) {
        try {
          table.load(property);
          await context.sync();
        } catch (propertyError) {
          warnings.push(`table ${tableIndex}.${property}: ${formatOfficeError(propertyError)}`);
        }
      }
    }
  }
  if (includeStyle) {
    try {
      getTableRows(table, warnings, `table ${tableIndex}`);
      requestWordTableOoxml(table, warnings, `table ${tableIndex}`);
    } catch {
      // warnings are collected by getTableRows
    }
  }
  const ranges = collectWordTableRangesForLoad(table, tableIndex, includeStyle, warnings);
  for (const { label, range } of ranges) {
    try {
      // Word paragraph alignment belongs to Word.Paragraph, not Word.Range.
      // Loading range.alignment makes the whole batch fail on hosts that reject
      // that optional property, so keep the range load to stable properties and
      // load range.paragraphs separately below.
      range.load(["text"]);
      range.font?.load?.(["name", "size", "color", "bold"]);
    } catch (error) {
      warnings.push(`${label}.load: ${formatOfficeError(error)}`);
    }
  }
  return ranges;
}

async function loadWordTableFormatProperties(context, tables = [], warnings = []) {
  for (const item of tables) {
    const table = item?.table || item;
    const tableIndex = item?.tableIndex ?? "";
    if (!table) continue;
    try {
      table.load(["rowCount", "columnCount", "values"]);
      getTableRows(table, warnings, `table ${tableIndex}`);
      requestWordTableOoxml(table, warnings, `table ${tableIndex}`);
    } catch (error) {
      warnings.push(`table ${tableIndex}.load format properties: ${formatOfficeError(error)}`);
    }
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`sync table format properties: ${formatOfficeError(error)}`);
  }
}

async function getWordTableByIndex(context, tableIndex, warnings = []) {
  const { tables, warnings: tableWarnings } = await loadWordTables(context, warnings);
  const index = Math.max(0, Math.floor(Number(tableIndex || 0)));
  const table = tables[index];
  if (!table) tableWarnings.push(`No Word table found at tableIndex ${index}.`);
  return { table, tableIndex: index, tables, warnings: tableWarnings };
}

async function getWordTableTarget(context, input, warnings) {
  let table;
  let tableIndex = null;
  const target = input.target || "First";
  if (target === "tableIndex" || target === "TableIndex" || input.tableIndex !== undefined && input.tableIndex !== null) {
    const result = await getWordTableByIndex(context, input.tableIndex || 0, warnings);
    return { table: result.table, tableIndex: result.tableIndex, tables: result.tables };
  }
  const { tables } = await loadWordTables(context, warnings);
  if (target === "Selection") {
    const diagnostics = await readWordSelectionTableDiagnostics(context, tables, warnings);
    if (diagnostics.tableIndex !== null && diagnostics.tableIndex !== undefined) {
      tableIndex = diagnostics.tableIndex;
      table = tables[tableIndex] || null;
    }
  }
  if (!table && tables.length && !input.selectionOnly) {
    table = tables[0];
    tableIndex = 0;
  }
  if (tableIndex === null && table && tables.length) {
    tableIndex = tables.indexOf(table);
    if (tableIndex < 0) tableIndex = target === "Selection" ? null : 0;
  }
  if (!table) warnings.push("No Word table found in selection or document body.");
  return { table, tableIndex, tables };
}

function tablePreviewNeedle(values = []) {
  return values.flat().map((cell) => String(cell ?? "").trim()).filter(Boolean).slice(0, 8).join("\n");
}

async function readWordSelectionTableDiagnostics(context, tables, warnings = []) {
  const diagnostics = {
    selectionText: "",
    selectionPreview: "",
    isInTable: false,
    tableIndex: null,
    nearestTableIndex: null,
    method: "none",
    warnings: [],
  };
  let selection;
  try {
    selection = context.document.getSelection();
    selection.load("text");
    await context.sync();
    diagnostics.selectionText = selection.text || "";
    diagnostics.selectionPreview = previewText(selection.text || "", 120);
  } catch (error) {
    diagnostics.warnings.push(`selection.text: ${formatOfficeError(error)}`);
  }
  let parentTable = null;
  try {
    parentTable = selection?.parentTable || null;
    if (parentTable) {
      parentTable.load(["values", "rowCount", "columnCount"]);
      await context.sync();
      const parentValues = readTableValues(parentTable, diagnostics.warnings, "selection.parentTable");
      const parentNeedle = tablePreviewNeedle(parentValues);
      let index = tables.indexOf(parentTable);
      if (index < 0 && parentNeedle) {
        for (let tableIndex = 0; tableIndex < tables.length; tableIndex += 1) {
          try {
            tables[tableIndex].load("values");
          } catch (error) {
            diagnostics.warnings.push(`table ${tableIndex}.values.load: ${formatOfficeError(error)}`);
          }
        }
        try {
          await context.sync();
        } catch (error) {
          diagnostics.warnings.push(`table values sync: ${formatOfficeError(error)}`);
        }
        index = tables.findIndex((table) => {
          const flat = tablePreviewNeedle(readTableValues(table, diagnostics.warnings, `table ${table.tableIndex ?? ""}`));
          return flat && (flat.includes(parentNeedle) || parentNeedle.includes(flat.slice(0, Math.min(flat.length, 80))));
        });
      }
      if (index >= 0) {
        diagnostics.isInTable = true;
        diagnostics.tableIndex = index;
        diagnostics.nearestTableIndex = index;
        diagnostics.method = "parentTable";
        return diagnostics;
      }
    }
  } catch (error) {
    diagnostics.warnings.push(`selection.parentTable: ${formatOfficeError(error)}`);
  }
  const needle = String(diagnostics.selectionText || "").trim();
  if (needle) {
    for (let index = 0; index < tables.length; index += 1) {
      const table = tables[index];
      try {
        table.load("values");
      } catch (error) {
        diagnostics.warnings.push(`table ${index}.values.load: ${formatOfficeError(error)}`);
      }
    }
    try {
      await context.sync();
    } catch (error) {
      diagnostics.warnings.push(`table values sync: ${formatOfficeError(error)}`);
    }
    for (let index = 0; index < tables.length; index += 1) {
      const flat = readTableValues(tables[index], diagnostics.warnings, `table ${index}`).flat().map((cell) => String(cell ?? "")).join("\n");
      if (flat && (flat.includes(needle) || needle.includes(flat.slice(0, Math.min(flat.length, 30))))) {
        diagnostics.isInTable = true;
        diagnostics.tableIndex = index;
        diagnostics.nearestTableIndex = index;
        diagnostics.method = "textMatch";
        return diagnostics;
      }
    }
  }
  diagnostics.nearestTableIndex = tables.length ? 0 : null;
  warnings.push(...diagnostics.warnings);
  return diagnostics;
}

function tableSelectionError(selection, message = "The current Word selection is not inside a table.") {
  return {
    code: "SELECTION_TABLE_NOT_FOUND",
    message,
    details: {
      selectionPreview: selection?.selectionPreview || "",
      isInTable: Boolean(selection?.isInTable),
      tableIndex: selection?.tableIndex ?? null,
      nearestTableIndex: selection?.nearestTableIndex ?? null,
      method: selection?.method || "none",
      warnings: selection?.warnings || [],
    },
  };
}

function selectedTableIndexesFromSelection(tables, selectedTable) {
  const index = tables.indexOf(selectedTable);
  return index >= 0 ? [index] : [];
}

async function resolveWordTableTargets(context, input = {}, warnings = []) {
  const target = input.target || "All";
  const { tables } = await loadWordTables(context, warnings);
  if (!tables.length) return { tables: [], targets: [], excludedTableIndexes: [], targetTableIndexes: [], selection: null };
  if (target === "All") {
    const targets = tables.map((table, index) => ({ table, tableIndex: index }));
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "tableIndex" || target === "TableIndex" || Object.prototype.hasOwnProperty.call(input, "tableIndex")) {
    const index = Math.max(0, Math.floor(Number(input.tableIndex || 0)));
    const targets = tables[index] ? [{ table: tables[index], tableIndex: index }] : [];
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "tableIndexes" || target === "TableIndexes" || Array.isArray(input.tableIndexes)) {
    const indexes = Array.isArray(input.tableIndexes) ? input.tableIndexes : [];
    const targets = indexes.map((item) => Math.max(0, Math.floor(Number(item)))).filter((index, pos, arr) => arr.indexOf(index) === pos && tables[index]).map((index) => ({ table: tables[index], tableIndex: index }));
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "ExceptSelection") {
    const selection = await readWordSelectionTableDiagnostics(context, tables, warnings);
    const excluded = selection.tableIndex !== null && selection.tableIndex !== undefined ? [selection.tableIndex] : [];
    const targets = tables.map((table, index) => ({ table, tableIndex: index })).filter((item) => !excluded.includes(item.tableIndex));
    const error = !excluded.length ? tableSelectionError(selection) : null;
    if (!excluded.length) warnings.push("ExceptSelection could not identify a selected table; no table was excluded.");
    return { tables, targets: error ? [] : targets, excludedTableIndexes: excluded, targetTableIndexes: error ? [] : targets.map((item) => item.tableIndex), selection, error };
  }
  warnings.push(`Unsupported table target: ${target}`);
  return { tables, targets: [], excludedTableIndexes: [], targetTableIndexes: [], selection: null };
}

async function wordReadTableStyle(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = input.target || (input.tableIndex !== undefined && input.tableIndex !== null ? "tableIndex" : "Selection");
    const targetInput = {
      target,
      selectionOnly: input.selectionOnly === undefined ? target === "Selection" : Boolean(input.selectionOnly),
    };
    if (input.tableIndex !== undefined && input.tableIndex !== null) targetInput.tableIndex = input.tableIndex;
    const { table, tableIndex } = await getWordTableTarget(context, targetInput, warnings);
    if (!table) {
      return { host: "Word", found: false, tableIndex: tableIndex ?? null, style: {}, warnings };
    }
    const ranges = await loadWordTableForRead(context, table, tableIndex ?? 0, true, warnings);
    await context.sync();
    await loadWordRangeParagraphProperties(context, ranges, warnings);
    const style = readWordTableStyleSnapshot(table, warnings, tableIndex ?? 0);
    return { host: "Word", found: true, tableIndex: tableIndex ?? 0, style, warnings };
  });
}

async function wordReadTables(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { tables, warnings: tableWarnings } = await loadWordTables(context, warnings);
    const maxTables = Math.max(1, Math.floor(input.maxTables || 20));
    const maxRows = Math.max(1, Math.floor(input.maxRows || 5));
    const maxColumns = Math.max(1, Math.floor(input.maxColumns || 5));
    const includeStyles = Boolean(input.includeStyles);
    const limit = Math.min(tables.length, maxTables);
    const loadedRanges = [];
    for (let tableIndex = 0; tableIndex < limit; tableIndex += 1) {
      loadedRanges.push(...await loadWordTableForRead(context, tables[tableIndex], tableIndex, includeStyles, tableWarnings));
    }
    await context.sync();
    if (includeStyles) await loadWordRangeParagraphProperties(context, loadedRanges, tableWarnings);
    const output = [];
    for (let tableIndex = 0; tableIndex < limit; tableIndex += 1) {
      const table = tables[tableIndex];
      const values = readTableValues(table, tableWarnings, `table ${tableIndex}`);
      const shape = readWordTableShape(table, tableWarnings, `table ${tableIndex}`);
      const item = {
        tableIndex,
        index: tableIndex,
        ...shape,
        preview: tableCellPreview(values, maxRows, maxColumns),
        cellPreview: tableCellPreview(values, maxRows, maxColumns),
        values: input.includeValues ? values : undefined,
        truncated: values.length > maxRows || values.some((row) => Array.isArray(row) && row.length > maxColumns),
        maxRows,
        maxColumns,
      };
      if (includeStyles) item.style = readWordTableStyleSnapshot(table, tableWarnings, tableIndex);
      output.push(item);
    }
    return {
      host: "Word",
      count: tables.length,
      returnedCount: output.length,
      tables: output,
      warnings: tableWarnings,
    };
  });
}

async function resolveWordTableSyncAnchor(context, anchorTag, warnings = []) {
  const controls = context.document.contentControls.getByTag(anchorTag);
  controls.load("items/tag,items/title,items/id");
  await context.sync();
  if (!controls.items.length) {
    throw new Error(`Word table sync anchor was not found: ${anchorTag}`);
  }
  if (controls.items.length > 1) {
    throw new Error(`Word table sync anchor is not unique: ${anchorTag}`);
  }
  const control = controls.items[0];
  const range = control.getRange();
  const tables = range.tables;
  tables.load("items");
  await context.sync();
  if (!tables.items.length) {
    throw new Error(`Word table sync anchor does not contain a table: ${anchorTag}`);
  }
  return { table: tables.items[0], control };
}

async function wordEnsureTableSyncAnchor(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex)));
    const { tables } = await loadWordTables(context, warnings);
    const table = tables[tableIndex];
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);

    const anchorTag = String(input.anchorTag || `oc-sync-${crypto.randomUUID()}`).trim();
    const existing = context.document.contentControls.getByTag(anchorTag);
    existing.load("items/tag,items/title,items/id");
    await context.sync();
    if (existing.items.length) {
      const resolved = await resolveWordTableSyncAnchor(context, anchorTag, warnings);
      await loadWordTableForRead(context, resolved.table, tableIndex, false, warnings);
      const shape = readWordTableShape(resolved.table, warnings, "syncTable");
      return {
        host: "Word",
        anchorTag,
        anchorTitle: existing.items[0].title || "",
        anchorId: existing.items[0].id || null,
        reused: true,
        tableIndex,
        ...shape,
        warnings,
      };
    }

    const range = table.getRange();
    const control = range.insertContentControl(Word.ContentControlType.richText || "RichText");
    control.tag = anchorTag;
    control.title = `Connector Suite DSH sync ${anchorTag}`;
    control.load(["tag", "title", "id"]);
    table.load(["rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Word",
      anchorTag: control.tag,
      anchorTitle: control.title,
      anchorId: control.id || null,
      reused: false,
      tableIndex,
      rowCount: table.rowCount,
      columnCount: table.columnCount,
      warnings,
    };
  });
}

async function wordResolveTableSyncAnchor(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { table, control } = await resolveWordTableSyncAnchor(context, input.anchorTag, warnings);
    await loadWordTableForRead(context, table, 0, false, warnings);
    const shape = readWordTableShape(table, warnings, "syncTable");
    return {
      host: "Word",
      found: true,
      anchorTag: control.tag || input.anchorTag,
      anchorTitle: control.title || "",
      anchorId: control.id || null,
      ...shape,
      values: input.includeValues ? readTableValues(table, warnings, "syncTable") : undefined,
      warnings,
    };
  });
}

async function wordFormatTables(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { targets, tables, excludedTableIndexes, targetTableIndexes, selection, error } = await resolveWordTableTargets(context, input || {}, warnings);
    if (error) {
      return {
        host: "Word",
        formatted: false,
        matchedCount: 0,
        changedCount: 0,
        tableCount: tables.length,
        excludedTableIndexes,
        targetTableIndexes,
        selection,
        tables: [],
        error,
        warnings,
      };
    }
    await loadWordTableFormatProperties(context, targets, warnings);
    const styleInput = normalizeWordTableStyleInput(input || {});
    const results = [];
    for (const target of targets) {
      const before = { tableIndex: target.tableIndex };
      try {
        const capability = makeTableCapabilityTracker();
        applyWordTableStyleSnapshot(target.table, {
          ...styleInput,
          rowCount: safeReadWordProperty(target.table, "rowCount", warnings, `table ${target.tableIndex}.rowCount`),
          columnCount: safeReadWordProperty(target.table, "columnCount", warnings, `table ${target.tableIndex}.columnCount`),
        }, warnings, capability);
        results.push({
          tableIndex: target.tableIndex,
          ok: capability.applied.length > 0 || capability.attemptedButUnverified.length > 0,
          before,
          applied: capability.applied,
          unsupported: capability.unsupported,
          attemptedButUnverified: capability.attemptedButUnverified,
          borderVerification: capability.borderRequest ? { requested: capability.borderRequest, matched: false, pending: true, attempt: capability.borderAttempt } : undefined,
        });
      } catch (error) {
        results.push({ tableIndex: target.tableIndex, ok: false, error: formatOfficeError(error), before, applied: [], unsupported: [], attemptedButUnverified: [] });
      }
    }
    if (input.selectTable && targets[0]?.table && typeof targets[0].table.select === "function") targets[0].table.select();
    await context.sync();
    const refreshed = await loadWordTables(context, warnings);
    for (const result of results) {
      if (!result.borderVerification?.requested) continue;
      const target = { table: refreshed.tables?.[result.tableIndex] || targets.find((item) => item.tableIndex === result.tableIndex)?.table, tableIndex: result.tableIndex };
      if (!target.table) continue;
      const verification = await verifyWordTableBorders(context, target.table, result.borderVerification.requested, warnings, `table ${result.tableIndex}`, result.borderVerification.attempt);
      result.borderVerification = verification;
      if (verification.matched) {
        result.applied = [...new Set([...(result.applied || []), "borders"])];
        result.attemptedButUnverified = (result.attemptedButUnverified || []).filter((item) => item !== "borders");
        result.ok = true;
      } else {
        result.applied = (result.applied || []).filter((item) => item !== "borders");
        result.attemptedButUnverified = [...new Set([...(result.attemptedButUnverified || []), "borders"])];
        result.mismatch = true;
        result.ok = (result.applied || []).length > 0;
      }
    }
    return {
      host: "Word",
      formatted: results.some((item) => item.ok),
      matchedCount: targets.length,
      changedCount: results.filter((item) => item.ok).length,
      tableCount: tables.length,
      excludedTableIndexes,
      targetTableIndexes,
      selection,
      tables: results,
      applied: [...new Set(results.flatMap((item) => item.applied || []))],
      unsupported: [...new Set(results.flatMap((item) => item.unsupported || []))],
      attemptedButUnverified: [...new Set(results.flatMap((item) => item.attemptedButUnverified || []))],
      borderResults: results.filter((item) => item.borderVerification).map((item) => ({ tableIndex: item.tableIndex, ...item.borderVerification })),
      mismatches: results.filter((item) => item.mismatch).map((item) => ({ tableIndex: item.tableIndex, borderVerification: item.borderVerification })),
      warnings,
    };
  });
}

async function wordCopyTableStyle(input = {}) {
  try {
    return await Word.run(async (context) => {
    const warnings = [];
    const steps = [];
    const sourceInput = input.source === "tableIndex" || Object.prototype.hasOwnProperty.call(input, "sourceTableIndex")
      ? { target: "tableIndex", tableIndex: input.sourceTableIndex ?? input.tableIndex ?? 0 }
      : { target: "Selection", selectionOnly: true };
    let sourceResult;
    try {
      sourceResult = await getWordTableTarget(context, sourceInput, warnings);
      steps.push({ step: "resolveSource", ok: true, sourceTableIndex: sourceResult.tableIndex ?? null });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "resolveSource", ok: false, error: message });
      return {
        host: "Word",
        copied: false,
        sourceFound: false,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { step: "resolveSource", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_SOURCE_FAILED", message, details: wordTableCopyDiagnostics(input, { step: "resolveSource", steps, warnings }) },
        warnings,
      };
    }
    const sourceTable = sourceResult.table;
    const sourceTableIndex = sourceResult.tableIndex ?? null;
    if (!sourceTable) {
      const selection = input.source === "tableIndex" ? null : await readWordSelectionTableDiagnostics(context, sourceResult.tables || [], warnings);
      return {
        host: "Word",
        copied: false,
        sourceFound: false,
        matchedCount: 0,
        changedCount: 0,
        selection,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, selection, tableCount: sourceResult.tables?.length || 0, step: "resolveSource", steps, warnings }),
        error: tableSelectionError(selection, "The source Word selection is not inside a table."),
        warnings,
      };
    }
    try {
      await loadWordTableForRead(context, sourceTable, sourceTableIndex ?? 0, true, warnings);
      await context.sync();
      steps.push({ step: "loadSourceStyle", ok: true, sourceTableIndex });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "loadSourceStyle", ok: false, error: message, sourceTableIndex });
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, tableCount: sourceResult.tables?.length || 0, step: "loadSourceStyle", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_SOURCE_STYLE_FAILED", message, details: wordTableCopyDiagnostics(input, { sourceTableIndex, tableCount: sourceResult.tables?.length || 0, step: "loadSourceStyle", steps, warnings }) },
        warnings,
      };
    }
    const sourceStyle = readWordTableStyleSnapshot(sourceTable, warnings, sourceTableIndex ?? 0);
    const copyStyle = buildCopyableWordTableStyle(sourceStyle);
    steps.push({ step: "buildCopyStyle", ok: true, copiedKeys: Object.keys(copyStyle) });
    const targetInput = { ...(input || {}), target: input.target || "ExceptSelection" };
    if (input.target === "tableIndexes" || Array.isArray(input.targetTableIndexes)) targetInput.tableIndexes = input.targetTableIndexes || input.tableIndexes || [];
    let resolvedTargets;
    try {
      resolvedTargets = await resolveWordTableTargets(context, targetInput, warnings);
      steps.push({ step: "resolveTargets", ok: true, targetTableIndexes: resolvedTargets.targetTableIndexes || [], tableCount: resolvedTargets.tables?.length || 0 });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "resolveTargets", ok: false, error: message });
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        sourceStyle,
        copyStyle,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, step: "resolveTargets", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_TARGET_RESOLVE_FAILED", message, details: wordTableCopyDiagnostics(input, { sourceTableIndex, step: "resolveTargets", steps, warnings }) },
        warnings,
      };
    }
    const { targets, tables, excludedTableIndexes, targetTableIndexes, selection, error } = resolvedTargets;
    if (error) {
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        sourceStyle,
        target: targetInput.target,
        tableCount: tables.length,
        matchedCount: 0,
        changedCount: 0,
        excludedTableIndexes,
        targetTableIndexes,
        selection,
        tables: [],
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, targetTableIndexes, selection, tableCount: tables.length, step: "resolveTargets", steps, warnings }),
        error,
        warnings,
      };
    }
    await loadWordTableFormatProperties(context, targets, warnings);
    const results = [];
    for (const target of targets) {
      if (sourceTableIndex !== null && target.tableIndex === sourceTableIndex && targetInput.target !== "All") continue;
      try {
        const capability = makeTableCapabilityTracker();
        applyWordTableStyleSnapshot(target.table, {
          ...copyStyle,
          rowCount: safeReadWordProperty(target.table, "rowCount", warnings, `table ${target.tableIndex}.rowCount`),
          columnCount: safeReadWordProperty(target.table, "columnCount", warnings, `table ${target.tableIndex}.columnCount`),
        }, warnings, capability);
        await context.sync();
        steps.push({ step: "applyTargetStyle", ok: true, tableIndex: target.tableIndex, applied: capability.applied, unsupported: capability.unsupported, attemptedButUnverified: capability.attemptedButUnverified });
        results.push({
          tableIndex: target.tableIndex,
          ok: capability.applied.length > 0 || capability.attemptedButUnverified.length > 0,
          appliedStyleFrom: sourceTableIndex,
          applied: capability.applied,
          unsupported: capability.unsupported,
          attemptedButUnverified: capability.attemptedButUnverified,
          borderVerification: capability.borderRequest ? { requested: capability.borderRequest, matched: false, pending: true, attempt: capability.borderAttempt } : undefined,
        });
      } catch (error) {
        const message = formatOfficeError(error);
        steps.push({ step: "applyTargetStyle", ok: false, tableIndex: target.tableIndex, error: message });
        results.push({ tableIndex: target.tableIndex, ok: false, error: message, errorCode: error?.code || "WORD_TABLE_COPY_TARGET_FAILED", appliedStyleFrom: sourceTableIndex, applied: [], unsupported: [], attemptedButUnverified: [] });
      }
    }
    const refreshed = await loadWordTables(context, warnings);
    for (const result of results) {
      if (!result.borderVerification?.requested) continue;
      const target = { table: refreshed.tables?.[result.tableIndex] || targets.find((item) => item.tableIndex === result.tableIndex)?.table, tableIndex: result.tableIndex };
      if (!target.table) continue;
      const verification = await verifyWordTableBorders(context, target.table, result.borderVerification.requested, warnings, `table ${result.tableIndex}`, result.borderVerification.attempt);
      result.borderVerification = verification;
      if (verification.matched) {
        result.applied = [...new Set([...(result.applied || []), "borders"])];
        result.attemptedButUnverified = (result.attemptedButUnverified || []).filter((item) => item !== "borders");
        result.ok = true;
      } else {
        result.applied = (result.applied || []).filter((item) => item !== "borders");
        result.attemptedButUnverified = [...new Set([...(result.attemptedButUnverified || []), "borders"])];
        result.mismatch = true;
        result.ok = (result.applied || []).length > 0;
      }
    }
    return {
      host: "Word",
      copied: results.some((item) => item.ok),
      sourceFound: true,
      sourceTableIndex,
      sourceStyle,
      copyStyle,
      target: targetInput.target,
      tableCount: tables.length,
      matchedCount: results.length,
      changedCount: results.filter((item) => item.ok).length,
      excludedTableIndexes,
      targetTableIndexes,
      selection,
      tables: results,
      applied: [...new Set(results.flatMap((item) => item.applied || []))],
      unsupported: [...new Set(results.flatMap((item) => item.unsupported || []))],
      attemptedButUnverified: [...new Set(results.flatMap((item) => item.attemptedButUnverified || []))],
      borderResults: results.filter((item) => item.borderVerification).map((item) => ({ tableIndex: item.tableIndex, ...item.borderVerification })),
      mismatches: results.filter((item) => item.mismatch).map((item) => ({ tableIndex: item.tableIndex, borderVerification: item.borderVerification })),
      diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, targetTableIndexes, selection, tableCount: tables.length, step: "complete", steps, warnings }),
      warnings,
    };
  });
  } catch (error) {
    const message = formatOfficeError(error);
    const diagnostics = wordTableCopyDiagnostics(input, { step: "wordRun", warnings: [] });
    return {
      host: "Word",
      copied: false,
      sourceFound: false,
      matchedCount: 0,
      changedCount: 0,
      diagnostics,
      error: { code: error?.code || "WORD_TABLE_COPY_FAILED", message, details: diagnostics },
      warnings: [message],
    };
  }
}

function wordTableValuesHaveContent(values = []) {
  return values.some((row) => Array.isArray(row) && row.some((cell) => String(cell ?? "").trim() !== ""));
}

function insertedTableMarker() {
  const random = globalThis.crypto?.randomUUID ? globalThis.crypto.randomUUID() : `${Date.now()}-${Math.random()}`;
  return `__OC_INSERTED_TABLE_${random}__`;
}

async function findWordTableIndexByMarker(context, marker, warnings = []) {
  const { tables } = await loadWordTables(context, warnings);
  for (let index = 0; index < tables.length; index += 1) {
    try {
      tables[index].load("values");
    } catch (error) {
      warnings.push(`insert marker table ${index}.values.load: ${formatOfficeError(error)}`);
    }
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`insert marker table values sync: ${formatOfficeError(error)}`);
  }
  for (let index = 0; index < tables.length; index += 1) {
    const values = readTableValues(tables[index], warnings, `insert marker table ${index}`);
    if (values.some((row) => Array.isArray(row) && row.some((cell) => String(cell ?? "").includes(marker)))) {
      return { table: tables[index], tableIndex: index, tables };
    }
  }
  return { table: null, tableIndex: null, tables };
}

async function wordInsertTableAttempt(input, insertLocation, values, warnings = []) {
  return Word.run(async (context) => {
    const rowCount = Math.max(1, Math.floor(input.rowCount || 1));
    const columnCount = Math.max(1, Math.floor(input.columnCount || 1));
    const marker = input.detectInsertedTable ? insertedTableMarker() : "";
    let table;
    if ((insertLocation === Word.InsertLocation.end || insertLocation === "End") && context.document.body && typeof context.document.body.insertTable === "function") {
      table = context.document.body.insertTable(rowCount, columnCount, Word.InsertLocation.end || "End");
    } else {
      const range = context.document.getSelection();
      if (typeof range.insertTable !== "function") {
        throw new Error("Word table insertion API is unavailable in this Office host. Please update Office or use a newer Word API requirement set.");
      }
      table = range.insertTable(rowCount, columnCount, insertLocation);
    }
    const capability = makeTableCapabilityTracker();
    applyWordTableFormatting(table, { ...(input || {}), rowCount, columnCount }, warnings, capability);
    if (table && typeof table.select === "function") table.select();
    await context.sync();

    let markerInfo = { table: null, tableIndex: null, tables: [] };
    if (marker) {
      const markerValues = values.map((row) => [...row]);
      markerValues[0][0] = marker;
      try {
        table.values = markerValues;
        await context.sync();
        markerInfo = await findWordTableIndexByMarker(context, marker, warnings);
        if (markerInfo.table && typeof markerInfo.table.select === "function") {
          markerInfo.table.select();
          await context.sync();
        }
      } catch (error) {
        warnings.push(`insert marker: ${formatOfficeError(error)}`);
      }
    }

    if (marker || wordTableValuesHaveContent(values)) {
      try {
        const targetTable = markerInfo.table || table;
        targetTable.values = values;
        await context.sync();
      } catch (error) {
        warnings.push(`table.values: ${formatOfficeError(error)}`);
        throw error;
      }
    }
    const targetInfo = markerInfo.tableIndex !== null && markerInfo.tableIndex !== undefined
      ? markerInfo
      : await getWordTableTarget(context, { target: "Selection", selectionOnly: true }, warnings);
    return {
      host: "Word",
      inserted: true,
      table: true,
      rowCount,
      columnCount,
      insertLocation,
      tableIndex: targetInfo.tableIndex,
      detectedByMarker: Boolean(marker && markerInfo.tableIndex !== null && markerInfo.tableIndex !== undefined),
      selected: Boolean(input.selectInserted),
      applied: capability.applied,
      unsupported: capability.unsupported,
      attemptedButUnverified: capability.attemptedButUnverified,
      warnings,
    };
  });
}

function wordTableInsertLocations(requestedLocation) {
  const normalized = requestedLocation || Word.InsertLocation.end || "End";
  const candidates = [normalized];
  for (const fallback of [Word.InsertLocation.after || "After", Word.InsertLocation.end || "End"]) {
    if (fallback && !candidates.includes(fallback)) candidates.push(fallback);
  }
  return candidates;
}

async function wordInsertTable(input) {
  const rowCount = Math.max(1, Math.floor(input.rowCount || 1));
  const columnCount = Math.max(1, Math.floor(input.columnCount || 1));
  const values = normalizeWordTableValues(rowCount, columnCount, input.values);
  const requestedLocation = input.insertLocation || Word.InsertLocation.end || "End";
  const warnings = [];
  let lastError = null;
  for (const insertLocation of wordTableInsertLocations(requestedLocation)) {
    try {
      const result = await wordInsertTableAttempt(input, insertLocation, values, warnings);
      result.requestedInsertLocation = requestedLocation;
      result.insertLocationFallback = insertLocation !== requestedLocation;
      return result;
    } catch (error) {
      lastError = error;
      warnings.push(`insertTable ${insertLocation}: ${formatOfficeError(error)}`);
    }
  }
  const message = warnings.length ? warnings.join("; ") : formatOfficeError(lastError);
  const error = new Error(message);
  error.code = lastError?.code || "WORD_INSERT_TABLE_FAILED";
  error.details = { requestedLocation, rowCount, columnCount, warnings };
  throw error;
}

async function wordSelectTable(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex)));
    const { table } = await getWordTableByIndex(context, tableIndex, warnings);
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    table.select();
    await context.sync();
    return { host: "Word", selected: true, tableIndex, warnings };
  });
}

async function wordReplaceTableValues(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    let tableIndex = input.tableIndex === undefined ? null : Math.max(0, Math.floor(Number(input.tableIndex)));
    let table;
    if (input.contentControlTag) {
      const resolved = await resolveWordTableSyncAnchor(context, input.contentControlTag, warnings);
      table = resolved.table;
    } else {
      const { tables } = await loadWordTables(context, warnings);
      table = tables[tableIndex];
      if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    }
    await loadWordTableForRead(context, table, tableIndex ?? 0, false, warnings);
    const beforeShape = readWordTableShape(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const beforeRowCount = beforeShape.rowCount;
    const beforeColumnCount = beforeShape.columnCount;
    const values = normalizeWordTableValues(
      Array.isArray(input.values) ? input.values.length : 0,
      Math.max(0, ...((Array.isArray(input.values) ? input.values : []).map((row) => Array.isArray(row) ? row.length : 0))),
      input.values,
    );
    const rowCount = values.length;
    const columnCount = values[0]?.length || 0;
    if (!rowCount || !columnCount) throw new Error("word.replace_table_values requires a non-empty values matrix.");
    if (beforeColumnCount !== columnCount) {
      throw new Error(`Word table has ${beforeColumnCount} columns but source data has ${columnCount}. Column changes are not supported by table sync.`);
    }
    const headerRowCount = input.syncHeader === false ? Math.max(0, Math.min(beforeRowCount, Math.floor(Number(input.headerRowCount || 0)))) : 0;
    const existingValues = readTableValues(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const targetValues = headerRowCount ? [...existingValues.slice(0, headerRowCount), ...values] : values;
    const targetRowCount = targetValues.length;
    const structuralChangesRequired = beforeRowCount !== targetRowCount;
    if (structuralChangesRequired && !input.allowStructuralChanges) {
      throw new Error(`Word table has ${beforeRowCount} rows but synchronization needs ${targetRowCount}. Set allowStructuralChanges=true after previewing the change.`);
    }

    if (targetRowCount > beforeRowCount) {
      table.addRows(Word.InsertLocation.end || "End", targetRowCount - beforeRowCount, targetValues.slice(beforeRowCount));
      await context.sync();
    } else if (targetRowCount < beforeRowCount) {
      const rows = getTableRows(table, warnings, `table ${tableIndex ?? "anchor"}`);
      await context.sync();
      const items = rows?.items || [];
      for (let rowIndex = items.length - 1; rowIndex >= targetRowCount; rowIndex -= 1) {
        items[rowIndex]?.delete();
      }
      await context.sync();
    }

    table.values = targetValues;
    table.load(["rowCount", "columnCount", "values"]);
    await context.sync();
    const verifiedValues = readTableValues(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const verified = JSON.stringify(verifiedValues) === JSON.stringify(targetValues);
    return {
      host: "Word",
      updated: verified,
      tableIndex,
      contentControlTag: input.contentControlTag || "",
      rowCount: safeReadWordProperty(table, "rowCount", warnings, `table ${tableIndex ?? "anchor"}.rowCount`),
      columnCount: safeReadWordProperty(table, "columnCount", warnings, `table ${tableIndex ?? "anchor"}.columnCount`),
      beforeRowCount,
      beforeColumnCount,
      headerRowCount,
      structuralChangesApplied: structuralChangesRequired,
      warnings,
    };
  });
}


async function wordFormatTable(input = {}) {
  const target = input.target || "First";
  if (target === "Selection") {
    return Word.run(async (context) => {
      const warnings = [];
      const targetInfo = await getWordTableTarget(context, { target: "Selection" }, warnings);
      const table = targetInfo.table;
      if (table) applyWordTableStyleSnapshot(table, input || {}, warnings);
      if (input.selectTable && table && typeof table.select === "function") table.select();
      await context.sync();
      return {
        host: "Word",
        formatted: Boolean(table),
        table: Boolean(table),
        tableIndex: targetInfo.tableIndex ?? null,
        warnings,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  }
  const result = await wordFormatTables({ ...(input || {}), target: Object.prototype.hasOwnProperty.call(input, "tableIndex") ? "tableIndex" : "tableIndex", tableIndex: input.tableIndex || 0 });
  return {
    host: "Word",
    formatted: result.formatted,
    table: result.changedCount > 0,
    tableIndex: result.tables?.[0]?.tableIndex ?? null,
    warnings: result.warnings || [],
    applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
    batchResult: result,
  };
}

async function wordSetParagraph(input) {
  try {
    return await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      const paragraphResult = await applyWordParagraphFormatting(context, range, input || {});
      await context.sync();
      return {
        host: "Word",
        paragraphFormatted: true,
        paragraphsFormatted: paragraphResult.paragraphCount,
        paragraphResults: paragraphResult.paragraphs,
        warnings: paragraphResult.warnings,
        length: range.text.length,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  } catch (error) {
    throw new Error(`word.set_paragraph failed while applying paragraph formatting to the current selection: ${formatOfficeError(error)}`);
  }
}

async function executeCommand(command) {
  const officeCommandResult = await executeOfficeCommand(command);
  if (officeCommandResult) return officeCommandResult;
  if (command.toolName === "excel.read_selection") return excelReadSelection(command.input);
  if (command.toolName === "excel.select_range") return excelSelectRange(command.input);
  if (command.toolName === "excel.list_worksheets") return excelListWorksheets(command.input);
  if (command.toolName === "excel.add_worksheet") return excelAddWorksheet(command.input);
  if (command.toolName === "excel.rename_worksheet") return excelRenameWorksheet(command.input);
  if (command.toolName === "excel.delete_worksheet") return excelDeleteWorksheet(command.input);
  if (command.toolName === "excel.read_range") return excelReadRange(command.input);
  if (command.toolName === "excel.ensure_named_range_anchor") return excelEnsureNamedRangeAnchor(command.input);
  if (command.toolName === "excel.read_named_range") return excelReadNamedRange(command.input);
  if (command.toolName === "excel.write_range") return excelWriteRange(command.input);
  if (command.toolName === "excel.format_range") return excelFormatRange(command.input);
  if (command.toolName === "excel.get_column_widths") return excelGetColumnWidths(command.input);
  if (command.toolName === "excel.autofit_columns") return excelAutofitColumns(command.input);
  if (command.toolName === "excel.apply_report_table_preset") return excelApplyReportTablePreset(command.input);
  if (command.toolName === "excel.list_tables") return excelListTables(command.input);
  if (command.toolName === "excel.add_table") return excelAddTable(command.input);
  if (command.toolName === "excel.format_table") return excelFormatTable(command.input);
  if (command.toolName === "excel.delete_table") return excelDeleteTable(command.input);
  if (command.toolName === "excel.add_comment") return excelAddComment(command.input);
  if (command.toolName === "excel.add_image") return excelAddImage(command.input);
  if (command.toolName === "excel.format_image") return excelFormatImage(command.input);
  if (command.toolName === "excel.delete_image") return excelDeleteImage(command.input);
  if (command.toolName === "excel.clear_range") return excelClearRange(command.input);
  if (command.toolName === "excel.insert_range") return excelInsertRange(command.input);
  if (command.toolName === "excel.delete_range") return excelDeleteRange(command.input);
  if (command.toolName === "excel.set_data_validation") return excelSetDataValidation(command.input);
  if (command.toolName === "excel.get_data_validation") return excelGetDataValidation(command.input);
  if (command.toolName === "excel.list_comments") return excelListComments(command.input);
  if (command.toolName === "excel.read_used_range") return excelReadUsedRange(command.input);
  if (command.toolName === "excel.find_cells") return excelFindCells(command.input);
  if (command.toolName === "excel.write_blocks") return excelWriteBlocks(command.input);
  if (command.toolName === "word.read_selection") return wordReadSelection(command.input);
  if (command.toolName === "word.read_document_identity") return wordReadDocumentIdentity(command.input);
  if (command.toolName === "word.insert_text") return wordInsertText(command.input);
  if (command.toolName === "word.add_comment") return wordAddComment(command.input);
  if (command.toolName === "word.add_comment_to_range") return wordAddCommentToRange(command.input);
  if (command.toolName === "word.find_text") return wordFindText(command.input);
  if (command.toolName === "word.replace_text_tracked") return wordReplaceTextTracked(command.input);
  if (command.toolName === "word.read_comments") return wordReadComments(command.input);
  if (command.toolName === "word.read_revisions") return wordReadRevisions(command.input);
  if (command.toolName === "word.read_tables") return wordReadTables(command.input);
  if (command.toolName === "word.apply_table_settings") return wordApplyTableSettings(command.input);
  if (command.toolName === "word.select_table") return wordSelectTable(command.input);
  if (command.toolName === "word.read_table_style") return wordReadTableStyle(command.input);
  if (command.toolName === "word.format_tables") return wordFormatTables(command.input);
  if (command.toolName === "word.copy_table_style") return wordCopyTableStyle(command.input);
  if (command.toolName === "word.read_document_structure") return wordReadDocumentStructure(command.input);
  if (command.toolName === "word.insert_table") return wordInsertTable(command.input);
  if (command.toolName === "word.replace_table_values") return wordReplaceTableValues(command.input);
  if (command.toolName === "word.ensure_table_sync_anchor") return wordEnsureTableSyncAnchor(command.input);
  if (command.toolName === "word.resolve_table_sync_anchor") return wordResolveTableSyncAnchor(command.input);
  if (command.toolName === "word.insert_image") return wordInsertImage(command.input);
  if (command.toolName === "word.format_image") return wordFormatImage(command.input);
  if (command.toolName === "word.delete_image") return wordDeleteImage(command.input);
  if (command.toolName === "word.format_table") return wordFormatTable(command.input);
  if (command.toolName === "word.set_paragraph") return wordSetParagraph(command.input);
  if (command.toolName === "word.format_paragraphs") return wordFormatParagraphs(command.input);
  if (command.toolName === "word.apply_document_preset") return wordApplyDocumentPreset(command.input);
  if (command.toolName === "word.format_news_article") return wordFormatNewsArticle(command.input);
  if (command.toolName === "word.apply_style") return wordApplyStyle(command.input);
  if (command.toolName === "word.format_selection") return wordFormatSelection(command.input);
  throw new Error(`Unsupported command: ${command.toolName}`);
}

function waitForCommandLoop(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function pollOnce(waitMs = 0) {
  if (!token) return;
  const query = waitMs > 0 ? `?waitMs=${Math.min(Math.max(Math.floor(waitMs), 0), 25000)}` : "";
  const json = await request(`/api/sessions/${sessionId}/commands/next${query}`, { method: "GET" });
  if (!json.command) return false;
  log("command received", json.command);
  try {
    const result = await executeCommand(json.command);
    await request(`/api/commands/${json.command.commandId}/result`, {
      method: "POST",
      body: JSON.stringify({ ok: true, result }),
    });
    log("command completed", result);
  } catch (error) {
    await request(`/api/commands/${json.command.commandId}/result`, {
      method: "POST",
      body: JSON.stringify({
        ok: false,
        error: {
          code: error.code || "ADDIN_ERROR",
          message: error.message,
          details: error.details || null,
        },
      }),
    });
    log("command failed", { message: error.message });
  }
  return true;
}

async function startCommandLoop() {
  if (commandLoopStarted) return;
  commandLoopStarted = true;
  let retryDelayMs = 250;
  while (commandLoopStarted) {
    if (!token) {
      await waitForCommandLoop(250);
      continue;
    }
    const startedAt = Date.now();
    try {
      const handled = await pollOnce(20000);
      retryDelayMs = 250;
      // An older Bridge ignores waitMs and immediately returns command:null.
      if (!handled && Date.now() - startedAt < 500) await waitForCommandLoop(250);
    } catch (error) {
      log("command loop failed", { code: error.code || "", message: error.message });
      if (isRecoverableSessionError(error)) {
        token = "";
        localStorage.removeItem("officeConnectorSessionToken");
        try {
          await registerSession();
          retryDelayMs = 250;
          continue;
        } catch (registerError) {
          log("command loop re-register failed", { message: registerError.message });
        }
      } else {
        setStatus(`命令通道重连中: ${error.message}`);
      }
      await waitForCommandLoop(retryDelayMs);
      retryDelayMs = Math.min(retryDelayMs * 2, 5000);
    }
  }
}

async function heartbeat() {
  if (!token) return;
  const documentIdentity = await readDocumentIdentity().catch(() => null);
  await request(`/api/sessions/${sessionId}/heartbeat`, {
    method: "POST",
    body: JSON.stringify({ documentIdentity }),
  }).catch(async (error) => {
    if (isRecoverableSessionError(error)) {
      setStatus("连接已刷新，正在重新注册 session");
      log("heartbeat session stale, re-registering", { code: error.code, message: error.message });
      token = "";
      localStorage.removeItem("officeConnectorSessionToken");
      await registerSession();
      return;
    }
    setStatus(`heartbeat failed: ${error.message}`);
  });
}

saveBridgeButton.addEventListener("click", () => {
  // 留空表示"回到自动解析"，这样把覆盖值清掉就能恢复默认行为，而不是卡在一个写错的地址上。
  const manual = bridgeInput.value.trim().replace(/\/$/, "");
  if (manual) localStorage.setItem("officeConnectorBridgeUrl", manual);
  else localStorage.removeItem("officeConnectorBridgeUrl");
  bridgeUrl = resolveAddonBaseUrl("officeConnectorBridgeUrl", "__officeConnectorBridgeUrl");
  bridgeInput.value = bridgeUrl;
  loadBindingOptions();
  log("bridge url saved", { bridgeUrl, manual: Boolean(manual) });
});

checkUpdateButton.addEventListener("click", () => {
  checkUpdate(checkUpdateButton).catch((error) => {
    setStatus(`检查更新失败: ${error.message}`);
    log("update check failed", { message: error.message });
  });
});
applyUpdateButton.addEventListener("click", () => {
  applyUpdate(applyUpdateButton).catch((error) => {
    setStatus(`更新启动失败: ${error.message}`);
    log("update apply failed", { message: error.message });
  });
});
skipUpdateButton.addEventListener("click", () => skipUpdate(skipUpdateButton));

tableFormatPanelController = globalThis.ConnectorTableFormatPanel?.mount({
  containerId: "tableFormatPanel",
  bridgeUrl: bridgeUrl,
  getHost: () => host,
  getSession: () => ({
    sessionId,
    host,
    documentName: document.title || "Word Document",
    documentKey: Office.context?.document?.url || "",
    activeContext,
    operationScope,
    binding: currentBinding,
  }),
  ensureSession: async () => {
    // The Office pane owns this one document-local session. Registration is
    // completed before a table-list command is issued; do not consult or
    // accidentally select another open Office document.
    if (!token || !host) return null;
    return { sessionId, host, documentKey: Office.context?.document?.url || "" };
  },
  callTool: (toolName, input) => request(`/api/tools/${toolName.replace(".", "/")}`, {
    method: "POST",
    body: JSON.stringify(input),
  }),
  onBack: () => setActiveTab("agent"),
});

Office.onReady(async (info) => {
  host = info.host === Office.HostType.Excel ? "Excel" : info.host === Office.HostType.Word ? "Word" : String(info.host);
  hostNode.textContent = host;
  configureSyncHostPanel();
  setStatus("Office 已初始化，注册 session");
  try {
    await registerVisibilityHandler();
    await loadAgentProviders().catch((error) => log("agent providers load failed", { message: error.message }));
    await loadProviderBinding({ silent: true }).catch((error) => log("provider binding load failed", { message: error.message }));
    await loadBindingOptions();
    await loadUpdateStatus(false).catch((error) => log("update status failed", { message: error.message }));
    await registerSession();
    tableFormatPanelController?.configure?.();
    if (globalThis.ConnectorSuiteUI?.resolveView(urlTab || localStorage.getItem("officeConnectorActiveTab") || "agent", "Office") === "table-format") {
      await tableFormatPanelController?.refresh?.();
    }
    void startCommandLoop();
    setInterval(() => heartbeat(), 5000);
    setInterval(() => refreshActiveContext(), 1200);
    setInterval(() => pollAgentReplies().catch((error) => log("agent poll failed", { message: error.message })), 1000);
    await refreshActiveContext();
    if (!document.getElementById("syncPanel")?.hidden) {
      await loadTableSyncPanel();
    }
  } catch (error) {
    setStatus(`注册失败: ${error.message}`);
    log("register failed", { message: error.message });
  }
});

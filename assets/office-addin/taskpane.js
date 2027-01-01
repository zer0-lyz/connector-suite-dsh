// Connector Suite DSH —— Office 侧加载项脚本（极简版）。
//
// 这个面板只做一件事：把当前打开的 Office 文档注册成一个会话，交给 DSH 对话去读写。
// 绑定、授权、表格同步、表格格式、Agent 对话全部由 DSH 侧发起，这里不再提供任何入口，
// 也不保存任何连接配置——接口地址固定取当前页面 origin。
const OFFICE_CONNECTOR_CLIENT_VERSION = "0.1.0";
const OFFICE_CONNECTOR_CLIENT_BUILD = "20270101-incremental.26";
const OFFICE_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS = 10000;

// 面板上只有四个展示节点和一个刷新按钮。
const statusNode = document.getElementById("status");
const hostNode = document.getElementById("host");
const documentNode = document.getElementById("document");
const sessionNode = document.getElementById("session");
const refreshButton = document.getElementById("refresh");

let commandLoopStarted = false;


const ADDON_FALLBACK_ORIGIN = "https://localhost:40261";

// 面板不做任何连接配置：接口地址就是加载项页面自己的来源，不读本地存储、不读全局变量。
function resolveAddonBaseUrl() {
  // file:// 之类的环境里 location.origin 是字符串 "null"，拿不到可用地址，只能退回兜底值。
  const origin = String(location.origin || "");
  const usable = /^https?:\/\//.test(origin) ? origin : ADDON_FALLBACK_ORIGIN;
  return usable.replace(/\/$/, "");
}

const bridgeUrl = resolveAddonBaseUrl();

// 会话号不再从 localStorage 取：Excel 与 Word 的任务窗格同源，共用一个键会互相顶掉。
// 注册时按「宿主 + 文档键」算出来，同一个文档永远得到同一个会话号。
let sessionId = "";

let token = localStorage.getItem("officeConnectorSessionToken") || "";

let host = "";



const excelDataValidationCache = new Map();

const wordTableOoxmlResults = new WeakMap();
localStorage.removeItem("officeConnectorHideAfterRegister");

function wordTableShape(table) {
  const rowCount = Number(table?.rowCount || 0) || (Array.isArray(table?.preview) ? table.preview.length : 0);
  const columnCount = Number(table?.columnCount || 0) || Math.max(0, ...(table?.preview || []).map((row) => (Array.isArray(row) ? row.length : 0)));
  return { rowCount, columnCount };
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

function resolveOfficeRequestTimeoutMs(path, explicitTimeoutMs) {
  if (Number.isFinite(Number(explicitTimeoutMs)) && Number(explicitTimeoutMs) > 0) {
    return Number(explicitTimeoutMs);
  }
  const match = String(path || "").match(/\/commands\/next\b[^]*[?&]waitMs=(\d+)/);
  if (match) {
    const waitMs = Number(match[1]);
    if (Number.isFinite(waitMs) && waitMs > 0) {
      return Math.max(OFFICE_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS, waitMs + 5000);
    }
  }
  return OFFICE_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS;
}

async function fetchOfficeWithTimeout(url, fetchOptions = {}, timeoutMs = OFFICE_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS) {
  const controller = typeof AbortController === "function" ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;
  try {
    return await fetch(url, {
      ...fetchOptions,
      ...(controller ? { signal: controller.signal } : {}),
    });
  } catch (error) {
    if (controller?.signal?.aborted) {
      const timeoutError = new Error(`Bridge request timed out after ${timeoutMs}ms: ${url}`);
      timeoutError.code = "BRIDGE_REQUEST_TIMEOUT";
      throw timeoutError;
    }
    throw error;
  } finally {
    if (timer !== null) clearTimeout(timer);
  }
}

async function handshake() {
  if (handshakePromise) return handshakePromise;
  handshakePromise = (async () => {
    try {
      const res = await fetchOfficeWithTimeout(
        `${bridgeUrl}/api/handshake`,
        { headers: { "content-type": "application/json" } },
        OFFICE_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS,
      );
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
  const { timeoutMs, ...fetchOptions } = options || {};
  const effectiveTimeoutMs = resolveOfficeRequestTimeoutMs(path, timeoutMs);
  const send = async (bearer) => {
    const headers = { "content-type": "application/json", ...(fetchOptions.headers || {}) };
    if (bearer) headers.authorization = `Bearer ${bearer}`;
    return fetchOfficeWithTimeout(`${bridgeUrl}${path}`, { ...fetchOptions, headers }, effectiveTimeoutMs);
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

// 未保存文档没有路径也没有网址，光靠文档名服务端不认（"文档身份无效"）。
// 跟 WPS 侧一样给每个文档一个稳定键：优先存进文档自身的设置里，随文件走；
// 存不了就退到内存里的随机键，至少保证本次打开期间身份稳定。
const OFFICE_RUNTIME_SETTING = "connectorSuiteDshRuntimeKey";
let officeRuntimeKeyCache = "";

function newOfficeRuntimeKey() {
  return `runtime-${crypto.randomUUID()}`;
}

async function readOfficeRuntimeKey() {
  if (officeRuntimeKeyCache) return officeRuntimeKeyCache;
  try {
    const settings = Office.context?.document?.settings;
    if (!settings) throw new Error("document settings unavailable");
    const existing = settings.get(OFFICE_RUNTIME_SETTING);
    if (existing) {
      officeRuntimeKeyCache = String(existing);
      return officeRuntimeKeyCache;
    }
    const created = newOfficeRuntimeKey();
    settings.set(OFFICE_RUNTIME_SETTING, created);
    await new Promise((resolve, reject) => {
      settings.saveAsync((result) => {
        const failed = result?.status === Office.AsyncResultStatus?.Failed;
        if (failed) reject(new Error(result?.error?.message || "save failed"));
        else resolve();
      });
    });
    officeRuntimeKeyCache = created;
    return officeRuntimeKeyCache;
  } catch (error) {
    log("runtime key unavailable", { message: error?.message || String(error) });
    officeRuntimeKeyCache = newOfficeRuntimeKey();
    return officeRuntimeKeyCache;
  }
}

// 与服务端 sessionStore.js hashKey、加载项 wpsConnectorHash 同一套 FNV-1a，
// 保证同一个文档每次都算出同一个会话号。
function officeHash(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

/** 文档键：已保存用路径/网址，未保存用 runtime 键。不带宿主前缀，服务端会按需剥。 */
function officeDocumentKey(identity) {
  if (!identity) return "";
  return identity.fullPath || identity.url || identity.runtimeKey || "";
}

async function readDocumentIdentity() {
  const runtimeKey = await readOfficeRuntimeKey();
  if (host === "Excel") {
    return Excel.run(async (context) => {
      const workbook = context.workbook;
      workbook.load("name");
      await context.sync();
      const name = workbook.name || "Excel Workbook";
      const url = Office.context?.document?.url || "";
      return { host: "Excel", name, title: name, url, fullPath: url, windowTitle: name, runtimeKey };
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
      // 不再用 document.title 兜底：那是任务窗格页面的标题，不是文档名。
      const name = nameFromUrl || title || "Word Document";
      return { host: "Word", name, title, url, fullPath: url, windowTitle: name, runtimeKey };
    });
  }
  return { host, name: "Office Document", title: "", url: "", fullPath: "", windowTitle: "Office Document", runtimeKey };
}

function capabilitiesForHost() {
  const family=host==="Excel"?"excel":host==="Word"?"word":"";
  return family?["office.hide_taskpane",...Object.keys(OFFICE_CONNECTOR_TOOL_HANDLERS).filter(name=>name.startsWith(family+"."))]:[];
}

// Native ExcelApi1.11 Workbook.save; never auto-name or SaveAs an unsaved workbook.
// Reference: https://learn.microsoft.com/javascript/api/excel/excel.workbook
async function excelSaveWorkbook(input={}){
  const fail=(code,message,details={})=>{throw excelBatchError(code,message,{possiblyApplied:false,...details});};
  if(input.confirmSave!==true)fail("SAVE_CONFIRMATION_REQUIRED","Explicit confirmSave:true required; no save.");
  if(typeof Office.context?.requirements?.isSetSupported!=="function"||!Office.context.requirements.isSetSupported("ExcelApi","1.11"))fail("SAVE_UNSUPPORTED","ExcelApi 1.11 native save required; no save.");
  const prior=await readDocumentIdentity(),key=officeDocumentKey(prior);
  if(!prior.url||key!==prior.url||input.__wpsConnectorTarget?.documentKey!==key||input.__wpsConnectorTarget?.sessionId!==sessionId)fail("SAVE_TARGET_UNVERIFIED","Exact previously saved workbook URL and native target required; no Save As.");
  let attempted=false,initial=null,final=null;
  try{
    await Excel.run(async context=>{
      const workbook=context.workbook;
      if(typeof workbook.save!=="function")fail("SAVE_UNSUPPORTED","Workbook.save unavailable; no save.");
      workbook.load(["name","previouslySaved","readOnly","isDirty"]);await context.sync();
      if(workbook.previouslySaved!==true||workbook.readOnly!==false||typeof workbook.isDirty!=="boolean"||typeof workbook.name!=="string"||workbook.name!==prior.name||Office.context.document.url!==key)fail("SAVE_TARGET_UNVERIFIED","Workbook must be previously saved, writable, and exactly identified; no Save As.");
      initial={name:workbook.name,worksheetDirty:workbook.isDirty};
      attempted=true;workbook.save("Save");await context.sync();
      workbook.load(["name","previouslySaved","readOnly","isDirty"]);await context.sync();
      final={name:workbook.name,previouslySaved:workbook.previouslySaved,readOnly:workbook.readOnly,dirty:workbook.isDirty};
    });
    const current=await readDocumentIdentity(),identityVerified=officeDocumentKey(current)===key&&current.url===prior.url&&current.name===prior.name&&final?.name===prior.name;
    const ok=identityVerified&&final?.previouslySaved===true&&final?.readOnly===false&&final?.dirty===false;
    return {host:"Excel",saved:ok,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",identityVerified,dirtyBefore:initial?.worksheetDirty,dirtyAfter:final?.dirty,saveInvoked:attempted,verificationScope:"native_saved_state"},...(!ok?{failure:{code:"SAVE_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(e){if(!attempted)throw e;return {host:"Excel",saved:false,status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",saveInvoked:true},failure:{code:"SAVE_UNVERIFIED",possiblyApplied:true,replay:false}};}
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
  if(input.verifySelection===true&&(typeof input.sheetName!=="string"||!input.sheetName.trim()||typeof input.address!=="string"||!(/^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?$/i).test(input.address)))throw wordBatchError("NAVIGATION_TARGET_REQUIRED","Explicit sheetName and local A1 range required.");
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    if(input.verifySelection===true){await context.sync();if(sheet.name!==input.sheetName)throw wordBatchError("NAVIGATION_TARGET_MISMATCH","Exact worksheet identity not proven.");}
    sheet.activate();
    range.select();
    await context.sync();
    if(input.verifySelection===true){
      const active=context.workbook.worksheets.getActiveWorksheet(),selected=context.workbook.getSelectedRange();
      active.load("name");selected.load("address");await context.sync();
      const local=v=>String(v||"").split("!").at(-1).replace(/\$/g,"").toUpperCase().replace(/^([A-Z]+[0-9]+):\1$/,"$1");
      if(active.name!==input.sheetName||local(selected.address)!==local(input.address))throw wordBatchError("NAVIGATION_UNVERIFIED","Active worksheet or selection did not match; no content changed.");
      return {host:"Excel",selected:true,sheetName:active.name,address:selected.address,verification:{ok:true,status:"passed",activeSheet:active.name,selectedAddress:selected.address}};
    }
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

// ExcelApi 1.15 required for actual data-source string (not just values).
async function excelChartInventory(context,sheet){
  const charts=sheet.charts;charts.load("items/name,items/chartType");await context.sync();
  if(charts.items.length>100)throw Error("Chart inventory above bounded limit.");
  for(const chart of charts.items){chart.title.load("text,visible");chart.series.load("items/name");}
  await context.sync();
  const entries=charts.items.map(chart=>({chart,name:chart.name,chartType:chart.chartType,title:chart.title.visible?chart.title.text:"",series:chart.series.items.map(series=>({name:series.name,categories:series.getDimensionDataSourceString("Categories"),values:series.getDimensionDataSourceString("Values")}))}));
  await context.sync();
  return entries.map(x=>({name:x.name,chartType:x.chartType,title:x.title,series:x.series.map(s=>{if(typeof s.categories.value!=="string"||typeof s.values.value!=="string")throw Error("Chart linked source unavailable.");return {name:s.name,categories:s.categories.value,values:s.values.value};})}));
}
function excelRequireChartApi(){if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.15"))throw wordBatchError("CHART_UNAVAILABLE","ExcelApi 1.15 chart source readback is required; no write.",{possiblyApplied:false});}
async function excelListChartsVerified(input={}){
  excelRequireChartApi();if(typeof input.sheetName!=="string"||!input.sheetName.trim())throw wordBatchError("CHART_ARGUMENT","Exact sheetName required.");
  return Excel.run(async context=>{const sheet=context.workbook.worksheets.getItem(input.sheetName);sheet.load("name");await context.sync();if(sheet.name!==input.sheetName)throw wordBatchError("CHART_ARGUMENT","Exact sheet identity required.");const charts=await excelChartInventory(context,sheet);return {host:"Excel",sheetName:sheet.name,charts,coverage:"complete",verification:{ok:true,status:"passed"}};});
}
async function excelCreateChartVerified(input={}){
  excelRequireChartApi();const core=globalThis.ConnectorIncremental,plan=core.verifiedChartPlan(input);
  const fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,name:plan.name,possiblyApplied});};
  const types={column:"ColumnClustered",bar:"BarClustered",line:"Line",pie:"Pie"},type=types[plan.chartType];
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName),source=sheet.getRange(plan.sourceRange),anchor=sheet.getRange(plan.anchor);
    sheet.load("name");source.load("values,formulas");anchor.load("left,top");await context.sync();
    if(sheet.name!==plan.sheetName)fail("CHART_ARGUMENT","Exact sheet identity required.");
    const before=await excelChartInventory(context,sheet);
    if(before.some(x=>x.name.toLowerCase()===plan.name.toLowerCase()))fail("CHART_NAME_EXISTS","Chart name already exists; nothing inserted.");
    const names=source.values[0].slice(1),snapshot=core.signature(source.values,source.formulas,{});
    if(source.values.length!==plan.rows||source.values.some(row=>row.length!==plan.cols)||names.some(x=>typeof x!=="string"||!x.trim())||source.values.slice(1).some(row=>row[0]===null||row[0]===undefined||row[0]===""||row.slice(1).some(x=>typeof x!=="number"||!Number.isFinite(x))))fail("CHART_SOURCE_ARGUMENT","Source must have headers, nonempty categories and numeric data.");
    if(!Number.isFinite(anchor.left)||!Number.isFinite(anchor.top))fail("CHART_UNAVAILABLE","Native chart anchor unavailable.");
    try{
      const chart=sheet.charts.add(type,source,"Columns");chart.name=plan.name;chart.title.visible=true;chart.title.text=plan.title;chart.left=anchor.left;chart.top=anchor.top;chart.width=plan.width;chart.height=plan.height;chart.series.load("items/name");await context.sync();
      if(chart.series.items.length!==plan.series.length)throw Error("Native series count differs from explicit plan");
      for(let i=0;i<plan.series.length;i++){const series=chart.series.items[i],s=plan.series[i];series.setXAxisValues(sheet.getRange(s.categoryRange));series.setValues(sheet.getRange(s.valueRange));series.name=names[i];}
      await context.sync();
      const after=await excelChartInventory(context,sheet),created=after.find(x=>x.name===plan.name);
      source.load("values,formulas");await context.sync();
      if(after.length!==before.length+1||JSON.stringify(after.filter(x=>x.name!==plan.name))!==JSON.stringify(before)||!created||created.chartType!==type||created.title!==plan.title||created.series.length!==plan.series.length||!created.series.every((series,i)=>series.name===names[i]&&core.chartRefMatches(series.categories,plan.sheetName,plan.series[i].categoryRange)&&core.chartRefMatches(series.values,plan.sheetName,plan.series[i].valueRange))||core.signature(source.values,source.formulas,{})!==snapshot)throw Error("Chart/source verification differs");
      return {host:"Excel",sheetName:plan.sheetName,name:plan.name,chartType:plan.chartType,title:plan.title,sourceRange:plan.sourceRange,linkedSeries:created.series,verification:{ok:true,status:"passed",sourceDataPreserved:true,otherChartsPreserved:true,linkedSeriesVerified:plan.series.length}};
    }catch(e){fail("CHART_WRITE_UNVERIFIED","Chart may have been inserted, but native verification failed: "+e.message+"; inspect, do not replay.",true);}
  });
}
async function excelFreezePanesVerified(input={}){
  const plan=globalThis.ConnectorIncremental.verifiedFreezePlan(input),fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,possiblyApplied});};
  if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.7"))fail("FREEZE_UNAVAILABLE","ExcelApi1.7 required.");
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName),active=context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");active.load("name");await context.sync();
    if(sheet.name!==plan.sheetName||active.name!==plan.sheetName)fail("FREEZE_ACTIVE_SHEET_REQUIRED","Exact active sheet required; no silent activation.");
    const panes=sheet.freezePanes;
    if(!panes||typeof panes.getLocationOrNullObject!=="function")fail("FREEZE_UNAVAILABLE","Native freeze range unavailable.");
    const read=async()=>{const r=panes.getLocationOrNullObject();r.load("rowIndex,columnIndex,rowCount,columnCount");await context.sync();if(r.isNullObject===true)return {frozen:false,rows:0,columns:0};if(r.isNullObject!==false||r.rowIndex!==0||r.columnIndex!==0||!Number.isInteger(r.rowCount)||!Number.isInteger(r.columnCount))throw Error("Native freeze range not top-left or unreadable.");return {frozen:true,rows:r.rowCount===1048576?0:r.rowCount,columns:r.columnCount===16384?0:r.columnCount};};
    let before;try{before=await read();}catch{fail("FREEZE_UNAVAILABLE","Native top-left freeze state unavailable.");}
    const expected={frozen:plan.rows!==0||plan.columns!==0,rows:plan.rows,columns:plan.columns},changed=JSON.stringify(before)!==JSON.stringify(expected);
    try{if(changed){if(!expected.frozen)panes.unfreeze();else if(plan.rows&&plan.columns)panes.freezeAt(sheet.getRangeByIndexes(0,0,plan.rows,plan.columns));else if(plan.rows)panes.freezeRows(plan.rows);else panes.freezeColumns(plan.columns);await context.sync();}
      const after=await read(),current=context.workbook.worksheets.getActiveWorksheet();current.load("name");await context.sync();
      if(current.name!==plan.sheetName||JSON.stringify(after)!==JSON.stringify(expected))throw Error("Native freeze readback differs.");
      return {host:"Excel",sheetName:plan.sheetName,before,after,changed,verification:{ok:true,status:"passed",scope:"activeWorksheetView"}};
    }catch(e){fail("FREEZE_WRITE_UNVERIFIED","Native view state differs; inspect before retry.",changed);}
  });
}
async function excelSetTabColorVerified(input={}){
  const plan=globalThis.ConnectorIncremental.verifiedTabColorPlan(input),fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,possiblyApplied});};
  if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.7"))fail("TAB_COLOR_UNAVAILABLE","ExcelApi1.7 required.");
  return Excel.run(async context=>{
    const sheets=context.workbook.worksheets;
    const read=async()=>{sheets.load("items/name,items/tabColor,items/visibility");await context.sync();const items=sheets.items.map(sheet=>{const color=sheet.tabColor;if(typeof sheet.name!=="string"||color!==null&&color!==""&&(typeof color!=="string"||!/^#?[0-9a-f]{6}$/i.test(color)))throw Error("Native tab color unavailable.");return {name:sheet.name,color:color===null?null:color===""?"":("#"+color.replace(/^#/,"")).toUpperCase(),visible:sheet.visibility,sheet};});if(!items.length||items.length>200)throw Error("Worksheet inventory unavailable.");return items;};
    let before;try{before=await read();}catch{fail("TAB_COLOR_UNAVAILABLE","Exact native color inventory unavailable.");}
    const target=before.find(x=>x.name===plan.sheetName);if(!target||target.visible!=="Visible"||target.color===null)fail("TAB_COLOR_UNAVAILABLE","Target must be visible with readable native tab color.");
    const expected=plan.color??"",changed=target.color!==expected;
    try{if(changed){target.sheet.tabColor=expected;await context.sync();}const after=await read();
      if(after.length!==before.length||after.some((x,i)=>x.name!==before[i].name||x.visible!==before[i].visible||x.color!==(x.name===plan.sheetName?expected:before[i].color)))throw Error("Tab inventory differs.");
      return {host:"Excel",sheetName:plan.sheetName,color:plan.color,previousColor:target.color||null,changed,verification:{ok:true,status:"passed",otherTabsVerified:true}};
    }catch(e){fail("TAB_COLOR_UNVERIFIED","Native tab color differs; inspect before retry.",changed);}
  });
}
async function excelSetWorksheetVisibility(input={}){
  const fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:input.sheetName,possiblyApplied});};
  const system=n=>/^__WPS_.*__$/i.test(n)||/^__DSH_.*__$/i.test(n);
  if(typeof input.sheetName!=="string"||!input.sheetName.trim()||input.sheetName!==input.sheetName.trim()||typeof input.visible!=="boolean")fail("VISIBILITY_ARGUMENT","Exact sheetName and boolean visible are required.");
  if(system(input.sheetName))fail("VISIBILITY_REFUSED","System worksheet cannot be changed.");
  if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.2"))fail("VISIBILITY_UNAVAILABLE","ExcelApi 1.2 worksheet visibility unavailable.");
  return Excel.run(async context=>{
    const sheets=context.workbook.worksheets;
    const read=async()=>{sheets.load("items/name,items/visibility");await context.sync();const result=sheets.items.map(sheet=>({name:sheet.name,visibility:sheet.visibility,sheet}));if(!result.length||result.length>200||result.some(x=>typeof x.name!=="string"||!x.name||!["Visible","Hidden","VeryHidden"].includes(x.visibility))||new Set(result.map(x=>x.name)).size!==result.length)throw Error("Worksheet inventory incomplete.");return result;};
    let before;try{before=await read()}catch{fail("VISIBILITY_UNAVAILABLE","Native visibility inventory incomplete; nothing changed.");}
    const target=before.find(x=>x.name===input.sheetName),desired=input.visible?"Visible":"Hidden";
    if(!target||target.visibility==="VeryHidden")fail("VISIBILITY_REFUSED","Only an ordinary named worksheet can be changed; VeryHidden is protected.");
    if(!input.visible&&target.visibility==="Visible"&&!before.some(x=>x.name!==target.name&&!system(x.name)&&x.visibility==="Visible"))fail("VISIBILITY_REFUSED","Cannot hide last visible ordinary worksheet.");
    const changed=target.visibility!==desired;
    if(changed)try{target.sheet.visibility=desired;await context.sync();}catch{fail("VISIBILITY_WRITE_UNVERIFIED","Native visibility assignment failed; inspect before any retry.",true);}
    let after;try{after=await read()}catch{fail("VISIBILITY_WRITE_UNVERIFIED","Native readback unavailable; inspect before any retry.",changed);}
    if(after.length!==before.length||after.some((x,i)=>x.name!==before[i].name||x.visibility!==(x.name===target.name?desired:before[i].visibility)))fail("VISIBILITY_WRITE_UNVERIFIED","Worksheet inventory differs; inspect before any retry.",changed);
    return {host:"Excel",sheetName:target.name,visibility:desired,previousVisibility:target.visibility,changed,scope:"Worksheet.visibility",verification:{ok:true,status:"passed",otherWorksheetsVerified:true,worksheetCount:after.length}};
  });
}
async function excelSetGridlines(input={}){
  if(typeof input.sheetName!=="string"||!input.sheetName.trim()||input.sheetName!==input.sheetName.trim()||typeof input.showGridlines!=="boolean")throw wordBatchError("INVALID_ARGUMENT","Explicit sheetName and boolean showGridlines required.");
  if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.8"))throw wordBatchError("GRIDLINES_UNAVAILABLE","ExcelApi 1.8 worksheet gridlines unavailable; no change.");
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(input.sheetName);
    sheet.load(["name","showGridlines"]);
    await context.sync();
    const before=sheet.showGridlines;
    if(sheet.name!==input.sheetName||typeof before!=="boolean")throw wordBatchError("GRIDLINES_UNAVAILABLE","Exact native worksheet gridline state unavailable; no change.");
    const changed=before!==input.showGridlines;
    if(changed)sheet.showGridlines=input.showGridlines;
    sheet.load(["name","showGridlines"]);await context.sync();
    if(sheet.name!==input.sheetName||sheet.showGridlines!==input.showGridlines)throw wordBatchError("GRIDLINES_WRITE_UNVERIFIED","Native worksheet gridline readback differs; inspect, do not replay.");
    return {host:"Excel",sheetName:sheet.name,showGridlines:sheet.showGridlines,previousShowGridlines:before,changed,scope:"Worksheet.showGridlines",verification:{ok:true,status:"passed"}};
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

// Explicit field projection prevents materializing/serializing unused matrices.
// With no fields, keep the existing public result shape.
const EXCEL_READ_FIELDS = Object.freeze({ values: "values", formulas: "formulas", numberFormats: "numberFormat", text: "text" });
const EXCEL_READ_CELL_LIMIT = 100000;
function excelReadFields(input, defaults) {
  const fields = Array.isArray(input.fields) ? [...new Set(input.fields)] : defaults;
  if (fields.some((field) => !Object.prototype.hasOwnProperty.call(EXCEL_READ_FIELDS, field))) {
    throw wordBatchError("INVALID_ARGUMENT", "fields must contain values, formulas, numberFormats or text");
  }
  return fields;
}
function excelReadLimit(input, rows, columns, address) {
  const requested = input.maxCellCount === undefined ? EXCEL_READ_CELL_LIMIT : Number(input.maxCellCount);
  if (!Number.isInteger(requested) || requested <= 0) throw wordBatchError("INVALID_ARGUMENT", "maxCellCount must be a positive integer");
  const limit = Math.min(requested, EXCEL_READ_CELL_LIMIT);
  if (!Number.isFinite(rows * columns) || rows * columns > limit) {
    throw wordBatchError("EXCEL_RANGE_TOO_LARGE", "Excel read exceeds the cell budget; use metadataOnly or smaller A1 ranges.", { address, rowCount: rows, columnCount: columns, maxCellCount: limit });
  }
}
// Small simple A1 addresses do not need a separate preflight round-trip.
function excelExplicitAddressShape(address) {
  const local = String(address || "").split("!").pop().replace(/\$/g, "");
  const match = /^([A-Z]{1,3}[1-9][0-9]*)(?::([A-Z]{1,3}[1-9][0-9]*))?$/i.exec(local);
  if (!match) return null;
  const a = parseWorksheetAddress(match[1]), b = parseWorksheetAddress(match[2] || match[1]);
  return { rows: Math.abs(a.startRowIndex - b.startRowIndex) + 1, columns: Math.abs(a.startColumnIndex - b.startColumnIndex) + 1 };
}
async function excelLoadReadRange(context, sheet, range, input, defaults, { preflight = true, emptyAllowed = false } = {}) {
  const fields = excelReadFields(input, defaults);
  const metadata = ["address", "rowCount", "columnCount"];
  const metadataOnly = input.metadataOnly === true;
  sheet.load("name");
  if (preflight || metadataOnly) {
    range.load(metadata);
    if (emptyAllowed) range.load("isNullObject");
    await context.sync();
    if (range.isNullObject === true) return { host: "Excel", sheetName: sheet.name, address: "", rowCount: 0, columnCount: 0, ...Object.fromEntries((input.fields ? fields : [...new Set([...fields, "formulas"])]).map(field => [field, []])), warnings: [] };
    if (!metadataOnly) excelReadLimit(input, Number(range.rowCount), Number(range.columnCount), range.address);
  }
  if (metadataOnly) {
    return { host: "Excel", sheetName: sheet.name, address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, metadataOnly: true };
  }
  const formatWarnings = [];
  const loadFields = [...(preflight ? [] : metadata), ...fields.map(field => EXCEL_READ_FIELDS[field])];
  if (loadFields.length) range.load(loadFields);
  const loadedBorders = input.includeFormats ? loadRangeFormats(range, formatWarnings) : {};
  await context.sync();
  const output = { host: "Excel", sheetName: sheet.name, address: range.address, rowCount: range.rowCount, columnCount: range.columnCount };
  for (const field of fields) output[field] = range[EXCEL_READ_FIELDS[field]];
  if (input.includeFormats) {
    output.formats = readRangeFormats(range, loadedBorders, formatWarnings);
    output.format = output.formats;
    if (formatWarnings.length) output.formatWarnings = formatWarnings;
  }
  return output;
}
async function excelReadRange(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const shape = excelExplicitAddressShape(input.address);
    if (shape && !input.metadataOnly) excelReadLimit(input, shape.rows, shape.columns, input.address);
    const range = sheet.getRange(input.address);
    return excelLoadReadRange(context, sheet, range, input, ["values", "formulas", "numberFormats", "text"], { preflight: !shape });
  });
}

function normalizeSyncAnchorName(value = "") {
  const cleaned = String(value || "").trim().replace(/[^A-Za-z0-9_]/g, "_");
  const suffix = cleaned.replace(/^OCSYNC_/i, "").slice(0, 48) || crypto.randomUUID().replaceAll("-", "").slice(0, 18);
  return `OCSYNC_${suffix}`;
}

// Explicit create-only hidden local reference: never retarget or reuse an existing name.
async function excelCreateNamedRangeVerified(input={}) {
  const {sheetName,address,anchorName}=input;
  const refuse=m=>{throw wordBatchError("NAMED_RANGE_PREFLIGHT_REFUSED",m,{possiblyApplied:false});};
  const box=typeof address==="string"&&/^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?$/i.test(address)?parseExcelA1RangeRect(address):null;
  if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!box||box.endColumn>16384||box.endRow>1048576||box.rowSpan*box.columnSpan>2000||typeof anchorName!=="string"||!/^OCSYNC_[A-Za-z0-9_]{1,48}$/.test(anchorName))refuse("Exact worksheet/local A1 range <=2,000 cells and explicit OCSYNC_ bounded anchor name required.");
  const sameBox=raw=>{const b=parseExcelA1RangeRect(raw);return !!b&&sheetNameFromRangeAddress(raw)===sheetName&&['startRow','endRow','startColumn','endColumn'].every(k=>b[k]===box[k]);};
  return Excel.run(async context=>{
    const wb=context.workbook,sheet=wb.worksheets.getItem(sheetName);sheet.load("name");const range=sheet.getRange(address);range.load("address,rowCount,columnCount,values,formulas");wb.worksheets.load("items/name");await context.sync();
    if(sheet.name!==sheetName||!sameBox(range.address)||range.rowCount!==box.rowSpan||range.columnCount!==box.columnSpan||[range.values,range.formulas].some(m=>!Array.isArray(m)||m.length!==box.rowSpan||m.some(row=>!Array.isArray(row)||row.length!==box.columnSpan))||!Array.isArray(wb.worksheets.items)||wb.worksheets.items.length>12)refuse("Native target range/content or bounded sheet inventory unavailable.");
    if(!wb.names||typeof wb.names.add!=="function")refuse("Native workbook name creation unavailable.");
    const collections=[{scope:"workbook",collection:wb.names},...wb.worksheets.items.map(s=>({scope:"worksheet:"+s.name,collection:s.names}))];
    if(collections.some(c=>!c.collection||typeof c.collection.load!=="function")||new Set(collections.map(c=>c.scope)).size!==collections.length)refuse("Native name inventory unavailable.");
    const inventory=async()=>{for(const x of collections)x.collection.load("items/name,items/formula,items/visible,items/type");await context.sync();const entries=[];for(const x of collections){if(!Array.isArray(x.collection.items))refuse("Native name entries unavailable.");for(const n of x.collection.items){if(typeof n.name!=="string"||typeof n.formula!=="string"||typeof n.visible!=="boolean"||typeof n.type!=="string")refuse("Native name metadata unreadable.");entries.push({scope:x.scope,name:n.name,formula:n.formula,visible:n.visible,type:n.type,item:n});if(entries.length>200)refuse("Native names inventory exceeds 200 entries.");}}return entries;};
    const before=await inventory();if(before.some(n=>n.name.split("!").pop().toLowerCase()===anchorName.toLowerCase()))refuse("Name already exists in workbook or worksheet scope; no reuse/overwrite permitted.");
    const state=entries=>entries.map(({item,...e})=>e).sort((a,b)=>(a.scope+"!"+a.name).localeCompare(b.scope+"!"+b.name));const original=JSON.stringify({values:range.values,formulas:range.formulas});let attempted=false;
    try{attempted=true;const created=wb.names.add(anchorName,range,"Connector Suite DSH verified local range anchor");created.visible=false;await context.sync();const after=await inventory(),newItems=after.filter(n=>n.scope==="workbook"&&n.name===anchorName);if(newItems.length!==1)throw Error("Native new workbook name not uniquely present.");const n=newItems[0],target=n.item.getRange();target.load("address,rowCount,columnCount");target.worksheet.load("name");range.load("values,formulas");await context.sync();const targetVerified=n.visible===false&&n.type==="Range"&&!/[\[\]]/.test(n.formula)&&sameBox(target.address)&&target.worksheet.name===sheetName&&target.rowCount===box.rowSpan&&target.columnCount===box.columnSpan,otherNamesPreserved=after.length===before.length+1&&JSON.stringify(state(before))===JSON.stringify(state(after.filter(x=>x!==n))),contentUnchanged=original===JSON.stringify({values:range.values,formulas:range.formulas}),ok=targetVerified&&otherNamesPreserved&&contentUnchanged;return {host:"Excel",sheetName,address:range.address,anchorName,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",targetVerified,otherNamesPreserved,contentUnchanged,formula:n.formula,visible:n.visible},...(!ok?{failure:{code:"NAMED_RANGE_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};}
    catch(error){return {host:"Excel",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"NAMED_RANGE_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false}};}
  });
}
async function excelEnsureNamedRangeAnchor(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const anchorName = normalizeSyncAnchorName(input.anchorName);
    const existing = context.workbook.names.getItemOrNullObject(anchorName);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.load("name");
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
    if(input.__externalBoundedRead){
      await context.sync();
      if(typeof namedItem.formula!=="string"||/\[[^\]]+\]/.test(namedItem.formula)||/(?:INDIRECT|OFFSET|WEBSERVICE)\s*\(/i.test(namedItem.formula))throw wordBatchError("READ_BUDGET_EXCEEDED","Named range is external or dynamic; no range resolved.");
    }
    const range = namedItem.getRange();
    const sheet = range.worksheet;
    if(input.__externalBoundedRead){
      range.load(["address","rowCount","columnCount"]);sheet.load("name");await context.sync();
      if(!Number.isInteger(range.rowCount)||!Number.isInteger(range.columnCount)||range.rowCount*range.columnCount>2000)throw wordBatchError("READ_BUDGET_EXCEEDED","Named range is unavailable or exceeds 2,000 cells.");
    }
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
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
  if (cells.length) {
    const size = matrixSize(formulas);
    // Dense formula matrix: assign the whole rectangle once instead of one proxy per cell.
    if (size && range.rowCount === size.rows && range.columnCount === size.columns
      && cells.length === range.rowCount * range.columnCount) {
      range.formulas = formulas;
      return cells.length;
    }
  }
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

async function previewWriteRange(range, input, sheet) {
  range.load(["address", "values", "formulas", "text", "rowCount", "columnCount"]);
  const formulaTargets = [];
  if (sheet && Array.isArray(input.formulaRanges)) {
    for (const item of input.formulaRanges) {
      if (!item?.address || !Array.isArray(item.formulas)) continue;
      const target = sheet.getRange(item.address);
      target.load(["address", "rowCount", "columnCount"]);
      const cells = collectFormulaCells(item.formulas).map((cell) => {
        const targetCell = target.getCell(cell.rowIndex, cell.columnIndex);
        targetCell.load(["values", "formulas", "text", "rowCount", "columnCount"]);
        return { ...cell, targetCell };
      });
      formulaTargets.push({ target, cells });
    }
  }
  await range.context.sync();
  if (input.values) assertMatrixFits("values", input.values, range, input);
  if (input.formulas) assertMatrixFits("formulas", input.formulas, range, input);
  for (const { target, cells } of formulaTargets) {
    for (const cell of cells) {
      if (cell.rowIndex >= target.rowCount || cell.columnIndex >= target.columnCount) {
        const error = new Error(`formulaRanges cell exceeds target range ${target.address}.`);
        error.code = "RANGE_SIZE_MISMATCH";
        throw error;
      }
    }
  }
  const formulaRangeNonEmptyCellCount = formulaTargets.reduce((sum, item) => sum + item.cells.reduce((n, cell) => n + countNonEmptyCells(cell.targetCell), 0), 0);
  // 只有真正写入内容（values / 公式 / formulaRanges）时才谈得上"覆盖"。
  // 纯格式块（仅 format/autofit/numberFormats 等）不占用内容通道，不应触发覆盖确认。
  const writesContent = Boolean(input.values)
    || collectFormulaCells(input.formulas).length > 0
    || (Array.isArray(input.formulaRanges) && input.formulaRanges.length > 0);
  const preview = {
    address: range.address,
    rowCount: range.rowCount,
    columnCount: range.columnCount,
    nonEmptyCellCount: countNonEmptyCells(range),
    valuesSize: matrixSize(input.values),
    formulasSize: matrixSize(input.formulas),
    formulaCellCount: collectFormulaCells(input.formulas).length,
    formulaRangeCount: Array.isArray(input.formulaRanges) ? input.formulaRanges.length : 0,
    formulaRangeNonEmptyCellCount,
    previewOnly: Boolean(input.previewOnly),
    writesContent,
  };
  preview.willOverwrite = writesContent && (preview.nonEmptyCellCount > 0 || formulaRangeNonEmptyCellCount > 0);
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

function excelValidateWriteMatrices(input) {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(input.address || "").split("!").pop());
  const expectedRows = match ? Math.abs(Number(match[4] || match[2]) - Number(match[2])) + 1 : null;
  const columnIndex = name => [...name.toUpperCase()].reduce((index, char) => index * 26 + char.charCodeAt(0) - 64, 0);
  const expectedColumns = match ? Math.abs(columnIndex(match[3] || match[1]) - columnIndex(match[1])) + 1 : null;
  for (const field of ["values", "numberFormats"]) {
    const matrix = input[field];
    if (matrix === undefined || matrix === null) continue;
    const columns = Array.isArray(matrix?.[0]) ? matrix[0].length : 0;
    if (!Array.isArray(matrix) || !matrix.length || !columns || !matrix.every(row => Array.isArray(row) && row.length === columns)
        || (expectedRows !== null && (matrix.length !== expectedRows || columns !== expectedColumns))) {
      const error = new Error(`${field} must be a rectangular two-dimensional array matching the target range. For A1 use [["value"]], not ["value"].`);
      error.code = "INVALID_ARGUMENT";
      error.details = { field, address: input.address, expectedRows, expectedColumns, actualRows: Array.isArray(matrix) ? matrix.length : null, actualColumns: columns };
      throw error;
    }
  }
}
async function excelWriteRange(input) {
  excelValidateWriteMatrices(input);
  if (!input.previewOnly && input.overwriteConfirmed === true) return excelWriteRangeConfirmedFast(input);
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const preview = await previewWriteRange(range, input, sheet);
    if (input.previewOnly) {
      return {
        host: "Excel",
        sheetName: input.sheetName || "active",
        ...preview,
        written: false,
      };
    }
    if (preview.willOverwrite && input.overwriteConfirmed !== true) {
      throw new Error(`Target ranges contain non-empty cells (${preview.nonEmptyCellCount} in the main range, ${preview.formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`);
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

    if(typeof input.numberFormat==="string"){range.load(["rowCount","columnCount"]);await context.sync();}
    const columnWidthInfo = applyExcelRangeFormatFields(range, sheet, input);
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

// excel.format_range / write_blocks(format) / format_range_batch 共用的字段应用层。
// 返回 columnWidthInfo（可能为 null）。borderStyle 按 weight/线型自动分流，
// 避免 Thin 之类粗细值写进 border.style 触发宿主 InvalidArgument。
function applyExcelRangeFormatFields(range, sheet, input = {}) {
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
  if (input.numberFormat) {
    if(typeof input.numberFormat==="string") {
      if(!Number.isInteger(range.rowCount)||!Number.isInteger(range.columnCount)||range.rowCount*range.columnCount>100000)throw excelBatchError("RANGE_SIZE_MISMATCH","Scalar numberFormat requires a verified range of at most 100000 cells; split the range.");
      range.numberFormat=Array.from({length:range.rowCount},()=>Array(range.columnCount).fill(input.numberFormat));
    } else range.numberFormat = input.numberFormat;
  }
  if (input.merge === true) range.merge(false);
  if (input.merge === false || input.unmerge === true) range.unmerge();
  if (input.borderStyle || input.borderColor) {
    const BORDER_WEIGHTS = new Set(["thin", "medium", "thick", "hairline"]);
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
      if (input.borderStyle) {
        const requested = String(input.borderStyle);
        if (BORDER_WEIGHTS.has(requested.toLowerCase())) border.weight = requested;
        else border.style = requested;
      }
      if (input.borderColor) border.color = input.borderColor;
    }
  }
  if (input.autofitColumns) range.format.autofitColumns();
  if (input.autofitRows) range.format.autofitRows();
  if (input.autoFilter && sheet?.autoFilter) sheet.autoFilter.apply(range);
  if (input.formatAsTable) {
    const table = sheet.tables.add(range, Boolean(input.tableHasHeaders ?? true));
    if (typeof input.tableName === "string" && input.tableName.trim()) table.name = input.tableName.trim();
    if (typeof input.tableStyle === "string" && input.tableStyle.trim()) table.style = input.tableStyle.trim();
  }
  if (Object.prototype.hasOwnProperty.call(input, "freezePanes")) {
    if (input.freezePanes === true) sheet.freezePanes.freezeAt(range);
    else if (input.freezePanes === "none" || input.freezePanes === false) sheet.freezePanes.unfreeze();
  }
  return columnWidthInfo;
}

const EXCEL_FORMAT_RANGE_BATCH_MAX_ITEMS = 50;

async function excelFormatRangeBatch(input = {}) {
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) throw excelBatchError("INVALID_ARGUMENT", "items is required and must contain at least one format item.");
  if (items.length > EXCEL_FORMAT_RANGE_BATCH_MAX_ITEMS) {
    throw excelBatchError("INVALID_ARGUMENT", `items accepts at most ${EXCEL_FORMAT_RANGE_BATCH_MAX_ITEMS} entries per batch (got ${items.length}). Split the batch.`);
  }
  const results = [];
  await Excel.run(async (context) => {
    for (let index = 0; index < items.length; index += 1) {
      const item = items[index] || {};
      const result = {
        index,
        type: "item",
        sheetName: item.sheetName || "active",
        address: item.address || "",
        ok: false,
        appliedFields: [],
        error: null,
      };
      try {
        if (!item.address) throw new Error("item.address is required.");
        const sheet = excelWorksheetForInput(context, item);
        const range = sheet.getRange(item.address);
        // 逐条 sync：让每条的失败只影响自己，不影响批次内其余条目。
        if(typeof item.numberFormat==="string"){range.load(["rowCount","columnCount"]);await context.sync();}
        const columnWidthInfo = applyExcelRangeFormatFields(range, sheet, item);
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();
        result.ok = true;
        const addressInfo = classifyExcelAddress(range.address, range.rowCount, range.columnCount);
        result.sheetName = sheetNameFromRangeAddress(range.address) || result.sheetName;
        result.address = range.address;
        result.rowCount = range.rowCount;
        result.columnCount = range.columnCount;
        result.addressType = addressInfo.addressType;
        if (columnWidthInfo) {
          result.inputColumnWidth = columnWidthInfo.inputColumnWidth;
          result.columnWidthUnit = columnWidthInfo.columnWidthUnit;
          result.appliedColumnWidth = columnWidthInfo.appliedColumnWidth;
        }
      } catch (error) {
        result.error = formatOfficeError(error);
        result.errorCode = error?.code || null;
      }
      results.push(result);
    }
  });
  return {
    host: "Excel",
    itemCount: items.length,
    okCount: results.filter((item) => item.ok).length,
    failedCount: results.filter((item) => !item.ok).length,
    results,
  };
}

function excelWorksheetForInput(context, input = {}) {
  return input.sheetName
    ? context.workbook.worksheets.getItem(input.sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
}
function splitExcelAreaAddressList(address = "") {
  const text = String(address || "").trim();
  if (!text) return [];
  const parts = [];
  let current = "";
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (char === "'") quoted = !quoted;
    if (char === "," && !quoted) {
      if (current.trim()) parts.push(current.trim());
      current = "";
    } else {
      current += char;
    }
  }
  if (current.trim()) parts.push(current.trim());
  return parts;
}
function parseExcelA1RangeRect(address = "") {
  const raw = String(address || "").trim();
  if (!raw) return null;
  const bangIndex = raw.lastIndexOf("!");
  const local = (bangIndex >= 0 ? raw.slice(bangIndex + 1) : raw).replace(/\$/g, "").replace(/\s+/g, "");
  const pieces = local.split(":");
  const parseCell = (token) => {
    const match = /^([A-Z]+)(\d+)$/i.exec(token);
    if (!match) return null;
    let column = 0;
    for (const char of match[1].toUpperCase()) column = column * 26 + (char.charCodeAt(0) - 64);
    const row = Number(match[2]);
    if (!Number.isFinite(row) || row < 1 || column < 1) return null;
    return { row, column };
  };
  const first = parseCell(pieces[0]);
  const second = pieces.length > 1 ? parseCell(pieces[1]) : first;
  if (!first || !second) return null;
  const startRow = Math.min(first.row, second.row);
  const endRow = Math.max(first.row, second.row);
  const startColumn = Math.min(first.column, second.column);
  const endColumn = Math.max(first.column, second.column);
  return {
    address: local,
    startRow, startColumn, endRow, endColumn,
    rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1,
  };
}
// RangeAreas.address 的已知宿主行为（OfficeDev/office-js #1590/#3611）：
// 顶层 address 只报每个合并区域的左上角单元格，且只返回"左上角落在查询范围内"的区域。
// 要拿到完整矩形必须走 areas 集合逐项读 address；集合不可用或读失败时退回顶层地址口径。
// 2026-12-27 实机补充：桌面版 Excel（16.x）areas 集合逐项 address 同样只报左上角锚点（1×1），
// 与 WPS ET（报完整矩形）不同；需要再读每项 rowCount/columnCount 尝试还原真实跨度，
// 并在合并校验里接受"锚点落在请求区域起点"作为已合并的判定。
async function resolveExcelMergedAddresses(context, merged, warnings = []) {
  if (!merged || merged.isNullObject) return [];
  const areas = [];
  const collection = merged.areas;
  if (collection && typeof collection.load === "function") {
    try {
      // RangeAreas 不暴露 rowCount/columnCount，批量 load 会让整次 sync 失败；
      // 先只取 address（各宿主都支持），跨度再逐项尽力读取，失败静默保留锚点口径。
      collection.load("address");
      await context.sync();
      for (const item of collection.items || []) {
        try {
          item.load(["rowCount", "columnCount"]);
          await context.sync();
        } catch {
          // 桌面版 Excel 该读取可能不可用：保留左上角锚点，由 excelAreaMatchesRect 兜底。
        }
        const local = String(item?.address || "").replace(/^.*!/, "");
        if (!local) continue;
        const base = parseExcelA1RangeRect(local);
        const rowCount = Number(item?.rowCount);
        const columnCount = Number(item?.columnCount);
        if (base && Number.isFinite(rowCount) && Number.isFinite(columnCount)
          && rowCount > 0 && columnCount > 0
          && (rowCount !== base.rowSpan || columnCount !== base.columnSpan)) {
          const full = {
            startRow: base.startRow, startColumn: base.startColumn,
            endRow: base.startRow + rowCount - 1, endColumn: base.startColumn + columnCount - 1,
            rowSpan: rowCount, columnSpan: columnCount,
          };
          full.address = `${columnNameFromIndex(full.startColumn - 1)}${full.startRow}:${columnNameFromIndex(full.endColumn - 1)}${full.endRow}`;
          areas.push(full.address);
          continue;
        }
        areas.push(local);
      }
      if (areas.length) return areas;
    } catch (error) {
      warnings.push(`merged.areas: ${formatOfficeError(error)}`);
    }
  }
  for (const address of splitExcelAreaAddressList(merged.address || "")) {
    const rect = parseExcelA1RangeRect(address);
    if (rect) areas.push(rect.address);
  }
  return areas;
}
function excelAreaMatchesRect(area = {}, rect = {}) {
  if (!area || !rect) return false;
  if (area.startRow !== rect.startRow || area.startColumn !== rect.startColumn) return false;
  if (excelRectsEqual(area, rect)) return true;
  // 桌面版 Excel 把合并区域只报成左上角锚点（1×1）：锚点对齐即视为已合并。
  return area.rowSpan === 1 && area.columnSpan === 1;
}
function excelMergedAreasFromAddressList(addressList, warnings = []) {
  const addresses = Array.isArray(addressList) ? addressList : splitExcelAreaAddressList(String(addressList || ""));
  const areas = [];
  for (const address of addresses) {
    const rect = parseExcelA1RangeRect(address);
    if (rect) areas.push(rect);
    else warnings.push(`无法解析合并区域地址：${address}`);
  }
  areas.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return areas;
}
function excelRectsOverlap(a = {}, b = {}) {
  return Number(a.startRow) <= Number(b.endRow) && Number(a.endRow) >= Number(b.startRow)
    && Number(a.startColumn) <= Number(b.endColumn) && Number(a.endColumn) >= Number(b.startColumn);
}
function excelRectsEqual(a = {}, b = {}) {
  return Number(a.startRow) === Number(b.startRow) && Number(a.startColumn) === Number(b.startColumn)
    && Number(a.endRow) === Number(b.endRow) && Number(a.endColumn) === Number(b.endColumn);
}
async function excelReadMergedCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const range = input.address ? sheet.getRange(input.address) : sheet.getUsedRange();
    range.load(["address", "rowCount", "columnCount"]);
    if (typeof range.getMergedAreasOrNullObject !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    const merged = range.getMergedAreasOrNullObject();
    if (!merged || typeof merged.load !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    merged.load(["address", "areaCount"]);
    await context.sync();
    const warnings = [];
    const mergedAddresses = await resolveExcelMergedAddresses(context, merged, warnings);
    const mergedCells = excelMergedAreasFromAddressList(mergedAddresses, warnings).map((area) => ({
      ...area, rowCount: area.rowSpan, columnCount: area.columnSpan,
    }));
    const scanRect = parseExcelA1RangeRect(String(range.address || input.address || ""));
    const partialMergedCells = scanRect ? mergedCells.filter((area) => !(
      area.startRow >= scanRect.startRow && area.endRow <= scanRect.endRow
      && area.startColumn >= scanRect.startColumn && area.endColumn <= scanRect.endColumn
    )) : [];
    return {
      host: "Excel",
      sheetName: sheetNameFromRangeAddress(range.address) || input.sheetName || "active",
      address: String(range.address || "").replace(/^.*!/, ""),
      indexBase: 1,
      mergedCells,
      count: mergedCells.length,
      mergedCount: mergedCells.length,
      partial: partialMergedCells.length > 0,
      partialCount: partialMergedCells.length,
      partialMergedCells,
      complete: true,
      truncated: false,
      verified: true,
      readMethod: "getMergedAreasOrNullObject",
      warnings,
    };
  });
}
async function excelMergeVerified(input={},merge){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedMergePlan(input);
  const fail=(code,message,possiblyApplied=false)=>{throw excelBatchError(code,message,{sheetName:plan.sheetName,address:plan.address,possiblyApplied});};
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName);sheet.load("name");
    const range=sheet.getRange(plan.address);
    if(typeof range[merge?"merge":"unmerge"]!=="function")fail("MERGE_PREFLIGHT_UNAVAILABLE","Native merge operation unavailable.");
    const strictAreas=async probe=>{
      if(typeof probe.getMergedAreasOrNullObject!=="function")throw Error("Native merged areas API unavailable.");
      const group=probe.getMergedAreasOrNullObject();group.load(["address","areaCount"]);await context.sync();
      if(group.isNullObject===true)return [];
      if(group.isNullObject!==false||!Number.isInteger(group.areaCount)||group.areaCount<1||group.areaCount>100||!group.areas||typeof group.areas.load!=="function")throw Error("Native merge inventory unavailable or exceeds 100.");
      group.areas.load("items/address,items/rowCount,items/columnCount");await context.sync();
      const items=group.areas.items;if(!Array.isArray(items)||items.length!==group.areaCount)throw Error("Native merge inventory count mismatch.");
      return items.map(item=>{
        const r=parseExcelA1RangeRect(item.address);
        if(sheetNameFromRangeAddress(item.address)!==plan.sheetName||!r||!Number.isInteger(item.rowCount)||!Number.isInteger(item.columnCount)||item.rowCount<1||item.columnCount<1||item.rowCount*item.columnCount<2)throw Error("Native merge geometry unavailable; anchor-only evidence rejected.");
        if(r.rowSpan===item.rowCount&&r.columnSpan===item.columnCount)return r.address;
        // Some desktop builds report just the anchor address but independent native
        // rowCount/columnCount are complete. Only those actual dimensions prove geometry.
        if(r.rowSpan===1&&r.columnSpan===1&&r.startRow+item.rowCount-1<=1048576&&r.startColumn+item.columnCount-1<=16384)return columnNameFromIndex(r.startColumn-1)+r.startRow+":"+columnNameFromIndex(r.startColumn+item.columnCount-2)+(r.startRow+item.rowCount-1);
        throw Error("Native merge address and dimensions disagree.");
      });
    };
    const snapshot=async after=>{
      const halo=sheet.getRange(plan.haloAddress);halo.load(["address","rowCount","columnCount","values","formulas"]);
      const used=sheet.getUsedRangeOrNullObject();used.load(["address","rowCount","columnCount"]);await context.sync();
      const h=parseExcelA1RangeRect(halo.address);
      if(sheet.name!==plan.sheetName||sheetNameFromRangeAddress(halo.address)!==plan.sheetName||!h||!excelRectsEqual(h,{startRow:plan.halo.r1,startColumn:plan.halo.c1,endRow:plan.halo.r2,endColumn:plan.halo.c2})||halo.rowCount!==h.rowSpan||halo.columnCount!==h.columnSpan)throw Error("Exact native content range unavailable.");
      const areas=new Set([...(used.isNullObject===true?[]:await strictAreas(used)),...await strictAreas(halo)]);
      return {geometry:core.verifiedMergeGeometry(plan,[...areas],merge,after),content:core.verifiedMergeContents(plan,halo.values,halo.formulas)};
    };
    let before;try{before=await snapshot(false);}catch(e){fail(e.code||"MERGE_PREFLIGHT_UNAVAILABLE",String(e.message||e)+" No write.");}
    if(before.geometry.exact===merge)return {host:"Excel",sheetName:plan.sheetName,address:plan.address,merged:merge,changed:false,blocksOk:true,verification:{ok:true,status:"passed",exactGeometry:true,contentsPreserved:true,neighborControlsPreserved:true}};
    try{
      if(merge)range.merge(false);else range.unmerge();
      await context.sync();const after=await snapshot(true);
      if(JSON.stringify(before.content)!==JSON.stringify(after.content)||JSON.stringify(before.geometry.outside)!==JSON.stringify(after.geometry.outside))throw Error("Native content, formula, or neighboring merge geometry changed.");
      return {host:"Excel",sheetName:plan.sheetName,address:plan.address,merged:merge,changed:true,blocksOk:true,verification:{ok:true,status:"passed",exactGeometry:true,contentsPreserved:true,neighborControlsPreserved:true}};
    }catch(e){fail("MERGE_UNVERIFIED","Native outcome not verified; inspect before retry: "+String(e.message||e),true);}
  });
}
async function excelMergeCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const inputAddress = String(input.address || "").trim();
    if (!inputAddress) throw excelBatchError("INVALID_ARGUMENT", "excel.merge_cells 需要 address。");
    const range = sheet.getRange(inputAddress);
    range.load(["address", "rowCount", "columnCount", "values"]);
    if (typeof range.getMergedAreasOrNullObject !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    const mergedBefore = range.getMergedAreasOrNullObject();
    if (!mergedBefore || typeof mergedBefore.load !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    mergedBefore.load(["address", "areaCount"]);
    await context.sync();
    const rect = parseExcelA1RangeRect(range.address || inputAddress);
    if (!rect) throw excelBatchError("INVALID_ARGUMENT", "无法解析 address。", { address: inputAddress });
    // 宿主会把指向已合并区域的 getRange 地址归一化为左上角锚点（如 A10:C10 → A10），
    // 因此判定一律用用户请求的矩形；归一化矩形只用于读取回显。
    const requestedRect = parseExcelA1RangeRect(inputAddress) || rect;
    const warnings = [];
    const sheetName = sheetNameFromRangeAddress(range.address) || input.sheetName || "active";
    const beforeAddresses = await resolveExcelMergedAddresses(context, mergedBefore, warnings);
    const beforeAreas = excelMergedAreasFromAddressList(beforeAddresses, warnings);
    const overlapping = beforeAreas.filter((area) => excelRectsOverlap(area, requestedRect));
    const exact = overlapping.length === 1 && excelAreaMatchesRect(overlapping[0], requestedRect);
    if (requestedRect.rowSpan * requestedRect.columnSpan < 2) {
      throw excelBatchError("INVALID_ARGUMENT", "merge_cells 需要至少两个单元格的区域。", { address: requestedRect.address });
    }
    if (overlapping.length && !exact) {
      throw excelBatchError("MERGE_OVERLAP", "请求区域与已有合并区域部分重叠，未尝试合并。", { address: requestedRect.address, overlapping });
    }
    if (exact) {
      let centered = false;
      if (input.center === true) {
        try {
          range.format.horizontalAlignment = "Center";
          range.format.load("horizontalAlignment");
          await context.sync();
          centered = String(range.format.horizontalAlignment || "").toLowerCase() === "center";
        } catch (error) {
          warnings.push(`合并后居中失败：${formatOfficeError(error)}`);
        }
        if (!centered) warnings.push("已请求合并后居中，但回读 horizontalAlignment 未确认为 Center。");
      }
      return {
        host: "Excel", sheetName, address: requestedRect.address, indexBase: 1,
        merged: true, alreadyMerged: true, changed: false, verified: !input.center || centered, centered,
        mergedCells: beforeAreas, count: beforeAreas.length, mergedCount: beforeAreas.length,
        complete: true, truncated: false, readMethod: "getMergedAreasOrNullObject", warnings,
      };
    }
    const values = Array.isArray(range.values) ? range.values : [];
    const nonEmptyCells = [];
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
      for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
        const value = row[columnIndex];
        if (value !== null && value !== undefined && value !== "") {
          nonEmptyCells.push({ row: requestedRect.startRow + rowIndex, column: requestedRect.startColumn + columnIndex, value });
        }
      }
    }
    if (nonEmptyCells.length > 1 && input.allowDataLoss !== true) {
      throw excelBatchError("MERGE_WOULD_DISCARD_VALUES", "目标区域包含多个非空单元格；合并会丢失左上角以外的内容。如需强制合并，请传 allowDataLoss=true。", { address: requestedRect.address, nonEmptyCells });
    }
    const topLeftBefore = nonEmptyCells.find((cell) => cell.row === requestedRect.startRow && cell.column === requestedRect.startColumn)?.value
      ?? values?.[0]?.[0] ?? null;
    try {
      range.merge(false);
      await context.sync();
    } catch (error) {
      throw excelBatchError("MERGE_FAILED", `Excel failed to merge ${requestedRect.address}: ${formatOfficeError(error)}`, { address: requestedRect.address });
    }
    let centered = false;
    if (input.center === true) {
      try {
        range.format.horizontalAlignment = "Center";
        range.format.load("horizontalAlignment");
      } catch (error) {
        warnings.push(`合并后居中失败：${formatOfficeError(error)}`);
      }
    }
    const mergedAfter = range.getMergedAreasOrNullObject();
    mergedAfter.load(["address", "areaCount"]);
    await context.sync();
    if (input.center === true) {
      try {
        centered = String(range.format.horizontalAlignment || "").toLowerCase() === "center";
      } catch (error) {
        warnings.push(`合并后居中回读失败：${formatOfficeError(error)}`);
      }
      if (!centered) warnings.push("已请求合并后居中，但回读 horizontalAlignment 未确认为 Center。");
    }
    const afterAddresses = await resolveExcelMergedAddresses(context, mergedAfter, warnings);
    const afterAreas = excelMergedAreasFromAddressList(afterAddresses, warnings);
    const observed = afterAreas.length === 1 && excelAreaMatchesRect(afterAreas[0], requestedRect);
    if (!observed) warnings.push("合并后的原生回读未确认请求区域为一个合并区域。");
    const verified = observed && (!input.center || centered);
    return {
      host: "Excel", sheetName, address: rect.address, indexBase: 1,
      merged: observed, changed: true, verified, centered,
      mergedCells: afterAreas, count: afterAreas.length, mergedCount: afterAreas.length,
      complete: true, truncated: false, readMethod: "getMergedAreasOrNullObject",
      topLeftBefore, discardedCells: nonEmptyCells.slice(1), warnings,
    };
  });
}
async function excelUnmergeCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const sheetName = input.sheetName || "";
    const warnings = [];
    const items = [];
    if (Array.isArray(input.mergedCells) && input.mergedCells.length) {
      for (const entry of input.mergedCells) {
        const address = typeof entry === "string" ? entry : entry?.address;
        if (address) items.push({ requestedAddress: String(address), asObject: true });
      }
    } else if (input.all === true) {
      const used = sheet.getUsedRange();
      used.load(["address"]);
      if (typeof used.getMergedAreasOrNullObject !== "function") {
        throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
      }
      const merged = used.getMergedAreasOrNullObject();
      merged.load(["address", "areaCount"]);
      await context.sync();
      const allAddresses = await resolveExcelMergedAddresses(context, merged, warnings);
      const areas = excelMergedAreasFromAddressList(allAddresses, warnings);
      if (!areas.length) {
        return {
          host: "Excel", sheetName: sheetNameFromRangeAddress(used.address) || sheetName || "active",
          indexBase: 1, unmerged: false, changed: false, alreadyUnmerged: true, verified: true,
          unmergedCount: 0, unmergedCells: [], remainingMergedCells: [],
          complete: true, truncated: false, results: [], warnings,
        };
      }
      items.push({ requestedAddress: String(used.address || "").replace(/^.*!/, ""), all: true });
    } else if (input.address) {
      for (const address of splitExcelAreaAddressList(input.address)) items.push({ requestedAddress: address });
    } else {
      throw excelBatchError("INVALID_ARGUMENT", "excel.unmerge_cells 需要 address、mergedCells 或 all=true。");
    }
    const results = new Array(items.length);
    const unmergedCells = [];
    const prepared = [];
    for (let index = 0; index < items.length; index += 1) {
      const item = items[index];
      try {
        const beforeRange = sheet.getRange(item.requestedAddress);
        beforeRange.load(["address", "rowCount", "columnCount"]);
        if (typeof beforeRange.getMergedAreasOrNullObject !== "function") {
          results[index] = { address: item.requestedAddress, ok: false, verified: false, error: "HOST_UNSUPPORTED", message: "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。" };
          continue;
        }
        const mergedBefore = beforeRange.getMergedAreasOrNullObject();
        mergedBefore.load(["address", "areaCount"]);
        prepared.push({ index, item, beforeRange, mergedBefore });
      } catch (error) {
        results[index] = { address: item.requestedAddress, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) };
      }
    }

    const readPreparedBefore = async (batch) => {
      await context.sync();
      const toUnmerge = [];
      for (const entry of batch) {
        try {
          const rect = parseExcelA1RangeRect(entry.beforeRange.address || entry.item.requestedAddress);
          if (!rect) {
            results[entry.index] = { address: entry.item.requestedAddress, ok: false, verified: false, error: "INVALID_ARGUMENT", message: "无法解析地址。" };
            continue;
          }
          const beforeEntryAddresses = await resolveExcelMergedAddresses(context, entry.mergedBefore, warnings);
          const areas = excelMergedAreasFromAddressList(beforeEntryAddresses, warnings);
          const partial = areas.filter((area) => !(
            area.startRow >= rect.startRow && area.endRow <= rect.endRow
            && area.startColumn >= rect.startColumn && area.endColumn <= rect.endColumn
          ));
          if (partial.length) {
            results[entry.index] = { address: rect.address, ok: false, verified: false, error: "UNMERGE_PARTIAL_REGION", message: "请求区域切穿了已有合并区域，请指定完整合并区域。", overlapping: partial };
            continue;
          }
          if (!areas.length) {
            results[entry.index] = { address: rect.address, ok: true, verified: true, alreadyUnmerged: true, changed: false, unmergedCells: [] };
            continue;
          }
          toUnmerge.push({ ...entry, rect, areas });
        } catch (error) {
          results[entry.index] = { address: entry.item.requestedAddress, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) };
        }
      }
      return toUnmerge;
    };

    let toUnmerge = [];
    if (prepared.length) {
      try {
        toUnmerge = await readPreparedBefore(prepared);
      } catch {
        // 某项地址非法导致批量 pre-read 失败时，逐项回退以保留精确的每项报错。
        for (const entry of prepared) {
          try {
            const single = await readPreparedBefore([entry]);
            toUnmerge.push(...single);
          } catch (error) {
            results[entry.index] = { address: entry.item.requestedAddress, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) };
          }
        }
      }
    }

    const verifyUnmerged = async (batch) => {
      for (const entry of batch) {
        entry.mergedAfter = entry.beforeRange.getMergedAreasOrNullObject();
        entry.mergedAfter.load(["address", "areaCount"]);
      }
      await context.sync();
      for (const entry of batch) {
        const remainingAddresses = await resolveExcelMergedAddresses(context, entry.mergedAfter, warnings);
        const remaining = excelMergedAreasFromAddressList(remainingAddresses, warnings);
        const verified = remaining.length === 0;
        if (!verified) warnings.push(`取消合并后 ${entry.rect.address} 仍读到 ${remaining.length} 个合并区域。`);
        results[entry.index] = {
          address: entry.rect.address, ok: true, verified, changed: true, alreadyUnmerged: false,
          unmergedCells: entry.areas, remainingMergedCells: remaining,
          remainingMergedCount: remaining.length,
        };
        unmergedCells.push(...entry.areas);
      }
    };

    if (toUnmerge.length) {
      let batchUnmerged = false;
      try {
        for (const entry of toUnmerge) entry.beforeRange.unmerge();
        await context.sync();
        batchUnmerged = true;
      } catch {
        // 批量 unmerge 失败时回退逐项执行，避免单项错误拖垮其它合法区域。
      }
      if (batchUnmerged) {
        try {
          await verifyUnmerged(toUnmerge);
        } catch (error) {
          for (const entry of toUnmerge) {
            results[entry.index] = { address: entry.rect.address, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) };
          }
        }
      } else {
        for (const entry of toUnmerge) {
          try {
            entry.beforeRange.unmerge();
            await context.sync();
          } catch (error) {
            results[entry.index] = { address: entry.rect.address, ok: false, verified: false, error: "UNMERGE_FAILED", message: formatOfficeError(error) };
            continue;
          }
          try {
            await verifyUnmerged([entry]);
          } catch (error) {
            results[entry.index] = { address: entry.rect.address, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) };
          }
        }
      }
    }
    for (let index = 0; index < items.length; index += 1) {
      if (results[index]) continue;
      // 保序合并，并在批量回退路径下保证每项都有确定结果。
      results[index] = { address: items[index].requestedAddress, ok: false, verified: false, error: "UNMERGE_FAILED", message: "取消合并失败。" };
    }
    const finalResults = results;
    const unmergedCount = finalResults.filter((item) => item.ok && !item.alreadyUnmerged).reduce((total, item) => total + (item.unmergedCells?.length || 0), 0);
    const allVerified = finalResults.length > 0 && finalResults.every((item) => item.verified === true);
    const remainingMergedCells = finalResults.flatMap((item) => item.remainingMergedCells || []);
    return {
      host: "Excel", sheetName, indexBase: 1,
      unmerged: unmergedCount > 0, changed: unmergedCount > 0, verified: allVerified,
      unmergedCount, unmergedCells, remainingMergedCells, remainingMergedCount: remainingMergedCells.length,
      complete: true, truncated: false, results: finalResults, warnings,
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

async function excelStructuredTableVerified(input={},create){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedExcelStructuredTablePlan(input,create);
  const fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,tableName:plan.tableName,possiblyApplied});};
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName),tables=context.workbook.tables;sheet.load("name");
    if(!tables||typeof tables.load!=="function")fail("STRUCTURED_TABLE_UNAVAILABLE","Native workbook table inventory unavailable.");
    const inventory=async()=>{tables.load("items/name,items/style,items/showBandedRows,items/showBandedColumns,items/highlightFirstColumn,items/highlightLastColumn");await context.sync();if(!Array.isArray(tables.items)||tables.items.length>100)throw Error("Native table inventory exceeds 100.");
      const entries=tables.items.map(t=>{const r=t.getRange();r.load("address");return {t,r}});await context.sync();
      return entries.map(({t,r})=>{if(typeof t.name!=="string"||typeof r.address!=="string"||typeof t.style!=="string")throw Error("Native table metadata unavailable.");return {name:t.name,address:r.address,style:t.style,showBandedRows:t.showBandedRows,showBandedColumns:t.showBandedColumns,highlightFirstColumn:t.highlightFirstColumn,highlightLastColumn:t.highlightLastColumn,table:t};});};
    let before;try{before=await inventory();}catch{fail("STRUCTURED_TABLE_UNAVAILABLE","Native table inventory unreadable; no write.");}
    if(sheet.name!==plan.sheetName)fail("STRUCTURED_TABLE_TARGET_MISMATCH","Exact worksheet identity required.");
    const existing=before.find(x=>x.name.toLowerCase()===plan.tableName.toLowerCase());
    if(create&&existing||!create&&(!existing||existing.name!==plan.tableName||sheetNameFromRangeAddress(existing.address)!==plan.sheetName))fail("STRUCTURED_TABLE_TARGET_MISMATCH","New unique table or exact existing table required.");
    const range=create?sheet.getRange(plan.address):existing.table.getRange();
    range.load("address,rowCount,columnCount,values,formulas");let merged=null;
    if(create){if(typeof range.getMergedAreasOrNullObject!=="function")fail("STRUCTURED_TABLE_UNAVAILABLE","Native merge preflight unavailable.");merged=range.getMergedAreasOrNullObject();merged.load("isNullObject");}
    await context.sync();
    if(create&&merged.isNullObject!==true)fail("STRUCTURED_TABLE_MERGED","Merged target refused before write.");
    if(range.rowCount!==plan.expectedValues.length||range.columnCount!==plan.expectedValues[0].length||JSON.stringify(range.values)!==JSON.stringify(plan.expectedValues)||range.formulas.some((row,r)=>row.some((v,c)=>typeof v==="string"&&v.startsWith("=")&&v!==plan.expectedFormulas?.[r]?.[c]))||plan.expectedFormulas&&JSON.stringify(range.formulas)!==JSON.stringify(plan.expectedFormulas))fail("STRUCTURED_TABLE_TARGET_MISMATCH","Exact native cell values/formulas differ.");
    if(create){const rect=parseExcelA1RangeRect(plan.address);if(!rect)fail("STRUCTURED_TABLE_TARGET_MISMATCH","Local rectangle unavailable.");
      for(const e of before.filter(x=>sheetNameFromRangeAddress(x.address)===plan.sheetName)){const r=parseExcelA1RangeRect(String(e.address).replace(/^.*!/,""));if(!r||r.startRow<=rect.endRow&&r.endRow>=rect.startRow&&r.startColumn<=rect.endColumn&&r.endColumn>=rect.startColumn)fail("STRUCTURED_TABLE_OVERLAP","Existing native table overlaps requested source range.");}}
    const comparable=entries=>entries.map(({table,...entry})=>entry),originalValues=JSON.stringify(range.values),originalFormulas=JSON.stringify(range.formulas),address=range.address;
    let attempted=false;
    try{
      attempted=true;const table=create?sheet.tables.add(range,true):existing.table;if(create)table.name=plan.tableName;
      for(const [key,value] of Object.entries(plan.format))table[key]=value;
      await context.sync();const after=await inventory(),current=after.find(x=>x.name===plan.tableName);
      range.load("values,formulas");await context.sync();
      const otherBefore=create?before:before.filter(x=>x!==existing),otherAfter=after.filter(x=>x.name!==plan.tableName);
      if(!current||current.address!==address||after.length!==before.length+(create?1:0)||JSON.stringify(comparable(otherBefore))!==JSON.stringify(comparable(otherAfter))||Object.entries(plan.format).some(([k,v])=>current[k]!==v)||JSON.stringify(range.values)!==originalValues||JSON.stringify(range.formulas)!==originalFormulas)throw Error("Native table data/range/style or other inventory differs.");
      return {host:"Excel",sheetName:plan.sheetName,tableName:plan.tableName,address,created:create,verification:{ok:true,status:"passed",sourceValuesAndFormulasPreserved:true,otherTablesPreserved:true,verifiedFormat:plan.format}};
    }catch(e){fail("STRUCTURED_TABLE_UNVERIFIED","Native table outcome not verified; inspect before retry.",attempted);}
  });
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
      if(input.__externalBoundedRead&&(sheet.name!==input.sheetName||(tables.items||[]).length>100))throw wordBatchError("READ_BUDGET_EXCEEDED","Exact worksheet table inventory unavailable or exceeds 100 tables.");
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
  const sheetList = sheets.items || [];
  const candidates = [];
  for (const sheet of sheetList) {
    try {
      const maybe = sheet.tables.getItemOrNullObject
        ? sheet.tables.getItemOrNullObject(tableName)
        : sheet.tables.getItem(tableName);
      maybe.load(sheet.tables.getItemOrNullObject ? ["name", "isNullObject"] : ["name"]);
      candidates.push({ sheet, table: maybe });
    } catch (error) {
      warnings.push(`${sheet.name}.${tableName}: ${formatOfficeError(error)}`);
    }
  }
  if (candidates.length) {
    try {
      await context.sync();
      const hit = candidates.find((entry) => !entry.table.isNullObject);
      if (hit) return hit;
    } catch {
      // 批量查询失败时回退逐个工作表查询，避免单表异常掩盖其它工作表。
      for (const sheet of sheetList) {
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

async function excelAddCommentVerified(input={}){
  const fail=(m,possiblyApplied=false)=>{throw wordBatchError("COMMENT_UNVERIFIED",m,{possiblyApplied});};
  if(typeof input.sheetName!=="string"||!input.sheetName.trim()||!(/^[A-Z]{1,3}[1-9][0-9]{0,6}$/i).test(input.address||"")||!Object.hasOwn(input,"expectedValue")||typeof input.text!=="string"||!input.text.trim()||input.text.length>1000)fail("Exact single cell, expectedValue and comment text required.");
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(input.sheetName),range=sheet.getRange(input.address),comments=context.workbook.comments;sheet.load("name");range.load("address,values,formulas,rowCount,columnCount");await context.sync();
    if(sheet.name!==input.sheetName||range.rowCount!==1||range.columnCount!==1||JSON.stringify(range.values?.[0]?.[0])!==JSON.stringify(input.expectedValue)||typeof range.formulas?.[0]?.[0]==="string"&&range.formulas[0][0].startsWith("=")&&range.formulas[0][0]!==input.expectedFormula||input.expectedFormula!==undefined&&range.formulas[0][0]!==input.expectedFormula)fail("Exact cell value/formula differs; nothing written.");
    if(!comments||typeof comments.add!=="function")fail("Native comment insertion unavailable.");
    const inventory=async()=>{comments.load("items/id,items/content");await context.sync();if(!Array.isArray(comments.items)||comments.items.length>200)throw Error("Native comment inventory unavailable.");const items=comments.items.map(c=>{const location=c.getLocation();location.load("address");return {c,location};});await context.sync();return items.map(({c,location})=>{if(typeof c.id!=="string"||typeof c.content!=="string"||typeof location.address!=="string")throw Error("Native comment content/location unavailable.");return {id:c.id,text:c.content,address:location.address};});};
    const before=await inventory(),address=range.address,values=JSON.stringify(range.values),formulas=JSON.stringify(range.formulas);
    if(before.some(c=>c.address===address))fail("Existing comment at exact cell; no duplicate or overwrite.");
    try{comments.add(address,input.text);await context.sync();const after=await inventory(),ids=new Set(before.map(c=>c.id)),added=after.filter(c=>!ids.has(c.id));range.load("values,formulas");await context.sync();
      if(added.length!==1||after.length!==before.length+1||added[0].address!==address||added[0].text!==input.text||JSON.stringify(after.filter(c=>ids.has(c.id)))!==JSON.stringify(before)||JSON.stringify(range.values)!==values||JSON.stringify(range.formulas)!==formulas)throw Error("Native comment or original cell mismatch.");
      return {host:"Excel",sheetName:sheet.name,address,commentId:added[0].id,commented:true,verification:{ok:true,status:"passed",previousCommentsPreserved:true,originalCellPreserved:true}};
    }catch(e){fail("Native comment outcome not verified; inspect before retry.",true);}
  });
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

async function excelPictureInventory(context,sheet){
  const shapes=sheet.shapes;if(!shapes||typeof shapes.load!=="function")throw Error("Native shape inventory unavailable.");
  shapes.load("items/name,items/type,items/left,items/top,items/width,items/height");await context.sync();
  if(!Array.isArray(shapes.items)||shapes.items.length>100)throw Error("Complete native shape inventory must contain <=100 shapes.");
  const entries=shapes.items.map(shape=>{const {name,type,left,top,width,height}=shape;
    if(typeof name!=="string"||!name||typeof type!=="string"||!type||![left,top,width,height].every(Number.isFinite))throw Error("Native shape identity or geometry unreadable.");return {name,type,left,top,width,height,shape};});
  if(new Set(entries.map(x=>x.name.toLowerCase())).size!==entries.length)throw Error("Native shape names are not unique.");
  return entries.sort((a,b)=>a.name.localeCompare(b.name));
}
async function excelPictureSheetContent(context,sheet){
  if(typeof sheet.getUsedRangeOrNullObject!=="function")throw Error("Native used-range snapshot unavailable.");
  const range=sheet.getUsedRangeOrNullObject();range.load("isNullObject");await context.sync();
  if(range.isNullObject===true)return "empty";
  range.load("address,rowCount,columnCount");await context.sync();const {address,rowCount:r,columnCount:c}=range;
  if(range.isNullObject!==false||typeof address!=="string"||![r,c].every(v=>Number.isInteger(v)&&v>=1)||r*c>10000)throw Error("Native used-range proof exceeds 10000 cells or is unreadable.");
  range.load("values,formulas");await context.sync();const valid=v=>v===null||typeof v==="string"||typeof v==="boolean"||Number.isFinite(v);
  if(![range.values,range.formulas].every(m=>Array.isArray(m)&&m.length===r&&m.every(row=>Array.isArray(row)&&row.length===c&&row.every(valid))))throw Error("Native values/formula matrix incomplete.");
  return JSON.stringify({address,values:range.values,formulas:range.formulas});
}
function excelRequirePictureApi(){if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.9"))throw wordBatchError("SHEET_IMAGE_UNAVAILABLE","ExcelApi1.9 native shapes required; no write.",{possiblyApplied:false});}
async function excelReadPicturesVerified(input={}){
  excelRequirePictureApi();if(typeof input.sheetName!=="string"||!input.sheetName.trim())throw wordBatchError("SHEET_IMAGE_ARGUMENT","Exact sheetName required.");
  return Excel.run(async context=>{const sheet=context.workbook.worksheets.getItem(input.sheetName);sheet.load("name");await context.sync();if(sheet.name!==input.sheetName)throw wordBatchError("SHEET_IMAGE_ARGUMENT","Exact worksheet identity required.");
    const images=(await excelPictureInventory(context,sheet)).filter(x=>x.type==="Image").map(({shape,...item})=>item);return {host:"Excel",sheetName:input.sheetName,images,coverage:"completeNativeImageShapes",verification:{ok:true,status:"passed"}};});
}
async function excelPictureVerified(input={},insert){
  excelRequirePictureApi();const core=globalThis.ConnectorIncremental,plan=core.verifiedSheetImagePlan(input,insert),close=core.sheetImageClose;
  const fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,name:plan.name,possiblyApplied,replay:false});};
  const plain=x=>x.map(({shape,...item})=>item),readLock=async(context,shape)=>{shape.load("lockAspectRatio");await context.sync();if(typeof shape.lockAspectRatio!=="boolean")throw Error("Native aspect lock unreadable.");return shape.lockAspectRatio;};
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName);sheet.load("name");await context.sync();if(input.operationScope?.mode==="selection"||sheet.name!==plan.sheetName)fail("SHEET_IMAGE_ARGUMENT","Exact worksheet identity required.");
    let before,content,existing,left,top,priorLock;
    try{before=await excelPictureInventory(context,sheet);content=await excelPictureSheetContent(context,sheet);existing=before.find(x=>x.name.toLowerCase()===plan.name.toLowerCase());
      if(insert){if(existing)throw Error("Shape name already exists.");const anchor=sheet.getRange(plan.address);anchor.load("left,top,rowCount,columnCount");await context.sync();left=anchor.left;top=anchor.top;
        if(!Number.isFinite(left)||!Number.isFinite(top)||anchor.rowCount!==1||anchor.columnCount!==1||typeof sheet.shapes.addImage!=="function"||typeof input.imageBase64!=="string"||!input.imageBase64||!input.materialMeta||!/^([0-9a-f]{64})$/.test(input.materialMeta.sha256))throw Error("Native insertion, validated image bytes or exact anchor unavailable.");
      }else{if(!existing||existing.name!==plan.name||existing.type!=="Image"||!close(existing.width,plan.expectedWidth)||!close(existing.height,plan.expectedHeight))throw Error("Exact native image or expected dimensions differ.");left=existing.left;top=existing.top;priorLock=await readLock(context,existing.shape);}
    }catch(e){fail("SHEET_IMAGE_PREFLIGHT_REFUSED",e.message+" Nothing written.");}
    try{
      let shape;
      if(insert){shape=sheet.shapes.addImage(input.imageBase64);if(!shape)throw Error("No native shape returned.");shape.name=plan.name;await context.sync();priorLock=await readLock(context,shape);shape.left=left;shape.top=top;}
      else shape=existing.shape;
      shape.lockAspectRatio=false;shape.width=plan.width;shape.height=plan.height;shape.lockAspectRatio=priorLock;await context.sync();
      const after=await excelPictureInventory(context,sheet),item=after.find(x=>x.name===plan.name),others=before.filter(x=>x.name!==plan.name);
      if(after.length!==before.length+(insert?1:0)||!item||item.type!=="Image"||!close(item.left,left)||!close(item.top,top)||!close(item.width,plan.width)||!close(item.height,plan.height)||await readLock(context,item.shape)!==priorLock||JSON.stringify(plain(after.filter(x=>x.name!==plan.name)))!==JSON.stringify(plain(others))||await excelPictureSheetContent(context,sheet)!==content)throw Error("Picture geometry/type, unrelated shapes or worksheet data differ.");
      return {host:"Excel",sheetName:plan.sheetName,image:plain([item])[0],inserted:insert,formatted:!insert,...(insert?{materialDigest:input.materialMeta.sha256}:{}),verification:{ok:true,status:"passed",nativeImageTypeVerified:true,geometryVerified:true,otherShapesPreserved:true,targetSheetValuesAndFormulasPreserved:true,sourceBytesReRead:false}};
    }catch(e){fail("SHEET_IMAGE_WRITE_UNVERIFIED","Native picture may have changed: "+e.message+" Inspect before retry; no replay.",true);}
  });
}
// ExcelApi1.9 ShapeCollection.addGeometricShape / ShapeFill / ShapeLineFormat.
async function excelInsertShapeVerified(input={}){
  excelRequirePictureApi();const core=globalThis.ConnectorIncremental,plan=core.verifiedSheetImagePlan(input,true),close=core.sheetImageClose;
  const fail=(code,message,possiblyApplied=false)=>{throw wordBatchError(code,message,{sheetName:plan.sheetName,name:plan.name,possiblyApplied,replay:false});};
  const geometry=input.shapeType==="rectangle"?"Rectangle":input.shapeType==="oval"?"Ellipse":null,colors={};
  if(!geometry||input.operationScope?.mode==="selection")fail("SHEET_SHAPE_ARGUMENT","Explicit rectangle or oval, exact worksheet only.");
  for(const k of ["fillColor","lineColor"])if(input[k]!==undefined){if(typeof input[k]!=="string"||!/^#[0-9a-f]{6}$/i.test(input[k]))fail("SHEET_SHAPE_ARGUMENT","Explicit #RRGGBB colors only.");colors[k]=input[k].toUpperCase();}
  const plain=x=>x.map(({shape,...item})=>item),color=v=>typeof v==="string"&&/^#?[0-9a-f]{6}$/i.test(v)?("#"+v.replace(/^#/,"")).toUpperCase():null;
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(plan.sheetName);sheet.load("name");await context.sync();if(sheet.name!==plan.sheetName)fail("SHEET_SHAPE_ARGUMENT","Exact worksheet identity required.");
    let before,content,left,top;
    try{before=await excelPictureInventory(context,sheet);content=await excelPictureSheetContent(context,sheet);if(before.some(x=>x.name.toLowerCase()===plan.name.toLowerCase()))throw Error("Shape name already exists.");const anchor=sheet.getRange(plan.address);anchor.load("left,top,rowCount,columnCount");await context.sync();left=anchor.left;top=anchor.top;if(!Number.isFinite(left)||!Number.isFinite(top)||anchor.rowCount!==1||anchor.columnCount!==1||typeof sheet.shapes.addGeometricShape!=="function")throw Error("Exact native geometric shape insertion or anchor unavailable.");}catch(e){fail("SHEET_SHAPE_PREFLIGHT_REFUSED",e.message+" Nothing written.");}
    try{
      const shape=sheet.shapes.addGeometricShape(geometry);if(!shape)throw Error("Native shape not returned.");shape.name=plan.name;shape.left=left;shape.top=top;shape.width=plan.width;shape.height=plan.height;
      if(colors.fillColor){if(typeof shape.fill?.setSolidColor!=="function")throw Error("Native solid fill unavailable.");shape.fill.setSolidColor(colors.fillColor);}
      if(colors.lineColor){if(!shape.lineFormat)throw Error("Native line format unavailable.");shape.lineFormat.visible=true;shape.lineFormat.color=colors.lineColor;}
      await context.sync();const after=await excelPictureInventory(context,sheet),item=after.find(x=>x.name===plan.name);
      if(after.length!==before.length+1||!item||item.type!=="GeometricShape"||!close(item.left,left)||!close(item.top,top)||!close(item.width,plan.width)||!close(item.height,plan.height)||JSON.stringify(plain(after.filter(x=>x.name!==plan.name)))!==JSON.stringify(plain(before))||await excelPictureSheetContent(context,sheet)!==content)throw Error("Native shape geometry/type, unrelated shapes or worksheet data differ.");
      item.shape.load("geometricShapeType");if(colors.fillColor)item.shape.fill.load("type,foregroundColor");if(colors.lineColor)item.shape.lineFormat.load("visible,color");await context.sync();
      if(item.shape.geometricShapeType!==geometry||colors.fillColor&&(item.shape.fill.type!=="Solid"||color(item.shape.fill.foregroundColor)!==colors.fillColor)||colors.lineColor&&(item.shape.lineFormat.visible!==true||color(item.shape.lineFormat.color)!==colors.lineColor))throw Error("Native geometric subtype or requested RGB/visibility differs.");
      return {host:"Excel",sheetName:plan.sheetName,shape:{...plain([item])[0],shapeType:input.shapeType,...colors},inserted:true,verification:{ok:true,status:"passed",nativeAutoShapeTypeVerified:true,geometryVerified:true,otherShapesPreserved:true,targetSheetValuesAndFormulasPreserved:true,verifiedColors:colors}};
    }catch(e){fail("SHEET_SHAPE_WRITE_UNVERIFIED","Native geometric shape may have been inserted: "+e.message+" Inspect before retry; no replay.",true);}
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

async function excelInsertColumnsVerified(input={}){return excelVerifiedStructural(input,false);}
async function excelRenameWorksheetVerified(input={}){return excelVerifiedStructural(input,true);}
async function excelVerifiedStructural(input,rename){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=rename?core.verifiedRenameWorksheetPlan(input):core.verifiedInsertColumnPlan(input);
  const fail=(reason,details={})=>{throw wordBatchError("STRUCTURE_PREFLIGHT_REFUSED","Cannot prove bounded native whole-workbook structural operation safety; nothing written.",{reason,possiblyApplied:false,...details});};
  if(typeof Office!=="undefined"&&Office.context?.requirements?.isSetSupported&&!Office.context.requirements.isSetSupported("ExcelApi","1.14"))fail("native_requirement_set_unavailable");
  return Excel.run(async context=>{
    const book=context.workbook;
    const snapshot=async preflight=>{
      const sheets=book.worksheets;sheets.load("items/name");const collections=[];
      const checkCollection=(owner,property)=>{const c=owner[property];if(!c||typeof c.load!=="function")fail("native_complex_collection_unavailable",{property});c.load("items");collections.push({c,property});};
      if(preflight)for(const property of ["names","comments","notes","queries"])checkCollection(book,property);
      await context.sync();
      if(!Array.isArray(sheets.items)||!sheets.items.length||sheets.items.length>12||sheets.items.some(s=>/^__(WPS|DSH)_.*__$/i.test(s.name))||new Set(sheets.items.map(s=>s.name)).size!==sheets.items.length)fail("worksheet_inventory_unavailable");
      const entries=[];
      for(const sheet of sheets.items){
        const used=sheet.getUsedRange();used.load("rowIndex,columnIndex,rowCount,columnCount");
        if(preflight)for(const property of ["names","tables","charts","shapes","pivotTables"])checkCollection(sheet,property);
        entries.push({sheet,used});
      }
      await context.sync();
      if(preflight&&collections.some(({c})=>!Array.isArray(c.items)||c.items.length!==0))fail("complex_workbook_objects_present_or_unreadable");
      let total=0;
      for(const {sheet,used} of entries){const r=used.rowCount,c=used.columnCount;
        if(![used.rowIndex,used.columnIndex,r,c].every(Number.isInteger)||r<1||c<1||total+r*c>10000)fail("native_used_range_budget_or_shape",{sheetName:sheet.name});
        total+=r*c;if(preflight&&!rename&&sheet.name===plan.sheetName&&used.columnIndex+c+plan.count>16384)fail("used_range_right_edge_overflow");
        used.load("values,formulas");
      }
      const guards=[];
      if(preflight)for(const {sheet,used} of entries){
        if(typeof used.getMergedAreasOrNullObject!=="function"||typeof used.getCellProperties!=="function")fail("native_merge_or_hyperlink_proof_unavailable");
        const merged=used.getMergedAreasOrNullObject();merged.load("isNullObject");
        const all=sheet.getRange();
        if(typeof all.getSpecialCellsOrNullObject!=="function")fail("native_validation_proof_unavailable");
        const validation=all.getSpecialCellsOrNullObject("DataValidations"),cf=all.getSpecialCellsOrNullObject("ConditionalFormats");validation.load("isNullObject");cf.load("isNullObject");
        const hyperlinks=used.getCellProperties({hyperlink:true});guards.push({sheet,used,merged,validation,cf,hyperlinks});
      }
      await context.sync();
      for(const g of guards){
        if(g.merged.isNullObject!==true||g.validation.isNullObject!==true||g.cf.isNullObject!==true)fail("merge_validation_conditional_format_present_or_unreadable",{sheetName:g.sheet.name});
        const v=g.hyperlinks.value;if(!Array.isArray(v)||v.length!==g.used.rowCount||v.some(row=>!Array.isArray(row)||row.length!==g.used.columnCount||row.some(cell=>!cell||!Object.hasOwn(cell,"hyperlink")||cell.hyperlink&&(cell.hyperlink.address||cell.hyperlink.documentReference))))fail("hyperlink_present_or_unreadable",{sheetName:g.sheet.name});
      }
      return entries.map(({sheet,used})=>({name:sheet.name,row:used.rowIndex+1,column:used.columnIndex+1,values:used.values,formulas:used.formulas}));
    };
    const before=await snapshot(true),expected=core.verifiedStructuralContent(before,plan);
    if(Date.now()-began>20000)fail("native_preflight_budget_reached");
    const target=book.worksheets.getItem(plan.sheetName);target.load("name");let range=null;if(!rename){range=target.getRange(plan.range);range.load("rowCount,columnCount");}await context.sync();
    if(target.name!==plan.sheetName||!rename&&(range.rowCount!==1048576||range.columnCount!==plan.count||typeof range.insert!=="function"))fail("native_full_column_bounds_unproven");
    if(Date.now()-began>20000)fail("native_preflight_budget_reached");
    try{
      if(rename)target.name=plan.renameTo;else range.insert("Right");await context.sync();
      const after=core.verifiedStructuralContent(await snapshot(false)),verification=core.verifiedStructuralCompare(expected,after);
      return {host:"Excel",sheetName:plan.sheetName,...(rename?{oldName:plan.sheetName,newName:plan.renameTo}:{column:plan.column,count:plan.count}),status:verification.ok?"completed":"stopped",blocksOk:verification.ok,verification:{...verification,contentsAndCrossSheetFormulaReferences:verification.ok,fullStyleAndExternalDependencyCoverage:false,scope:"boundedSimpleWorkbook"},timings:{totalMs:Date.now()-began},...(!verification.ok?{failure:{code:"STRUCTURE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Excel",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"STRUCTURE_INSERT_UNVERIFIED",message:error.message,possiblyApplied:true,replay:false},timings:{totalMs:Date.now()-began}};}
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

// Literal dropdown rules only. Per-cell native rule confirmation; no cached/input-derived proof.
async function excelListValidationVerified(input={}) {
  const {sheetName,address,action,options}=input;
  const refuse=m=>{throw wordBatchError("VALIDATION_PREFLIGHT_REFUSED",m,{possiblyApplied:false});};
  const optsValid=Array.isArray(options)&&options.length>=1&&options.length<=30&&options.every(x=>typeof x==="string"&&x.length>0&&x===x.trim()&&!/[=,;\r\n\t\x00-\x1f]/.test(x)&&!/^[-+@]/.test(x))&&new Set(options).size===options.length&&options.join(",").length<=255;
  const rect=typeof address==="string"&&/^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?$/i.test(address)?parseExcelA1RangeRect(address):null;
  if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!rect||rect.endRow>1048576||rect.endColumn>16384||rect.rowSpan*rect.columnSpan>100||!optsValid||!["set","clear"].includes(action))refuse("Exact sheet and local range <=100 cells, literal unique options <=255 characters and set/clear required.");
  const source=options.join(","),match=(type,rule)=>type==="List"&&rule?.list?.source===source&&rule.list.inCellDropDown===true;
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(sheetName);sheet.load("name");const target=sheet.getRange(address);target.load("address,rowCount,columnCount,values,formulas");
    if(!target.dataValidation||typeof target.getCell!=="function")refuse("Native validation API unavailable.");
    const entries=[];for(let r=0;r<rect.rowSpan;r++)for(let c=0;c<rect.columnSpan;c++){const cell=target.getCell(r,c),v=cell.dataValidation;if(!v||typeof v.load!=="function")refuse("Native per-cell rule unreadable.");v.load("type,rule,prompt,errorAlert");entries.push(v);}
    await context.sync();
    if(sheet.name!==sheetName||target.rowCount!==rect.rowSpan||target.columnCount!==rect.columnSpan||!Array.isArray(target.values)||!Array.isArray(target.formulas))refuse("Native range or sheet proof unavailable.");
    const nativeAddress=String(target.address||""),actual=parseExcelA1RangeRect(nativeAddress);if(!actual||sheetNameFromRangeAddress(nativeAddress)!==sheetName||["startRow","endRow","startColumn","endColumn"].some(k=>actual[k]!==rect[k]))refuse("Native address differs.");
    if(entries.some(v=>!v.prompt||!v.errorAlert||[v.prompt,v.errorAlert].some(x=>!x||typeof x!=="object"||[x.title,x.message].some(t=>typeof t!=="string"||t!==""))||(action==="set"?v.type!=="None":!match(v.type,v.rule))))refuse(action==="set"?"Existing/mixed validation cannot be overwritten.":"Clear requires exact matching literal dropdown in every cell.");
    const baseline=JSON.stringify({values:target.values,formulas:target.formulas});
    if(action==="clear"&&typeof target.dataValidation.clear!=="function")refuse("Native clear unavailable.");
    let attempted=false;
    try{attempted=true;if(action==="set")target.dataValidation.rule={list:{source,inCellDropDown:true}};else target.dataValidation.clear();await context.sync();target.load("values,formulas");for(const v of entries)v.load("type,rule");await context.sync();
      const contentUnchanged=baseline===JSON.stringify({values:target.values,formulas:target.formulas}),verifiedCells=entries.filter(v=>action==="set"?match(v.type,v.rule):v.type==="None").length,ok=contentUnchanged&&verifiedCells===entries.length;
      return {host:"Excel",sheetName,address:nativeAddress,action,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",contentUnchanged,verifiedCells,expectedCells:entries.length,source:"native per-cell DataValidation.type and rule",coverage:"target values/formulas and every target validation"},...(!ok?{failure:{code:"VALIDATION_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Excel",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"VALIDATION_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false}};}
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
    if(input.__externalBoundedRead&&items.length>200)throw wordBatchError("READ_BUDGET_EXCEEDED","Workbook comment inventory exceeds 200.");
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
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const nullable = typeof sheet.getUsedRangeOrNullObject === "function";
    const range = nullable ? sheet.getUsedRangeOrNullObject() : sheet.getUsedRange();
    const fields = ["values", "text", ...(input.includeFormulas ? ["formulas"] : [])];
    return excelLoadReadRange(context, sheet, range, input, fields, { preflight: true, emptyAllowed: nullable });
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
    const nullable = !input.address && typeof sheet.getUsedRangeOrNullObject === "function";
    const range = input.address ? sheet.getRange(input.address) : nullable ? sheet.getUsedRangeOrNullObject() : sheet.getUsedRange();
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    if (nullable) range.load("isNullObject");
    await context.sync();
    if (range.isNullObject) {
      return { host: "Excel", sheetName: sheet.name, query, matchedCount: 0, matches: [], warnings: ["Worksheet used range is empty."] };
    }
    excelReadLimit(input, Number(range.rowCount), Number(range.columnCount), range.address);
    const searchIn = input.searchIn || "values";
    if (!["values", "formulas", "text"].includes(searchIn)) throw wordBatchError("INVALID_ARGUMENT", "Invalid searchIn");
    const origin = parseWorksheetAddress(range.address);
    const maxResults = Math.max(1, Math.floor(input.maxResults || 100));
    const projected = range.rowCount * range.columnCount >= 10000 && maxResults <= 1000 && typeof range.getCell === "function";
    range.load(projected ? [searchIn] : ["values", "formulas", "text"]);
    await context.sync();
    const scan = () => {
      const sourceMatrix = range[searchIn];
      const matches = [];
      let matchedCount = 0;
      for (let rowIndex = 0; rowIndex < range.rowCount; rowIndex += 1) {
        for (let columnIndex = 0; columnIndex < range.columnCount; columnIndex += 1) {
          const candidate = sourceMatrix?.[rowIndex]?.[columnIndex];
          if (!matchCellText(candidate, query, input)) continue;
          matchedCount += 1;
          if (matches.length >= maxResults) continue;
          const absoluteRow = origin.startRowIndex + rowIndex;
          const absoluteColumn = origin.startColumnIndex + columnIndex;
          const localAddress = cellAddressFromIndexes(absoluteRow, absoluteColumn);
          matches.push({ row: rowIndex, column: columnIndex, candidate, address: `${sheet.name}!${localAddress}`, rowIndex: absoluteRow, columnIndex: absoluteColumn });
        }
      }
      return { matches, matchedCount };
    };
    let { matches, matchedCount } = scan();
    let samples = null;
    if (projected && matches.length) {
      try {
        samples = matches.map(match => {
          const cell = range.getCell(match.row, match.column);
          cell.load(["values", "formulas", "text"]);
          return cell;
        });
        await context.sync();
        if (samples.some((cell, index) => !Object.is(cell[searchIn]?.[0]?.[0], matches[index].candidate))) {
          // The document changed between scans, so perform a fresh coherent
          // full read instead of returning a sample with inconsistent metadata.
          throw new Error("search sample changed");
        }
        if (samples.some(cell => !Array.isArray(cell.values) || !Array.isArray(cell.formulas) || !Array.isArray(cell.text))) throw new Error("sample metadata unavailable");
      } catch {
        samples = null;
        range.load(["values", "formulas", "text"]);
        await context.sync();
        ({ matches, matchedCount } = scan());
      }
    }
    matches = matches.map((match, i) => {
      const cell = samples?.[i];
      const field = key => cell ? cell[key]?.[0]?.[0] : range[key]?.[match.row]?.[match.column];
      return { address: match.address, value: field("values"), formula: field("formulas"), text: field("text"), rowIndex: match.rowIndex, columnIndex: match.columnIndex };
    });
    return {
      host: "Excel",
      sheetName: sheet.name,
      query,
      searchIn,
      matchedCount,
      matches,
      truncated: matchedCount > matches.length,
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
  if (input.numberFormat) {
    if(typeof input.numberFormat==="string") {
      if(!Number.isInteger(range.rowCount)||!Number.isInteger(range.columnCount)||range.rowCount*range.columnCount>100000)throw excelBatchError("RANGE_SIZE_MISMATCH","Scalar numberFormat requires a verified range of at most 100000 cells; split the range.");
      range.numberFormat=Array.from({length:range.rowCount},()=>Array(range.columnCount).fill(input.numberFormat));
    } else range.numberFormat=input.numberFormat;
  }
  if (input.merge === true) range.merge(false);
  if (input.merge === false || input.unmerge === true) range.unmerge();
  if (input.borderStyle || input.borderColor) {
    // Office JS 把"粗细"和"线型"分成两个属性：Thin/Medium/Thick/Hairline 是 weight，
    // Continuous/DashDot/... 才是 style。历史上把 "Thin" 写进 style 会得到宿主
    // InvalidArgument（"参数无效或缺少，或格式不正确"），这里按取值自动分流。
    const BORDER_WEIGHTS = new Set(["thin", "medium", "thick", "hairline"]);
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
      if (input.borderStyle) {
        const requested = String(input.borderStyle);
        if (BORDER_WEIGHTS.has(requested.toLowerCase())) border.weight = requested;
        else border.style = requested;
      }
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

// Deterministic report width recommendation, with exact column scoping and native readback.
async function excelAutofitColumnsVerified(input={}) {
  const {sheetName,sampleAddress,columns,mode="report"}=input;
  const refuse=m=>{throw wordBatchError("AUTOFIT_PREFLIGHT_REFUSED",m,{possiblyApplied:false});};
  const box=typeof sampleAddress==="string"&&/^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?$/.test(sampleAddress)?parseExcelA1RangeRect(sampleAddress):null;
  if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!box||box.endRow>1048576||box.endColumn>16384||box.rowSpan>200||box.columnSpan>30||box.rowSpan*box.columnSpan>2000||!Array.isArray(columns)||columns.length<1||columns.length>30||new Set(columns).size!==columns.length||columns.some(c=>typeof c!=="string"||!/^[A-Z]{1,3}$/.test(c)||!Array.from({length:box.columnSpan},(_,i)=>columnNameFromIndex(box.startColumn-1+i)).includes(c))||!['report','compact','content'].includes(mode))refuse("Explicit sheet, local sample <=2,000 cells/200 rows/30 columns and unique columns contained in sample required.");
  const roles=input.roles??{};if(!roles||typeof roles!=="object"||Array.isArray(roles)||Object.entries(roles).some(([c,r])=>!columns.includes(c)||!['amount','percent','remark','project','text'].includes(r)))refuse("Roles must map specified columns to known role strings.");
  return Excel.run(async context=>{
    const sheet=context.workbook.worksheets.getItem(sheetName);sheet.load("name");if(typeof sheet.getUsedRangeOrNullObject!=="function")refuse("Native used-content range unavailable.");
    const sample=sheet.getRange(sampleAddress);sample.load("address,rowCount,columnCount,text");sample.format.load("wrapText");
    const used=sheet.getUsedRangeOrNullObject(true);used.load("isNullObject,address,rowCount,columnCount,rowIndex,columnIndex");await context.sync();
    if(sheet.name!==sheetName||sheetNameFromRangeAddress(sample.address)!==sheetName||sample.rowCount!==box.rowSpan||sample.columnCount!==box.columnSpan||!Array.isArray(sample.text)||sample.text.length!==box.rowSpan||sample.text.some(r=>!Array.isArray(r)||r.length!==box.columnSpan||r.some(t=>typeof t!=="string"))||textMatrixHasHashes(sample.text))refuse("Native sample address/display text unavailable or contains ####; supply readable sample.");
    const actualBox=parseExcelA1RangeRect(sample.address);if(!actualBox||['startRow','endRow','startColumn','endColumn'].some(k=>actualBox[k]!==box[k]))refuse("Native sample coordinates differ.");
    if(!used.isNullObject&&(![used.rowCount,used.columnCount].every(n=>Number.isInteger(n)&&n>0)||!Number.isInteger(used.columnIndex)||used.columnIndex<0||used.rowCount*used.columnCount>10000||used.columnCount>96))refuse("Whole native used content proof bounded to 10,000 cells/96 columns.");
    if(!used.isNullObject)used.load("values,formulas");
    const controlled=new Set();if(!used.isNullObject)for(let i=used.columnIndex;i<used.columnIndex+used.columnCount;i++)controlled.add(i);
    for(const col of columns){const n=parseExcelA1RangeRect(col+"1").startColumn-1;for(let i=Math.max(0,n-1);i<=Math.min(16383,n+1);i++)controlled.add(i);}
    if(controlled.size>128)refuse("Native width proof exceeds 128 columns.");
    const entries=[...controlled].sort((a,b)=>a-b).map(i=>{const col=columnNameFromIndex(i),r=sheet.getRange(`${col}:${col}`);r.load("rowIndex,columnIndex,rowCount,columnCount,columnHidden");r.format.load("columnWidth");return {i,col,r};});await context.sync();
    const valid=e=>e.r.columnIndex===e.i&&e.r.rowIndex===0&&e.r.columnCount===1&&e.r.rowCount===1048576&&typeof e.r.columnHidden==="boolean"&&typeof e.r.format.columnWidth==="number"&&Number.isFinite(e.r.format.columnWidth)&&e.r.format.columnWidth>=0;
    if(entries.some(e=>!valid(e)||columns.includes(e.col)&&e.r.columnHidden))refuse("Exact full column width/visibility unavailable or selected column is hidden.");
    const baseline=()=>used.isNullObject?"empty":JSON.stringify({address:used.address,values:used.values,formulas:used.formulas});
    if(!used.isNullObject&&(!Array.isArray(used.values)||!Array.isArray(used.formulas)||[used.values,used.formulas].some(m=>m.length!==used.rowCount||m.some(r=>!Array.isArray(r)||r.length!==used.columnCount))))refuse("Native content matrices unavailable.");
    const contentBefore=baseline(),wrapBefore=sample.format.wrapText;if(typeof used.isNullObject!=="boolean"||wrapBefore!==null&&typeof wrapBefore!=="boolean")refuse("Native sample wrap or used-content state unavailable.");const states=entries.map(e=>({col:e.col,width:e.r.format.columnWidth,hidden:e.r.columnHidden}));
    const decisions=columns.map(col=>{const i=parseExcelA1RangeRect(col+"1").startColumn-box.startColumn,values=columnValues(sample.text,i,box.rowSpan),role=detectColumnRole(col,values,roles[col]||(col===columnNameFromIndex(box.startColumn-1)?"project":"")),maxLength=values.reduce((max,v)=>Math.max(max,textVisualLength(v)),0),recommendedWidth=recommendedWidthForColumn(role,maxLength,mode),officeJsWidth=excelUiColumnWidthToOfficeJs(recommendedWidth);return {column:col,role,sampledMaxTextLength:maxLength,recommendedWidth,officeJsWidth};});
    const targets=new Map(decisions.map(d=>[d.column,d.officeJsWidth]));let attempted=false;
    try{for(const e of entries)if(targets.has(e.col)){attempted=true;e.r.format.columnWidth=targets.get(e.col);}await context.sync();
      const afterUsed=sheet.getUsedRangeOrNullObject(true);afterUsed.load("isNullObject,address,rowCount,columnCount");sample.format.load("wrapText");for(const e of entries){e.r.load("columnHidden");e.r.format.load("columnWidth");}await context.sync();
      let contentAfter="empty";if(!afterUsed.isNullObject){if(afterUsed.rowCount*afterUsed.columnCount>10000)throw Error("After-used-range exceeds budget.");afterUsed.load("values,formulas");await context.sync();contentAfter=JSON.stringify({address:afterUsed.address,values:afterUsed.values,formulas:afterUsed.formulas});}
      const checks=entries.map((e,i)=>({column:e.col,requested:targets.get(e.col)??null,actual:e.r.format.columnWidth,ok:valid(e)&&e.r.columnHidden===states[i].hidden&&Math.abs(e.r.format.columnWidth-(targets.get(e.col)??states[i].width))<=(targets.has(e.col)?1:0.01)}));
      const contentUnchanged=contentBefore===contentAfter,wrapUnchanged=wrapBefore===sample.format.wrapText,ok=contentUnchanged&&wrapUnchanged&&checks.every(c=>c.ok);return {host:"Excel",sheetName,sampleAddress,status:ok?"completed":"stopped",blocksOk:ok,decisions,verification:{ok,status:ok?"passed":"mismatch",contentUnchanged,wrapUnchanged,checks,coverage:"whole used-content values/formulas, used/target-adjacent column widths and visibility, sample wrapText"},...(!ok?{failure:{code:"AUTOFIT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};}
    catch(error){return {host:"Excel",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"AUTOFIT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false}};}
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

function scheduleExcelVerifyRanges(context, verifyRanges = []) {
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
  return entries;
}

function collectExcelVerifyRanges(entries) {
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

async function verifyExcelWriteRanges(context, verifyRanges = []) {
  const entries = scheduleExcelVerifyRanges(context, verifyRanges);
  await context.sync();
  return collectExcelVerifyRanges(entries);
}

// ---------------------------------------------------------------------------
// Excel 严格批量写入（verifyAfterBatch=true）
// 顺序：本地参数校验 → 一次性只读预检 → 冻结计划 → 一次性排队写入 → 断言级回读验证
// 铁律：预检失败零写入；验证必须由计划生成必验集；无法验证的字段标 unsupported，不得冒充 passed。
// ---------------------------------------------------------------------------

const EXCEL_BATCH_DIFF_LIMIT = 20;
const EXCEL_BATCH_BORDER_EDGES = [
  ["edgeTop", "top"],
  ["edgeBottom", "bottom"],
  ["edgeLeft", "left"],
  ["edgeRight", "right"],
  ["insideHorizontal", "insideHorizontal"],
  ["insideVertical", "insideVertical"],
];
const EXCEL_BATCH_VERIFIABLE_FORMAT_FIELDS = [
  ["fillColor", "format.fillColor"],
  ["fontColor", "format.fontColor"],
  ["fontName", "format.fontName"],
  ["fontSize", "format.fontSize"],
  ["bold", "format.bold"],
  ["horizontalAlignment", "format.horizontalAlignment"],
  ["verticalAlignment", "format.verticalAlignment"],
  ["wrapText", "format.wrapText"],
  ["rowHeight", "format.rowHeight"],
];

function excelBatchError(code, message, details = null) {
  const error = new Error(message);
  error.code = code;
  if (details) error.details = details;
  return error;
}

function isExcelSheetNotFoundError(error) {
  const code = String(error?.code || "");
  const message = String(error?.message || "");
  return code === "ItemNotFound" || /ItemNotFound/i.test(message);
}

function isBlankExcelCellValue(value) {
  return value === null || value === undefined || value === "";
}

function excelNumbersEqual(expected, actual) {
  if (!Number.isFinite(expected) || !Number.isFinite(actual)) return Object.is(expected, actual);
  const scale = Math.max(Math.abs(expected), Math.abs(actual), 1);
  return Math.abs(expected - actual) <= scale * 1e-12;
}

function excelCellValuesEqual(expected, actual) {
  if (isBlankExcelCellValue(expected) && isBlankExcelCellValue(actual)) return true;
  if (typeof expected === "number" && typeof actual === "number") return excelNumbersEqual(expected, actual);
  if (typeof expected === "boolean" || typeof actual === "boolean") return expected === actual;
  if (typeof expected === "number" || typeof actual === "number") return false;
  if (expected instanceof Date || actual instanceof Date) {
    const left = expected instanceof Date ? expected.getTime() : Date.parse(String(expected));
    const right = actual instanceof Date ? actual.getTime() : Date.parse(String(actual));
    return Number.isFinite(left) && Number.isFinite(right) ? left === right : false;
  }
  return String(expected) === String(actual);
}

// 只在双引号字符串字面量之外去空白并小写，字面量内容保持原样。
function normalizeExcelFormulaForCompare(value) {
  const text = String(value ?? "");
  let out = "";
  let inString = false;
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (inString) {
      out += char;
      if (char === '"') {
        if (text[index + 1] === '"') {
          out += '"';
          index += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (char === '"') {
      inString = true;
      out += char;
      continue;
    }
    if (/\s/.test(char)) continue;
    out += char.toLowerCase();
  }
  return out;
}

function excelFormulaStringsEqual(expected, actual) {
  return normalizeExcelFormulaForCompare(expected) === normalizeExcelFormulaForCompare(actual);
}

function normalizeExcelColorForCompare(value) {
  const text = String(value ?? "").trim().toUpperCase();
  if (!text) return "";
  const hex = text.startsWith("#") ? text.slice(1) : text;
  if (/^[0-9A-F]{8}$/.test(hex)) return `#${hex.slice(2)}`;
  if (/^[0-9A-F]{6}$/.test(hex)) return `#${hex}`;
  return text;
}

function excelFormatValuesEqual(field, expected, actual) {
  if (actual === undefined || actual === null) return false;
  switch (field) {
    case "fillColor":
    case "fontColor":
    case "borderColor":
      return normalizeExcelColorForCompare(expected) === normalizeExcelColorForCompare(actual);
    case "fontSize":
    case "rowHeight":
    case "columnWidth":
      return typeof actual === "number" ? Math.abs(actual - Number(expected)) <= 0.01 : String(expected) === String(actual);
    case "bold":
    case "wrapText":
      return expected === actual;
    case "fontName":
    case "horizontalAlignment":
    case "verticalAlignment":
    case "borderStyle":
      return String(expected).trim().toLowerCase() === String(actual).trim().toLowerCase();
    default:
      return String(expected) === String(actual);
  }
}

function excelBoundsFromRange(range) {
  const parsed = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
  return {
    startRowIndex: parsed.startRowIndex,
    startColumnIndex: parsed.startColumnIndex,
    rowCount: parsed.endRowIndex - parsed.startRowIndex + 1,
    columnCount: parsed.endColumnIndex - parsed.startColumnIndex + 1,
  };
}

function excelBoundsLocalAddress(bounds) {
  const start = cellAddressFromIndexes(bounds.startRowIndex, bounds.startColumnIndex);
  if (bounds.rowCount === 1 && bounds.columnCount === 1) return start;
  const end = cellAddressFromIndexes(bounds.startRowIndex + bounds.rowCount - 1, bounds.startColumnIndex + bounds.columnCount - 1);
  return `${start}:${end}`;
}

function excelBoundsIntersect(left, right) {
  return !(left.startRowIndex + left.rowCount - 1 < right.startRowIndex
    || right.startRowIndex + right.rowCount - 1 < left.startRowIndex
    || left.startColumnIndex + left.columnCount - 1 < right.startColumnIndex
    || right.startColumnIndex + right.columnCount - 1 < left.startColumnIndex);
}

function assertExcelMatrixShape(label, matrix) {
  if (matrix === undefined || matrix === null) return;
  if (!Array.isArray(matrix)) throw excelBatchError("INVALID_ARGUMENT", `${label} 必须是二维数组。`);
  const width = Array.isArray(matrix[0]) ? matrix[0].length : -1;
  matrix.forEach((row, rowIndex) => {
    if (!Array.isArray(row)) throw excelBatchError("INVALID_ARGUMENT", `${label} 第 ${rowIndex + 1} 行不是数组。`);
    if (row.length !== width) throw excelBatchError("INVALID_ARGUMENT", `${label} 每行列数必须一致（第 ${rowIndex + 1} 行为 ${row.length}，期望 ${width}）。`);
  });
}

function assertExcelFormulaMatrix(label, matrix) {
  assertExcelMatrixShape(label, matrix);
  if (!Array.isArray(matrix)) return;
  matrix.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell === null || cell === undefined || cell === "") return;
      if (typeof cell !== "string") {
        throw excelBatchError("INVALID_ARGUMENT", `${label} 第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列必须是字符串公式或空值（实际 ${typeof cell}）。`);
      }
    });
  });
}

function excelBlockWriteKinds(block = {}) {
  const kinds = [];
  if (block.values !== undefined) kinds.push("values");
  if (block.numberFormats !== undefined) kinds.push("numberFormats");
  if (collectFormulaCells(block.formulas).length) kinds.push("formulas");
  if (Array.isArray(block.formulaRanges) && block.formulaRanges.some((item) => collectFormulaCells(item?.formulas).length)) kinds.push("formulaRanges");
  const format = block.format && typeof block.format === "object" ? block.format : null;
  if (format && (format.fillColor || format.fontColor || format.fontName || typeof format.fontSize === "number"
    || typeof format.bold === "boolean" || format.horizontalAlignment || format.verticalAlignment
    || typeof format.wrapText === "boolean" || typeof format.rowHeight === "number"
    || typeof format.columnWidth === "number" || format.numberFormat || format.borderStyle || format.borderColor)) {
    kinds.push("format");
  }
  if (block.autofitColumns === true) kinds.push("autofitColumns");
  if (block.autofitRows === true) kinds.push("autofitRows");
  if (block.dataValidation) kinds.push("dataValidation");
  if (block.comment) kinds.push("comment");
  return kinds;
}

function excelBlockUnverifiedFields(block = {}) {
  const fields = [];
  if (block.comment) fields.push("comment");
  if (block.dataValidation) fields.push("dataValidation");
  if (block.autofitColumns === true) fields.push("autofitColumns");
  if (block.autofitRows === true) fields.push("autofitRows");
  const format = block.format && typeof block.format === "object" ? block.format : null;
  if (format) {
    if (format.merge !== undefined || format.unmerge !== undefined) fields.push("format.merge");
    if (format.autoFilter) fields.push("format.autoFilter");
    if (Object.prototype.hasOwnProperty.call(format, "freezePanes")) fields.push("format.freezePanes");
    if (format.autofitColumns) fields.push("format.autofitColumns");
    if (format.autofitRows) fields.push("format.autofitRows");
  }
  return fields;
}

// 稀疏公式矩阵：按行取最大连续段，整段一次写入；空洞绝不写入（避免清空既有内容）。
function writeExcelFormulaMatrix(range, formulas) {
  const cells = collectFormulaCells(formulas);
  if (!cells.length) return 0;
  const size = matrixSize(formulas);
  const total = size ? size.rows * size.columns : 0;
  if (size && cells.length === total) {
    range.formulas = formulas;
    return cells.length;
  }
  const byRow = new Map();
  for (const cell of cells) {
    if (!byRow.has(cell.rowIndex)) byRow.set(cell.rowIndex, []);
    byRow.get(cell.rowIndex).push(cell);
  }
  for (const rowIndex of [...byRow.keys()].sort((left, right) => left - right)) {
    const rowCells = byRow.get(rowIndex).slice().sort((left, right) => left.columnIndex - right.columnIndex);
    let start = 0;
    while (start < rowCells.length) {
      let end = start;
      while (end + 1 < rowCells.length && rowCells[end + 1].columnIndex === rowCells[end].columnIndex + 1) end += 1;
      const segment = rowCells.slice(start, end + 1);
      const first = range.getCell(rowIndex, segment[0].columnIndex);
      if (segment.length === 1) {
        first.formulas = [[segment[0].formula]];
      } else if (typeof first.getResizedRange === "function") {
        first.getResizedRange(0, segment.length - 1).formulas = [segment.map((cell) => cell.formula)];
      } else {
        for (const cell of segment) range.getCell(cell.rowIndex, cell.columnIndex).formulas = [[cell.formula]];
      }
      start = end + 1;
    }
  }
  return cells.length;
}

function excelCountFilledCells(values, formulas, text, rowCount, columnCount, cellFilter = null) {
  let count = 0;
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      if (cellFilter && !cellFilter(rowIndex, columnIndex)) continue;
      if (isFilledCell(values?.[rowIndex]?.[columnIndex], formulas?.[rowIndex]?.[columnIndex], text?.[rowIndex]?.[columnIndex])) count += 1;
    }
  }
  return count;
}

function buildExcelBatchAssertions(records) {
  const collected = [];
  const push = (assertion) => collected.push(assertion);
  for (const record of records) {
    const { block, bounds, index } = record;
    const formulaCovered = new Set();
    if (Array.isArray(block.formulas)) {
      block.formulas.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (typeof cell === "string" && cell !== "") formulaCovered.add(`${rowIndex},${columnIndex}`);
        });
      });
    }
    const cellAssertion = (rowIndex, columnIndex, field, expected, extra = {}) => push({
      blockIndex: index,
      sheetName: record.sheetName,
      bounds,
      absoluteRow: bounds.startRowIndex + rowIndex,
      absoluteColumn: bounds.startColumnIndex + columnIndex,
      address: cellAddressFromIndexes(bounds.startRowIndex + rowIndex, bounds.startColumnIndex + columnIndex),
      field,
      expected,
      rangeLevel: false,
      ...extra,
    });
    if (Array.isArray(block.values)) {
      block.values.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (formulaCovered.has(`${rowIndex},${columnIndex}`)) return;
          // Excel 宿主会把 values 里 "=" 开头的字符串自动解析成公式：写进去的是公式，
          // 回读 values 得到计算结果。这样的单元格必须按公式断言（比较公式文本），
          // 否则校验必然误报 mismatch。
          if (typeof cell === "string" && cell.trim().startsWith("=")) {
            cellAssertion(rowIndex, columnIndex, "formula", cell);
            return;
          }
          const intent=record.incremental?globalThis.ConnectorIncremental.dateIntent(block,rowIndex,columnIndex):null;
          cellAssertion(rowIndex, columnIndex, intent==="native"?"nativeDate":"value", cell);
          if(intent==="text"&&block.numberFormats?.[rowIndex]?.[columnIndex]==null)cellAssertion(rowIndex,columnIndex,"numberFormat","@");
        });
      });
    }
    if (Array.isArray(block.formulas)) {
      block.formulas.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (typeof cell !== "string" || cell === "") return;
          cellAssertion(rowIndex, columnIndex, "formula", cell);
        });
      });
    }
    if (Array.isArray(block.numberFormats)) {
      block.numberFormats.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if(!record.incremental||cell!==null)cellAssertion(rowIndex, columnIndex, "numberFormat", cell);
        });
      });
    }
    const format = block.format && typeof block.format === "object" ? block.format : null;
    if (format) {
      if (typeof format.numberFormat === "string" && format.numberFormat) {
        for (let rowIndex = 0; rowIndex < bounds.rowCount; rowIndex += 1) {
          for (let columnIndex = 0; columnIndex < bounds.columnCount; columnIndex += 1) {
            cellAssertion(rowIndex, columnIndex, "numberFormat", format.numberFormat);
          }
        }
      }
      const rangeAssertion = (field, expected) => push({
        blockIndex: index,
        sheetName: record.sheetName,
        bounds,
        absoluteRow: bounds.startRowIndex,
        absoluteColumn: bounds.startColumnIndex,
        address: excelBoundsLocalAddress(bounds),
        field,
        expected,
        rangeLevel: true,
      });
      for (const [property, field] of EXCEL_BATCH_VERIFIABLE_FORMAT_FIELDS) {
        if (format[property] === undefined) continue;
        rangeAssertion(field, format[property]);
      }
      const columnWidthInfo = resolveColumnWidth(format);
      if (columnWidthInfo) rangeAssertion("format.columnWidth", columnWidthInfo.appliedColumnWidth);
      for (const [, edgeKey] of EXCEL_BATCH_BORDER_EDGES) {
        if (format.borderStyle) rangeAssertion(`format.border.${edgeKey}.style`, format.borderStyle);
        if (format.borderColor) rangeAssertion(`format.border.${edgeKey}.color`, format.borderColor);
      }
    }
    for (const target of record.formulaTargets) {
      const cells = collectFormulaCells(target.item.formulas);
      const written = new Set(cells.map((cell) => `${cell.rowIndex},${cell.columnIndex}`));
      for (const cell of cells) {
        push({
          blockIndex: index,
          sheetName: record.sheetName,
          bounds: target.bounds,
          absoluteRow: target.bounds.startRowIndex + cell.rowIndex,
          absoluteColumn: target.bounds.startColumnIndex + cell.columnIndex,
          address: cellAddressFromIndexes(target.bounds.startRowIndex + cell.rowIndex, target.bounds.startColumnIndex + cell.columnIndex),
          field: "formula",
          expected: cell.formula,
          rangeLevel: false,
        });
      }
      const snapshot = target.snapshot;
      if (snapshot) {
        for (let rowIndex = 0; rowIndex < target.bounds.rowCount; rowIndex += 1) {
          for (let columnIndex = 0; columnIndex < target.bounds.columnCount; columnIndex += 1) {
            if (written.has(`${rowIndex},${columnIndex}`)) continue;
            push({
              blockIndex: index,
              sheetName: record.sheetName,
              bounds: target.bounds,
              absoluteRow: target.bounds.startRowIndex + rowIndex,
              absoluteColumn: target.bounds.startColumnIndex + columnIndex,
              address: cellAddressFromIndexes(target.bounds.startRowIndex + rowIndex, target.bounds.startColumnIndex + columnIndex),
              field: "value",
              expected: snapshot.values?.[rowIndex]?.[columnIndex] ?? null,
              rangeLevel: false,
              hole: true,
            });
            const beforeFormula = snapshot.formulas?.[rowIndex]?.[columnIndex];
            if (beforeFormula !== undefined && beforeFormula !== null && beforeFormula !== "") {
              push({
                blockIndex: index,
                sheetName: record.sheetName,
                bounds: target.bounds,
                absoluteRow: target.bounds.startRowIndex + rowIndex,
                absoluteColumn: target.bounds.startColumnIndex + columnIndex,
                address: cellAddressFromIndexes(target.bounds.startRowIndex + rowIndex, target.bounds.startColumnIndex + columnIndex),
                field: "formula",
                expected: beforeFormula,
                rangeLevel: false,
                hole: true,
              });
            }
          }
        }
      }
    }
  }
  // 同一断言键以最后一次写入为准。
  const deduped = new Map();
  for (const assertion of collected) {
    const key = assertion.rangeLevel
      ? `${String(assertion.sheetName).toLowerCase()}|${assertion.bounds.startRowIndex}|${assertion.bounds.startColumnIndex}|${assertion.bounds.rowCount}|${assertion.bounds.columnCount}|${assertion.field}`
      : `${String(assertion.sheetName).toLowerCase()}|${assertion.absoluteRow}|${assertion.absoluteColumn}|${assertion.field}`;
    deduped.set(key, assertion);
  }
  return [...deduped.values()];
}

function buildExcelBatchVerifyInput(assertions, explicitVerifyRanges = []) {
  const map = new Map();
  const ensure = (sheetName, bounds) => {
    const key = `${String(sheetName).toLowerCase()}|${bounds.startRowIndex}|${bounds.startColumnIndex}|${bounds.rowCount}|${bounds.columnCount}`;
    if (!map.has(key)) {
      map.set(key, {
        sheetName,
        address: excelBoundsLocalAddress(bounds),
        includeValues: false,
        includeFormulas: false,
        includeNumberFormats: false,
        includeFormats: false,
        required: true,
      });
    }
    return map.get(key);
  };
  for (const assertion of assertions) {
    const entry = ensure(assertion.sheetName, assertion.bounds);
    if (assertion.rangeLevel) entry.includeFormats = true;
    else if (assertion.field === "nativeDate") {entry.includeValues=true;entry.includeText=true;entry.includeNumberFormats=true;}
    else if (assertion.field === "value") entry.includeValues = true;
    else if (assertion.field === "formula") entry.includeFormulas = true;
    else if (assertion.field === "numberFormat") entry.includeNumberFormats = true;
  }
  for (const item of Array.isArray(explicitVerifyRanges) ? explicitVerifyRanges : []) {
    if (!item?.address) continue;
    const key = `explicit|${String(item.sheetName || "").toLowerCase()}|${rangeLocalAddress(item.address).toUpperCase()}`;
    if (map.has(key)) {
      const existing = map.get(key);
      existing.includeValues = existing.includeValues || item.includeValues !== false;
      existing.includeFormulas = existing.includeFormulas || item.includeFormulas !== false;
      existing.includeNumberFormats = existing.includeNumberFormats || item.includeNumberFormats === true;
      existing.includeFormats = existing.includeFormats || item.includeFormats === true;
      continue;
    }
    map.set(key, {
      sheetName: item.sheetName,
      address: item.address,
      includeValues: item.includeValues !== false,
      includeFormulas: item.includeFormulas !== false,
      includeNumberFormats: item.includeNumberFormats === true,
      includeFormats: item.includeFormats === true,
      required: false,
    });
  }
  return [...map.values()];
}

function excelVerifiedCellActual(entry, bounds, assertion) {
  const rowOffset = assertion.absoluteRow - bounds.startRowIndex;
  const columnOffset = assertion.absoluteColumn - bounds.startColumnIndex;
  if (assertion.field === "nativeDate") {
    const value=entry.values?.[rowOffset]?.[columnOffset],text=entry.text?.[rowOffset]?.[columnOffset],format=entry.numberFormats?.[rowOffset]?.[columnOffset];
    return value===undefined||text===undefined||format===undefined?undefined:{value,text,format};
  }
  if (assertion.field === "value") return Array.isArray(entry.values) ? entry.values?.[rowOffset]?.[columnOffset] : undefined;
  if (assertion.field === "formula") return Array.isArray(entry.formulas) ? entry.formulas?.[rowOffset]?.[columnOffset] : undefined;
  if (assertion.field === "numberFormat") return Array.isArray(entry.numberFormats) ? entry.numberFormats?.[rowOffset]?.[columnOffset] : undefined;
  return undefined;
}

function excelVerifiedFormatActual(entry, field) {
  const formats = entry.formats;
  if (!formats || typeof formats !== "object") return undefined;
  if (field.startsWith("format.border.")) {
    const [, , edgeKey, property] = field.split(".");
    const border = formats.borders?.[edgeKey];
    return border ? border[property] : undefined;
  }
  const property = field.slice("format.".length);
  return formats[property];
}

function excelAssertionMatches(assertion, actual) {
  if(assertion.field==="nativeDate")return typeof actual?.value==="number"&&Number.isFinite(actual.value)&&globalThis.ConnectorIncremental.calendarDisplay(actual.text)===assertion.expected&&globalThis.ConnectorIncremental.calendarFormat(actual.format);
  if (assertion.field === "value") return excelCellValuesEqual(assertion.expected, actual);
  if (assertion.field === "formula") return excelFormulaStringsEqual(assertion.expected, actual);
  if (assertion.field === "numberFormat") {
    return assertion.expected!=null&&globalThis.ConnectorIncremental?globalThis.ConnectorIncremental.numberFormatMatches(assertion.expected,actual):String(assertion.expected ?? "").trim().toLowerCase() === String(actual ?? "").trim().toLowerCase();
  }
  if (assertion.field.startsWith("format.")) {
    if (assertion.field.startsWith("format.border.")) {
      const property = assertion.field.split(".")[3];
      return excelFormatValuesEqual(property === "color" ? "borderColor" : "borderStyle", assertion.expected, actual);
    }
    return excelFormatValuesEqual(assertion.field.slice("format.".length), assertion.expected, actual);
  }
  return String(assertion.expected) === String(actual);
}

function compareExcelBatchAssertions(assertions, verifiedRanges) {
  const entries = (Array.isArray(verifiedRanges) ? verifiedRanges : []).map((entry) => ({
    entry,
    sheetName: String(entry?.sheetName || ""),
    bounds: excelBoundsFromRange({
      address: entry?.address || "",
      rowCount: Number(entry?.rowCount) || 1,
      columnCount: Number(entry?.columnCount) || 1,
    }),
  }));
  const sameSheet = (left, right) => String(left || "").toLowerCase() === String(right || "").toLowerCase();
  const findEntry = (assertion) => {
    if (assertion.rangeLevel) {
      return entries.find((item) => sameSheet(item.sheetName, assertion.sheetName)
        && item.bounds.startRowIndex === assertion.bounds.startRowIndex
        && item.bounds.startColumnIndex === assertion.bounds.startColumnIndex
        && item.bounds.rowCount === assertion.bounds.rowCount
        && item.bounds.columnCount === assertion.bounds.columnCount);
    }
    return entries.find((item) => sameSheet(item.sheetName, assertion.sheetName)
      && assertion.absoluteRow >= item.bounds.startRowIndex
      && assertion.absoluteRow < item.bounds.startRowIndex + item.bounds.rowCount
      && assertion.absoluteColumn >= item.bounds.startColumnIndex
      && assertion.absoluteColumn < item.bounds.startColumnIndex + item.bounds.columnCount);
  };
  const diffs = [];
  const perBlock = new Map();
  const blockStats = (blockIndex) => {
    if (!perBlock.has(blockIndex)) perBlock.set(blockIndex, { expected: 0, checked: 0, missing: 0, mismatch: 0 });
    return perBlock.get(blockIndex);
  };
  let checkedCount = 0;
  let missingCount = 0;
  let mismatchCount = 0;
  for (const assertion of assertions) {
    const stats = blockStats(assertion.blockIndex);
    stats.expected += 1;
    const found = findEntry(assertion);
    const actual = found
      ? (assertion.rangeLevel
        ? excelVerifiedFormatActual(found.entry, assertion.field)
        : excelVerifiedCellActual(found.entry, found.bounds, assertion))
      : undefined;
    if (!found || actual === undefined) {
      missingCount += 1;
      stats.missing += 1;
      if (diffs.length < EXCEL_BATCH_DIFF_LIMIT) {
        diffs.push({
          blockIndex: assertion.blockIndex,
          sheetName: assertion.sheetName,
          address: assertion.address,
          field: assertion.field,
          expected: assertion.expected,
          actual: null,
          code: "READBACK_MISSING",
        });
      }
      continue;
    }
    checkedCount += 1;
    stats.checked += 1;
    if (!excelAssertionMatches(assertion, actual)) {
      mismatchCount += 1;
      stats.mismatch += 1;
      if (diffs.length < EXCEL_BATCH_DIFF_LIMIT) {
        diffs.push({
          blockIndex: assertion.blockIndex,
          sheetName: assertion.sheetName,
          address: assertion.address,
          field: assertion.field,
          expected: assertion.expected,
          actual,
          code: "MISMATCH",
        });
      }
    }
  }
  return {
    expectedCount: assertions.length,
    checkedCount,
    missingCount,
    mismatchCount,
    diffs,
    truncated: missingCount + mismatchCount > diffs.length,
    perBlock,
  };
}

function excelBatchBlockResult(record, overrides = {}) {
  return {
    index: record.index,
    type: "block",
    sheetName: record.sheetName || record.sheetNameInput || "active",
    address: record.localAddress || record.block?.address || "",
    ok: false,
    written: false,
    formatted: false,
    dataValidationSet: false,
    commented: false,
    ...overrides,
  };
}

async function reconcileExcelBatchTargets(records) {
  const targets = [];
  for (const record of records) {
    if (!record.sheetName || !record.bounds) continue;
    targets.push({
      sheetName: record.sheetName,
      address: excelBoundsLocalAddress(record.bounds),
      includeValues: true,
      includeFormulas: true,
      includeNumberFormats: true,
    });
    for (const target of record.formulaTargets || []) {
      if (!target.bounds) continue;
      targets.push({
        sheetName: record.sheetName,
        address: excelBoundsLocalAddress(target.bounds),
        includeValues: true,
        includeFormulas: true,
        includeNumberFormats: true,
      });
    }
  }
  if (!targets.length) return { ok: true, ranges: [], note: "no targets to reconcile" };
  try {
    const ranges = await Excel.run(async (context) => {
      const entries = scheduleExcelVerifyRanges(context, targets);
      await context.sync();
      return collectExcelVerifyRanges(entries);
    });
    return { ok: true, ranges };
  } catch (error) {
    return { ok: false, ranges: [], error: { code: error?.code || "RECONCILIATION_FAILED", message: formatOfficeError(error) } };
  }
}

function excelIncrementalSnapshot(record) {
  const range=record.mainRange, fmt=record.block?.format;
  const requested={};
  if(fmt){
    const formats=readRangeFormats(range,record.snapshotBorders||{},[]);
    for(const field of Object.keys(fmt)){
      if(field==="borderColor"||field==="borderStyle")requested.borders=formats.borders;
      else if(field==="columnWidthUnit")continue;
      else requested[field]=formats[field]??null;
    }
  }
  return globalThis.ConnectorIncremental.signature(range.values,range.formulas,[range.numberFormat,requested]);
}
async function excelWriteBlocksBatch(input, blocks, control = null) {
  if (input.continueOnError === true) {
    throw excelBatchError(
      "BATCH_MODE_CONFLICT",
      "verifyAfterBatch=true 使用严格全或无批次，不支持 continueOnError；请去掉 continueOnError，或设置 verifyAfterBatch=false 走逐块路径。",
      { verifyAfterBatch: true, continueOnError: true },
    );
  }
  blocks.forEach((block, index) => {
    if (!block || typeof block !== "object") throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}] 必须是对象。`);
    if (typeof block.address !== "string" || !block.address.trim()) {
      throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].address 必填且必须是非空字符串。`);
    }
    if (block.sheetName !== undefined && typeof block.sheetName !== "string") {
      throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].sheetName 必须是字符串。`);
    }
    assertExcelMatrixShape(`blocks[${index}].values`, block.values);
    assertExcelFormulaMatrix(`blocks[${index}].formulas`, block.formulas);
    assertExcelMatrixShape(`blocks[${index}].numberFormats`, block.numberFormats);
    if (block.formulaRanges !== undefined) {
      if (!Array.isArray(block.formulaRanges)) throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].formulaRanges 必须是数组。`);
      block.formulaRanges.forEach((item, itemIndex) => {
        if (!item || typeof item.address !== "string" || !item.address.trim()) {
          throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].formulaRanges[${itemIndex}].address 必填。`);
        }
        assertExcelFormulaMatrix(`blocks[${index}].formulaRanges[${itemIndex}].formulas`, item.formulas);
      });
    }
  });

  const batchId = `excel-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  const startedAt = Date.now();
  const timings = { preflightMs: 0, writeMs: 0, verifyMs: 0 };
  const records = blocks.map((block, index) => ({
    index,
    block,
    sheetNameInput: block.sheetName || "",
    confirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true,
    writeKinds: excelBlockWriteKinds(block),
    unverifiedFields: excelBlockUnverifiedFields(block),
    formulaTargets: [],
    failure: null,
  }));
  const failRecord = (record, code, message, details = null) => {
    if (!record.failure) record.failure = { code, message, details };
  };

  let phase = "preflight";
  let syncCount = 0;
  let outcome = null;
  try {
    outcome = await Excel.run(async (context) => {
      const preflightStartedAt = Date.now();
      // ---- 阶段 1：只读预检，一次加载、一次 sync ----
      for (const record of records) {
        const { block } = record;
        try {
          record.sheet = record.sheetNameInput
            ? context.workbook.worksheets.getItem(record.sheetNameInput)
            : context.workbook.worksheets.getActiveWorksheet();
        } catch (error) {
          failRecord(record, "SHEET_NOT_FOUND", `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`, { sheetName: record.sheetNameInput });
          continue;
        }
        try {
          record.sheet.load("name");
          record.mainRange = record.sheet.getRange(block.address);
        } catch (error) {
          const sheetMissing = isExcelSheetNotFoundError(error);
          failRecord(
            record,
            sheetMissing ? "SHEET_NOT_FOUND" : "INVALID_ADDRESS",
            sheetMissing
              ? `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`
              : `无法解析地址 ${block.address}：${formatOfficeError(error)}`,
            sheetMissing ? { sheetName: record.sheetNameInput } : { address: block.address },
          );
          continue;
        }
        const fields = ["address", "rowCount", "columnCount"];
        if (!record.confirmed || control) fields.push("values", "formulas", "text");
        if (control) fields.push("numberFormat");
        record.mainRange.load(fields);
        if(control && block.format)record.snapshotBorders=loadRangeFormats(record.mainRange,[]);
        if (control && typeof record.mainRange.getMergedAreasOrNullObject === "function") { record.merged = record.mainRange.getMergedAreasOrNullObject(); record.merged.load("isNullObject"); }
        for (const item of Array.isArray(block.formulaRanges) ? block.formulaRanges : []) {
          try {
            const targetRange = record.sheet.getRange(item.address);
            targetRange.load(["address", "rowCount", "columnCount", "values", "formulas", "text"]);
            record.formulaTargets.push({ item, range: targetRange });
          } catch (error) {
            const sheetMissing = isExcelSheetNotFoundError(error);
            failRecord(
              record,
              sheetMissing ? "SHEET_NOT_FOUND" : "INVALID_ADDRESS",
              sheetMissing
                ? `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`
                : `无法解析 formulaRanges 地址 ${item.address}：${formatOfficeError(error)}`,
              sheetMissing ? { sheetName: record.sheetNameInput } : { address: item.address },
            );
          }
        }
        if (block.dataValidation && !record.mainRange.dataValidation) {
          failRecord(record, "API_UNAVAILABLE", "Excel data validation API is unavailable in this Office host.");
        }
        if (block.comment && (!context.workbook.comments || typeof context.workbook.comments.add !== "function")) {
          failRecord(record, "API_UNAVAILABLE", "Excel comments API is unavailable in this Office host.");
        }
      }
      await context.sync();
      syncCount += 1;

      for (const record of records) {
        if (record.failure) continue;
        const { block } = record;
        record.sheetName = record.sheet.name;
        record.localAddress = rangeLocalAddress(record.mainRange.address);
        record.bounds = excelBoundsFromRange(record.mainRange);
        if (control) {
          record.incremental=true;
          if (record.merged && !record.merged.isNullObject) {
            failRecord(record, "PLAN_MERGED_TARGET", "Merged target requires a structural workflow."); continue;
          }
          if (!Array.isArray(record.mainRange.values) || !Array.isArray(record.mainRange.formulas)) {
            failRecord(record, "PLAN_SNAPSHOT_UNAVAILABLE", "Cannot prove current target contents."); continue;
          }
          record.snapshot = excelIncrementalSnapshot(record);
          if (control.expectedSnapshots && record.snapshot !== control.expectedSnapshots[record.index]) {
            failRecord(record, "PLAN_TARGET_CHANGED", "Target changed since preflight; stopped before this chunk."); continue;
          }
          if (record.unverifiedFields.length || !record.writeKinds.length) {
            failRecord(record, "PLAN_UNVERIFIED_FIELDS", "Operation cannot be fully verified."); continue;
          }
        }
        try {
          assertMatrixFits(`blocks[${record.index}].values`, block.values, record.mainRange, block);
          assertMatrixFits(`blocks[${record.index}].formulas`, block.formulas, record.mainRange, block);
          assertMatrixFits(`blocks[${record.index}].numberFormats`, block.numberFormats, record.mainRange, block);
        } catch (error) {
          failRecord(record, error.code || "RANGE_SIZE_MISMATCH", formatOfficeError(error), error.details || null);
          continue;
        }
        let formulaRangeNonEmptyCellCount = 0;
        for (const target of record.formulaTargets) {
          target.bounds = excelBoundsFromRange(target.range);
          target.snapshot = {
            values: target.range.values,
            formulas: target.range.formulas,
            text: target.range.text,
          };
          const cells = collectFormulaCells(target.item.formulas);
          const outOfBounds = cells.find((cell) => cell.rowIndex >= target.bounds.rowCount || cell.columnIndex >= target.bounds.columnCount);
          if (outOfBounds) {
            failRecord(record, "RANGE_SIZE_MISMATCH", `formulaRanges ${target.item.address} 的公式矩阵超出目标区域 ${target.bounds.rowCount}x${target.bounds.columnCount}。`, {
              label: `blocks[${record.index}].formulaRanges`,
              address: target.item.address,
              expectedRows: target.bounds.rowCount,
              expectedCols: target.bounds.columnCount,
              rowIndex: outOfBounds.rowIndex,
              columnIndex: outOfBounds.columnIndex,
            });
            break;
          }
          if (!record.confirmed) {
            const written = new Set(cells.map((cell) => `${cell.rowIndex},${cell.columnIndex}`));
            formulaRangeNonEmptyCellCount += excelCountFilledCells(
              target.snapshot.values,
              target.snapshot.formulas,
              target.snapshot.text,
              target.bounds.rowCount,
              target.bounds.columnCount,
              (rowIndex, columnIndex) => written.has(`${rowIndex},${columnIndex}`),
            );
          }
        }
        if (record.failure) continue;
        // 覆盖确认只针对内容写入；纯格式块（仅 format 等）不应被 TARGET_RANGE_NOT_EMPTY 拦截。
        const recordWritesContent = record.writeKinds.includes("values") || record.writeKinds.includes("formulas");
        if (!record.confirmed && recordWritesContent) {
          const nonEmptyCellCount = excelCountFilledCells(
            record.mainRange.values,
            record.mainRange.formulas,
            record.mainRange.text,
            record.bounds.rowCount,
            record.bounds.columnCount,
          );
          if (nonEmptyCellCount > 0 || formulaRangeNonEmptyCellCount > 0) {
            failRecord(
              record,
              "TARGET_RANGE_NOT_EMPTY",
              `Target ranges contain non-empty cells (${nonEmptyCellCount} in the main range, ${formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`,
              { sheetName: record.sheetName, address: record.localAddress, nonEmptyCellCount, formulaRangeNonEmptyCellCount },
            );
          }
        }
      }

      // ---- 跨块冲突：重复 / 重叠的内容写入目标 ----
      const contentTargets = [];
      for (const record of records) {
        if (record.failure) continue;
        const writesContent = record.writeKinds.includes("values") || record.writeKinds.includes("formulas");
        if (writesContent) contentTargets.push({ record, bounds: record.bounds, label: record.localAddress });
        for (const target of record.formulaTargets) {
          if (!target.bounds) continue;
          if (!collectFormulaCells(target.item.formulas).length) continue;
          contentTargets.push({ record, bounds: target.bounds, label: target.item.address });
        }
      }
      for (let leftIndex = 0; leftIndex < contentTargets.length; leftIndex += 1) {
        for (let rightIndex = leftIndex + 1; rightIndex < contentTargets.length; rightIndex += 1) {
          const left = contentTargets[leftIndex];
          const right = contentTargets[rightIndex];
          if (String(left.record.sheetName).toLowerCase() !== String(right.record.sheetName).toLowerCase()) continue;
          const sameAddress = excelBoundsLocalAddress(left.bounds) === excelBoundsLocalAddress(right.bounds);
          if (sameAddress) {
            const message = `批次内存在重复写入目标 ${left.record.sheetName}!${left.label}。`;
            failRecord(left.record, "DUPLICATE_BATCH_TARGET", message, { sheetName: left.record.sheetName, address: left.label });
            failRecord(right.record, "DUPLICATE_BATCH_TARGET", message, { sheetName: right.record.sheetName, address: right.label });
          } else if (excelBoundsIntersect(left.bounds, right.bounds)) {
            const message = `批次内存在重叠写入目标 ${left.record.sheetName}!${left.label} 与 ${right.label}。`;
            failRecord(left.record, "OVERLAPPING_BATCH_TARGET", message, { sheetName: left.record.sheetName, address: left.label, otherAddress: right.label });
            failRecord(right.record, "OVERLAPPING_BATCH_TARGET", message, { sheetName: right.record.sheetName, address: right.label, otherAddress: left.label });
          }
        }
      }
      timings.preflightMs = Date.now() - preflightStartedAt;

      if (records.some((record) => record.failure)) {
        return { kind: "preflight_failed" };
      }

      if (control?.preflightOnly) return { kind: "preflight_only", snapshots: records.map(record => record.snapshot) };
      // ---- 阶段 2：冻结计划后一次性排队写入 ----
      phase = "write";
      const writeStartedAt = Date.now();
      for (const record of records) {
        const { block, mainRange, sheet } = record;
        if (record.incremental) {
          if(block.numberFormats){
            if(block.numberFormats.every(row=>row.every(v=>v!==null)))mainRange.numberFormat=block.numberFormats;
            else for(const rect of globalThis.ConnectorIncremental.formatRectangles(block.numberFormats))for(let r=rect.r;r<rect.r+rect.rows;r++)for(let c=rect.c;c<rect.c+rect.cols;c++)mainRange.getCell(r,c).numberFormat=[[rect.value]];
          }
          if(block.values)for(let r=0;r<block.values.length;r++)for(let c=0;c<block.values[r].length;c++)if(block.numberFormats?.[r]?.[c]==null&&globalThis.ConnectorIncremental.dateIntent(block,r,c)==="text")mainRange.getCell(r,c).numberFormat=[["@"]];
        }
        if (block.values) mainRange.values = block.values;
        if (!record.incremental && block.numberFormats) mainRange.numberFormat = block.numberFormats;
        const formulaCellsWritten = writeExcelFormulaMatrix(mainRange, block.formulas);
        let formulaRangesWritten = 0;
        for (const target of record.formulaTargets) {
          formulaRangesWritten += writeExcelFormulaMatrix(target.range, target.item.formulas);
        }
        if (block.format) applyExcelFormatToRange(mainRange, sheet, block.format);
        if (block.autofitColumns === true) mainRange.format.autofitColumns();
        if (block.autofitRows === true) mainRange.format.autofitRows();
        if (block.dataValidation) {
          if (block.dataValidation.clear) mainRange.dataValidation.clear();
          else {
            if (block.dataValidation.rule) mainRange.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) mainRange.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) mainRange.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") mainRange.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
        }
        if (block.comment) {
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(mainRange.address, commentText);
        }
        record.writeInfo = { formulaCellsWritten, formulaRangesWritten };
      }
      const assertions = buildExcelBatchAssertions(records);
      await context.sync();
      syncCount += 1;
      timings.writeMs = Date.now() - writeStartedAt;
      for (const record of records) {
        if (record.block.dataValidation) rememberExcelDataValidation(record.sheetName, record.mainRange.address, record.block.dataValidation);
      }

      // ---- 阶段 3：必验集回读验证 ----
      phase = "verify";
      const verifyStartedAt = Date.now();
      const verifyInput = buildExcelBatchVerifyInput(assertions, input.verifyRanges);
      const entries = scheduleExcelVerifyRanges(context, verifyInput);
      if (control && records.length===1) {
        records[0].mainRange.load(["values","formulas","numberFormat"]);
        if(records[0].block.format)records[0].snapshotBorders=loadRangeFormats(records[0].mainRange,[]);
      }
      await context.sync();
      syncCount += 1;
      let repairSnapshot;
      if (control && records.length===1) {
        repairSnapshot = excelIncrementalSnapshot(records[0]);
      }
      const verifiedRanges = collectExcelVerifyRanges(entries);
      timings.verifyMs = Date.now() - verifyStartedAt;
      return { kind: "written", assertions, verifiedRanges, repairSnapshot };
    });
  } catch (error) {
    if (phase === "preflight") {
      const message = `批次预检在宿主侧失败，整批未写入：${formatOfficeError(error)}`;
      return {
        host: "Excel",
        batchId,
        mode: "strict-batch",
        verifyAfterBatch: true,
        blockCount: blocks.length,
        processedBlockCount: 0,
        status: "preflight_failed",
        blocksOk: false,
        results: records.map((record) => excelBatchBlockResult(record, {
          skipped: true,
          error: { code: "PREFLIGHT_HOST_ERROR", message, details: null },
        })),
        verification: {
          ok: false,
          status: "not_requested",
          expectedCount: 0,
          checkedCount: 0,
          missingCount: 0,
          mismatchCount: 0,
          diffs: [],
          truncated: false,
          ranges: [],
          unverifiedFields: [],
          error: { code: error?.code || "PREFLIGHT_HOST_ERROR", message: formatOfficeError(error) },
        },
        syncCount,
        timings,
        totalMs: Date.now() - startedAt,
      };
    }
    if (phase === "write") {
      const reconciliation = await reconcileExcelBatchTargets(records);
      return {
        host: "Excel",
        batchId,
        mode: "strict-batch",
        verifyAfterBatch: true,
        blockCount: blocks.length,
        processedBlockCount: 0,
        status: "write_aborted",
        blocksOk: false,
        results: records.map((record) => excelBatchBlockResult(record, {
          unknown: true,
          error: {
            code: error?.code || "WRITE_ABORTED",
            message: `写入阶段失败，宿主未提交本批排队操作：${formatOfficeError(error)}`,
            details: null,
          },
        })),
        verification: {
          ok: false,
          status: "error",
          expectedCount: 0,
          checkedCount: 0,
          missingCount: 0,
          mismatchCount: 0,
          diffs: [],
          truncated: false,
          ranges: [],
          unverifiedFields: [],
          error: { code: error?.code || "WRITE_ABORTED", message: formatOfficeError(error) },
        },
        reconciliation,
        syncCount,
        timings,
        totalMs: Date.now() - startedAt,
      };
    }
    // verify 阶段失败：写入已提交，必须如实报告未验证。
    return {
      host: "Excel",
      batchId,
      mode: "strict-batch",
      verifyAfterBatch: true,
      blockCount: blocks.length,
      processedBlockCount: records.length,
      status: "verification_error",
      blocksOk: false,
      results: records.map((record) => excelBatchBlockResult(record, {
        written: record.writeKinds.length > 0,
        ok: false,
        error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error), details: null },
      })),
      verification: {
        ok: false,
        status: "error",
        expectedCount: 0,
        checkedCount: 0,
        missingCount: 0,
        mismatchCount: 0,
        diffs: [],
        truncated: false,
        ranges: [],
        unverifiedFields: [],
        error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error) },
      },
      syncCount,
      timings,
      totalMs: Date.now() - startedAt,
    };
  }

  if (outcome.kind === "preflight_only") return { host: "Excel", ok: true, snapshots: outcome.snapshots };
  if (outcome.kind === "preflight_failed") {
    return {
      host: "Excel",
      batchId,
      mode: "strict-batch",
      verifyAfterBatch: true,
      blockCount: blocks.length,
      processedBlockCount: 0,
      status: "preflight_failed",
      blocksOk: false,
      results: records.map((record) => excelBatchBlockResult(record, record.failure
        ? { error: record.failure }
        : {
          skipped: true,
          error: { code: "BATCH_PREFLIGHT_ABORTED", message: "批次预检未通过，整批未写入。", details: null },
        })),
      verification: {
        ok: false,
        status: "not_requested",
        expectedCount: 0,
        checkedCount: 0,
        missingCount: 0,
        mismatchCount: 0,
        diffs: [],
        truncated: false,
        ranges: [],
        unverifiedFields: [],
      },
      syncCount,
      timings,
      totalMs: Date.now() - startedAt,
    };
  }

  const comparison = compareExcelBatchAssertions(outcome.assertions, outcome.verifiedRanges);
  const unverifiedFields = [...new Set(records.flatMap((record) => record.unverifiedFields))].sort();
  const writesScheduled = records.some((record) => record.writeKinds.length > 0);
  let status;
  if (!writesScheduled) status = "no_op";
  else if (comparison.missingCount > 0 || comparison.mismatchCount > 0) status = "mismatch";
  else if (unverifiedFields.length > 0 || comparison.expectedCount === 0) status = "unsupported";
  else status = "passed";

  const results = records.map((record) => {
    const stats = comparison.perBlock.get(record.index) || { expected: 0, checked: 0, missing: 0, mismatch: 0 };
    const nothingToWrite = record.writeKinds.length === 0;
    const ok = !nothingToWrite && stats.missing === 0 && stats.mismatch === 0 && record.unverifiedFields.length === 0;
    const base = excelBatchBlockResult(record, {
      ok,
      written: record.writeKinds.length > 0,
      formatted: record.writeKinds.includes("format"),
      dataValidationSet: Boolean(record.block.dataValidation && !record.block.dataValidation.clear),
      commented: Boolean(record.block.comment),
      formulaCellsWritten: record.writeInfo?.formulaCellsWritten ?? 0,
      formulaRangesWritten: record.writeInfo?.formulaRangesWritten ?? 0,
      assertions: stats,
      unverifiedFields: record.unverifiedFields,
    });
    if (record.block.dataValidation) base.dataValidationCleared = Boolean(record.block.dataValidation.clear);
    if (record.block.autofitColumns === true) base.autofitColumns = true;
    if (record.block.autofitRows === true) base.autofitRows = true;
    if (nothingToWrite) {
      base.error = { code: "NOTHING_TO_WRITE", message: "该块没有可写入字段。", details: null };
    } else if (!ok) {
      base.error = {
        code: stats.missing > 0 ? "READBACK_MISSING" : (stats.mismatch > 0 ? "VERIFICATION_MISMATCH" : "UNVERIFIED_FIELDS"),
        message: stats.missing > 0
          ? "回读缺失，无法确认写入结果。"
          : (stats.mismatch > 0 ? "回读与预期不一致。" : `存在无法验证的写入字段：${record.unverifiedFields.join(", ")}`),
        details: null,
      };
    }
    return base;
  });

  return {
    host: "Excel",
    batchId,
    mode: "strict-batch",
    verifyAfterBatch: true,
    blockCount: blocks.length,
    processedBlockCount: results.length,
    status,
    ...(status === "mismatch" && typeof outcome.repairSnapshot === "string" ? { repairSnapshot: outcome.repairSnapshot } : {}),
    blocksOk: status === "passed" && results.every((item) => item.ok),
    results,
    verification: {
      ok: status === "passed",
      status,
      expectedCount: comparison.expectedCount,
      checkedCount: comparison.checkedCount,
      missingCount: comparison.missingCount,
      mismatchCount: comparison.mismatchCount,
      diffs: comparison.diffs,
      truncated: comparison.truncated,
      ranges: outcome.verifiedRanges,
      unverifiedFields,
    },
    syncCount,
    timings,
    totalMs: Date.now() - startedAt,
  };
}

async function excelWriteBlocks(input = {}) {
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
  if (blocks.length === 0) throw new Error("blocks is required and must contain at least one block.");
  if (input.verifyAfterBatch === true) return excelWriteBlocksBatch(input, blocks);
  const results = [];
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index] || {};
    const result = { index, type: "block", sheetName: block.sheetName || "active", address: block.address || "", ok: false, written: false, formatted: false, dataValidationSet: false, commented: false };
    try {
      await Excel.run(async (context) => {
        if (!block.address) throw new Error("block.address is required.");
        const sheet = block.sheetName ? context.workbook.worksheets.getItem(block.sheetName) : context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(block.address);
        sheet.load("name");
        const confirmed = block.overwriteConfirmed === true || input.overwriteConfirmed === true;
        const preview = await previewWriteRange(range, block, confirmed ? null : sheet);
        if (!confirmed && preview.willOverwrite) {
          const error = new Error(`Target ranges contain non-empty cells (${preview.nonEmptyCellCount} in the main range, ${preview.formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`);
          error.code = "TARGET_RANGE_NOT_EMPTY";
          error.details = { sheetName: block.sheetName || "", address: block.address, nonEmptyCellCount: preview.nonEmptyCellCount, formulaRangeNonEmptyCellCount: preview.formulaRangeNonEmptyCellCount };
          throw error;
        }
        if (block.dataValidation && !range.dataValidation) throw new Error("Excel data validation API is unavailable in this Office host.");
        if (block.comment && (!context.workbook.comments || typeof context.workbook.comments.add !== "function")) throw new Error("Excel comments API is unavailable in this Office host.");
        if(typeof block.format?.numberFormat==="string"){range.load(["rowCount","columnCount"]);await context.sync();}
        if (block.values) range.values = block.values;
        if (block.numberFormats) range.numberFormat = block.numberFormats;
        const formulaCellsWritten = writeFormulaCells(range, block.formulas);
        const formulaRangesWritten = writeFormulaRanges(sheet, block.formulaRanges);
        if (block.format) applyExcelFormatToRange(range, sheet, block.format);
        if (block.autofitColumns === true) range.format.autofitColumns();
        if (block.autofitRows === true) range.format.autofitRows();
        if (block.dataValidation) {
          if (block.dataValidation.clear) range.dataValidation.clear();
          else {
            if (block.dataValidation.rule) range.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) range.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) range.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
        }
        if (block.comment) {
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(range.address, commentText);
        }
        await context.sync();
        if (block.dataValidation) rememberExcelDataValidation(sheet.name, range.address, block.dataValidation);
        Object.assign(result, { ok: true, sheetName: sheet.name, address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, written: Boolean(block.values || formulaCellsWritten || formulaRangesWritten), formatted: Boolean(block.format), dataValidationSet: Boolean(block.dataValidation && !block.dataValidation.clear), commented: Boolean(block.comment), formulaCellsWritten, formulaRangesWritten });
        if (block.dataValidation) result.dataValidationCleared = Boolean(block.dataValidation.clear);
        if (block.autofitColumns === true) result.autofitColumns = true;
        if (block.autofitRows === true) result.autofitRows = true;
      });
    } catch (error) {
      result.error = { code: error.code || "BLOCK_FAILED", message: formatOfficeError(error), details: error.details || null };
    }
    results.push(result);
    if (!result.ok && input.continueOnError !== true) break;
  }
  let verification = null;
  if (results.some((result) => result.ok) && Array.isArray(input.verifyRanges) && input.verifyRanges.length) {
    try {
      verification = { ok: true, ranges: await Excel.run((context) => verifyExcelWriteRanges(context, input.verifyRanges)) };
    } catch (error) {
      verification = { ok: false, ranges: [], error: { code: error.code || "VERIFICATION_FAILED", message: formatOfficeError(error), details: error.details || null } };
    }
  }
  return { host: "Excel", blockCount: blocks.length, processedBlockCount: results.length, blocksOk: results.length === blocks.length && results.every((item) => item.ok) && verification?.ok !== false, results, ...(verification ? { verification } : {}) };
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

function wordVerifiedParagraphInput(input) {
  const explicit=input.paragraphsJson!==undefined||input.paragraphs!==undefined;
  if(explicit&&input.text!==undefined)throw wordBatchError("PLAN_INVALID_TEXT","Use paragraphsJson (array of strings) OR text, not both; nothing written.");
  let source=input.paragraphs;
  if(input.paragraphsJson!==undefined){
    if(input.paragraphs!==undefined||typeof input.paragraphsJson!=="string"||input.paragraphsJson.length>48000)throw wordBatchError("PLAN_INVALID_TEXT","paragraphsJson must be one JSON array of strings.");
    try{source=JSON.parse(input.paragraphsJson);}catch{throw wordBatchError("PLAN_INVALID_TEXT","paragraphsJson is not valid JSON.");}
  }
  const text=explicit?null:input.text;
  if(!explicit&&typeof text!=="string")throw wordBatchError("PLAN_INVALID_TEXT","Provide text or paragraphsJson.");
  // A literal backslash-r is not a paragraph break. Never guess and corrupt literal code/path text.
  if(!explicit&&/\\[rn]/.test(text)&&!/[\r\n]/.test(text))throw wordBatchError("PLAN_ESCAPED_PARAGRAPH_SEPARATOR","Text contains literal backslash-r/backslash-n, not native paragraph breaks. Use paragraphsJson with one string per paragraph.");
  if(!explicit)source=text.replace(/\r\n|\r/g,"\n").split("\n");
  if(!Array.isArray(source)||!source.length||source.length>100||source.some(v=>typeof v!=="string"||/[\r\n]/.test(v))||source.join("\n").length<1||source.join("\n").length>8000)throw wordBatchError("PLAN_INVALID_TEXT","Verified paragraph insertion supports 1–100 paragraph strings / 1–8000 characters; no embedded line separators in each paragraph.");
  return source;
}
async function wordReadBodyParagraphSequence(context) {
  const collection=context.document.body.paragraphs;
  if(!collection||typeof collection.load!=="function")throw wordBatchError("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Body paragraph collection is unavailable; nothing written.");
  collection.load("items/text");await context.sync();
  const items=collection.items;if(!Array.isArray(items)||items.some(p=>typeof p.text!=="string"))throw wordBatchError("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Cannot prove the full body paragraph sequence.");
  if(items.length>2000||items.reduce((n,p)=>n+p.text.length,0)>200000)throw wordBatchError("PLAN_PARAGRAPH_VERIFY_LIMIT","Body exceeds verified insertion snapshot limit; no write authorized.");
  return items.map(p=>p.text);
}
async function wordAnchorPlainSnapshot(context){
  if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Change tracking must be off.");
  const body=context.document.body,paragraphs=body?.paragraphs,tables=body?.tables;
  if(!paragraphs||typeof paragraphs.load!=="function"||!tables||typeof tables.load!=="function"||typeof body.getOoxml!=="function")throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Native plain body and OOXML proof unavailable.");
  paragraphs.load("items/text");tables.load("items");const packed=body.getOoxml();await context.sync();
  const items=paragraphs.items,xml=packed.value;
  if(!Array.isArray(tables.items)||tables.items.length||!Array.isArray(items)||!items.length||items.length>2000||items.some(p=>typeof p.text!=="string"||/[\x00-\x08\x0a-\x1f]/.test(p.text))||items.reduce((n,p)=>n+p.text.length+1,0)>200000||typeof xml!=="string"||xml.length>2000000)throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Only complete bounded plain paragraph body with no tables is supported.");
  // Native body OOXML supplies independent proof, including hidden revisions that native visible text can omit.
  const bodies=xml.match(/<w:body\b[^>]*>[\s\S]*?<\/w:body>/g)||[];
  if(bodies.length!==1||!/(?:xmlns:w\s*=\s*["']http:\/\/schemas.openxmlformats.org\/wordprocessingml\/2006\/main["'])/.test(xml)||/<w:(?:tbl|ins|del|moveFrom|moveTo|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd|[A-Za-z]+PrChange|cellIns|cellDel|cellMerge|customXmlInsRangeStart|customXmlDelRangeStart|sdt|customXml|drawing|pict|object|fldSimple|fldChar|instrText|altChunk|hyperlink|commentRangeStart|commentRangeEnd|commentReference|footnoteReference|endnoteReference|br)\b/.test(bodies[0])||(bodies[0].match(/<w:p\b/g)||[]).length!==items.length)throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Native serialized plain body structure/revision proof failed; no write.");
  return {items,texts:items.map(p=>p.text)};
}
async function wordInsertParagraphsAtAnchorVerified(input={}) {
  const started=Date.now(),plan=globalThis.ConnectorIncremental.verifiedAnchorParagraphPlan(input,"word");
  return Word.run(async context=>{
    const before=await wordAnchorPlainSnapshot(context),anchor=before.items[plan.index];
    if(!anchor||anchor.text!==plan.expectedText||typeof anchor.insertParagraph!=="function")throw wordBatchError("PLAN_ANCHOR_CHANGED","Exact native body paragraph index/text/insert API mismatch; nothing written.");
    const offset=plan.index+(plan.position==="after"?1:0),expected=before.texts.slice(0,offset).concat(plan.items,before.texts.slice(offset));
    if(expected.length>2000||expected.reduce((n,t)=>n+t.length+1,0)>200000)throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Expected body exceeds verification budget; nothing written.");
    try{
      const after=plan.position==="after",order=after?[...plan.items].reverse():plan.items;
      for(const text of order)anchor.insertParagraph(text,after?"After":"Before");
      await context.sync();const actual=await wordAnchorPlainSnapshot(context),ok=actual.texts.length===expected.length&&actual.texts.every((t,i)=>t===expected[i]);
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",anchorIndex:plan.index,position:plan.position,paragraphsBefore:before.texts.length,paragraphsAfter:actual.texts.length,expectedInsertedParagraphs:plan.items.length,positionVerified:ok,originalParagraphSequencePreserved:ok,plainBodyNoTablesOrRevisions:true},timings:{totalMs:Date.now()-started},...(!ok?{failure:{code:"INSERT_POSITION_OR_PARAGRAPH_MISMATCH",possiblyApplied:true,replay:false,message:"Native paragraph sequence differs; inspect, never replay."}}:{})};
    }catch(e){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",positionVerified:false},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,replay:false,message:e.message},timings:{totalMs:Date.now()-started}};}
  });
}
async function wordInsertText(input) {
  const started=Date.now();
  if (input.executionMode === "incremental") return Word.run(async context => {
    const normalize=s=>String(s??"").replace(/\r\n|\r/g,"\n");
    const location=input.insertLocation||"Replace";
    const boundary=location==="DocumentEnd"||location==="End"?"End":location==="DocumentStart"||location==="Start"?"Start":null;
    if(boundary){
      const paragraphs=wordVerifiedParagraphInput(input),body=context.document.body;
      if(typeof body?.insertParagraph!=="function")throw wordBatchError("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Native Word Body.insertParagraph is unavailable; nothing written.");
      if(input.selectInserted&&paragraphs.length>1)throw wordBatchError("PLAN_SELECTION_UNSUPPORTED","Multi-paragraph document-boundary insert cannot safely select the entire inserted range; omit selectInserted.");
      const before=await wordReadBodyParagraphSequence(context);
      const expected=boundary==="End"?before.concat(paragraphs):paragraphs.concat(before);
      let inserted=null;
      try{
        for(const paragraph of boundary==="End"?paragraphs:[...paragraphs].reverse())inserted=body.insertParagraph(paragraph,boundary);
        if(input.selectInserted&&inserted?.select)inserted.select();
        await context.sync();
        const actual=await wordReadBodyParagraphSequence(context);
        const equal=(left,right)=>left.length===right.length&&left.every((v,i)=>v===right[i]);
        const emptyStub=before.length===1&&before[0]===""&&equal(actual,paragraphs);
        const ok=equal(actual,expected)||emptyStub;
        return {host:"Word",executionMode:"incremental",status:ok?"completed":"stopped",inserted:true,blocksOk:ok,resolvedLocation:boundary==="End"?"documentEnd":"documentStart",timings:{totalMs:Date.now()-started},length:paragraphs.join("\n").length,verification:{ok,status:ok?"passed":"mismatch",paragraphsBefore:before.length,paragraphsAfter:actual.length,expectedInsertedParagraphs:paragraphs.length,expectedParagraphsAfter:expected.length,positionVerified:ok,originalParagraphSequencePreserved:ok,emptyDocumentStubNormalized:emptyStub},...(!ok?{failure:{code:"INSERT_POSITION_OR_PARAGRAPH_MISMATCH",possiblyApplied:true,message:"Native paragraph sequence did not equal the requested absolute insertion. Read back and correct locally; do not repeat."}}:{})};
      }catch(e){return {host:"Word",executionMode:"incremental",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",positionVerified:false},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,message:e.message},timings:{totalMs:Date.now()-started}};}
    }
    if(input.paragraphs!==undefined||input.paragraphsJson!==undefined)throw wordBatchError("PLAN_INVALID_TEXT","Paragraph arrays require DocumentStart/DocumentEnd; use text for a selection edit.");
    const text=String(input.text||"");
    if(!text.length||text.length>8000)throw wordBatchError("PLAN_INVALID_TEXT","Verified insertion supports 1–8000 characters.");
    if(!["Replace","Before","After","SelectionStart","SelectionEnd"].includes(location))throw wordBatchError("PLAN_INVALID_LOCATION","Use DocumentStart/DocumentEnd or an explicit selection location.");
    if(/[\r\n]/.test(text))throw wordBatchError("PLAN_PARAGRAPH_POSITION_REQUIRED","For separate paragraphs use DocumentStart/DocumentEnd with paragraphsJson; nothing written.");
    const range=context.document.getSelection();
    range.load("text");await context.sync();
    const selectionLocation=location==="SelectionStart"?"Start":location==="SelectionEnd"?"End":location;
    if(range.text&&(typeof input.expectedSelection!=="string"||normalize(input.expectedSelection)!==normalize(range.text)))throw wordBatchError("PLAN_SELECTION_CHANGED","Nonempty selection requires exact expectedSelection; nothing was written.");
    const inserted=range.insertText(text,selectionLocation);
    if(input.selectInserted)inserted.select();
    await context.sync();
    try {
      inserted.load("text");await context.sync();
      const ok=normalize(inserted.text)===normalize(text);
      return {host:"Word",executionMode:"incremental",status:ok?"completed":"stopped",inserted:true,length:text.length,blocksOk:ok,resolvedLocation:"selection:"+selectionLocation,timings:{totalMs:Date.now()-started},verification:{ok,status:ok?"passed":"mismatch",actualLength:String(inserted.text||"").length,expectedLength:text.length,scope:"native_selection_range"},...(!ok?{failure:{code:"INSERT_VERIFY_MISMATCH",possiblyApplied:true,message:"Read back this range; never repeat the insertion."}}:{})};
    }catch(e){return {host:"Word",executionMode:"incremental",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,message:e.message}};}
  });
  if(input.paragraphs!==undefined||input.paragraphsJson!==undefined||["DocumentEnd","DocumentStart","SelectionEnd","SelectionStart"].includes(input.insertLocation))throw wordBatchError("PLAN_INCREMENTAL_REQUIRED","Explicit document/selection locations and paragraph arrays require incremental execution.");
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

async function wordStrictInlinePictures(context,includeLock=false){
  const collection=context.document.body.inlinePictures;
  if(!collection||typeof collection.load!=="function")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native inline picture collection unavailable.");
  collection.load("items");await context.sync();
  const pictures=collection.items;if(!Array.isArray(pictures)||pictures.length>100)throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native inline picture inventory unavailable or exceeds limit.");
  for(const p of pictures)p.load(["width","height","altTextTitle",...(includeLock?["lockAspectRatio"]:[])]);
  if(pictures.length)await context.sync();
  const images=pictures.map((p,index)=>{
    if(typeof p.width!=="number"||typeof p.height!=="number"||!Number.isFinite(p.width)||!Number.isFinite(p.height)||p.width<=0||p.height<=0||typeof p.altTextTitle!=="string")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native picture dimensions or alt title unavailable.");
    if(includeLock&&typeof p.lockAspectRatio!=="boolean")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native aspect lock unavailable.");
    return {index,width:p.width,height:p.height,altTextTitle:p.altTextTitle,...(includeLock?{lockAspectRatio:p.lockAspectRatio}:{})};
  });
  return {pictures,images};
}
async function wordReadImagesVerified(){
  return Word.run(async context=>{
    const {images}=await wordStrictInlinePictures(context);
    return {host:"Word",indexBase:0,scope:"inlineOnly",images,verification:{ok:true,status:"passed",count:images.length}};
  });
}
function wordSetStrictImageDimensions(picture,format){
  if(format.lockAspectRatio!==undefined)picture.lockAspectRatio=format.lockAspectRatio;
  if(format.width!==undefined)picture.width=format.width;
  if(format.height!==undefined)picture.height=format.height;
}
async function wordInsertImageVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,format=core.verifiedImageDimensions(input);
  if(input.location!=="DocumentEnd"||input.operationScope?.mode==="selection"||typeof input.imageBase64!=="string"||!/^[a-f0-9]{64}$/.test(input.materialMeta?.sha256||""))throw wordBatchError("PLAN_IMAGE_MATERIAL_INVALID","Explicit supplied image bytes and DocumentEnd required.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),old=await wordStrictInlinePictures(context,format.lockAspectRatio!==undefined);
    const body=context.document.body,anchorIndex=before.texts.findLastIndex(x=>x!=="");
    if(typeof body.insertInlinePictureFromBase64!=="function")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native body picture insertion unavailable; nothing written.");
    if(anchorIndex>=0&&typeof before.items[anchorIndex].getRange()?.compareLocationWith!=="function")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native range position proof unavailable.");
    if(input.altTextTitle!==undefined&&old.images.some(x=>x.altTextTitle===input.altTextTitle))throw wordBatchError("PLAN_IMAGE_TARGET_INVALID","Use a unique explicit image alt title.");
    let attempted=false;
    try{
      attempted=true;const picture=body.insertInlinePictureFromBase64(input.imageBase64,"End");
      wordSetStrictImageDimensions(picture,format);
      if(input.altTextTitle!==undefined)picture.altTextTitle=input.altTextTitle;
      await context.sync();
      const after=await wordStrictDocumentSnapshot(context),now=await wordStrictInlinePictures(context,format.lockAspectRatio!==undefined);
      const image=now.images.at(-1),otherImagesPreserved=now.images.length===old.images.length+1&&JSON.stringify(old.images)===JSON.stringify(now.images.slice(0,-1)),otherTablesPreserved=JSON.stringify(before.tables)===JSON.stringify(after.tables);
      // Word may represent the inserted inline object as a U+FFFC marker in
      // the last paragraph or create one trailing paragraph. No other text difference.
      const candidate=[...after.texts];if(candidate.length&&candidate.at(-1).endsWith("\ufffc"))candidate[candidate.length-1]=candidate.at(-1).slice(0,-1);
      const originalTextPreserved=JSON.stringify(candidate)===JSON.stringify(before.texts)||candidate.at(-1)===""&&JSON.stringify(candidate.slice(0,-1))===JSON.stringify(before.texts);
      let positionVerified=anchorIndex<0&&originalTextPreserved;
      if(anchorIndex>=0&&originalTextPreserved){
        const p=now.pictures.at(-1),native=p?.getRange?.(),anchor=after.items[anchorIndex]?.getRange();
        if(native&&anchor&&typeof native.compareLocationWith==="function"){
          const relation=native.compareLocationWith(anchor);await context.sync();
          positionVerified=["after","adjacentafter","insideend"].includes(String(relation.value||"").toLowerCase());
        }
      }
      const dimensionsVerified=!!image&&core.verifiedImageDimensionsMatch(format,image)&&(input.altTextTitle===undefined||image.altTextTitle===input.altTextTitle);
      const ok=otherImagesPreserved&&otherTablesPreserved&&originalTextPreserved&&positionVerified&&dimensionsVerified;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,image,materialDigest:input.materialMeta.sha256,scope:"inlineOnly",verification:{ok,status:ok?"passed":"mismatch",positionVerified,dimensionsVerified,originalTextPreserved,otherImagesPreserved,floatingImagesNotCovered:true,otherTablesPreserved},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"IMAGE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"IMAGE_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordFormatImageVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,format=core.verifiedImageDimensions(input),expected=input.expected;
  if(input.operationScope?.mode==="selection"||!Object.keys(format).length||!expected||!Number.isInteger(expected.index)||expected.index<0||typeof expected.altTextTitle!=="string"||!Number.isFinite(expected.width)||!Number.isFinite(expected.height))throw wordBatchError("PLAN_IMAGE_TARGET_INVALID","Exact inventory index, alt title and dimensions required.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_IMAGE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),old=await wordStrictInlinePictures(context,format.lockAspectRatio!==undefined),target=old.images[expected.index];
    if(!target||target.altTextTitle!==expected.altTextTitle||old.images.length>1&&(!target.altTextTitle||old.images.filter(x=>x.altTextTitle===target.altTextTitle).length!==1)||!core.verifiedImageDimensionsMatch({width:expected.width,height:expected.height},target))throw wordBatchError("PLAN_IMAGE_TARGET_CHANGED","Exact unique native picture identity not proven; nothing written.");
    let attempted=false;
    try{
      attempted=true;wordSetStrictImageDimensions(old.pictures[expected.index],format);await context.sync();
      const after=await wordStrictDocumentSnapshot(context),now=await wordStrictInlinePictures(context,format.lockAspectRatio!==undefined),image=now.images[expected.index];
      const otherImagesPreserved=now.images.length===old.images.length&&JSON.stringify(now.images.filter(x=>x.index!==expected.index))===JSON.stringify(old.images.filter(x=>x.index!==expected.index));
      const unchanged=JSON.stringify(before.texts)===JSON.stringify(after.texts)&&JSON.stringify(before.tables)===JSON.stringify(after.tables),dimensionsVerified=!!image&&image.altTextTitle===target.altTextTitle&&core.verifiedImageDimensionsMatch(format,image);
      const ok=otherImagesPreserved&&unchanged&&dimensionsVerified;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,image,scope:"inlineOnly",verification:{ok,status:ok?"passed":"mismatch",dimensionsVerified,originalTextAndTablesPreserved:unchanged,otherImagesPreserved,floatingImagesNotCovered:true},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"IMAGE_FORMAT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"IMAGE_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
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
    // 未 load 的可选属性是预期内的静默缺失（OOXML 回退会补齐大部分值），
    // 不值得为每个属性刷一条"请先 load"告警；只有真正的意外错误才上报告警。
    const message = String(error?.message || error || "");
    if (error?.code === "PropertyNotLoaded"
      || message.includes("PropertyNotLoaded")
      || message.includes("请先对包含对象调用 load 方法")
      || message.includes("property is not loaded")
      || message.includes("read the value of its properties first")) {
      return undefined;
    }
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

// Output keys of a paragraph structure, grouped by the host property family they need.
const WORD_PARAGRAPH_FIELD_GROUPS = {
  style: ["style", "styleBuiltIn"],
  font: ["fontName", "fontSize", "bold", "fontColor"],
  paragraph: [
    "alignment",
    "firstLineIndent",
    "leftIndent",
    "rightIndent",
    "spaceBefore",
    "spaceAfter",
    "lineSpacing",
    "keepWithNext",
    "keepTogether",
  ],
};

const WORD_PARAGRAPH_FULL_PLAN = Object.freeze({ style: true, font: true, paragraph: true });

// `fields` gates loading, not only output trimming: a text-only read must not pull style/font/
// paragraph properties from the host. A field matches a group when it is one of that group's
// output keys or a dotted path under the group name (font.size / paragraph.* / font.*).
function resolveWordParagraphFieldPlan(fields) {
  const tokens = Array.isArray(fields) && fields.length
    ? fields.map((field) => String(field ?? "").trim().toLowerCase()).filter(Boolean)
    : null;
  if (!tokens) return { ...WORD_PARAGRAPH_FULL_PLAN };
  const wants = (group) => {
    const keys = WORD_PARAGRAPH_FIELD_GROUPS[group];
    const prefix = `${group}.`;
    return tokens.some((token) => keys.includes(token) || token.startsWith(prefix));
  };
  return { style: wants("style"), font: wants("font"), paragraph: wants("paragraph") };
}

function safeLoadWordParagraphFormatting(paragraph, index, warnings, plan = WORD_PARAGRAPH_FULL_PLAN) {
  const needs = plan || WORD_PARAGRAPH_FULL_PLAN;
  const properties = ["text"];
  if (needs.style) properties.push("style", "styleBuiltIn");
  if (needs.paragraph) {
    properties.push(
      "alignment",
      "leftIndent",
      "rightIndent",
      "firstLineIndent",
      "spaceBefore",
      "spaceAfter",
      "lineSpacing",
      "keepWithNext",
      "keepTogether",
    );
  }
  try {
    paragraph.load(properties);
  } catch (error) {
    warnings.push(`paragraph ${index} load paragraph properties: ${formatOfficeError(error)}`);
    paragraph.load("text");
  }
  if (!needs.font) return null;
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

function paragraphStructure(paragraph, range, index, role, input, warnings = [], plan = WORD_PARAGRAPH_FULL_PLAN) {
  const needs = plan || WORD_PARAGRAPH_FULL_PLAN;
  const text = safeReadWordProperty(paragraph, "text", warnings, `paragraph ${index}.text`) || "";
  const item = {
    index,
    previewText: previewText(text, input.maxTextLength || 120),
    role,
  };
  if (needs.style) {
    item.style = safeReadWordProperty(paragraph, "style", warnings, `paragraph ${index}.style`);
    item.styleBuiltIn = safeReadWordProperty(paragraph, "styleBuiltIn", warnings, `paragraph ${index}.styleBuiltIn`);
  }
  if (needs.font) {
    item.fontName = safeReadWordProperty(range?.font, "name", warnings, `paragraph ${index}.font.name`);
    item.fontSize = safeReadWordProperty(range?.font, "size", warnings, `paragraph ${index}.font.size`);
    item.bold = safeReadWordProperty(range?.font, "bold", warnings, `paragraph ${index}.font.bold`);
    item.fontColor = safeReadWordProperty(range?.font, "color", warnings, `paragraph ${index}.font.color`);
  }
  if (needs.paragraph) {
    item.alignment = safeReadWordProperty(paragraph, "alignment", warnings, `paragraph ${index}.alignment`);
    item.firstLineIndent = safeReadWordProperty(paragraph, "firstLineIndent", warnings, `paragraph ${index}.firstLineIndent`);
    item.leftIndent = safeReadWordProperty(paragraph, "leftIndent", warnings, `paragraph ${index}.leftIndent`);
    item.rightIndent = safeReadWordProperty(paragraph, "rightIndent", warnings, `paragraph ${index}.rightIndent`);
    item.spaceBefore = safeReadWordProperty(paragraph, "spaceBefore", warnings, `paragraph ${index}.spaceBefore`);
    item.spaceAfter = safeReadWordProperty(paragraph, "spaceAfter", warnings, `paragraph ${index}.spaceAfter`);
    item.lineSpacing = safeReadWordProperty(paragraph, "lineSpacing", warnings, `paragraph ${index}.lineSpacing`);
    item.keepWithNext = safeReadWordProperty(paragraph, "keepWithNext", warnings, `paragraph ${index}.keepWithNext`);
    item.keepTogether = safeReadWordProperty(paragraph, "keepTogether", warnings, `paragraph ${index}.keepTogether`);
  }
  if (input.includeText) item.text = text;
  return item;
}

function buildWordParagraphStructure(entry, paragraph, range, input, warnings, mode, plan = WORD_PARAGRAPH_FULL_PLAN) {
  if (mode === "full") return paragraphStructure(paragraph, range, entry.index, entry.role, input, warnings, plan);
  const item = {
    index: entry.index,
    previewText: previewText(entry.text, input.maxTextLength || 120),
    role: entry.role,
  };
  if (mode === "structure" && (plan || WORD_PARAGRAPH_FULL_PLAN).style) {
    item.style = safeReadWordProperty(paragraph, "style", warnings, `paragraph ${entry.index}.style`);
    item.styleBuiltIn = safeReadWordProperty(paragraph, "styleBuiltIn", warnings, `paragraph ${entry.index}.styleBuiltIn`);
  }
  if (input.includeText) item.text = entry.text;
  return item;
}

async function loadWordParagraphStructures(context, input = {}) {
  const target = input.target || "Document";
  const range = target === "Selection" ? context.document.getSelection() : context.document.body;
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph collection API is unavailable for the selected target.");
  }
  const paragraphs = range.paragraphs;
  const warnings = [];
  let items = [];
  try {
    paragraphs.load("items/text");
    await context.sync();
    items = paragraphs.items || [];
  } catch (bulkError) {
    // Some hosts/mocks only allow loading the item collection, then each paragraph's text.
    paragraphs.load("items");
    await context.sync();
    items = paragraphs.items || [];
    for (let index = 0; index < items.length; index += 1) {
      try { items[index].load("text"); }
      catch (error) { warnings.push(`paragraph ${index} load text: ${formatOfficeError(error)}`); }
    }
    await context.sync();
  }
  const mode = ["text", "structure", "full"].includes(input.mode) ? input.mode : "full";
  const total = items.length;
  const startIndex = input.startIndex !== undefined ? Math.max(0, Math.min(total, Math.floor(Number(input.startIndex)))) : 0;
  const endIndex = input.endIndex !== undefined ? Math.max(startIndex - 1, Math.min(total - 1, Math.floor(Number(input.endIndex)))) : total - 1;
  let nonEmptyIndex = 0;
  const base = [];
  for (let index = 0; index < total; index += 1) {
    const text = items[index].text || "";
    const role = classifyParagraphRole(text, nonEmptyIndex, input);
    if (role !== "blank") nonEmptyIndex += 1;
    base.push({ index, text, role, container: null });
  }
  const selected = [];
  for (let index = startIndex; index <= endIndex; index += 1) selected.push(base[index]);
  // 容器上下文（是否在表格内）是版面级信息：字符格式回读正确不代表版面正确。
  // 典型事故是整篇报告被插进表格 A1 单元格后逐段"格式化成功"。
  if (selected.length && input.includeContainer !== false) {
    try {
      const containerByIndex = await probeWordParagraphContainers(context, items, selected.map((entry) => entry.index), warnings);
      for (const entry of selected) {
        const info = containerByIndex.get(entry.index);
        if (info) entry.container = info;
      }
    } catch (error) {
      warnings.push(`container readback: ${formatOfficeError(error)}`);
    }
  }
  const ranges = new Array(total).fill(null);
  // `fields` gates the load stage: only the property families this read actually asks for are
  // pulled from the host. A text-only read must not load style/font/paragraph properties.
  const plan = resolveWordParagraphFieldPlan(input.fields);
  if (mode === "structure" && selected.length && plan.style) {
    for (const entry of selected) {
      try { items[entry.index].load(["style", "styleBuiltIn"]); }
      catch (error) { warnings.push(`paragraph ${entry.index} load style: ${formatOfficeError(error)}`); }
    }
    await context.sync();
  } else if (mode === "full" && selected.length) {
    for (const entry of selected) ranges[entry.index] = safeLoadWordParagraphFormatting(items[entry.index], entry.index, warnings, plan);
    await context.sync();
  }
  const structures = selected.map((entry) => {
    const structure = buildWordParagraphStructure(entry, items[entry.index], ranges[entry.index], input, warnings, mode, plan);
    if (entry.container) {
      structure.container = entry.container.container;
      structure.insideTable = entry.container.insideTable;
      if (entry.container.tableIndex !== undefined) structure.tableIndex = entry.container.tableIndex;
      if (entry.container.tableRowCount !== undefined) structure.tableRowCount = entry.container.tableRowCount;
      if (entry.container.tableColumnCount !== undefined) structure.tableColumnCount = entry.container.tableColumnCount;
    }
    return structure;
  });
  const truncated = endIndex < total - 1;
  return {
    items, ranges, structures, warnings, mode, totalCount: total, base,
    startIndex, endIndex, truncated,
    nextStartIndex: truncated ? endIndex + 1 : null,
  };
}

// 探测若干段落是否位于表格内。返回 Map<index, containerInfo>：
//   { insideTable: boolean, container: "body"|"tableCell", tableIndex?, tableRowCount?, tableColumnCount? }
// 宿主不支持 parentTable 或属性缺失时降级为 insideTable:false + container:"unknown"，
// 调用方只在"确实探测到表格内"时才拒绝写入（兼容不支持该 API 的宿主与旧 mock）。
async function probeWordParagraphContainers(context, items, indexes, warnings = []) {
  const result = new Map();
  const wanted = [...new Set((Array.isArray(indexes) ? indexes : []).filter((index) => Number.isInteger(index) && items[index]))];
  if (!wanted.length) return result;
  const tablesByIndex = new Map();
  for (const index of wanted) {
    const paragraph = items[index];
    const table=paragraph?.parentTableOrNullObject ?? paragraph?.parentTable;
    if (!table || typeof table !== "object") {
      result.set(index, { insideTable: false, container: "unknown" });
      continue;
    }
    tablesByIndex.set(index,table);
    table.load("isNullObject");
  }
  await context.sync();
  const tableProxies = new Map();
  for (const index of wanted) {
    const table = tablesByIndex.get(index);
    if (!table || table.isNullObject !== false) {
      if (result.get(index)?.container !== "unknown") result.set(index, { insideTable: false, container: "body" });
      continue;
    }
    tableProxies.set(table, tableProxies.get(table) || []);
    tableProxies.get(table).push(index);
  }
  if (!tableProxies.size) return result;
  for (const table of tableProxies.keys()) table.load(["rowCount", "columnCount"]);
  let tableIndexByProxy = null;
  try {
    const tablesCollection = context.document.body.tables;
    tablesCollection.load("items");
    await context.sync();
    const itemsArray = tablesCollection.items || [];
    tableIndexByProxy = new Map();
    for (let position = 0; position < itemsArray.length; position += 1) tableIndexByProxy.set(itemsArray[position], position);
  } catch (error) {
    warnings.push(`container table index readback: ${formatOfficeError(error)}`);
    await context.sync();
  }
  for (const [table, ownerIndexes] of tableProxies) {
    const info = {
      insideTable: true,
      container: "tableCell",
      tableRowCount: safeReadWordProperty(table, "rowCount", warnings, "parentTable.rowCount"),
      tableColumnCount: safeReadWordProperty(table, "columnCount", warnings, "parentTable.columnCount"),
    };
    const tableIndex = tableIndexByProxy ? tableIndexByProxy.get(table) : undefined;
    if (tableIndex !== undefined) info.tableIndex = tableIndex;
    for (const index of ownerIndexes) result.set(index, { ...info });
  }
  return result;
}

// Only the public read path can use this shortcut; role/container/format
// consumers (including all write preflight) keep the full original reader.
async function wordReadTextPage(context, input, fields) {
  const range = input.target === "Selection" ? context.document.getSelection() : context.document.body;
  const paragraphs = range.paragraphs;
  paragraphs.load("items");
  await context.sync();
  const items = paragraphs.items || [];
  const total = items.length;
  const startIndex = input.startIndex !== undefined ? Math.max(0, Math.min(total, Math.floor(Number(input.startIndex)))) : 0;
  const endIndex = input.endIndex !== undefined ? Math.max(startIndex - 1, Math.min(total - 1, Math.floor(Number(input.endIndex)))) : total - 1;
  const needText = fields.includes("previewText") || (fields.includes("text") && input.includeText !== false);
  const selected = [];
  for (let index = startIndex; index <= endIndex; index += 1) {
    if (needText) items[index].load("text");
    selected.push(index);
  }
  if (needText && selected.length) await context.sync();
  const structures = selected.map(index => {
    const item = { index };
    if (needText) {
      const text = items[index].text;
      if (typeof text !== "string") throw new Error("Requested paragraph text unavailable");
      if (fields.includes("previewText")) item.previewText = previewText(text, input.maxTextLength || 120);
      if (fields.includes("text") && input.includeText !== false) item.text = text;
    }
    return item;
  });
  const truncated = endIndex < total - 1;
  return { structures, totalCount: total, startIndex, endIndex, truncated, nextStartIndex: truncated ? endIndex + 1 : null, warnings: [] };
}

async function wordReadDocumentStructure(input) {
  input = input || {};
  const mode = ["text", "structure", "full"].includes(input.mode) ? input.mode : "full";
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : null;
  return Word.run(async (context) => {
    const containerFields = new Set(["container", "insideTable", "tableIndex", "tableRowCount", "tableColumnCount"]);
    const includeContainer = input.includeContainer === true || (input.includeContainer !== false && (!fields || fields.some(field => containerFields.has(field))));
    const options = { preset: "news_article", detectHeadings: true, ...input, mode, includeContainer,
      ...(fields?.includes("text") && input.includeText === undefined ? { includeText: true } : {}) };
    const textPage = !includeContainer && fields?.every(field => ["index", "text", "previewText"].includes(field))
      && (input.startIndex !== undefined || input.endIndex !== undefined);
    let result;
    if (textPage) {
      try { result = await wordReadTextPage(context, options, fields); }
      catch { /* old hosts: preserve the existing full-load fallback */ }
    }
    if (!result) result = await loadWordParagraphStructures(context, options);
    const paragraphs = fields
      ? result.structures.map((item) => Object.fromEntries(fields.filter((field) => field in item).map((field) => [field, item[field]])))
      : result.structures;
    return {
      host: "Word",
      target: input.target || "Document",
      mode,
      paragraphCount: result.totalCount,
      returnedCount: paragraphs.length,
      startIndex: result.startIndex,
      endIndex: result.endIndex,
      truncated: result.truncated,
      nextStartIndex: result.nextStartIndex,
      paragraphs,
      warnings: result.warnings,
    };
  });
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
    const allowTableParagraph = options.allowTableParagraph === true;
    for (let index = 0; index < paragraphs.length; index += 1) {
      const paragraph = paragraphs[index];
      const before = beforeStructures[index] || { index, previewText: previewText(paragraph.text) };
      if (!allowTableParagraph && before.insideTable) {
        // 预设排版会加首行缩进/居中等版面属性，套到表格内段落通常毁版式：
        // 默认跳过并记录原因，allowTableParagraph:true 才处理。
        counts.blank += before.role === "blank" ? 1 : 0;
        paragraphResults.push({
          index,
          role: before.role,
          previewText: before.previewText,
          actions: [],
          ok: true,
          skipped: true,
          reason: "paragraph is inside a table cell; pass allowTableParagraph:true to apply the preset to it",
        });
        continue;
      }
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
  // Neighbour paragraphs are addressed by absolute index, so the upper bound must be the
  // document total — never the current window length, which would truncate neighbours when
  // the caller passed startIndex/endIndex.
  const requestedTotal = Number(input.totalCount);
  const totalCount = Number.isInteger(requestedTotal) && requestedTotal > 0
    ? Math.max(requestedTotal, structures.length)
    : structures.length;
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
        if (nextIndex < totalCount) selected.add(nextIndex);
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

async function wordStrictDocumentSnapshot(context){
  const body=context.document.body,paragraphs=body.paragraphs,tables=body.tables;
  if(!paragraphs||!tables||typeof paragraphs.load!=="function"||typeof tables.load!=="function")throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Native body paragraph/table collections unavailable.");
  paragraphs.load("items/text");tables.load("items");await context.sync();
  const items=paragraphs.items,tableItems=tables.items;
  if(!Array.isArray(items)||items.length>2000||items.some(p=>typeof p.text!=="string")||items.reduce((n,p)=>n+p.text.length,0)>200000||!Array.isArray(tableItems)||tableItems.length>50)throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Complete bounded body snapshot unavailable.");
  for(const table of tableItems)table.load(["rowCount","values"]);
  if(tableItems.length)await context.sync();
  const tableValues=tableItems.map(t=>{
    if(!Number.isInteger(t.rowCount)||!Array.isArray(t.values)||t.values.length!==t.rowCount||t.values.some(r=>!Array.isArray(r)||r.some(v=>typeof v!=="string")))throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Existing table value snapshot unavailable.");
    return {rowCount:t.rowCount,values:t.values.map(r=>r.slice())};
  });
  if(tableValues.reduce((n,t)=>n+t.values.reduce((m,r)=>m+r.length,0),0)>5000)throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Existing tables exceed verification budget.");
  return {items,texts:items.map(p=>p.text),tables:tableValues,tableItems};
}
async function wordStrictFormatTargets(context,snapshot,plan){
  const prepared=[];
  for(const target of plan.targets){
    const paragraph=snapshot.items[target.index];
    if(!paragraph||paragraph.text!==target.expectedText)throw wordBatchError("PLAN_PARAGRAPH_TARGET_CHANGED","Body paragraph index/exact text changed; nothing written.",{index:target.index,possiblyApplied:false});
    let container=null;
    if(snapshot.tables.length){
      container=paragraph.parentTableOrNullObject;
      if(!container||typeof container.load!=="function")throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Cannot prove paragraph outside existing tables.");
      container.load("isNullObject");
    }
    const pf=[...new Set(Object.keys(plan.format).filter(k=>!["fontSize","bold","italic"].includes(k)).map(k=>k==="firstLineIndentChars"?"firstLineIndent":k))];if(pf.length)paragraph.load(pf);
    const fontFields=Object.keys(plan.format).filter(k=>["fontSize","bold","italic"].includes(k)).map(k=>k==="fontSize"?"size":k);if(plan.format.firstLineIndentChars!==undefined&&!fontFields.includes("size"))fontFields.push("size");
    const font=fontFields.length?paragraph.getRange()?.font:null;
    if(fontFields.length&&(!font||typeof font.load!=="function"))throw wordBatchError("PLAN_PARAGRAPH_FORMAT_UNVERIFIABLE","Native paragraph font API unavailable.");
    if(font)font.load(fontFields);
    prepared.push({target,paragraph,font,container});
  }
  await context.sync();
  const align={left:"left",centered:"center",center:"center",right:"right",justified:"justify",justify:"justify"};
  for(const p of prepared){
    if(p.container&&p.container.isNullObject!==true)throw wordBatchError("PLAN_PARAGRAPH_TARGET_CHANGED","Paragraph container is inside a table or unavailable; no write.",{index:p.target.index,possiblyApplied:false});
    const actual={},expected={...plan.format};let indentVerification=null;
    if(expected.firstLineIndentChars!==undefined){const size=expected.fontSize??p.font.size;if(typeof size!=="number"||!Number.isFinite(size)||size<6||size>72)throw wordBatchError("PLAN_PARAGRAPH_FORMAT_UNVERIFIABLE","Actual font size unavailable for equivalent points.");indentVerification={unit:"equivalentPoints",requestedChars:expected.firstLineIndentChars,fontSize:size,requestedPoints:expected.firstLineIndentChars*size};expected.firstLineIndent=indentVerification.requestedPoints;delete expected.firstLineIndentChars;}
    for(const [key,value] of Object.entries(expected)){
      let v=key==="fontSize"?p.font.size:["bold","italic"].includes(key)?p.font[key]:p.paragraph[key];
      if(key==="alignment")v=align[String(v??"").toLowerCase()];
      if(v===undefined||v===null||v===""||typeof v!==typeof value||typeof v==="number"&&!Number.isFinite(v))throw wordBatchError("PLAN_PARAGRAPH_FORMAT_UNVERIFIABLE","Requested native format field unavailable.",{index:p.target.index,field:key});
      actual[key]=v;
    }p.actual=actual;p.expected=expected;p.indentVerification=indentVerification;
  }
  return prepared;
}
async function wordInsertTableVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,values=core.verifiedTableMatrix(input.values,input.valuesJson);
  if(input.location!=="DocumentEnd"||input.operationScope?.mode==="selection")throw wordBatchError("PLAN_TABLE_LOCATION_INVALID","Strict native insertion requires explicit DocumentEnd.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),body=context.document.body;
    if(typeof body.insertTable!=="function")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Native body insertion unavailable; no write.");
    const anchorIndex=before.texts.findLastIndex(x=>x!=="");
    const anchor=anchorIndex>=0?before.items[anchorIndex].getRange():null;
    if(anchor&&typeof anchor.compareLocationWith!=="function")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Native range location comparison unavailable; no write.");
    let attempted=false;
    try{
      attempted=true;body.insertTable(values.length,values[0].length,"End",values);
      await context.sync();
      const after=await wordStrictDocumentSnapshot(context),count=after.tables.length,actual=after.tables.at(-1);
      const otherTablesPreserved=count===before.tables.length+1&&JSON.stringify(after.tables.slice(0,-1))===JSON.stringify(before.tables);
      const valuesVerified=actual?.rowCount===values.length&&JSON.stringify(actual.values)===JSON.stringify(values);
      // Some Office builds include inserted cell paragraphs in Body.paragraphs,
      // others omit them. Accept the exact original prefix plus only table
      // values and optional final empty paragraph; never arbitrary new text.
      const prefix=after.texts.slice(0,before.texts.length),tail=after.texts.slice(before.texts.length);
      const expectedTail=values.flat();
      const tailOk=tail.length===0||JSON.stringify(tail)===JSON.stringify(expectedTail)||JSON.stringify(tail)===JSON.stringify([...expectedTail,""])||JSON.stringify(tail)===JSON.stringify([""]);
      const originalTextPreserved=JSON.stringify(prefix)===JSON.stringify(before.texts)&&tailOk;
      let positionVerified=false;
      if(anchorIndex<0)positionVerified=originalTextPreserved&&count===1;
      else if(originalTextPreserved){
        const last=after.tableItems.at(-1)?.getRange(),oldAnchor=after.items[anchorIndex]?.getRange();
        if(last&&oldAnchor&&typeof last.compareLocationWith==="function"){
          const relation=last.compareLocationWith(oldAnchor);await context.sync();
          positionVerified=["after","adjacentafter"].includes(String(relation.value||"").toLowerCase());
        }
      }
      const ok=otherTablesPreserved&&valuesVerified&&originalTextPreserved&&positionVerified;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,insertedTable:ok,tableIndex:count-1,indexBase:0,verification:{ok,status:ok?"passed":"mismatch",previousTables:before.tables.length,tableCount:count,rowCount:actual?.rowCount,columnCount:actual?.values?.[0]?.length,verifiedCells:valuesVerified?values.length*values[0].length:0,valuesVerified,positionVerified,originalTextPreserved,otherTablesPreserved},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"TABLE_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordInsertTableAtAnchorVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedAnchorTablePlan(input,"word");
  if(typeof Office.context?.requirements?.isSetSupported==="function"&&!Office.context.requirements.isSetSupported("WordApi","1.3"))throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","WordApi 1.3 required; no write.");
  return Word.run(async context=>{
    const before=await wordAnchorPlainSnapshot(context),anchor=before.items[plan.index],range=anchor?.getRange?.();
    if(!anchor||anchor.text!==plan.expectedText||typeof range?.insertTable!=="function"||typeof range.compareLocationWith!=="function")throw wordBatchError("PLAN_ANCHOR_CHANGED","Exact native anchor index/text/insert API mismatch; no write.");
    const offset=plan.index+(plan.position==="after"?1:0),prefix=before.texts.slice(0,offset),suffix=before.texts.slice(offset),flat=plan.values.flat();
    if(before.texts.length+flat.length+1>2000||before.texts.concat(flat).reduce((n,v)=>n+v.length+1,0)>200000)throw wordBatchError("PLAN_ANCHOR_UNVERIFIABLE","Expected body exceeds verification budget; no write.");
    let attempted=false;
    try{
      attempted=true;range.insertTable(plan.values.length,plan.values[0].length,plan.position==="before"?"Before":"After",plan.values);await context.sync();
      const after=await wordStrictDocumentSnapshot(context),actual=after.tables[0],native=after.tableItems[0]?.getRange?.();
      const valuesVerified=after.tables.length===1&&actual?.rowCount===plan.values.length&&JSON.stringify(actual.values)===JSON.stringify(plan.values);
      if(!native||typeof native.compareLocationWith!=="function")throw Error("Inserted native table position proof unavailable.");
      const relations=after.items.map(p=>{const r=p.getRange?.();if(typeof r?.compareLocationWith!=="function")throw Error("Native paragraph position proof unavailable.");return r.compareLocationWith(native);});await context.sync();
      const classify=result=>{const v=String(result?.value??"").toLowerCase();return ["before","adjacentbefore"].includes(v)?"before":["after","adjacentafter"].includes(v)?"after":["inside","insidestart","insideend","equal"].includes(v)?"inside":null;};
      const types=relations.map(classify),order={before:0,inside:1,after:2},nativeOrder=types.every((c,i)=>c&&(!i||order[c]>=order[types[i-1]]));
      const p=after.texts.filter((_,i)=>types[i]==="before"),q=after.texts.filter((_,i)=>types[i]==="after"),inner=after.texts.filter((_,i)=>types[i]==="inside");
      const prefixOk=JSON.stringify(p)===JSON.stringify(prefix),suffixOk=JSON.stringify(q)===JSON.stringify(suffix)||suffix.length===0&&JSON.stringify(q)===JSON.stringify([""]);
      const insideOk=inner.length===0||JSON.stringify(inner)===JSON.stringify(flat),originalTextPreserved=prefixOk&&suffixOk&&insideOk,positionVerified=nativeOrder&&originalTextPreserved;
      const ok=valuesVerified&&positionVerified;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,tableIndex:0,indexBase:0,verification:{ok,status:ok?"passed":"mismatch",anchorIndex:plan.index,position:plan.position,tableCount:after.tables.length,rowCount:actual?.rowCount,columnCount:actual?.values?.[0]?.length,verifiedCells:valuesVerified?flat.length:0,valuesVerified,positionVerified,originalTextPreserved,otherTablesPreserved:after.tables.length===1,boundaryProof:"native_range_relations"},...(!ok?{failure:{code:"TABLE_ANCHOR_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{}),timings:{totalMs:Date.now()-began}};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_ANCHOR_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordStrictTableStyleCells(context,table,plan){
  const cells=[],alignment={left:"left",centered:"center",center:"center",right:"right",justified:"justify",justify:"justify"};
  for(let r=0;r<plan.expectedValues.length;r++)for(let c=0;c<plan.expectedValues[0].length;c++){
    const cell=getWordTableCell(table,r,c),range=getWordTableCellRange(cell);
    if(!cell||!range)throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell range unavailable.");
    const expected=globalThis.ConnectorIncremental.verifiedTableCellStyle(plan.format,r,c);
    const fontFields=[];if(expected.fontSize!==undefined)fontFields.push("size");if(expected.headerBold!==undefined)fontFields.push("bold");
    const font=fontFields.length?range.font:null;
    if(fontFields.length){if(!font||typeof font.load!=="function")throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell font unavailable.");font.load(fontFields);}
    const paras=expected.cellAlignment!==undefined?range.paragraphs:null;
    if(expected.cellAlignment!==undefined){if(!paras||typeof paras.load!=="function")throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell paragraph alignment unavailable.");paras.load("items/alignment");}
    cells.push({r,c,font,paras,expected});
  }
  await context.sync();
  for(const cell of cells){
    const actual={};
    if(cell.expected.fontSize!==undefined){if(typeof cell.font.size!=="number"||!Number.isFinite(cell.font.size))throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native font size unreadable.");actual.fontSize=cell.font.size;}
    if(cell.expected.headerBold!==undefined){if(typeof cell.font.bold!=="boolean")throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native bold unreadable.");actual.headerBold=cell.font.bold;}
    if(cell.expected.cellAlignment!==undefined){
      if(!Array.isArray(cell.paras.items)||cell.paras.items.length!==1)throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Only single-paragraph cells are eligible for alignment.");
      const v=alignment[String(cell.paras.items[0].alignment??"").toLowerCase()];if(!v)throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native alignment unreadable.");actual.cellAlignment=v;
    }cell.actual=actual;
  }
  return cells;
}
async function wordReplaceTableValuesVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableReplacePlan(input,"word");
  if(input.operationScope?.mode==="selection")throw wordBatchError("PLAN_SCOPE_MISMATCH","Exact table scope required.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),table=before.tableItems[plan.index];
    if(!table||JSON.stringify(before.tables[plan.index].values)!==JSON.stringify(plan.before))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Exact table baselines differ; no write.");
    const original=plan.before.flat(),desired=plan.after.flat(),starts=[];
    for(let i=0;i+original.length<=before.texts.length;i++)if(original.every((v,j)=>before.texts[i+j]===v))starts.push(i);
    if(starts.length>1)throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Ambiguous original body paragraph sequence; no write.");
    const expectedTexts=starts.length?[...before.texts.slice(0,starts[0]),...desired,...before.texts.slice(starts[0]+original.length)]:before.texts;
    const prepared=[];
    for(const c of plan.changes){const cell=table.getCell(c.r,c.c);if(!cell||typeof cell.load!=="function")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Native table cell unavailable.");cell.load("value");prepared.push({cell,c});}
    await context.sync();
    if(prepared.some(({cell,c})=>cell.value!==c.expected))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Exact native cell values differ; no write.");
    let attempted=false;
    try{
      for(const {cell,c} of prepared){attempted=true;cell.value=c.value;}await context.sync();
      const after=await wordStrictDocumentSnapshot(context),expectedTables=before.tables.map((t,i)=>i===plan.index?{...t,values:plan.after}:t);
      const valuesVerified=JSON.stringify(after.tables)===JSON.stringify(expectedTables),bodyPreserved=JSON.stringify(after.texts)===JSON.stringify(expectedTexts),ok=valuesVerified&&bodyPreserved;
      return {host:"Word",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",changedCells:plan.changes.length,verifiedChangedCells:valuesVerified?plan.changes.length:0,allCellsAndOtherTablesVerified:valuesVerified,originalTextOutsideTablePreserved:bodyPreserved,fullRunStyleCoverage:false},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_VALUE_WRITE_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_VALUE_WRITE_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
// Exact native table-axis insertion. A full body inventory and native range
// relations independently prove the original text and other table locations.
async function wordInsertTableAxesVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableInsertAxesPlan(input,"word");
  if(input.operationScope?.mode==="selection")throw wordBatchError("PLAN_SCOPE_MISMATCH","Exact table scope required.");
  if(typeof Office.context?.requirements?.isSetSupported==="function"&&!Office.context.requirements.isSetSupported("WordApi","1.3"))throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","WordApi 1.3 native axis insertion required; no write.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),table=before.tableItems[plan.index];
    if(!table||JSON.stringify(before.tables[plan.index].values)!==JSON.stringify(plan.before))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Exact table baseline differs; no write.");
    const snapshotProof=async(snapshot,values)=>{
      const t=snapshot.tableItems[plan.index],range=t?.getRange?.();
      if(!range||typeof range.getOoxml!=="function"||typeof range.compareLocationWith!=="function")throw Error("Native table range/XML unavailable.");
      const xml=range.getOoxml();
      const relations=snapshot.items.map(p=>{const r=p.getRange?.();if(typeof r?.compareLocationWith!=="function")throw Error("Native paragraph position unavailable.");return r.compareLocationWith(range);});
      const otherRelations=snapshot.tableItems.map((item,i)=>{if(i===plan.index)return null;const r=item.getRange?.();if(typeof r?.compareLocationWith!=="function")throw Error("Native other-table position unavailable.");return r.compareLocationWith(range);});
      await context.sync();
      if(!core.verifiedTableAxisXml(xml.value,values))throw Error("Single plain unmerged native table XML required.");
      const classify=result=>{const v=String(result?.value??"").toLowerCase();return ["before","adjacentbefore"].includes(v)?"before":["after","adjacentafter"].includes(v)?"after":["inside","insidestart","insideend","equal"].includes(v)?"inside":null;};
      const classes=relations.map(classify),others=otherRelations.map((r,i)=>i===plan.index?"target":classify(r));
      if(classes.some(c=>!c)||others.some((c,i)=>i!==plan.index&&c!==(i<plan.index?"before":"after")))throw Error("Overlapping, nested or unrelated native ranges unavailable for exact proof.");
      const order={before:0,inside:1,after:2};if(classes.some((c,i)=>i&&order[c]<order[classes[i-1]]))throw Error("Body paragraph order could not be proven.");
      const inner=snapshot.texts.filter((_,i)=>classes[i]==="inside");
      if(inner.length&&JSON.stringify(inner)!==JSON.stringify(values.flat()))throw Error("Native table paragraph sequence differs from full cell matrix.");
      return {prefix:snapshot.texts.filter((_,i)=>classes[i]==="before"),suffix:snapshot.texts.filter((_,i)=>classes[i]==="after"),otherRelations:others,bodyIncludesCells:inner.length>0};
    };
    let original;try{original=await snapshotProof(before,plan.before);}catch(error){throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE",error.message+" No write.");}
    const axisLength=plan.axis==="row"?plan.before.length:plan.before[0].length,append=plan.slot===axisLength;
    const method=plan.axis==="row"?append?"addRows":"insertRows":append?"addColumns":"insertColumns";
    const owner=append?table:table.getCell(plan.axis==="row"?plan.slot:0,plan.axis==="column"?plan.slot:0);
    if(!owner||typeof owner[method]!=="function")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Native table axis insertion unavailable; no write.");
    const blank=Array.from({length:plan.axis==="row"?plan.count:plan.before.length},()=>Array(plan.axis==="row"?plan.before[0].length:plan.count).fill(""));
    let attempted=false;
    try{
      attempted=true;owner[method](append?"End":"Before",plan.count,blank);await context.sync();
      const after=await wordStrictDocumentSnapshot(context),expected=before.tables.map((t,i)=>i===plan.index?{...t,rowCount:plan.after.length,values:plan.after}:t);
      const valuesOk=JSON.stringify(after.tables)===JSON.stringify(expected),now=await snapshotProof(after,plan.after);
      const outsideOk=JSON.stringify(original.prefix)===JSON.stringify(now.prefix)&&JSON.stringify(original.suffix)===JSON.stringify(now.suffix)&&original.bodyIncludesCells===now.bodyIncludesCells;
      const positions=JSON.stringify(original.otherRelations)===JSON.stringify(now.otherRelations),ok=valuesOk&&outsideOk&&positions;
      return {host:"Word",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",axis:plan.axis,insertIndex:plan.slot,insertedCount:ok?plan.count:0,rowCount:plan.after.length,columnCount:plan.after[0].length,blankCellsVerified:ok?plan.count*(plan.axis==="row"?plan.after[0].length:plan.after.length):0,allCellsAndOtherTablesVerified:valuesOk,originalTextOutsideTablePreserved:outsideOk,tableLocationsVerified:positions,rectangularXmlVerified:true,boundaryProof:"native_range_relations",fullRunStyleCoverage:false},...(!ok?{failure:{code:"TABLE_AXIS_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{}),timings:{totalMs:Date.now()-began}};
    }catch(error){return {host:"Word",tableIndex:plan.index,status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",insertedCount:0},failure:{code:"TABLE_AXIS_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordStrictReportLayout(context,table,plan,preflight=true){
  const core=globalThis.ConnectorIncremental,f=plan.format,checks=[],actions=[];
  const range=table.getRange();if(!range||typeof range.getOoxml!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native table OOXML unavailable; no advanced write.");
  const xmlResult=range.getOoxml();
  const prop=(owner,key,value,compare=(a,b)=>a===b)=>{if(!owner||typeof owner.load!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native table property unavailable: "+key);owner.load(key);actions.push(()=>{owner[key]=value;});checks.push({field:key,read:()=>owner[key],expected:value,compare});};
  const num=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=1;
  const color=(a,b)=>typeof a==="string"&&a.toUpperCase()===b.toUpperCase();
  const rows=plan.expectedValues.length,cols=plan.expectedValues[0].length;
  if(f.columnWidths){
    if(typeof table.autoFitBehavior!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Fixed native table layout unavailable.");
    actions.push(()=>table.autoFitBehavior("FixedSize"));prop(table,"width",f.columnWidths.reduce((a,b)=>a+b,0),num);
    for(let c=0;c<cols;c++)prop(table.getCell(0,c),"columnWidth",f.columnWidths[c],num);
    for(let r=1;r<rows;r++)for(let c=0;c<cols;c++){
      const cell=table.getCell(r,c);cell.load("columnWidth");checks.push({field:"columnWidth",row:r,column:c,read:()=>cell.columnWidth,expected:f.columnWidths[c],compare:num});
    }
  }
  if(f.border)for(const edge of ["Top","Left","Bottom","Right",...(rows>1?["InsideHorizontal"]:[]),...(cols>1?["InsideVertical"]:[])]){
    const border=table.getBorder(edge);prop(border,"type","Single",(a,b)=>String(a).toLowerCase()===b.toLowerCase());prop(border,"width",f.border.width,num);prop(border,"color",f.border.color,color);
  }
  if(f.headerFillColor)for(let c=0;c<cols;c++)prop(table.getCell(0,c),"shadingColor",f.headerFillColor,color);
  if(f.cellPadding)for(const [edge,value] of Object.entries(f.cellPadding)){
    const location=edge[0].toUpperCase()+edge.slice(1);
    for(const owner of [table,...Array.from({length:rows*cols},(_,i)=>table.getCell(Math.floor(i/cols),i%cols))]){
      if(typeof owner.getCellPadding!=="function"||typeof owner.setCellPadding!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native cell padding unavailable.");
      const result=owner.getCellPadding(location);actions.push(()=>owner.setCellPadding(location,value));checks.push({field:"padding."+edge,read:()=>result.value,expected:value,compare:num});
    }
  }
  if(f.rowHeights){
    if(Office.context?.requirements?.isSetSupported?.("WordApiDesktop","1.4")!==true||typeof table.rows?.getFirst!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native WordApiDesktop 1.4 TableRow.setHeight unavailable; no write.");
    let row=table.rows.getFirst();
    for(let r=0;r<rows;r++){
      const nativeRow=row,item=f.rowHeights[r];if(!nativeRow||typeof nativeRow.setHeight!=="function"||typeof nativeRow.load!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native row setter unavailable.");
      nativeRow.load("preferredHeight,rowIndex");
      actions.push(()=>nativeRow.setHeight(item.height,item.rule==="exactly"?"Exactly":"AtLeast"));
      checks.push({field:"rowHeight",row:r,read:()=>nativeRow.preferredHeight,expected:item.height,compare:num});
      checks.push({field:"rowIndex",row:r,read:()=>nativeRow.rowIndex,expected:r,compare:(a,b)=>a===b});
      if(r<rows-1){if(typeof nativeRow.getNext!=="function")throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native next row unavailable.");row=nativeRow.getNext();}
    }
  }
  if(f.headerRowCount!==undefined)prop(table,"headerRowCount",f.headerRowCount);
  await context.sync();
  const xml=core.verifiedTableLayoutXml(xmlResult.value,plan,preflight);
  if(preflight&&!xml.ok)throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native single rectangular table OOXML baseline unavailable or merged.",{xml});
  const native=checks.map(c=>{const actual=c.read();if(actual===undefined||actual===null||actual===""||typeof c.expected==="number"&&(typeof actual!=="number"||!Number.isFinite(actual)))throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native table layout field unreadable: "+c.field);return {field:c.field,expected:c.expected,actual,ok:c.compare(actual,c.expected)};});
  if(preflight&&native.some(c=>c.field==="rowIndex"&&!c.ok))throw wordBatchError("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native row index mismatch; no write.");
  return {apply:()=>{for(const action of actions)action();},verification:{ok:xml.ok&&native.every(c=>c.ok),native,xml}};
}
async function wordFormatTableCellsVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableTargetStylePlan(input,"word");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const inspect=async()=>{
      const snapshot=await wordStrictDocumentSnapshot(context),table=snapshot.tableItems[plan.index];
      if(!table||JSON.stringify(snapshot.tables[plan.index].values)!==JSON.stringify(plan.expectedValues))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Exact full table baseline differs; no write.");
      const tableRange=table.getRange();if(typeof tableRange?.getOoxml!=="function")throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native table OOXML unavailable.");
      const xmlResult=tableRange.getOoxml(),prepared=plan.positions.map(({r,c})=>{
        const cell=getWordTableCell(table,r,c),range=getWordTableCellRange(cell),font=range?.font,paras=range?.paragraphs;
        if(!font||typeof font.load!=="function"||!paras||typeof paras.load!=="function")throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native exact cell range/font/paragraph unavailable.");
        font.load(["size","bold","italic"]);paras.load("items/alignment");return {r,c,font,paras};
      });
      await context.sync();const xml=core.verifiedTableTargetXml(xmlResult.value,plan),align={left:"left",centered:"center",center:"center",right:"right",justified:"justify",justify:"justify"};
      for(const p of prepared){
        if(!Array.isArray(p.paras.items)||p.paras.items.length!==1||!Number.isFinite(p.font.size)||typeof p.font.bold!=="boolean"||typeof p.font.italic!=="boolean"||!align[String(p.paras.items[0].alignment).toLowerCase()])throw wordBatchError("PLAN_TABLE_FORMAT_UNVERIFIABLE","Only single-paragraph cells with native uniform/readable font and alignment supported.");
        p.actual={fontSize:p.font.size,bold:p.font.bold,italic:p.font.italic,alignment:align[String(p.paras.items[0].alignment).toLowerCase()]};
      }
      return {snapshot,xml,prepared};
    };
    const before=await inspect();let attempted=false;
    try{
      const align={left:"Left",center:"Centered",right:"Right",justify:"Justified"};
      for(const p of before.prepared){
        if(core.verifiedParagraphFormatsMatch(plan.format,p.actual))continue;
        attempted=true;if(plan.format.fontSize!==undefined)p.font.size=plan.format.fontSize;if(plan.format.bold!==undefined)p.font.bold=plan.format.bold;if(plan.format.italic!==undefined)p.font.italic=plan.format.italic;if(plan.format.alignment!==undefined)p.paras.items[0].alignment=align[plan.format.alignment];
      }
      if(attempted)await context.sync();
      const after=await inspect(),results=after.prepared.map((p,i)=>({row:p.r,column:p.c,actual:p.actual,ok:core.verifiedParagraphFormatsMatch({...before.prepared[i].actual,...plan.format},p.actual)}));
      const originalTextAndTableStructurePreserved=JSON.stringify(before.snapshot.texts)===JSON.stringify(after.snapshot.texts)&&JSON.stringify(before.snapshot.tables)===JSON.stringify(after.snapshot.tables);
      const otherCellsAndLayoutPreserved=JSON.stringify(before.xml)===JSON.stringify(after.xml);
      const ok=results.every(x=>x.ok)&&originalTextAndTableStructurePreserved&&otherCellsAndLayoutPreserved;
      return {host:"Word",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,changed:attempted,results,verification:{ok,status:ok?"passed":"mismatch",verifiedCells:results.filter(x=>x.ok).length,originalTextAndTableStructurePreserved,otherCellsAndLayoutPreserved},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_CELL_FORMAT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_CELL_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordFormatTableVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableStylePlan(input,"word");
  if(input.operationScope?.mode==="selection")throw wordBatchError("PLAN_SCOPE_MISMATCH","Strict native table formatting requires document scope.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_VERIFY_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),table=before.tableItems[plan.index];
    if(!table||JSON.stringify(before.tables[plan.index].values)!==JSON.stringify(plan.expectedValues))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Exact full table values mismatch; nothing written.");
    const cells=await wordStrictTableStyleCells(context,table,plan);
    const layout=plan.advanced?await wordStrictReportLayout(context,table,plan,true):null;
    let attempted=false;
    try{
      const alignment={left:"Left",center:"Centered",right:"Right",justify:"Justified"};
      if(layout){attempted=true;layout.apply();}
      for(const c of cells){
        attempted=true;if(c.expected.fontSize!==undefined)c.font.size=c.expected.fontSize;if(c.expected.headerBold!==undefined)c.font.bold=c.expected.headerBold;
        if(c.expected.cellAlignment!==undefined)c.paras.items[0].alignment=alignment[c.expected.cellAlignment];
      }
      await context.sync();
      const after=await wordStrictDocumentSnapshot(context),fresh=await wordStrictTableStyleCells(context,after.tableItems[plan.index],plan);
      const originalTextAndOtherTablesPreserved=JSON.stringify(before.texts)===JSON.stringify(after.texts)&&JSON.stringify(before.tables)===JSON.stringify(after.tables);
      const results=fresh.map(c=>({row:c.r,column:c.c,actual:c.actual,ok:core.verifiedParagraphFormatsMatch(c.expected,c.actual)}));
      const layoutVerification=layout?(await wordStrictReportLayout(context,after.tableItems[plan.index],plan,false)).verification:null;
      const ok=originalTextAndOtherTablesPreserved&&results.every(x=>x.ok)&&(!layout||layoutVerification.ok);
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,tableIndex:plan.index,results,verification:{ok,status:ok?"passed":"mismatch",verifiedCells:results.filter(x=>x.ok).length,originalTextAndOtherTablesPreserved,...(layout?{layout:layoutVerification}:{})},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_FORMAT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"TABLE_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordFormatParagraphsVerified(input={}){
  if(input.operationScope?.mode==="selection")throw wordBatchError("PLAN_SCOPE_MISMATCH","Exact body formatting requires document scope.");
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedParagraphFormatPlan(input,"word");
  return Word.run(async context=>{
    const mode=await readWordRevisionMode(context);
    if(String(mode).toLowerCase()!=="off")throw wordBatchError("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Verified format requires change tracking off.");
    const before=await wordStrictDocumentSnapshot(context),prepared=await wordStrictFormatTargets(context,before,plan);
    // All target text, containers, requested native properties are validated before any write.
    let attempted=false;
    try{
      const alignment={left:"Left",center:"Centered",right:"Right",justify:"Justified"};
      for(const p of prepared){
        const pf={};for(const [k,v] of Object.entries(p.expected))if(!["fontSize","bold","italic"].includes(k))pf[k]=k==="alignment"?alignment[v]:v;
        attempted=true;applyWordParagraphProperties(p.paragraph,pf);
        if(plan.format.fontSize!==undefined)p.font.size=plan.format.fontSize;
        if(plan.format.bold!==undefined)p.font.bold=plan.format.bold;
        if(plan.format.italic!==undefined)p.font.italic=plan.format.italic;
      }
      await context.sync();
      const after=await wordStrictDocumentSnapshot(context),actual=await wordStrictFormatTargets(context,after,plan);
      const unchanged=JSON.stringify(before.texts)===JSON.stringify(after.texts),tableUnchanged=JSON.stringify(before.tables)===JSON.stringify(after.tables);
      const results=actual.map(p=>({index:p.target.index,actual:p.actual,ok:core.verifiedParagraphFormatsMatch(p.expected,p.actual),...(p.indentVerification?{indentVerification:p.indentVerification}:{})}));
      const ok=results.every(r=>r.ok)&&unchanged&&tableUnchanged;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,results,verification:{ok,status:ok?"passed":"mismatch",expectedTargets:plan.targets.length,verifiedTargets:results.filter(x=>x.ok).length,originalTextPreserved:unchanged,tableStructurePreserved:tableUnchanged},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"PARAGRAPH_FORMAT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
    }catch(error){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"PARAGRAPH_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  });
}
async function wordFormatParagraphs(input) {
  return Word.run(async (context) => {
    const options = { target: "Document", includeText: true, detectHeadings: true, ...(input || {}) };
    // First read only text/roles, then load paragraph formatting for the targets that will actually be edited.
    const { items, structures, warnings, totalCount } = await loadWordParagraphStructures(context, { ...options, mode: "text" });
    const targetIndexes = buildParagraphTargetIndexes(structures, { ...options, totalCount });
    // structures is the returned window, so look entries up by absolute index.
    const structureByIndex = new Map(structures.map((item) => [item.index, item]));
    const structureAt = (index) => structureByIndex.get(index);
    // 按索引写入前先确认容器与文本前置条件：
    //   1) 表格内段落默认拒绝编辑（历史事故：整篇报告被追加进表格 A1 单元格）；
    //   2) expectedTexts 不匹配时拒绝写入，避免序号漂移后改错段落。
    const containers = options.includeContainer === false
      ? null
      : await probeWordParagraphContainers(context, items, targetIndexes, warnings);
    const allowTableParagraph = options.allowTableParagraph === true;
    const expectedTexts = new Map(Object.entries(options.expectedTexts && typeof options.expectedTexts === "object" ? options.expectedTexts : {})
      .map(([key, value]) => [Number(key), String(value)]));
    const normalizeExpected = (value) => String(value || "").replace(/\r\n/g, "\n").trim();
    const ranges = new Array(items.length).fill(null);
    for (const index of targetIndexes) {
      if (!items[index]) continue;
      const container = containers ? containers.get(index) : null;
      if (container?.insideTable && !allowTableParagraph) continue;
      const expected = expectedTexts.get(index);
      if (expected !== undefined && normalizeExpected(expected) !== normalizeExpected(items[index].text)) continue;
      ranges[index] = safeLoadWordParagraphFormatting(items[index], index, warnings);
    }
    if (targetIndexes.length) await context.sync();
    const results = [];
    for (const index of targetIndexes) {
      const paragraph = items[index];
      if (!paragraph) {
        results.push({ index, ok: false, error: "paragraph index out of range", actions: [] });
        continue;
      }
      const container = containers ? containers.get(index) : null;
      if (container?.insideTable && !allowTableParagraph) {
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
          container: container,
          actions: [],
          ok: false,
          skipped: true,
          error: "paragraph is inside a table cell; pass allowTableParagraph:true to edit it (inserting long text into a cell usually breaks the layout)",
        });
        continue;
      }
      const expected = expectedTexts.get(index);
      if (expected !== undefined && normalizeExpected(expected) !== normalizeExpected(paragraph.text)) {
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
          actions: [],
          ok: false,
          skipped: true,
          error: `expectedText mismatch: paragraph text does not match the provided expectedTexts[${index}]`,
        });
        continue;
      }
      try {
        const actions = applyWordParagraphEdit(paragraph, ranges[index], options, warnings, index);
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
          actions,
          ok: true,
        });
      } catch (error) {
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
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

async function wordApplyStyleVerified(input={}) {
  const started=Date.now(),plan=globalThis.ConnectorIncremental.verifiedApplyStylePlan(input,"word");
  return Word.run(async context=>{
    const snapshot=async()=>{
      if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Change tracking must be off.");
      const doc=context.document,body=doc.body;
      if(typeof doc.getStyles!=="function"||typeof body?.getOoxml!=="function")throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Native style inventory and body OOXML proof unavailable.");
      const styles=doc.getStyles();if(typeof styles?.load!=="function"||typeof styles.getByNameOrNullObject!=="function")throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","WordApi 1.5 style inventory unavailable.");
      const chosen=styles.getByNameOrNullObject(plan.styleName);if(!chosen||typeof chosen.load!=="function")throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Native style lookup unavailable.");
      chosen.load("isNullObject,nameLocal,type");styles.load("items/nameLocal,items/type");const packed=body.getOoxml();
      const state=await wordStrictDocumentSnapshot(context);
      if(state.items.length>500||state.items.some(p=>typeof p.load!=="function"))throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Complete body style proof exceeds 500 paragraphs or is unavailable.");
      for(const p of state.items)p.load("style");
      const anchor=state.items[plan.index];if(!anchor||anchor.text!==plan.expectedText)throw wordBatchError("PLAN_STYLE_TARGET_CHANGED","Exact native paragraph index/text changed; nothing written.");
      let container=null;if(state.tables.length){container=anchor.parentTableOrNullObject;if(!container||typeof container.load!=="function")throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Native target paragraph container unavailable.");container.load("isNullObject");}
      await context.sync();
      if(container&&container.isNullObject!==true)throw wordBatchError("PLAN_STYLE_TARGET_CHANGED","Target must be outside a table.");
      const xml=packed.value,bodies=typeof xml==="string"&&xml.length<=2000000?xml.match(/<w:body\b[^>]*>[\s\S]*?<\/w:body>/g)||[]:[];
      if(bodies.length!==1||!/(?:xmlns:w\s*=\s*["']http:\/\/schemas.openxmlformats.org\/wordprocessingml\/2006\/main["'])/.test(xml)||/<w:(?:ins|del|moveFrom|moveTo|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd|[A-Za-z]+PrChange|cellIns|cellDel|cellMerge|customXmlInsRangeStart|customXmlDelRangeStart)\b/.test(bodies[0]))throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Native body revision proof unavailable or tracked revisions present.");
      const inventory=styles.items;if(chosen.isNullObject!==false||chosen.nameLocal!==plan.styleName||chosen.type!=="Paragraph"||!Array.isArray(inventory)||!inventory.length||inventory.length>1000||inventory.some(s=>typeof s.nameLocal!=="string"||!s.nameLocal.length||typeof s.type!=="string"||!s.type.length)||inventory.filter(s=>s.nameLocal===plan.styleName&&s.type==="Paragraph").length!==1)throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Only one exact existing localized paragraph style supported.");
      const identities=state.items.map(p=>p.style);if(identities.some(s=>typeof s!=="string"||!s.length))throw wordBatchError("PLAN_STYLE_UNVERIFIABLE","Native style identity unreadable.");
      return {...state,anchor,identities,inventory:inventory.map(s=>[s.nameLocal,s.type]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)))};
    };
    const before=await snapshot();let attempted=false;
    try{
      if(before.identities[plan.offset]!==plan.styleName){attempted=true;before.anchor.style=plan.styleName;await context.sync();}
      const after=await snapshot(),targetStyle=after.identities[plan.offset],otherStyles=before.identities.every((s,i)=>i===plan.offset||s===after.identities[i]);
      const unchanged=JSON.stringify(before.texts)===JSON.stringify(after.texts)&&JSON.stringify(before.tables)===JSON.stringify(after.tables),inventoryPreserved=JSON.stringify(before.inventory)===JSON.stringify(after.inventory),ok=targetStyle===plan.styleName&&otherStyles&&unchanged&&inventoryPreserved;
      return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,index:plan.index,styleName:targetStyle,verification:{ok,status:ok?"passed":"mismatch",styleIdentityVerified:targetStyle===plan.styleName,otherParagraphStylesPreserved:otherStyles,originalTextAndTablesPreserved:unchanged,nativeStyleInventoryPreserved:inventoryPreserved,globalStyleDefinitionSetterCalled:false},timings:{totalMs:Date.now()-started},...(!ok?{failure:{code:"STYLE_VERIFY_MISMATCH",possiblyApplied:attempted,replay:false,message:"Native style or control snapshot differs; inspect before further action."}}:{})};
    }catch(e){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"STYLE_VERIFY_UNAVAILABLE",possiblyApplied:attempted,replay:false,message:e.message},timings:{totalMs:Date.now()-started}};}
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

// 显式落盘：Word JS API 的 document.save() 只在支持它的宿主上可用（WordApiDesktop 等）。
// 不可用时明确报错而不是假装保存成功——调用方（报告生成流程）依赖 saved:true 判断是否已写入磁盘。
async function wordSaveDocument(input = {}) {
  return Word.run(async (context) => {
    const document = context.document;
    if (typeof document.save !== "function") {
      const error = new Error("Word document.save() is unavailable in this Office host; ask the user to save manually (Ctrl+S / Cmd+S).");
      error.code = "SAVE_UNSUPPORTED";
      throw error;
    }
    document.save();
    await context.sync();
    const identity = await readDocumentIdentity();
    return {
      host: "Word",
      saved: true,
      documentKey: `Word::${identity.url || identity.fullPath || identity.name || ""}`,
      name: identity.name,
      url: identity.url,
      fullPath: identity.fullPath,
      warnings: Array.isArray(input.warnings) ? input.warnings : [],
    };
  });
}

const WORD_OVERLAP_PAIR_LIMIT = 4000;
const WORD_SEARCH_COMPLETENESS_LIMIT = 1000;
const WORD_LOCATION_RELATIONS = new Set([
  "Before",
  "After",
  "Equal",
  "Contains",
  "Inside",
  "Overlaps",
  "AdjacentBefore",
  "AdjacentAfter",
  "Unrelated",
]);
const WORD_OVERLAPPING_RELATIONS = new Set(["Equal", "Contains", "Inside", "Overlaps"]);

function wordBatchError(code, message, details = null) {
  const error = new Error(message);
  error.code = code;
  if (details) error.details = details;
  return error;
}

function isWordOverlappingRelation(relation) {
  return WORD_OVERLAPPING_RELATIONS.has(String(relation));
}

function countWordNeedleOccurrences(haystack, needle, options = {}) {
  const text = String(haystack ?? "");
  const target = String(needle ?? "");
  if (!target) return 0;
  const source = options.matchCase ? text : text.toLowerCase();
  const pattern = options.matchCase ? target : target.toLowerCase();
  const isWordChar = (char) => /[0-9A-Za-z_]/.test(char);
  let count = 0;
  let index = source.indexOf(pattern);
  while (index >= 0) {
    if (!options.matchWholeWord) {
      count += 1;
    } else {
      const before = index > 0 ? source[index - 1] : "";
      const afterIndex = index + pattern.length;
      const after = afterIndex < source.length ? source[afterIndex] : "";
      if (!isWordChar(before) && !isWordChar(after)) count += 1;
    }
    index = source.indexOf(pattern, index + 1);
  }
  return count;
}

function normalizeWordPositiveInteger(value, field) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric) || !Number.isInteger(numeric) || numeric < 1) {
    throw wordBatchError("INVALID_ARGUMENT", `${field} 必须是正整数。`, { field, value });
  }
  return numeric;
}

// 能力检查不能用 hasOwnProperty（Office 代理对象没有自有属性）：
// 只能尝试 load + sync，抛错即视为宿主不支持修订模式。
async function readWordRevisionMode(context) {
  try {
    context.document.load("changeTrackingMode");
    await context.sync();
  } catch (error) {
    throw wordBatchError(
      "REVISION_MODE_UNSUPPORTED",
      `宿主不支持修订模式（changeTrackingMode 无法加载或同步）：${formatOfficeError(error)}`,
    );
  }
  let mode;
  try {
    mode = context.document.changeTrackingMode;
  } catch (error) {
    throw wordBatchError("REVISION_MODE_UNSUPPORTED", `修订模式读回失败：${formatOfficeError(error)}`);
  }
  if (typeof mode !== "string" || !mode) {
    throw wordBatchError("REVISION_MODE_UNSUPPORTED", `修订模式读回不可确认：${String(mode)}`);
  }
  return mode;
}

// 默认继承用户当前修订模式；只有显式要求修订且当前未开启时，才按授权设置并回读确认。
async function authorizeWordRevisionMode(context, revision, wantsTracking) {
  revision.originalMode = await readWordRevisionMode(context);
  revision.mode = revision.originalMode;
  revision.tracking = revision.originalMode !== "Off";
  if (wantsTracking !== true || revision.tracking) return revision;
  revision.attemptedChange = true;
  try {
    context.document.changeTrackingMode = "TrackAll";
    await context.sync();
  } catch (error) {
    throw wordBatchError(
      "REVISION_MODE_SET_FAILED",
      `无法按授权开启修订（changeTrackingMode=TrackAll）：${formatOfficeError(error)}`,
    );
  }
  const confirmed = await readWordRevisionMode(context);
  if (confirmed !== "TrackAll") {
    throw wordBatchError(
      "REVISION_MODE_CONFIRM_FAILED",
      `修订开启未确认：期望 TrackAll，实际 ${confirmed}；整批未写入。`,
      { expected: "TrackAll", actual: confirmed },
    );
  }
  revision.changed = true;
  revision.mode = confirmed;
  revision.tracking = true;
  return revision;
}

async function restoreWordRevisionMode(context, revision) {
  if (!revision?.attemptedChange) return null;
  try {
    context.document.changeTrackingMode = revision.originalMode;
    await context.sync();
    const confirmed = await readWordRevisionMode(context);
    if (confirmed !== revision.originalMode) {
      return {
        ok: false,
        expected: revision.originalMode,
        actual: confirmed,
        error: {
          code: "REVISION_MODE_RESTORE_MISMATCH",
          message: `修订模式恢复未确认：期望 ${revision.originalMode}，实际 ${confirmed}。`,
        },
      };
    }
    return { ok: true, restoredMode: confirmed };
  } catch (error) {
    return {
      ok: false,
      error: { code: error?.code || "REVISION_MODE_RESTORE_FAILED", message: formatOfficeError(error) },
    };
  }
}

// 交叠判定必须用宿主位置关系（compareLocationWith / Word.LocationRelation），
// 不得退回按查找词或 replaceText.includes 判断。
async function assertWordTargetsNotOverlapping(context, targetRanges) {
  const ranges = targetRanges.filter(Boolean);
  const pairCount = (ranges.length * (ranges.length - 1)) / 2;
  if (pairCount === 0) return { pairCount: 0, compared: 0 };
  if (pairCount > WORD_OVERLAP_PAIR_LIMIT) {
    throw wordBatchError(
      "OVERLAP_CHECK_LIMIT_EXCEEDED",
      `目标对数量 ${pairCount} 超过可靠判定上限 ${WORD_OVERLAP_PAIR_LIMIT}，无法证明互不交叠；整批未写入。`,
      { pairCount, limit: WORD_OVERLAP_PAIR_LIMIT },
    );
  }
  const pairs = [];
  for (let left = 0; left < ranges.length; left += 1) {
    for (let right = left + 1; right < ranges.length; right += 1) {
      let relation;
      try {
        relation = ranges[left].compareLocationWith(ranges[right]);
      } catch (error) {
        throw wordBatchError(
          "OVERLAP_CHECK_UNSUPPORTED",
          `宿主不支持 compareLocationWith，无法可靠判定交叠；整批未写入：${formatOfficeError(error)}`,
        );
      }
      if (relation && typeof relation === "object" && typeof relation.load === "function") {
        try {
          relation.load("value");
        } catch {
          // ClientResult 形态：无需 load，sync 后直接读 value。
        }
      }
      pairs.push({ left, right, relation });
    }
  }
  await context.sync();
  for (const pair of pairs) {
    let value;
    try {
      value = typeof pair.relation === "string" ? pair.relation : pair.relation?.value;
    } catch (error) {
      throw wordBatchError(
        "OVERLAP_CHECK_UNSUPPORTED",
        `位置关系读回失败，无法可靠判定交叠；整批未写入：${formatOfficeError(error)}`,
      );
    }
    if (typeof value !== "string" || !WORD_LOCATION_RELATIONS.has(value)) {
      throw wordBatchError(
        "OVERLAP_CHECK_UNSUPPORTED",
        `位置关系读回不可确认（${String(value)}），无法可靠判定交叠；整批未写入。`,
        { relation: value === undefined ? null : value },
      );
    }
    if (isWordOverlappingRelation(value)) {
      throw wordBatchError(
        "OVERLAPPING_BATCH_TARGET",
        `目标范围存在交叠（位置关系 ${value}）；整批未写入。`,
        { relation: value, left: pair.left, right: pair.right },
      );
    }
  }
  return { pairCount, compared: pairs.length };
}

// 末验：每个目标读回完整替换文 + 每个 item 重新 search 原词复核剩余命中数。
// 读回不可得/不可确认一律记 unknown，整批 ok:false，绝不自动重试。
async function verifyWordReplacementRecords(context, records, trackingEnabled) {
  const groups = new Map();
  for (const record of records) {
    const key = String(record.itemIndex);
    if (!groups.has(key)) {
      groups.set(key, {
        itemIndex: record.itemIndex,
        opId: record.opId,
        needle: record.needle,
        options: record.options || {},
        matchedCount: record.matchedCount,
        replacedCount: 0,
        replaceText: record.replaceText,
      });
    }
    groups.get(key).replacedCount += 1;
  }
  const loadErrors = new Map();
  for (const record of records) {
    try {
      record.range.load("text");
    } catch (error) {
      loadErrors.set(record, formatOfficeError(error));
    }
  }
  const rechecks = [];
  for (const group of groups.values()) {
    let collection = null;
    try {
      collection = context.document.body.search(group.needle, searchOptions(group.options));
      collection.load("items");
    } catch (error) {
      loadErrors.set(group, formatOfficeError(error));
    }
    rechecks.push({ group, collection });
  }
  await context.sync();

  const diffs = [];
  const pushDiff = (diff) => {
    if (diffs.length < 20) diffs.push(diff);
  };
  let checkedCount = 0;
  let mismatchCount = 0;
  let unknownCount = 0;

  for (const record of records) {
    if (loadErrors.has(record)) {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: loadErrors.get(record),
      });
      continue;
    }
    let actual;
    try {
      actual = record.range.text;
    } catch (error) {
      actual = undefined;
      loadErrors.set(record, formatOfficeError(error));
    }
    if (typeof actual !== "string") {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: loadErrors.get(record) || "写后文本读回不可确认",
      });
      continue;
    }
    checkedCount += 1;
    if (actual === record.replaceText) continue;
    if (trackingEnabled) {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: "修订开启时读回文本与完整替换文不一致，无法确认最终可见视图",
        expected: record.replaceText,
        actual: actual.slice(0, 200),
      });
    } else {
      mismatchCount += 1;
      pushDiff({
        kind: "text",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        expected: record.replaceText,
        actual: actual.slice(0, 200),
      });
    }
  }

  const itemChecks = [];
  for (const { group, collection } of rechecks) {
    const introduced = countWordNeedleOccurrences(group.replaceText, group.needle, group.options);
    const expectedRemaining = group.matchedCount - group.replacedCount + introduced * group.replacedCount;
    let actualRemaining = null;
    let reason = loadErrors.get(group) || null;
    if (collection) {
      try {
        actualRemaining = (collection.items || []).length;
      } catch (error) {
        reason = reason || formatOfficeError(error);
        actualRemaining = null;
      }
    }
    let status;
    if (actualRemaining === null) {
      unknownCount += 1;
      status = "unknown";
      pushDiff({
        kind: "unknown",
        scope: "remaining",
        itemIndex: group.itemIndex,
        opId: group.opId,
        reason: reason || "重新查找剩余命中数不可确认",
      });
    } else if (actualRemaining !== expectedRemaining) {
      mismatchCount += 1;
      status = "mismatch";
      pushDiff({
        kind: "remaining",
        scope: "item",
        itemIndex: group.itemIndex,
        opId: group.opId,
        expected: expectedRemaining,
        actual: actualRemaining,
      });
    } else {
      status = "passed";
    }
    itemChecks.push({
      index: group.itemIndex,
      opId: group.opId,
      needle: group.needle,
      matchedCount: group.matchedCount,
      replacedCount: group.replacedCount,
      expectedRemaining,
      actualRemaining,
      status,
    });
  }

  const status = unknownCount > 0 ? "unknown" : mismatchCount > 0 ? "mismatch" : "passed";
  return {
    status,
    ok: status === "passed",
    expectedCount: records.length,
    checkedCount,
    mismatchCount,
    unknownCount,
    itemChecks,
    diffs,
    truncated: mismatchCount + unknownCount > diffs.length,
  };
}

function wordVerificationUnavailable(records, error) {
  return {
    status: "unknown",
    ok: false,
    expectedCount: records.length,
    checkedCount: 0,
    mismatchCount: 0,
    unknownCount: records.length,
    itemChecks: [],
    diffs: [],
    truncated: false,
    error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error) },
  };
}

function createWordRevisionState() {
  return { originalMode: null, changed: false, attemptedChange: false, mode: null, tracking: false };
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

async function wordAddCommentsVerified(input={}){
  const fail=(m,possiblyApplied=false)=>{throw wordBatchError("COMMENT_UNVERIFIED",m,{possiblyApplied});},items=input.items;
  if(!Array.isArray(items)||!items.length||items.length>20||items.some(x=>!x||typeof x.expectedText!=="string"||!x.expectedText.length||x.expectedText.length>500||typeof x.text!=="string"||!x.text.trim()||x.text.length>1000||Object.keys(x).some(k=>!["expectedText","text"].includes(k)))||new Set(items.map(x=>x.expectedText)).size!==items.length)fail("1–20 exact unique body anchor texts and comments required.");
  return Word.run(async context=>{
    const before=await wordStrictDocumentSnapshot(context),body=context.document.body,comments=context.document.comments;
    if(!comments||typeof comments.load!=="function"||typeof body.search!=="function")fail("Native comment inventory or search unavailable.");
    const inventory=async()=>{comments.load("items/id,items/content");await context.sync();if(!Array.isArray(comments.items)||comments.items.length>200)throw Error("Native comment inventory unavailable.");const out=comments.items.map(c=>{const range=c.getRange();range.load("text");return {c,range}});await context.sync();return out.map(({c,range})=>{if(typeof c.id!=="string"||typeof c.content!=="string"||typeof range.text!=="string")throw Error("Native comment content/anchor unavailable.");return {id:c.id,text:c.content,anchor:range.text,range};});};
    let prior=await inventory();const targets=[];
    for(const x of items){const matches=body.search(x.expectedText,{matchCase:true,matchWholeWord:false,matchWildcards:false});matches.load("items/text");await context.sync();const exact=matches.items.filter(r=>r.text===x.expectedText);if(exact.length!==1||typeof exact[0].insertComment!=="function"||typeof exact[0].compareLocationWith!=="function")fail("Native exact unique comment anchor unavailable.");if(prior.some(c=>c.anchor===x.expectedText&&c.text===x.text))fail("Identical existing comment; no duplicate.");targets.push({x,range:exact[0]});}
    const relations=[];for(let i=0;i<targets.length;i++)for(let j=i+1;j<targets.length;j++)relations.push(targets[i].range.compareLocationWith(targets[j].range));if(relations.length)await context.sync();
    if(relations.some(r=>!["before","after","adjacentbefore","adjacentafter"].includes(String(r.value).toLowerCase())))fail("Native comment targets overlap or relation unproven.");
    const serial=entries=>entries.map(({id,text,anchor})=>({id,text,anchor})),results=[];
    try{for(const {x,range} of targets){range.insertComment(x.text);await context.sync();const after=await inventory(),ids=new Set(prior.map(c=>c.id)),added=after.filter(c=>!ids.has(c.id));
      if(added.length!==1||after.length!==prior.length+1||added[0].text!==x.text||added[0].anchor!==x.expectedText||JSON.stringify(serial(after.filter(c=>ids.has(c.id))))!==JSON.stringify(serial(prior)))throw Error("Native comment contents/previous inventory differ.");
      const relation=added[0].range.compareLocationWith(range);await context.sync();if(String(relation.value).toLowerCase()!=="equal")throw Error("Native comment anchor location differs.");
      prior=after;results.push({commentId:added[0].id,verified:true});
    }const final=await wordStrictDocumentSnapshot(context),ok=JSON.stringify(before.texts)===JSON.stringify(final.texts)&&JSON.stringify(before.tables)===JSON.stringify(final.tables);
    return {host:"Word",status:ok?"completed":"stopped",blocksOk:ok,results,verification:{ok,status:ok?"passed":"mismatch",verifiedComments:results.length,originalTextAndTablesPreserved:ok,previousCommentsPreserved:true},...(!ok?{failure:{code:"COMMENT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
    }catch(e){return {host:"Word",status:"stopped",blocksOk:false,results,verification:{ok:false,status:"unknown",verifiedComments:results.length},failure:{code:"COMMENT_UNVERIFIED",message:e.message,possiblyApplied:true,replay:false}};}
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
  const started = Date.now();
  const request = input || {};
  return Word.run(async (context) => {
    const warnings = [];
    const revision = createWordRevisionState();
    let revisionRestore = null;
    let result = null;
    let failure = null;
    try {
      if (!context.document.body || typeof context.document.body.search !== "function") {
        throw wordBatchError("WORD_SEARCH_UNAVAILABLE", "Word search API is unavailable in this host.");
      }
      const ranges = await findWordTextRanges(context, request);
      if (!ranges.length) {
        throw wordBatchError("NO_MATCH", "No match found for the requested text; nothing was written.", {
          findText: String(request.text || request.findText || ""),
        });
      }
      let targets = ranges;
      if (request.maxReplacements !== undefined && request.maxReplacements !== null) {
        targets = ranges.slice(0, normalizeWordPositiveInteger(request.maxReplacements, "maxReplacements"));
      }
      const overlap = await assertWordTargetsNotOverlapping(context, targets);
      await authorizeWordRevisionMode(context, revision, request.trackRevisions === true);
      const needle = String(request.text || request.findText || "").trim();
      const replaceText = String(request.replaceText ?? "");
      const options = { matchCase: Boolean(request.matchCase), matchWholeWord: Boolean(request.matchWholeWord) };
      const applied = targets.map((range, index) => {
        const beforeText = range.text || "";
        range.insertText(replaceText, Word.InsertLocation.replace);
        return {
          itemIndex: 0,
          index,
          opId: request.opId,
          needle,
          range,
          beforeText,
          replaceText,
          matchedCount: ranges.length,
          options,
        };
      });
      await context.sync();
      let verification;
      try {
        verification = await verifyWordReplacementRecords(context, applied, revision.tracking);
      } catch (error) {
        verification = wordVerificationUnavailable(applied, error);
      }
      result = {
        host: "Word",
        matchedCount: ranges.length,
        changedCount: applied.length,
        changes: applied.map((record, index) => ({
          index,
          beforeText: record.beforeText,
          afterText: record.replaceText,
          previewText: previewText(record.beforeText, 160),
        })),
        verification,
        ok: verification.ok,
        blocksOk: verification.ok && applied.length > 0,
        overlapCheck: overlap,
        revision: { originalMode: revision.originalMode, mode: revision.mode, changed: revision.changed },
        warnings,
        timings: { totalMs: Date.now() - started },
      };
    } catch (error) {
      failure = error;
    } finally {
      if (revision.attemptedChange) revisionRestore = await restoreWordRevisionMode(context, revision);
    }
    if (failure) {
      if (revisionRestore) failure.revisionRestore = revisionRestore;
      throw failure;
    }
    if (revisionRestore) {
      result.revisionRestore = revisionRestore;
      if (!revisionRestore.ok) {
        result.ok = false;
        result.blocksOk = false;
      }
    }
    return result;
  });
}

async function wordReplaceTextBatch(input = {}, control = null) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) {
    throw wordBatchError("INVALID_ARGUMENT", "items is required and must contain at least one replacement.");
  }
  const verify = input.verifyAfterBatch !== false;
  const wantsTracking = input.trackRevisions === true;
  return Word.run(async (context) => {
    const warnings = [];
    const revision = createWordRevisionState();
    let revisionRestore = null;
    let result = null;
    let failure = null;
    try {
      if (!context.document.body || typeof context.document.body.search !== "function") {
        throw wordBatchError("WORD_SEARCH_UNAVAILABLE", "Word search API is unavailable in this host.");
      }
      const normalized = items.map((item, itemIndex) => {
        const findText = String(item?.findText ?? "");
        if (!findText.trim()) {
          throw wordBatchError("INVALID_ARGUMENT", `items[${itemIndex}].findText is required.`, { itemIndex });
        }
        return {
          itemIndex, opId: item?.opId, findText, needle: findText.trim(), replaceText: String(item?.replaceText ?? ""),
          occurrence: item?.occurrence, maxReplacements: item?.maxReplacements, expectedCount: item?.expectedCount,
          matchCase: Boolean(item?.matchCase), matchWholeWord: Boolean(item?.matchWholeWord),
        };
      });
      // Guard duplicate targets and chained replacements before any write is queued.
      const targetKeys = new Map();
      for (const item of normalized) {
        const key = `${item.matchCase ? "c" : "i"}:${item.matchWholeWord ? "w" : ""}:${item.needle}`;
        const wantsAll = item.occurrence === undefined || item.occurrence === null || item.occurrence === "all";
        const prior = targetKeys.get(key);
        if (prior === true || (prior && item.occurrence === prior)) {
          throw wordBatchError(
            "DUPLICATE_BATCH_TARGET",
            `Duplicate or overlapping batch target for "${item.needle}"; nothing was written.`,
            { needle: item.needle },
          );
        }
        targetKeys.set(key, wantsAll ? true : item.occurrence);
      }
      for (const a of normalized) {
        for (const b of normalized) {
          if (a === b || a.needle === b.needle) continue;
          if (b.findText && a.replaceText.includes(b.findText)) {
            throw wordBatchError(
              "CHAINED_REPLACEMENT",
              `Chained replacement refused: replaceText for "${a.needle}" contains "${b.findText}"; nothing was written.`,
              { from: a.needle, to: b.findText },
            );
          }
        }
      }
      if (control) context.document.body.load("text");
      // Phase 1: queue every search in one batch, then load all matches and their text.
      const searches = normalized.map((item) => {
        const collection = context.document.body.search(item.needle, searchOptions(item));
        collection.load("items");
        return collection;
      });
      await context.sync();
      if (control && typeof context.document.body.text !== "string") throw wordBatchError("PLAN_SNAPSHOT_UNAVAILABLE", "Word body text is unavailable.");
      if (control?.expectedSnapshot !== undefined && context.document.body.text !== control.expectedSnapshot) throw wordBatchError("PLAN_TARGET_CHANGED", "Word document changed since last checkpoint.");
      const perItemMatches = searches.map((collection) => collection.items || []);
      for (const matches of perItemMatches) for (const range of matches) range.load("text");
      await context.sync();
      // Resolve targets and validate counts/occurrences before the first write.
      for (const item of normalized) {
        const matches = perItemMatches[item.itemIndex] || [];
        item.matchedCount = matches.length;
        if (!matches.length) {
          throw wordBatchError("NO_MATCH", `No match found for "${item.needle}"; nothing was written.`, {
            itemIndex: item.itemIndex,
            needle: item.needle,
          });
        }
        if (matches.length >= WORD_SEARCH_COMPLETENESS_LIMIT) {
          throw wordBatchError(
            "SEARCH_COMPLETENESS_UNPROVEN",
            `"${item.needle}" 命中 ${matches.length} 处，已达完整性上限 ${WORD_SEARCH_COMPLETENESS_LIMIT}，无法证明查找结果完整；整批未写入。`,
            { itemIndex: item.itemIndex, needle: item.needle, matchedCount: matches.length, limit: WORD_SEARCH_COMPLETENESS_LIMIT },
          );
        }
        let targets;
        const wantsAll = item.occurrence === undefined || item.occurrence === null || item.occurrence === "all";
        if (wantsAll) {
          if (item.maxReplacements === undefined || item.maxReplacements === null) {
            targets = matches;
          } else {
            targets = matches.slice(
              0,
              normalizeWordPositiveInteger(item.maxReplacements, `items[${item.itemIndex}].maxReplacements`),
            );
          }
        } else {
          // occurrence 在 Word 侧按 0-based 索引处理（与 WPS 的 1-based 不同，见交付说明）。
          const occurrence = Number(item.occurrence);
          if (!Number.isInteger(occurrence) || occurrence < 0 || occurrence >= matches.length) {
            throw wordBatchError(
              "OCCURRENCE_OUT_OF_RANGE",
              `Occurrence ${item.occurrence} out of range for "${item.needle}" (${matches.length} match(es)); nothing was written.`,
              { itemIndex: item.itemIndex, needle: item.needle, occurrence: item.occurrence, matchedCount: matches.length },
            );
          }
          targets = [matches[occurrence]];
        }
        if (item.expectedCount !== undefined && item.expectedCount !== null) {
          const expected = Number(item.expectedCount);
          if (!Number.isInteger(expected) || expected !== targets.length) {
            throw wordBatchError(
              "EXPECTED_COUNT_MISMATCH",
              `Expected ${item.expectedCount} match(es) for "${item.needle}" but resolved ${targets.length}; nothing was written.`,
              { itemIndex: item.itemIndex, needle: item.needle, expectedCount: item.expectedCount, resolved: targets.length },
            );
          }
        }
        item.targets = targets;
      }
      // 交叠必须由宿主位置关系判定；不支持或规模过大一律整批拒绝。
      const allTargets = [];
      for (const item of normalized) for (const range of item.targets) allTargets.push(range);
      const overlap = await assertWordTargetsNotOverlapping(context, allTargets);
      if (control?.preflightOnly) return { ok:true, snapshot:context.document.body.text, counts:normalized.map(x=>x.targets.length) };
      if (control?.expectedCounts && (control.expectedCounts.length!==normalized.length||normalized.some((x,i)=>x.targets.length!==control.expectedCounts[i])))throw wordBatchError("EXPECTED_COUNT_MISMATCH","One or more target counts changed.");
      if (control?.expectedCount !== undefined && allTargets.length !== control.expectedCount) throw wordBatchError("EXPECTED_COUNT_MISMATCH", "Target count changed.");
      // 修订授权：默认继承用户模式；显式要求时才设置并回读确认。
      await authorizeWordRevisionMode(context, revision, wantsTracking);
      // Phase 2: queue every replacement, then a single sync.
      const applied = [];
      for (const item of normalized) {
        for (const range of item.targets) {
          const beforeText = range.text || "";
          range.insertText(item.replaceText, Word.InsertLocation.replace);
          applied.push({
            itemIndex: item.itemIndex,
            opId: item.opId,
            needle: item.needle,
            range,
            beforeText,
            replaceText: item.replaceText,
            matchedCount: item.matchedCount,
            options: { matchCase: item.matchCase, matchWholeWord: item.matchWholeWord },
          });
        }
      }
      await context.sync();
      // Phase 3: 完整末验（读回完整替换文 + 重新查找原词复核剩余命中数）。
      let verification;
      if (!verify) {
        verification = {
          status: "not_requested",
          ok: false,
          expectedCount: applied.length,
          checkedCount: 0,
          mismatchCount: 0,
          unknownCount: 0,
          itemChecks: [],
          diffs: [],
          truncated: false,
        };
      } else if (!applied.length) {
        verification = {
          status: "no_op",
          ok: false,
          expectedCount: 0,
          checkedCount: 0,
          mismatchCount: 0,
          unknownCount: 0,
          itemChecks: [],
          diffs: [],
          truncated: false,
        };
      } else {
        try {
          verification = await verifyWordReplacementRecords(context, applied, revision.tracking);
        } catch (error) {
          verification = wordVerificationUnavailable(applied, error);
        }
      }
      let incrementalSnapshot;
      if (control && verification.ok) { context.document.body.load("text"); await context.sync(); incrementalSnapshot = context.document.body.text; }
      const itemResults = normalized.map((item) => ({
        index: item.itemIndex, opId: item.opId, findText: item.findText, replaceText: item.replaceText,
        matchedCount: item.matchedCount, replacedCount: item.targets.length,
      }));
      result = {
        host: "Word", batchId: `word-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
        verifyAfterBatch: verify,
        itemCount: normalized.length,
        appliedItemCount: itemResults.filter((entry) => entry.replacedCount > 0).length,
        replaced: applied.length > 0,
        replacedCount: applied.length,
        items: itemResults,
        replacements: applied.map((record) => ({
          itemIndex: record.itemIndex,
          opId: record.opId,
          beforePreview: previewText(record.beforeText, 160),
          after: record.replaceText,
        })),
        verification,
        ok: verification.ok,
        blocksOk: verification.ok && itemResults.every((entry) => entry.replacedCount > 0),
        ...(control && verification.ok ? { incrementalSnapshot } : {}),
        overlapCheck: overlap,
        revision: { originalMode: revision.originalMode, mode: revision.mode, changed: revision.changed },
        warnings,
        timings: { totalMs: Date.now() - started },
      };
    } catch (error) {
      failure = error;
    } finally {
      if (revision.attemptedChange) revisionRestore = await restoreWordRevisionMode(context, revision);
    }
    if (failure) {
      if (revisionRestore) failure.revisionRestore = revisionRestore;
      throw failure;
    }
    if (revisionRestore) {
      result.revisionRestore = revisionRestore;
      if (!revisionRestore.ok) {
        result.ok = false;
        result.blocksOk = false;
      }
    }
    return result;
  });
}

async function wordReadComments(input={}) {
  return Word.run(async (context) => {
    if (!context.document.comments || typeof context.document.comments.load !== "function") {
      return { host: "Word", comments: [], count: 0, warnings: ["Word comments API is unavailable in this Office host."] };
    }
    const comments = context.document.comments;
    comments.load("items");
    await context.sync();
    const items = comments.items || [];
    if(input.__externalBoundedRead&&items.length>200)throw wordBatchError("READ_BUDGET_EXCEEDED","Word comment inventory exceeds 200.");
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

async function wordReadRevisions(input={}) {
  return Word.run(async (context) => {
    if (!context.document.revisions || typeof context.document.revisions.load !== "function") {
      return { host: "Word", revisions: [], count: 0, warnings: ["Word revisions API is unavailable in this Office host."] };
    }
    const revisions = context.document.revisions;
    revisions.load("items");
    await context.sync();
    if(input.__externalBoundedRead&&(revisions.items||[]).length>200)throw wordBatchError("READ_BUDGET_EXCEEDED","Word revision inventory exceeds 200.");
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
  // 优先复用 loadWordTableForRead 预载过的同一代理；没有缓存（离线/直调）才新建。
  const range = cachedWordStyleRange(table, `row:${rowIndex}`) || getTableRowRange(table, rowIndex, warnings, label);
  const snapshots = [];
  if (range) snapshots.push(readRangeStyleSnapshot(range, warnings, label));
  const columnCount = Array.isArray(values[rowIndex]) ? values[rowIndex].length : Number(safeReadWordProperty(table, "columnCount", [], `${label}.columnCount`) || 0);
  for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
    const cachedCellRange = cachedWordStyleRange(table, `cell:${rowIndex}:${columnIndex}`);
    if (cachedCellRange) {
      snapshots.push(readRangeStyleSnapshot(cachedCellRange, warnings, `${label}.cell ${columnIndex}`));
      continue;
    }
    const { ranges } = getWordTableCellRanges(table, rowIndex, columnCount, warnings, label);
    for (const item of ranges) {
      snapshots.push(readRangeStyleSnapshot(item.range, warnings, `${label}.cell ${item.columnIndex}`));
    }
    break;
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
      const range = cachedWordStyleRange(table, `cell:${rowIndex}:${columnIndex}`) || getWordTableCellRange(cell, warnings, `cell ${rowIndex},${columnIndex}`);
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

function wordTableTargetNotFoundError(tableIndex, tableCount) {
  return wordBatchError(
    "WORD_TABLE_TARGET_NOT_FOUND",
    `Word table ${tableIndex} was not found after re-resolving table targets for border verification.`,
    { tableIndex, tableCount },
  );
}

// Border verification must run against the table proxy re-resolved after the write.
// Never fall back to the pre-write proxy: once the table collection changed, that proxy is
// stale and verifying against it would report borders the host no longer holds.
// Only reload the table collection when this run actually asked for border verification.
async function verifyWordTableBorderResults(context, results, warnings = []) {
  const pending = results.filter((result) => result.borderVerification?.requested);
  if (!pending.length) return;
  const refreshed = await loadWordTables(context, warnings);
  const tables = refreshed.tables || [];
  for (const result of pending) {
    const table = tables[result.tableIndex];
    if (!table) throw wordTableTargetNotFoundError(result.tableIndex, tables.length);
    const verification = await verifyWordTableBorders(context, table, result.borderVerification.requested, warnings, `table ${result.tableIndex}`, result.borderVerification.attempt);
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
}

// 样式快照要读的行/单元格 range 代理必须在 loadWordTableForRead 里预载过才能读出属性。
// 这里按表代理（WeakMap，跨 Word.run 不复用）缓存已载入的代理，快照侧优先取缓存，
// 避免"另建新代理再读 → 全部 undefined → style unavailable"的降级。
const wordStyleRangeCache = new WeakMap();
function cacheWordStyleRange(table, key, range) {
  if (!table || !range) return;
  let map = wordStyleRangeCache.get(table);
  if (!map) { map = new Map(); wordStyleRangeCache.set(table, map); }
  map.set(key, range);
}
function cachedWordStyleRange(table, key) {
  return wordStyleRangeCache.get(table)?.get(key) || null;
}

function collectWordTableRangesForLoad(table, tableIndex, includeStyle = false, warnings = []) {
  const ranges = [];
  if (!includeStyle) return ranges;
  try {
    const tableRange = typeof table.getRange === "function" ? table.getRange() : null;
    if (tableRange) {
      ranges.push({ label: `table ${tableIndex}`, range: tableRange });
      cacheWordStyleRange(table, "range:table", tableRange);
    }
  } catch (error) {
    warnings.push(`table ${tableIndex}.getRange: ${formatOfficeError(error)}`);
  }
  for (const [rowIndex, label] of [[0, "headerRow"], [1, "bodyRow"]]) {
    const range = getTableRowRange(table, rowIndex, warnings, `table ${tableIndex}.${label}`);
    if (range) {
      ranges.push({ label: `table ${tableIndex}.${label}`, range });
      cacheWordStyleRange(table, `row:${rowIndex}`, range);
    }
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
        cacheWordStyleRange(table, `cell:${rowIndex}:${item.columnIndex}`, item.range);
      }
    }
  }
  return ranges;
}

async function loadWordTableForRead(context, table, tableIndex, includeStyle = false, warnings = []) {
  const stableProps = ["rowCount", "values"];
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
    const startTableIndex = Math.max(0, Math.floor(Number(input.startTableIndex) || 0));
    const maxTables = Math.max(1, Math.floor(input.maxTables || 20));
    const maxRows = Math.max(1, Math.floor(input.maxRows || 5));
    const maxColumns = Math.max(1, Math.floor(input.maxColumns || 5));
    const includeStyles = Boolean(input.includeStyles);
    const metadataOnly = input.metadataOnly === true;
    if (metadataOnly && (includeStyles || input.includeValues)) throw wordBatchError("INVALID_ARGUMENT", "metadataOnly cannot be combined with includeValues or includeStyles");
    const limit = Math.min(tables.length, startTableIndex + maxTables);
    const selected = tables.slice(startTableIndex, limit);
    const output = [];
    const loadedRanges = [];
    let batchShapes = false;
    const previews = new Map();
    const fallbacks = new Set();
    const shapes = new Map();
    if (!includeStyles && selected.length) {
      try {
        // Word.Table has rowCount and isUniform, not columnCount. Derive
        // the column count from actual TableRow.cellCount without reading text.
        // For nonuniform tables the count is the maximum native row cell count.
        for (const table of selected) table.load(["rowCount", "isUniform"]);
        await context.sync();
        const rowProbes = new Map();
        for (let offset = 0; offset < selected.length; offset += 1) {
          const table = selected[offset];
          const rows = Number(table.rowCount);
          if (!Number.isInteger(rows) || rows <= 0) continue;
          shapes.set(offset, { rowCount: rows, columnCount: null });
          try {
            if (table.isUniform === true && typeof table.rows?.getFirst === "function") {
              const row = table.rows.getFirst();
              row.load("cellCount");
              rowProbes.set(offset, { row });
            } else if (rows <= 2000 && typeof table.rows?.load === "function") {
              table.rows.load("items/cellCount");
              rowProbes.set(offset, { rows: table.rows });
            }
          } catch (error) { tableWarnings.push("table row shape: " + formatOfficeError(error)); }
        }
        if (rowProbes.size) await context.sync();
        for (const [offset, probe] of rowProbes) {
          const shape = shapes.get(offset);
          try {
            const counts = probe.row ? [Number(probe.row.cellCount)] : probe.rows.items.map(row => Number(row.cellCount));
            if ((probe.row || counts.length === shape.rowCount) && counts.length && counts.every(value => Number.isInteger(value) && value > 0)) {
              shape.columnCount = Math.max(...counts);
            }
          } catch (error) { tableWarnings.push("table cell count: " + formatOfficeError(error)); }
        }
        batchShapes = selected.every((_, offset) => shapes.get(offset)?.columnCount > 0);
      } catch (error) { tableWarnings.push("table shape batch: " + formatOfficeError(error)); }
      if (batchShapes && !metadataOnly) {
        // Large previews use cell.value only when supported; small tables and
        // explicit includeValues use a single batched full matrix load.
        for (let offset = 0; offset < selected.length; offset += 1) {
          const table = selected[offset];
          const { rowCount: rows, columnCount: cols } = shapes.get(offset);
          const pr = Math.min(rows, maxRows), pc = Math.min(cols, maxColumns);
          if (input.includeValues || table.isUniform !== true || rows * cols <= pr * pc || typeof table.getCell !== "function") {
            fallbacks.add(offset);
            continue;
          }
          try {
            const cells = [];
            for (let row = 0; row < pr; row += 1) {
              const line = [];
              for (let column = 0; column < pc; column += 1) {
                const cell = table.getCell(row, column);
                if (!cell || typeof cell.load !== "function") throw new Error("table cell value unavailable");
                cell.load("value");
                line.push(cell);
              }
              cells.push(line);
            }
            previews.set(offset, cells);
          } catch { fallbacks.add(offset); }
        }
        try {
          for (const offset of fallbacks) selected[offset].load("values");
          await context.sync();
          for (const [offset, cells] of previews) {
            try {
              const matrix = cells.map(row => row.map(cell => {
                if (typeof cell.value !== "string") throw new Error("table cell value unavailable");
                return cell.value;
              }));
              previews.set(offset, matrix);
            } catch { previews.delete(offset); fallbacks.add(offset); }
          }
          const missing = [...fallbacks].filter(offset => {
            try { return !Array.isArray(selected[offset].values); } catch { return true; }
          });
          if (missing.length) {
            for (const offset of missing) selected[offset].load("values");
            await context.sync();
          }
        } catch (error) {
          tableWarnings.push("table preview batch fallback: " + formatOfficeError(error));
          batchShapes = false;
          previews.clear();
        }
      }
    }
    if (!batchShapes && metadataOnly && selected.length) tableWarnings.push("Some table dimensions are unavailable without reading full contents; metadata is partial.");
    if (!batchShapes && !metadataOnly) {
      for (let tableIndex = startTableIndex; tableIndex < limit; tableIndex += 1) {
        loadedRanges.push(...await loadWordTableForRead(context, tables[tableIndex], tableIndex, includeStyles, tableWarnings));
      }
      await context.sync();
      if (includeStyles) await loadWordRangeParagraphProperties(context, loadedRanges, tableWarnings);
    }
    for (let tableIndex = startTableIndex; tableIndex < limit; tableIndex += 1) {
      const table = tables[tableIndex];
      const preview = batchShapes ? previews.get(tableIndex - startTableIndex) : undefined;
      const values = metadataOnly || preview ? [] : readTableValues(table, tableWarnings, `table ${tableIndex}`);
      const shape = metadataOnly
        ? (shapes.get(tableIndex - startTableIndex) || { rowCount: null, columnCount: null })
        : batchShapes ? shapes.get(tableIndex - startTableIndex) : readWordTableShape(table, tableWarnings, `table ${tableIndex}`);
      const cellPreview = metadataOnly ? [] : tableCellPreview(preview || values, maxRows, maxColumns);
      const unavailable = !metadataOnly && !preview && shape.rowCount > 0 && !values.length;
      if (unavailable) tableWarnings.push(`table ${tableIndex}: values unavailable; preview is partial`);
      const item = {
        tableIndex, index: tableIndex, ...shape,
        preview: cellPreview, cellPreview,
        values: input.includeValues ? values : undefined,
        truncated: metadataOnly || unavailable || (preview ? shape.rowCount > maxRows || shape.columnCount > maxColumns : values.length > maxRows || values.some(row => Array.isArray(row) && row.length > maxColumns)),
        ...(unavailable ? { previewUnavailable: true } : {}),
        ...(metadataOnly ? { dimensionsComplete: shape.rowCount > 0 && shape.columnCount > 0 } : {}),
        maxRows, maxColumns,
      };
      if (includeStyles) item.style = readWordTableStyleSnapshot(table, tableWarnings, tableIndex);
      output.push(item);
    }
    return { host: "Word", count: tables.length, returnedCount: output.length, tables: output, nextStartTableIndex: limit < tables.length ? limit : null, warnings: tableWarnings };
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

async function wordEnsureTableSyncAnchorVerified(input={}){
  const {tableIndex,anchorTag}=input,core=globalThis.ConnectorIncremental,values=core.verifiedTableMatrix(input.expectedValues,input.expectedValuesJson);
  if(!Number.isInteger(tableIndex)||tableIndex<0||tableIndex>49||typeof anchorTag!=="string"||!/^oc-sync-[A-Za-z0-9_-]{1,96}$/.test(anchorTag))throw wordBatchError("ANCHOR_ARGUMENT","Exact native table index, current full expected values, and explicit oc-sync- tag required.");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("ANCHOR_UNAVAILABLE","Change tracking must be off.");
    const before=await wordStrictDocumentSnapshot(context),table=before.tableItems[tableIndex],controls=context.document.contentControls;
    if(!table||JSON.stringify(before.tables[tableIndex].values)!==JSON.stringify(values)||typeof table.getRange!=="function"||!controls||typeof controls.load!=="function")throw wordBatchError("ANCHOR_TARGET_CHANGED","Exact table values/identity or native controls inventory unavailable.");
    const target=table.getRange();
    if(typeof target.compareLocationWith!=="function"||typeof target.insertContentControl!=="function")throw wordBatchError("ANCHOR_UNAVAILABLE","Native range control/position unavailable.");
    const inventory=async()=>{
      controls.load("items/tag,items/title,items/id");await context.sync();
      if(!Array.isArray(controls.items)||controls.items.length>100)throw Error("Native content-control inventory unavailable.");
      const out=controls.items.map(c=>{if(typeof c.tag!=="string"||typeof c.title!=="string"||(typeof c.id!=="number"&&typeof c.id!=="string")||typeof c.getRange!=="function")throw Error("Native content control identity unavailable.");return {id:c.id,tag:c.tag,title:c.title,control:c};});
      return out;
    };
    let baseline;try{baseline=await inventory();}catch{throw wordBatchError("ANCHOR_UNAVAILABLE","Complete content-control inventory unavailable; no write.");}
    if(baseline.some(c=>c.tag===anchorTag))throw wordBatchError("ANCHOR_DUPLICATE","Existing tag refused; resolve existing anchor instead.");
    const relations=baseline.map(c=>target.compareLocationWith(c.control.getRange()));await context.sync();
    if(relations.some(r=>!["before","after"].includes(String(r.value||"").toLowerCase())))throw wordBatchError("ANCHOR_OVERLAP","Target overlaps or cannot distinguish an existing native content control.");
    const plain=arr=>arr.map(({control,...c})=>c);let attempted=false;
    try{
      attempted=true;const control=target.insertContentControl("RichText");control.tag=anchorTag;control.title="Connector Suite DSH sync "+anchorTag;await context.sync();
      const after=await wordStrictDocumentSnapshot(context),actual=await inventory(),fresh=actual.filter(c=>c.tag===anchorTag);
      if(fresh.length!==1||actual.length!==baseline.length+1||JSON.stringify(plain(baseline))!==JSON.stringify(plain(actual.filter(c=>c!==fresh[0])))||JSON.stringify(before.texts)!==JSON.stringify(after.texts)||JSON.stringify(before.tables)!==JSON.stringify(after.tables))throw Error("Native contents or control identity inventory changed.");
      const contained=fresh[0].control.getRange().tables;contained.load("items");await context.sync();
      if(contained.items?.length!==1)throw Error("Native new tag does not contain exactly one table.");
      const relation=contained.items[0].getRange().compareLocationWith(after.tableItems[tableIndex].getRange());await context.sync();
      if(String(relation.value).toLowerCase()!=="equal")throw Error("Native content control wraps a different table.");
      return {host:"Word",tableIndex,anchorTag,anchorId:fresh[0].id,status:"completed",blocksOk:true,verification:{ok:true,status:"passed",originalTextAndTablesPreserved:true,otherControlsPreserved:true,actualNativeTablePosition:true}};
    }catch(e){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"ANCHOR_CREATE_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false}};}
  });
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
    if(input.__externalBoundedRead){
      const tag=input.anchorTag;
      if(typeof tag!=="string"||tag!==tag.trim()||!tag||tag.length>128)throw wordBatchError("ANCHOR_READ_ARGUMENT","Explicit existing content-control tag required.");
      const controls=context.document.contentControls.getByTag(tag);controls.load("items/tag,items/title,items/id");await context.sync();
      if(controls.items?.length!==1||controls.items[0].tag!==tag)throw wordBatchError("ANCHOR_READ_UNAVAILABLE","Exact unique native content control unavailable.");
      const control=controls.items[0],contained=control.getRange().tables,bodyTables=context.document.body.tables;
      contained.load("items");bodyTables.load("items");await context.sync();
      if(contained.items?.length!==1||!Array.isArray(bodyTables.items)||bodyTables.items.length>50)throw wordBatchError("ANCHOR_READ_UNAVAILABLE","Unique anchored table and bounded native body inventory required.");
      const table=contained.items[0],range=table.getRange();table.load("rowCount,columnCount");
      if(typeof range.compareLocationWith!=="function")throw wordBatchError("ANCHOR_READ_UNAVAILABLE","Native table position cannot be proven.");
      const locations=bodyTables.items.map(t=>range.compareLocationWith(t.getRange()));await context.sync();
      const matches=locations.map((x,i)=>String(x.value).toLowerCase()==="equal"?i:-1).filter(i=>i>=0);
      if(matches.length!==1||!Number.isInteger(table.rowCount)||!Number.isInteger(table.columnCount))throw wordBatchError("ANCHOR_READ_UNAVAILABLE","Anchored table native position/shape unavailable.");
      return {host:"Word",found:true,anchorTag:control.tag,anchorTitle:control.title,anchorId:control.id,tableIndex:matches[0],rowCount:table.rowCount,columnCount:table.columnCount,coverage:{metadataOnly:true,exactNativePosition:true}};
    }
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
    await verifyWordTableBorderResults(context, results, warnings);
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
    await verifyWordTableBorderResults(context, results, warnings);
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
    // 插入后先预载 rows 并 sync 一次：applyWordTableFormatting 的 headerRow/bodyRow
    // 路径要读行集合，不预载会在真机上抛 PropertyNotLoaded（属性"items"不可用）。
    try {
      getTableRows(table, warnings, "insertedTable");
      await context.sync();
    } catch (error) {
      warnings.push(`insertedTable.rows preload: ${formatOfficeError(error)}`);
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

async function wordNavigateVerified(input={}){
  const fail=(message,possiblyApplied=false)=>{throw wordBatchError("NAVIGATION_UNVERIFIED",message,{possiblyApplied});};
  const core=globalThis.ConnectorIncremental;
  return Word.run(async context=>{
    const before=await wordStrictDocumentSnapshot(context),body=context.document.body;let range;
    if(input.kind==="paragraph"){
      if(!Number.isInteger(input.paragraphIndex)||input.paragraphIndex<0||typeof input.expectedText!=="string"||!input.expectedText.length||before.texts[input.paragraphIndex]!==input.expectedText)fail("Exact paragraph index/text differs.");
      range=before.items[input.paragraphIndex].getRange();
    }else if(input.kind==="table"){
      if(!Number.isInteger(input.tableIndex)||input.tableIndex<0)fail("Exact table index required.");
      const values=core.verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),table=before.tableItems[input.tableIndex];
      if(!table||JSON.stringify(before.tables[input.tableIndex].values)!==JSON.stringify(values))fail("Exact table old values differ.");
      range=table.getRange();
    }else if(input.kind==="uniqueText"){
      if(typeof input.expectedText!=="string"||!input.expectedText.length||input.expectedText.length>500||typeof body.search!=="function")fail("Exact unique body text <=500 required.");
      const matches=body.search(input.expectedText,{matchCase:true,matchWholeWord:false,matchWildcards:false});matches.load("items/text");await context.sync();
      const found=matches.items.filter(r=>r.text===input.expectedText);if(found.length!==1)fail("Body text is not an exact unique match; no selection.");
      range=found[0];
    }else fail("kind must be paragraph, table or uniqueText.");
    if(!range||typeof range.select!=="function"||typeof range.compareLocationWith!=="function")fail("Native selection/location comparison unavailable.");
    try{range.select();await context.sync();const selection=context.document.getSelection(),relation=selection.compareLocationWith(range);await context.sync();
      const after=await wordStrictDocumentSnapshot(context);
      if(String(relation.value).toLowerCase()!=="equal"||JSON.stringify(before.texts)!==JSON.stringify(after.texts)||JSON.stringify(before.tables)!==JSON.stringify(after.tables))throw Error("Native selection relation or document control differs.");
      return {host:"Word",kind:input.kind,selected:true,verification:{ok:true,status:"passed",actualRangeRelation:relation.value,documentTextAndTablesPreserved:true}};
    }catch(e){fail("Native selection not verified; no text write performed.",true);}
  });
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

function parseWordTableMergedRegionsFromOoxml(ooxml = "") {
  const tableXml = extractWordTableOoxml(ooxml);
  if (!tableXml) return null;
  const rows = tableXml.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) || [];
  const regions = [];
  const warnings = [];
  let activeVertical = new Map();
  let rowCount = 0;
  let columnCount = 0;
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const cells = rows[rowIndex].match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g) || [];
    let columnIndex = 0;
    const nextActiveVertical = new Map();
    for (const cellXml of cells) {
      const tcPr = /<w:tcPr\b[^>]*>([\s\S]*?)<\/w:tcPr>/.exec(cellXml)?.[1] || "";
      const gridSpanMatch = /<w:gridSpan\b[^>]*?\/?>/.exec(tcPr);
      const gridSpanAttrs = gridSpanMatch ? parseXmlAttributes(gridSpanMatch[0]) : {};
      const span = Math.max(1, Number(gridSpanAttrs["w:val"] ?? gridSpanAttrs.val) || 1);
      const vMergeMatch = /<w:vMerge\b[^>]*?\/?>/.exec(tcPr);
      const vMergeAttrs = vMergeMatch ? parseXmlAttributes(vMergeMatch[0]) : {};
      const vValue = String(vMergeAttrs["w:val"] ?? vMergeAttrs.val ?? "").toLowerCase();
      const isRestart = Boolean(vMergeMatch) && vValue === "restart";
      const isContinue = Boolean(vMergeMatch) && !isRestart;
      if (isRestart) {
        const region = {
          startRow: rowIndex, startColumn: columnIndex,
          endRow: rowIndex, endColumn: columnIndex + span - 1,
          rowSpan: 1, columnSpan: span,
        };
        regions.push(region);
        activeVertical.set(columnIndex, region);
        nextActiveVertical.set(columnIndex, region);
      } else if (isContinue) {
        const region = activeVertical.get(columnIndex);
        if (region) {
          if (span !== region.columnSpan) warnings.push(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列的纵向合并跨度（${span}）与起始行（${region.columnSpan}）不一致。`);
          region.endRow = rowIndex;
          region.rowSpan = region.endRow - region.startRow + 1;
          nextActiveVertical.set(columnIndex, region);
        } else {
          warnings.push(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列存在没有 restart 起点的 vMerge 续行。`);
        }
      } else if (span > 1) {
        regions.push({
          startRow: rowIndex, startColumn: columnIndex,
          endRow: rowIndex, endColumn: columnIndex + span - 1,
          rowSpan: 1, columnSpan: span,
        });
      }
      columnIndex += span;
    }
    activeVertical = nextActiveVertical;
    rowCount = Math.max(rowCount, rowIndex + 1);
    columnCount = Math.max(columnCount, columnIndex);
  }
  regions.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return { regions, warnings, rowCount, columnCount };
}
async function getWordTableOoxmlState(context, table, tableIndex, warnings) {
  const label = `table ${tableIndex ?? ""}`.trim();
  try {
    if (typeof table?.load === "function") table.load(["rowCount", "columnCount", "values"]);
  } catch (error) {
    warnings.push(`${label}.load: ${formatOfficeError(error)}`);
  }
  requestWordTableOoxml(table, warnings, label);
  await context.sync();
  const ooxml = readCachedWordTableOoxml(table);
  const parsed = parseWordTableMergedRegionsFromOoxml(ooxml);
  const shape = typeof readWordTableShape === "function" ? readWordTableShape(table, warnings, label) : {};
  const rowCount = parsed?.rowCount || Number(shape?.rowCount || 0);
  const columnCount = parsed?.columnCount || Number(shape?.columnCount || 0);
  if (!parsed) warnings.push("Word 表格没有返回可解析的 WordOpenXML；无法权威确认合并区域。");
  return {
    ooxml, parsed, rowCount, columnCount,
    mergedCells: parsed ? parsed.regions.slice() : [],
    complete: Boolean(parsed),
    verified: Boolean(parsed),
    readMethod: "table.getRange().getOoxml()",
    warnings: parsed ? [...(parsed.warnings || [])] : [],
  };
}
function wordMergeIndex(value, field) {
  const number = Number(value);
  if (!Number.isInteger(number) || number < 0) {
    throw wordBatchError("INVALID_ARGUMENT", `${field} 必须是非负整数（Word 表格行列索引从 0 开始）。`, { field, value });
  }
  return number;
}
async function wordReadMergedCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) {
      return {
        host: "Word", found: false, tableIndex: target.tableIndex ?? null, indexBase: 0,
        mergedCells: [], count: 0, mergedCount: 0, partial: false, partialCount: 0, partialMergedCells: [], complete: false, truncated: false,
        verified: false, readMethod: null, warnings,
      };
    }
    if(input.__externalBoundedRead){target.table.load(["rowCount","values"]);await context.sync();if(!Array.isArray(target.table.values)||target.table.values.reduce((n,row)=>n+row.length,0)>1000)throw wordBatchError("READ_BUDGET_EXCEEDED","Native merged-table inventory exceeds 1,000 cells.");}
    const state = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(state.warnings || []));
    return {
      host: "Word", found: true, tableIndex: target.tableIndex ?? 0, indexBase: 0,
      mergedCells: state.mergedCells, count: state.mergedCells.length, mergedCount: state.mergedCells.length,
      partial: false, partialCount: 0, partialMergedCells: [],
      complete: state.complete, truncated: false, verified: state.verified, readMethod: state.readMethod,
      rowCount: state.rowCount, columnCount: state.columnCount, warnings,
    };
  });
}
async function wordReadTableCellsForMerge(context, table, rect, warnings, label) {
  const entries = [];
  for (let row = rect.startRow; row <= rect.endRow; row += 1) {
    for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
      const cell = getWordTableCell(table, row, column, warnings, `${label}[${row},${column}]`);
      const range = getWordTableCellRange(cell, warnings, `${label}[${row},${column}]`);
      if (range?.load) {
        try { range.load("text"); } catch (error) { warnings.push(`${label}[${row},${column}].load: ${formatOfficeError(error)}`); }
      }
      entries.push({ row, column, cell, range });
    }
  }
  await context.sync();
  return entries.map((entry) => ({
    row: entry.row, column: entry.column, cell: entry.cell,
    text: String(entry.range?.text ?? ""),
  }));
}
async function wordMergeTableVerified(input={},merge){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedTableHorizontalMergePlan(input,"word");
  return Word.run(async context=>{
    if(String(await readWordRevisionMode(context)).toLowerCase()!=="off")throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Change tracking must be off.");
    const body=context.document.body;
    const inspect=async()=>{
      const tables=body.tables;if(!tables||typeof tables.load!=="function"||typeof body.getOoxml!=="function")throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Native table inventory and whole body OOXML required.");
      tables.load("items");const bodyResult=body.getOoxml();await context.sync();
      const items=tables.items,table=items?.[plan.index];if(!Array.isArray(items)||items.length>50||!table)throw wordBatchError("PLAN_TABLE_TARGET_INVALID","Exact native table index missing.");
      const nativeTable=table.getRange();if(typeof nativeTable?.getOoxml!=="function")throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Native table OOXML unavailable.");
      const targetXml=nativeTable.getOoxml(),anchor=getWordTableCell(table,plan.row,plan.start),range=getWordTableCellRange(anchor);
      if(!range||typeof range.load!=="function")throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Native anchor text unavailable.");
      range.load("text");await context.sync();
      const xml=core.verifiedTableHorizontalMergeXml(targetXml.value,plan);
      if(typeof range.text!=="string"||range.text.replace(/\r?\x07$/,"").replace(/\r+$/,"")!==plan.expectedValues[plan.row][plan.start])throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Native anchor text differs.");
      if(!xml.merged){table.load(["rowCount","values"]);await context.sync();if(table.rowCount!==plan.expectedValues.length||JSON.stringify(table.values)!==JSON.stringify(plan.expectedValues))throw wordBatchError("PLAN_TABLE_TARGET_CHANGED","Native complete rectangular matrix differs.");}
      const raw=bodyResult.value;
      if(typeof raw!=="string"||raw.length>2000000)throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Bounded body OOXML unavailable.");
      const packed=raw.match(/<w:body\b[^>]*>[\s\S]*?<\/w:body>/g);
      if(!packed||packed.length!==1)throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Exact body OOXML unavailable.");
      const bodyXml=packed[0],nativeTables=bodyXml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g)||[];
      if(nativeTables.length!==items.length||(bodyXml.match(/<w:tbl\b/g)||[]).length!==items.length||JSON.stringify(core.verifiedTableHorizontalMergeXml(nativeTables[plan.index],plan))!==JSON.stringify(xml))throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Body table geometry and native table OOXML disagree.");
      let i=0;const outside=bodyXml.replace(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g,t=>i++===plan.index?"<TARGET_TABLE/>":t);
      return {table,anchor,xml,outside};
    };
    const before=await inspect();if(before.xml.merged===merge)return {host:"Word",tableIndex:plan.index,merged:merge,changed:false,blocksOk:true,verification:{ok:true,status:"passed",nativeAndXmlGeometry:true,contentsPreserved:true,otherCellsAndBodyPreserved:true}};
    const last=merge?getWordTableCell(before.table,plan.row,plan.end):null;
    if(typeof before.anchor?.[merge?"merge":"split"]!=="function"||merge&&!last)throw wordBatchError("PLAN_TABLE_MERGE_UNVERIFIABLE","Native exact merge/split unavailable; no write.");
    try{
      if(merge)before.anchor.merge(last);else before.anchor.split(1,plan.span);
      await context.sync();const after=await inspect();
      const other=before.outside===after.outside&&JSON.stringify(before.xml.untouched)===JSON.stringify(after.xml.untouched)&&JSON.stringify(before.xml.layout)===JSON.stringify(after.xml.layout)&&before.xml.tableEnvelope===after.xml.tableEnvelope;
      if(after.xml.merged!==merge||!other)throw Error("Native geometry, original body, other cells or table layout did not verify.");
      return {host:"Word",tableIndex:plan.index,merged:merge,changed:true,blocksOk:true,verification:{ok:true,status:"passed",nativeAndXmlGeometry:true,contentsPreserved:true,otherCellsAndBodyPreserved:true}};
    }catch(e){return {host:"Word",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_MERGE_UNVERIFIED",message:e.message,possiblyApplied:true,replay:false}};}
  });
}
async function wordMergeTableCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) throw wordBatchError("TABLE_NOT_FOUND", "No Word table found for merge.", { warnings });
    const startRow = wordMergeIndex(input.startRow, "startRow");
    const startColumn = wordMergeIndex(input.startColumn, "startColumn");
    const endRow = wordMergeIndex(input.endRow, "endRow");
    const endColumn = wordMergeIndex(input.endColumn, "endColumn");
    if (endRow < startRow || endColumn < startColumn) {
      throw wordBatchError("INVALID_ARGUMENT", "merge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
    }
    const before = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(before.warnings || []));
    if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
      throw wordBatchError("INVALID_ARGUMENT", "merge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
    }
    const rect = { startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 };
    const beforeAreas = before.mergedCells;
    const overlapping = beforeAreas.filter((area) => (
      area.startRow <= rect.endRow && area.endRow >= rect.startRow
      && area.startColumn <= rect.endColumn && area.endColumn >= rect.startColumn
    ));
    const exact = overlapping.length === 1 && (
      overlapping[0].startRow === rect.startRow && overlapping[0].startColumn === rect.startColumn
      && overlapping[0].endRow === rect.endRow && overlapping[0].endColumn === rect.endColumn
    );
    if (overlapping.length && !exact) {
      throw wordBatchError("MERGE_OVERLAP", "请求区域与已有合并区域部分重叠，未尝试合并。", { tableIndex: target.tableIndex, target: rect, overlapping });
    }
    if (exact) {
      return {
        host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0, ...rect,
        merged: true, changed: false, alreadyMerged: true, verified: before.verified,
        mergedCells: beforeAreas, count: beforeAreas.length, mergedCount: beforeAreas.length,
        complete: before.complete, truncated: false, readMethod: before.readMethod, warnings,
      };
    }
    if (before.complete && beforeAreas.some((area) => area.startRow <= endRow && area.endRow >= startRow && area.startColumn <= endColumn && area.endColumn >= startColumn)) {
      throw wordBatchError("MERGE_OVERLAP", "请求区域与已有合并区域重叠。", { tableIndex: target.tableIndex, target: rect });
    }
    const beforeTexts = await wordReadTableCellsForMerge(context, target.table, rect, warnings, "cell");
    const startCell = getWordTableCell(target.table, startRow, startColumn, warnings, "merge.start");
    const endCell = getWordTableCell(target.table, endRow, endColumn, warnings, "merge.end");
    if (!startCell || !endCell || typeof startCell.merge !== "function") {
      throw wordBatchError("HOST_UNSUPPORTED", "当前 Word 版本不支持 TableCell.merge，无法合并表格单元格。", { tableIndex: target.tableIndex, target: rect });
    }
    try {
      startCell.merge(endCell);
      await context.sync();
    } catch (error) {
      throw wordBatchError("MERGE_FAILED", `Word failed to merge table cells: ${formatOfficeError(error)}`, { tableIndex: target.tableIndex, target: rect });
    }
    const after = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(after.warnings || []));
    const observed = after.mergedCells.find((area) => (
      area.startRow === rect.startRow && area.startColumn === rect.startColumn
      && area.endRow === rect.endRow && area.endColumn === rect.endColumn
    )) || null;
    let mergedText = "";
    const anchorCell = getWordTableCell(target.table, startRow, startColumn, warnings, "merge.after.anchor");
    const anchorRange = getWordTableCellRange(anchorCell, warnings, "merge.after.anchor");
    if (anchorRange?.load) {
      try { anchorRange.load("text"); } catch (error) { warnings.push(`merge.after.anchor.load: ${formatOfficeError(error)}`); }
    }
    await context.sync();
    mergedText = String(anchorRange?.text ?? "");
    // Word 单元格回读文本带 "\t"/"\r\x07" 等结构标记，合并锚点又把这些边界换成 "\r"，
    // 直接 includes 会把没丢的内容误判为丢失；两侧统一归一后再比对。
    const normalizeWordMergeText = (text) => String(text || "")
      .replace(/\r\x07/g, "\r")
      .replace(/\x07/g, "")
      .replace(/[\t\r\n]+$/g, "")
      .trimEnd();
    const mergedTextNormalized = normalizeWordMergeText(mergedText);
    const nonEmptyBefore = beforeTexts.filter((item) => normalizeWordMergeText(item.text) !== "");
    const missingTexts = nonEmptyBefore.filter((item) => !mergedTextNormalized.includes(normalizeWordMergeText(item.text)));
    const contentPreserved = missingTexts.length === 0;
    if (!contentPreserved) warnings.push(`合并后回读的单元格文本缺少 ${missingTexts.length} 个原有非空单元格内容。`);
    if (!after.verified) warnings.push("WordOpenXML 不可用或不可解析，未能完成权威回读确认。");
    const verified = after.verified && Boolean(observed) && contentPreserved;
    if (!verified && after.verified) warnings.push("合并后的 WordOpenXML 回读未确认请求区域。");
    return {
      host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0, ...rect,
      merged: Boolean(observed), changed: true, verified,
      mergedCells: after.mergedCells, count: after.mergedCells.length, mergedCount: after.mergedCells.length,
      complete: after.complete, truncated: false, readMethod: after.readMethod,
      beforeTexts, missingTexts, contentPreserved, mergedText, warnings,
    };
  });
}
async function wordUnmergeTableCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) throw wordBatchError("TABLE_NOT_FOUND", "No Word table found for unmerge.", { warnings });
    const before = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(before.warnings || []));
    const targets = [];
    if (Array.isArray(input.mergedCells) && input.mergedCells.length) {
      for (const entry of input.mergedCells) {
        const startRow = wordMergeIndex(entry.startRow, "startRow");
        const startColumn = wordMergeIndex(entry.startColumn, "startColumn");
        const endRow = wordMergeIndex(entry.endRow, "endRow");
        const endColumn = wordMergeIndex(entry.endColumn, "endColumn");
        if (endRow < startRow || endColumn < startColumn) throw wordBatchError("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
        if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
          throw wordBatchError("INVALID_ARGUMENT", "unmerge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
        }
        targets.push({ startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 });
      }
    } else if (input.all === true) {
      targets.push(...before.mergedCells);
    } else if (input.startRow !== undefined || input.endRow !== undefined || input.startColumn !== undefined || input.endColumn !== undefined) {
      const startRow = wordMergeIndex(input.startRow, "startRow");
      const startColumn = wordMergeIndex(input.startColumn, "startColumn");
      const endRow = wordMergeIndex(input.endRow, "endRow");
      const endColumn = wordMergeIndex(input.endColumn, "endColumn");
      if (endRow < startRow || endColumn < startColumn) throw wordBatchError("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
      if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
        throw wordBatchError("INVALID_ARGUMENT", "unmerge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
      }
      const requested = { startRow, startColumn, endRow, endColumn };
      const overlapping = before.mergedCells.filter((area) => area.startRow <= endRow && area.endRow >= startRow && area.startColumn <= endColumn && area.endColumn >= startColumn);
      const partial = overlapping.filter((area) => !(
        area.startRow >= startRow && area.endRow <= endRow && area.startColumn >= startColumn && area.endColumn <= endColumn
      ));
      if (partial.length) throw wordBatchError("UNMERGE_PARTIAL_REGION", "请求区域切穿了已有合并区域，请指定完整合并区域。", { tableIndex: target.tableIndex, requested, partial });
      targets.push(...overlapping);
    } else {
      throw wordBatchError("INVALID_ARGUMENT", "word.unmerge_table_cells 需要 mergedCells、start/end 矩形或 all=true。", { tableIndex: target.tableIndex });
    }
    const results = [];
    let pendingSync = false;
    for (const rect of targets) {
      const overlapping = before.mergedCells.filter((area) => (
        area.startRow <= rect.endRow && area.endRow >= rect.startRow
        && area.startColumn <= rect.endColumn && area.endColumn >= rect.startColumn
      ));
      const partial = overlapping.filter((area) => !(
        area.startRow >= rect.startRow && area.endRow <= rect.endRow
        && area.startColumn >= rect.startColumn && area.endColumn <= rect.endColumn
      ));
      if (partial.length) {
        results.push({ ...rect, ok: false, verified: false, error: "UNMERGE_PARTIAL_REGION", message: "请求区域切穿了已有合并区域，请指定完整合并区域。", partial });
        continue;
      }
      const existing = overlapping.find((area) => (
        area.startRow === rect.startRow && area.startColumn === rect.startColumn && area.endRow === rect.endRow && area.endColumn === rect.endColumn
      ));
      if (!existing) {
        results.push({ ...rect, ok: true, alreadyUnmerged: true, changed: false });
        continue;
      }
      const cell = getWordTableCell(target.table, rect.startRow, rect.startColumn, warnings, "unmerge.anchor");
      if (!cell || typeof cell.split !== "function") {
        results.push({ ...rect, ok: false, verified: false, error: "HOST_UNSUPPORTED", message: "当前 Word 版本不支持 TableCell.split。" });
        continue;
      }
      try {
        cell.split(rect.rowSpan || (rect.endRow - rect.startRow + 1), rect.columnSpan || (rect.endColumn - rect.startColumn + 1));
        pendingSync = true;
        results.push({ ...rect, ok: true, changed: true });
      } catch (error) {
        results.push({ ...rect, ok: false, verified: false, error: "UNMERGE_FAILED", message: formatOfficeError(error) });
      }
    }
    if (pendingSync) {
      try { await context.sync(); } catch (error) {
        warnings.push(`unmerge sync: ${formatOfficeError(error)}`);
      }
    }
    const after = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(after.warnings || []));
    for (const result of results) {
      if (!result.ok) { result.verified = false; continue; }
      if (result.alreadyUnmerged) { result.verified = before.verified && !after.mergedCells.some((area) => (
        area.startRow === result.startRow && area.startColumn === result.startColumn && area.endRow === result.endRow && area.endColumn === result.endColumn
      )); continue; }
      const remaining = after.mergedCells.some((area) => area.startRow <= result.endRow && area.endRow >= result.startRow && area.startColumn <= result.endColumn && area.endColumn >= result.startColumn);
      result.remainingOverlap = remaining;
      result.verified = after.verified && !remaining;
    }
    const unmergedCells = results.filter((item) => item.ok && !item.alreadyUnmerged);
    const verified = after.verified && results.every((item) => item.verified === true);
    if (!after.verified) warnings.push("WordOpenXML 不可用或不可解析，未能完成取消合并的权威回读确认。");
    if (!verified) warnings.push("取消合并后的原生回读未能确认所有目标区域均已拆开。");
    return {
      host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0,
      unmerged: unmergedCells.length > 0, changed: unmergedCells.length > 0, verified,
      unmergedCount: unmergedCells.length, unmergedCells,
      remainingMergedCells: after.mergedCells, remainingMergedCount: after.mergedCells.length,
      complete: after.complete, truncated: false, readMethod: after.readMethod,
      results, warnings,
    };
  });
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

function waitForCommandLoop(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}


// ── 极简面板：状态展示与 DSH 对接 ────────────────────────────────────────
// 面板没有日志区，log 只保留调用点，排查时看浏览器控制台。
function log(message, payload) {
  if (globalThis.console?.debug) globalThis.console.debug("[connector-suite-dsh]", message, payload ?? "");
}

function showConnection(kind, label, detail = "") {
    const connection=document.getElementById("connection"), display=document.getElementById("statusDisplay"), description=document.getElementById("statusDetail");
    if(connection?.dataset)connection.dataset.state=kind;
    if(display)display.textContent=label;
    if(description){description.textContent=detail;if(description.dataset)description.dataset.state=kind;}
  }
function initPaneProgressDisplay(){
    const progress=document.getElementById("incrementalProgress");
    if(!progress||typeof MutationObserver!=="function")return;
    let timer=null;
    new MutationObserver(()=>{
      if(timer!==null)clearTimeout(timer);
      const text=progress.textContent||"";
      if(text.startsWith("已核验完成："))timer=setTimeout(()=>{if(progress.textContent===text)progress.textContent="";},4000);
    }).observe(progress,{childList:true,characterData:true,subtree:true});
  }
initPaneProgressDisplay();
function setStatus(value) {
  if (statusNode) statusNode.textContent = value;
  if(value==="已连接 DSH，等待指令")showConnection("connected","已连接");
  else if(/失败|被拒绝/.test(value))showConnection("failed","连接异常",value);
  else if(/重连中/.test(value))showConnection("pending","正在重连",value);
  else showConnection("pending",/刷新/.test(value)?"正在刷新":"正在连接",/刷新/.test(value)?"":value);
}

async function enableStartupAndHide() {
  // 共享运行时让加载项在后台保持存活，DSH 才能随时下发命令。
  try {
    if (Office.addin?.setStartupBehavior) await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  } catch (error) {
    log("startup behavior unavailable", { message: error.message });
  }
}

async function registerSession() {
  // 身份读不出来就按失败处理，不注册半截身份：会话没有可验证文档键的话面板会标"文档身份无效"。
  const documentIdentity = await readDocumentIdentity();
  const documentName = documentIdentity.name || "未命名文档";
  const documentKey = officeDocumentKey(documentIdentity);
  if (!documentKey) throw new Error("无法识别当前文档身份");
  const normalizedHost = host === "Excel" ? "excel" : host === "Word" ? "word" : String(host || "").toLowerCase();
  // 会话号由文档键决定：同一个文档重开、重新注册都回到同一个会话，绑定的对话不会丢。
  const nextSessionId = `office-${normalizedHost}-${officeHash(documentKey)}`;
  const json = await request("/api/sessions/register", {
    method: "POST",
    body: JSON.stringify({
      sessionId: nextSessionId,
      token: token || undefined,
      host,
      documentName,
      documentKey,
      documentIdentity,
      capabilities: capabilitiesForHost(),
      commandProtocol: "execution-id-v1",
      clientVersion: OFFICE_CONNECTOR_CLIENT_VERSION,
      clientBuild: OFFICE_CONNECTOR_CLIENT_BUILD,
    }),
  });
  token = json.token;
  sessionId = json.session.sessionId;
  officeHeartbeatIdentityAt = Date.now();
  officeHeartbeatIdentityUrl = Office.context?.document?.url || "";
  localStorage.setItem("officeConnectorSessionToken", token);
  localStorage.removeItem("officeConnectorSessionId");
  if (sessionNode) sessionNode.textContent = sessionId;
  const buildNode=document.getElementById("clientBuild"),versionNode=document.getElementById("pluginVersion");
  if(buildNode)buildNode.textContent=json.session.clientBuild||"未确认";
  if(versionNode)void fetchOfficeWithTimeout(bridgeUrl+"/api/update/check",{cache:"no-store"}).then(r=>r.ok?r.json():null).then(data=>{versionNode.textContent=data?.current?.version?"v"+data.current.version:"未确认";const hint=document.getElementById("serviceHint");if(hint)hint.textContent=data?.channel==="standalone-local"?"在本机连接器中授权当前文档后即可使用。":"在 DSH 中绑定当前文档后即可使用。";}).catch(()=>{versionNode.textContent="未确认";});
  if (documentNode) documentNode.textContent = documentName;
  setStatus("已连接 DSH，等待指令");
}

let officeHeartbeatInFlight = false;
let officeHeartbeatIdentityAt = 0;
let officeHeartbeatIdentityUrl = null;
async function heartbeat() {
  if (!token || !sessionId || officeHeartbeatInFlight) return;
  officeHeartbeatInFlight = true;
  try {
    const url = Office.context?.document?.url || "";
    let documentIdentity = null;
    if (url !== officeHeartbeatIdentityUrl || Date.now() - officeHeartbeatIdentityAt >= 15000) {
      documentIdentity = await readDocumentIdentity().catch(() => null);
      if (documentIdentity) {
        officeHeartbeatIdentityAt = Date.now();
        officeHeartbeatIdentityUrl = url;
      }
    }
    await request(`/api/sessions/${sessionId}/heartbeat`, {
      method: "POST",
      // Transport-only heartbeat cannot change the authoritative document key.
      body: JSON.stringify({ ...(documentIdentity ? { documentIdentity } : {}), commandProtocol: "execution-id-v1" }),
    });
    if(statusNode?.textContent?.startsWith("心跳失败："))setStatus("已连接 DSH，等待指令");
  } catch (error) {
    if (isRecoverableSessionError(error)) {
      setStatus("连接已刷新，正在重新注册会话");
      token = "";
      localStorage.removeItem("officeConnectorSessionToken");
      try { await registerSession(); } catch (registerError) { setStatus(`重新连接失败：${registerError.message}`); }
    } else setStatus(`心跳失败：${error.message}`);
  } finally { officeHeartbeatInFlight = false; }
}

const OFFICE_CONNECTOR_TOOL_HANDLERS = Object.assign(Object.create(null), {
  "excel.save_workbook": (input) => excelSaveWorkbook(input),
  "excel.read_selection": (input) => excelReadSelection(input),
  "excel.select_range": (input) => excelSelectRange(input),
  "excel.list_worksheets": (input) => excelListWorksheets(input),
  "excel.add_worksheet": (input) => excelAddWorksheet(input),
  "excel.set_gridlines": (input) => excelSetGridlines(input),
  "excel.set_worksheet_visibility": (input) => excelSetWorksheetVisibility(input),
  "excel.freeze_panes_verified": (input) => excelFreezePanesVerified(input),
  "excel.set_tab_color_verified": (input) => excelSetTabColorVerified(input),
  "excel.create_chart_verified": (input) => excelCreateChartVerified(input),
  "excel.list_charts_verified": (input) => excelListChartsVerified(input),
  "excel.rename_worksheet": (input) => excelRenameWorksheet(input),
  "excel.rename_worksheet_verified": (input) => excelRenameWorksheetVerified(input),
  "excel.delete_worksheet": (input) => excelDeleteWorksheet(input),
  "excel.read_range": (input) => excelReadRange(input),
  "excel.create_named_range_verified": (input) => excelCreateNamedRangeVerified(input),
  "excel.ensure_named_range_anchor": (input) => excelEnsureNamedRangeAnchor(input),
  "excel.read_named_range": (input) => excelReadNamedRange(input),
  "excel.write_range": (input) => excelWriteRange(input),
  "excel.format_range": (input) => excelFormatRange(input),
  "excel.format_range_batch": (input) => excelFormatRangeBatch(input),
  "excel.merge_cells_verified": (input) => excelMergeVerified(input,true),
  "excel.unmerge_cells_verified": (input) => excelMergeVerified(input,false),
  "excel.merge_cells": (input) => excelMergeCells(input),
  "excel.unmerge_cells": (input) => excelUnmergeCells(input),
  "excel.read_merged_cells": (input) => excelReadMergedCells(input),
  "excel.get_column_widths": (input) => excelGetColumnWidths(input),
  "excel.autofit_columns_verified": (input) => excelAutofitColumnsVerified(input),
  "excel.autofit_columns": (input) => excelAutofitColumns(input),
  "excel.apply_report_table_preset": (input) => excelApplyReportTablePreset(input),
  "excel.list_tables": (input) => excelListTables(input),
  "excel.add_table": (input) => excelAddTable(input),
  "excel.add_table_verified": (input) => excelStructuredTableVerified(input,true),
  "excel.format_table_verified": (input) => excelStructuredTableVerified(input,false),
  "excel.format_table": (input) => excelFormatTable(input),
  "excel.delete_table": (input) => excelDeleteTable(input),
  "excel.add_comment": (input) => excelAddComment(input),
  "excel.add_comment_verified": (input) => excelAddCommentVerified(input),
  "excel.insert_shape_verified": (input) => excelInsertShapeVerified(input),
  "excel.add_image_verified": (input) => excelPictureVerified(input,true),
  "excel.format_image_verified": (input) => excelPictureVerified(input,false),
  "excel.read_images_verified": (input) => excelReadPicturesVerified(input),
  "excel.add_image": (input) => excelAddImage(input),
  "excel.format_image": (input) => excelFormatImage(input),
  "excel.delete_image": (input) => excelDeleteImage(input),
  "excel.clear_range": (input) => excelClearRange(input),
  "excel.insert_range": (input) => excelInsertRange(input),
  "excel.insert_columns_verified": (input) => excelInsertColumnsVerified(input),
  "excel.delete_range": (input) => excelDeleteRange(input),
  "excel.list_validation_verified": (input) => excelListValidationVerified(input),
  "excel.set_data_validation": (input) => excelSetDataValidation(input),
  "excel.get_data_validation": (input) => excelGetDataValidation(input),
  "excel.list_comments": (input) => excelListComments(input),
  "excel.read_used_range": (input) => excelReadUsedRange(input),
  "excel.find_cells": (input) => excelFindCells(input),
  "excel.write_blocks": (input) => excelWriteBlocks(input),
  "word.read_selection": (input) => wordReadSelection(input),
  "word.read_document_identity": (input) => wordReadDocumentIdentity(input),
  "word.save_document": (input) => wordSaveDocument(input),
  "word.insert_paragraphs_at_anchor_verified": (input) => wordInsertParagraphsAtAnchorVerified(input),
  "word.insert_text": (input) => wordInsertText(input),
  "word.add_comment": (input) => wordAddComment(input),
  "word.add_comment_to_range": (input) => wordAddCommentToRange(input),
  "word.add_comments_verified": (input) => wordAddCommentsVerified(input),
  "word.find_text": (input) => wordFindText(input),
  "word.replace_text_tracked": (input) => wordReplaceTextTracked(input),
  "word.replace_text_batch": (input) => wordReplaceTextBatch(input),
  "word.read_comments": (input) => wordReadComments(input),
  "word.read_revisions": (input) => wordReadRevisions(input),
  "word.read_tables": (input) => wordReadTables(input),
  "word.apply_table_settings": (input) => wordApplyTableSettings(input),
  "word.select_table": (input) => wordSelectTable(input),
  "word.navigate_verified": (input) => wordNavigateVerified(input),
  "word.read_table_style": (input) => wordReadTableStyle(input),
  "word.format_tables": (input) => wordFormatTables(input),
  "word.copy_table_style": (input) => wordCopyTableStyle(input),
  "word.read_document_structure": (input) => wordReadDocumentStructure(input),
  "word.insert_table": (input) => wordInsertTable(input),
  "word.replace_table_values": (input) => wordReplaceTableValues(input),
  "word.replace_table_values_verified": (input) => wordReplaceTableValuesVerified(input),
  "word.insert_table_axes_verified": (input) => wordInsertTableAxesVerified(input),
  "word.insert_table_at_anchor_verified": (input) => wordInsertTableAtAnchorVerified(input),
  "word.ensure_table_sync_anchor_verified": (input) => wordEnsureTableSyncAnchorVerified(input),
  "word.ensure_table_sync_anchor": (input) => wordEnsureTableSyncAnchor(input),
  "word.resolve_table_sync_anchor": (input) => wordResolveTableSyncAnchor(input),
  "word.insert_image": (input) => wordInsertImage(input),
  "word.insert_image_verified": (input) => wordInsertImageVerified(input),
  "word.read_images_verified": () => wordReadImagesVerified(),
  "word.format_image_verified": (input) => wordFormatImageVerified(input),
  "word.format_image": (input) => wordFormatImage(input),
  "word.delete_image": (input) => wordDeleteImage(input),
  "word.format_table": (input) => wordFormatTable(input),
  "word.merge_table_cells_verified": (input) => wordMergeTableVerified(input,true),
  "word.unmerge_table_cells_verified": (input) => wordMergeTableVerified(input,false),
  "word.merge_table_cells": (input) => wordMergeTableCells(input),
  "word.unmerge_table_cells": (input) => wordUnmergeTableCells(input),
  "word.read_merged_cells": (input) => wordReadMergedCells(input),
  "word.set_paragraph": (input) => wordSetParagraph(input),
  "word.format_paragraphs": (input) => wordFormatParagraphs(input),
  "word.format_paragraphs_verified": (input) => wordFormatParagraphsVerified(input),
  "word.insert_table_verified": (input) => wordInsertTableVerified(input),
  "word.format_table_cells_verified": (input) => wordFormatTableCellsVerified(input),
  "word.format_table_verified": (input) => wordFormatTableVerified(input),
  "word.apply_document_preset": (input) => wordApplyDocumentPreset(input),
  "word.format_news_article": (input) => wordFormatNewsArticle(input),
  "word.apply_style_verified": (input) => wordApplyStyleVerified(input),
  "word.apply_style": (input) => wordApplyStyle(input),
  "word.format_selection": (input) => wordFormatSelection(input),
});

async function executeCommand(command) {
  if (command.input?.executionMode === "incremental" && command.toolName === "word.replace_text_batch") {
    const engine = globalThis.ConnectorIncremental;
    if (!engine) throw wordBatchError("PLAN_RUNTIME_MISSING", "Incremental runtime not loaded.");
    const input = command.input, target = command.target || input.__wpsConnectorTarget;
    const guard = async () => {
      const actual = officeDocumentKey(await readDocumentIdentity());
      if (!target?.documentKey || target.documentKey !== actual || target.sessionId !== sessionId)
        throw wordBatchError("COMMAND_TARGET_MISMATCH", "Target Word document changed; stopped.");
    };
    return engine.executeText({ input,host:"word",guard,onProgress:p=>{engine.report(p);command.__incrementalProgressReporter?.(p);},
      preflight:items=>wordReplaceTextBatch({...input,items,verifyAfterBatch:true},{preflightOnly:true}),
      apply:(item,snapshot,count)=>wordReplaceTextBatch({...input,items:[item],verifyAfterBatch:true},{expectedSnapshot:snapshot,expectedCount:count}),
      applyGroup:(items,snapshot,counts)=>wordReplaceTextBatch({...input,items,verifyAfterBatch:true},{expectedSnapshot:snapshot,expectedCounts:counts}),
    });
  }
  if (command.input?.executionMode === "incremental" && command.toolName === "excel.write_blocks") {
    const engine = globalThis.ConnectorIncremental;
    if (!engine) throw excelBatchError("PLAN_RUNTIME_MISSING", "Incremental runtime not loaded; reopen the add-in.");
    const input = command.input, target = command.target || input.__wpsConnectorTarget;
    const guard = async () => {
      const actual = officeDocumentKey(await readDocumentIdentity());
      if (!target?.documentKey || target.documentKey !== actual || target.sessionId !== sessionId)
        throw excelBatchError("COMMAND_TARGET_MISMATCH", "Target Office workbook changed; stopped.");
    };
    return engine.execute({
      input, host: "excel", guard, onProgress:p=>{engine.report(p);command.__incrementalProgressReporter?.(p);},
      preflight: async blocks => {
        const r = await excelWriteBlocksBatch({ ...input, continueOnError:false, overwriteConfirmed:false, verifyAfterBatch: true }, blocks, { preflightOnly: true });
        return r.ok ? r : { ok: false, failure: r.results?.find(x => x.error && !x.skipped)?.error || r.results?.[0]?.error };
      },
      apply: (block, snapshot) => excelWriteBlocksBatch({ ...input, continueOnError:false, overwriteConfirmed:false, verifyAfterBatch: true }, [block], { expectedSnapshots: [snapshot] }),
      finalCheck: async blocks => Excel.run(async context => {
        const ranges=blocks.map(b=>({b,range:context.workbook.worksheets.getItem(b.sheetName).getRange(b.address)}));
        for(const x of ranges)x.range.load(["values","text","formulas"]);
        await context.sync();
        const errors=[];let count=0;
        const codes=new Set(["#REF!","#DIV/0!","#VALUE!","#NAME?","#N/A","#NULL!","#NUM!","#SPILL!","#CALC!","#GETTING_DATA"]);
        for(const {b,range} of ranges)for(let r=0;r<b.formulas.length;r++)for(let c=0;c<b.formulas[r].length;c++){
          if(typeof b.formulas[r][c]!=="string"||!b.formulas[r][c].startsWith("="))continue;
          const value=range.values?.[r]?.[c], text=range.text?.[r]?.[c];
          if(value===undefined||value===null||text===undefined||value===b.formulas[r][c]||!excelFormulaStringsEqual(range.formulas?.[r]?.[c],b.formulas[r][c])||codes.has(String(value).toUpperCase())||codes.has(String(text).toUpperCase())) {
            count++;if(errors.length<20)errors.push({sheetName:b.sheetName,address:b.address,rowOffset:r,columnOffset:c,error:String(text??value??"UNAVAILABLE")});
          }
        }
        return {ok:count===0,checkedChunks:ranges.length,failureCount:count,failures:errors};
      }),
    });
  }
  const officeCommandResult = await executeOfficeCommand(command);
  if (officeCommandResult) return officeCommandResult;
  const handler = OFFICE_CONNECTOR_TOOL_HANDLERS[command.toolName];
  if (handler) return handler(command.input);
  throw new Error(`Unsupported command: ${command.toolName}`);
}

async function pollOnce(waitMs = 0) {
  if (!token || !sessionId) return { handled: false, waited: false, busy: false };
  const blocked = globalThis.officeConnectorReceiptBlocks || (globalThis.officeConnectorReceiptBlocks = Object.create(null));
  const firstBlock = Object.values(blocked)[0];
  if (firstBlock) {
    setStatus(`命令回执被拒绝（${firstBlock.code || firstBlock.httpStatus}），会话已阻断，请核实并对账`);
    return { handled: false, waited: false, busy: true, blocked: true };
  }
  const query = waitMs > 0 ? `?waitMs=${Math.min(Math.max(Math.floor(waitMs), 0), 25000)}` : "";
  const json = await request(`/api/sessions/${sessionId}/commands/next${query}`, { method: "GET" });
  // 服务端真的挂起等过（waited）就不用再补睡；忙或旧版立即返回才补一个短等待。
  if (!json.command) return { handled: false, waited: json.waited === true, busy: json.busy === true };
  const identity = { sessionId, executionId: json.command.executionId, documentKey: json.command.target?.documentKey || json.command.input?.__wpsConnectorTarget?.documentKey, toolName: json.command.toolName };
  let heartbeatBusy = false;
  let incrementalProgress = null, lastProgressSent = 0;
  const sendIncrementalProgress = (progress) => {
    incrementalProgress = progress;
    if (Date.now() - lastProgressSent < 500 && progress.phase === "writing") return;
    lastProgressSent = Date.now();
    void request("/api/commands/" + json.command.commandId + "/heartbeat", { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId, progress }) }).catch(() => {});
  };
  if (json.command.input?.executionMode === "incremental") json.command.__incrementalProgressReporter = sendIncrementalProgress;
  const heartbeatTimer = setInterval(() => {
    if (heartbeatBusy || !identity.executionId) return;
    heartbeatBusy = true;
    void request(`/api/commands/${json.command.commandId}/heartbeat`, { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId, ...(incrementalProgress ? { progress: incrementalProgress } : {}) }) })
      .catch(() => {}).finally(() => { heartbeatBusy = false; });
  }, 5000);
  let receipt;
  try {
    const target = json.command.input?.__wpsConnectorTarget;
    const currentKey = officeDocumentKey(await readDocumentIdentity());
    if (!target?.documentKey || !currentKey || target.sessionId !== sessionId || target.documentKey !== currentKey || String(target.host || '').toLowerCase() !== String(host || '').toLowerCase()) {
      const mismatch = new Error("无法确认命令目标与当前 Office 文档一致，已拒绝执行。");
      mismatch.code = "COMMAND_TARGET_MISMATCH";
      throw mismatch;
    }
    const result = await executeCommand(json.command);
    receipt = { ...identity, ok: true, result };
  } catch (error) {
    const detail={code:error.code||"ADDIN_ERROR",message:error.message,details:error.details||null},redactor=globalThis.ConnectorIncremental?.redactImageDiagnostic;
    const safeDetail=typeof redactor==="function"?redactor(detail,json.command.input):{code:detail.code,message:"Native operation failed; diagnostic payload withheld."};
    receipt = { ...identity, ok: false, error:safeDetail };
    log("command failed", { message:safeDetail.message });
  } finally {
    clearInterval(heartbeatTimer);
    delete json.command.__incrementalProgressReporter;
  }
  let receiptBody = JSON.stringify(receipt);
  // Read-only results may exceed the bridge's 8 MiB receipt limit. Return a
  // small explicit error instead of permanently blocking the command channel.
  // Never replace the receipt of any write or ambiguous operation.
  if (receipt.ok && receiptBody.length > 2796202 && /^(?:excel\.(?:read_range|read_used_range|find_cells)|word\.(?:read_document_structure|read_tables))$/.test(identity.toolName)) {
    let bytes = 0;
    for (const char of receiptBody) {
      const code = char.codePointAt(0);
      bytes += code <= 0x7f ? 1 : code <= 0x7ff ? 2 : code <= 0xffff ? 3 : 4;
      if (bytes > 8388608) break;
    }
    if (bytes > 8388608) receiptBody = JSON.stringify({ ...identity, ok: false, error: {
      code: "READ_RESULT_TOO_LARGE", message: "Read result exceeds the bridge limit; retry with smaller ranges, pages or fewer fields.", details: { maxBytes: 8388608 },
    } });
  }
  for (;;) {
    try {
      await request(`/api/commands/${json.command.commandId}/result`, { method: "POST", body: receiptBody });
      break;
    } catch (error) {
      const status = Number(error?.httpStatus || 0);
      const code = String(error?.code || "");
      const permanent = /^(COMMAND_|RECEIPT_|UNAUTHORIZED|FORBIDDEN|INVALID_SESSION_TOKEN|SESSION_NOT_FOUND)/.test(code)
        || (status >= 400 && status < 500 && ![408, 425, 429].includes(status));
      if (permanent) {
        blocked[sessionId] = { commandId: json.command.commandId, receiptBody, code, httpStatus: status };
        setStatus(`命令回执被拒绝（${code || status}），会话已阻断，请核实并对账`);
        log("command receipt blocked", { sessionId, commandId: json.command.commandId, code, httpStatus: status });
        return { handled: false, waited: false, busy: true, blocked: true };
      }
      await new Promise((resolve) => setTimeout(resolve, 2000));
    }
  }
  return { handled: true, waited: false, busy: false };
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
    try {
      const outcome = await pollOnce(20000);
      retryDelayMs = 250;
      if (outcome.blocked) { await waitForCommandLoop(5000); continue; }
      // 旧版 Bridge 忽略 waitMs 立即返回 command:null，或会话正忙时，补一个短等待避免空转。
      if (!outcome.handled && !outcome.waited) await waitForCommandLoop(250);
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
        setStatus(`命令通道重连中：${error.message}`);
      }
      await waitForCommandLoop(retryDelayMs);
      retryDelayMs = Math.min(retryDelayMs * 2, 5000);
    }
  }
}

refreshButton?.addEventListener("click", () => {
  setStatus("正在刷新连接状态…");
  registerSession().catch((error) => setStatus(`连接 DSH 失败：${error.message}`));
});

Office.onReady(async (info) => {
  host = info.host === Office.HostType.Excel ? "Excel" : info.host === Office.HostType.Word ? "Word" : String(info.host);
  if (hostNode) hostNode.textContent = host;
  if(document.body?.dataset)document.body.dataset.host=host.toLowerCase();
  setStatus("Office 已初始化，正在连接 DSH");
  try {
    await enableStartupAndHide();
    await registerSession();
    void startCommandLoop();
    setInterval(() => { void heartbeat(); }, 5000);
  } catch (error) {
    setStatus(`连接 DSH 失败：${error.message}`);
    log("register failed", { message: error.message });
  }
});

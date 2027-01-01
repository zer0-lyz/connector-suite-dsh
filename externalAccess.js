// Optional external-document authority. Separate principal; never synthesizes a DSH identity.
// Reuses the same in-process native command queue, locks and verified host execution.
import { randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';
import { canonicalRequestDigest, canonicalDocumentKey, documentKeyFor, pruneOfflineSessions, enqueueCommand, waitForCommand, publicCommand, COMMAND_STATUS, commandHoldsWriteLock, commandPumpStatus } from './sessionStore.js';
import { trustedDocumentIdentity, deepseekBindingStatus, findBindingForSession, savedAgentThread, acquireDocumentLock, releaseDocumentLock, renewDocumentLock, peekDocumentLock, recordDocumentWriteAudit } from './bindingStore.js';
import { INCREMENTAL_CLIENT_BUILD, INCREMENTAL_TOOLS, incrementalCapabilities } from './capabilities.js';
import { normalizeDocumentMatrixInput } from './documentTools.js';
import { policyGroup, registryEntries, mcpToolNames } from './capabilityRegistry.js';
import { serviceVersionSnapshot } from './serviceVersion.js';

const FAIL = (code, message, details = {}) => Object.assign(new Error(message), {code, details});
const READ = new Set(policyGroup("READ"));
// Audited document-local read interfaces. They reuse native handlers, with
// explicit target/resources and host read-budget guard; no filesystem access.
const BOUNDED_READ = new Set(policyGroup("BOUNDED_READ"));
const WPP_TABLE_READ=new Set(["wpp.read_cell_format","wpp.read_column_widths","wpp.read_row_heights","wpp.read_table_cell","wpp.read_table_cell_styles","wpp.read_table_format","wpp.read_table_format_range","wpp.read_table_format_sample","wpp.read_table_structure","wpp.read_merged_cells"]);
function boundedReadInput(name,copy){
  const fail=m=>{throw FAIL("EXTERNAL_BOUNDED_READ_ARGUMENT",m);},int=(v,min,max)=>Number.isInteger(v)&&v>=min&&v<=max;
  const string=(v,max=200)=>typeof v==="string"&&v.trim()===v&&v.length>0&&v.length<=max;
  const a1=(v,max)=>{
    if(typeof v!=="string")return false;const m=/^([A-Z]{1,3})([1-9][0-9]{0,6})(?::([A-Z]{1,3})([1-9][0-9]{0,6}))?$/i.exec(v);if(!m)return false;
    const col=t=>[...t.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0),c1=col(m[1]),c2=col(m[3]||m[1]),r1=Number(m[2]),r2=Number(m[4]||m[2]);
    return c1<=c2&&r1<=r2&&c2<=16384&&r2<=1048576&&(r2-r1+1)*(c2-c1+1)<=max;
  };
  if(name.startsWith("et.")||name.startsWith("excel.")){
    if(name==="excel.read_named_range"){if(!string(copy.anchorName,128)||!/^[_\p{L}][_\p{L}\p{N}.]*$/u.test(copy.anchorName))fail("Explicit local named range only.");}
    else if(!string(copy.sheetName,31))fail("Explicit worksheet required.");
    if(name.endsWith("find_cells")){if(!a1(copy.address,20000)||!string(copy.query,200))fail("Explicit local search range <=20,000 cells and query required.");if(copy.maxResults!==undefined&&!int(copy.maxResults,1,200)||copy.maxCellCount!==undefined&&!int(copy.maxCellCount,1,20000))fail("Search budgets exceed limit.");copy.maxResults??=100;copy.maxCellCount??=20000;}
    else if(name.endsWith("read_merged_cells")||name.endsWith("get_data_validation")||name.endsWith("list_comments")){if(!a1(copy.address,2000))fail("Explicit local A1 range <=2,000 cells required.");if(name==="et.read_merged_cells"){if(copy.maxCells!==undefined&&!int(copy.maxCells,1,2000))fail("Merged read limit 2,000.");copy.maxCells??=2000;}}
    else if(name==="et.inspect_sheet_overlays"){if(copy.maxItems!==undefined&&!int(copy.maxItems,1,100)||copy.maxRows!==undefined&&!int(copy.maxRows,1,50)||copy.maxColumns!==undefined&&!int(copy.maxColumns,1,20))fail("Overlay budget exceeded.");copy.maxItems??=100;copy.maxRows??=50;copy.maxColumns??=20;copy.includeValidation??=false;}
    else if(name==="et.read_row_outline"){const ranges=copy.ranges??[{startRow:copy.startRow,endRow:copy.endRow}];if(!Array.isArray(ranges)||!ranges.length||ranges.length>20||ranges.some(r=>!int(r.startRow,1,1048576)||!int(r.endRow,r.startRow,1048576))||ranges.reduce((n,r)=>n+r.endRow-r.startRow+1,0)>500)fail("Exact row outline ranges <=500 total rows.");}
  }
  if(WPP_TABLE_READ.has(name)){
    if(!int(copy.tableIndex,1,50))fail("Explicit one-based tableIndex required.");
    if(["wpp.read_cell_format","wpp.read_table_cell"].includes(name)&&(!int(copy.row,1,200)||!int(copy.column??copy.col,1,50)))fail("Exact native row/column required.");
    if(copy.cells!==undefined&&(!Array.isArray(copy.cells)||!copy.cells.length||copy.cells.length>100||copy.cells.some(c=>!int(c.row,1,200)||!int(c.column??c.col,1,50))))fail("Explicit cells <=100.");
    const bounds=["startRow","endRow","startCol","endCol","startColumn","endColumn"];
    if(bounds.some(k=>copy[k]!==undefined)){
      const c1=copy.startCol??copy.startColumn,c2=copy.endCol??copy.endColumn;
      if(!int(copy.startRow,1,200)||!int(copy.endRow,copy.startRow,200)||!int(c1,1,50)||!int(c2,c1,50)||(copy.endRow-copy.startRow+1)*(c2-c1+1)>200)fail("Explicit bounded table rectangle <=200 cells.");
    }
    if(copy.fields!==undefined&&(!Array.isArray(copy.fields)||copy.fields.length>50||copy.fields.some(x=>!string(x,100))))fail("Invalid format field list.");
  }
  if(name==="wpp.get_paragraph_range"&&!int(copy.index,1,2000))fail("Explicit paragraph index required.");
  if(name==="wpp.read_text_format"&&(!int(copy.start,0,200000)||!int(copy.end,copy.start,200000)||copy.end-copy.start>20000))fail("Explicit normalized text range <=20,000 characters required.");
  if(name==="wpp.find_block"){if(!string(copy.anchorText,500)||copy.options?.includeFollowingParagraphs!==undefined&&!int(copy.options.includeFollowingParagraphs,0,20))fail("Explicit anchor and bounded following paragraphs required.");copy.options={...copy.options,includeFollowingParagraphs:copy.options?.includeFollowingParagraphs??20};}
  if(name==="wpp.compare_paragraph_format"){
    if(!int(copy.sourceParagraphIndex,1,2000))fail("Explicit source paragraph required.");
    if(copy.targetParagraphIndexes!==undefined){if(!Array.isArray(copy.targetParagraphIndexes)||!copy.targetParagraphIndexes.length||copy.targetParagraphIndexes.length>50||copy.targetParagraphIndexes.some(i=>!int(i,1,2000)))fail("At most fifty explicit target paragraphs.");}
    else if(!int(copy.startParagraphIndex,1,2000)||!int(copy.endParagraphIndex,copy.startParagraphIndex,2000)||copy.endParagraphIndex-copy.startParagraphIndex>=50)fail("Explicit bounded target paragraph range <=50.");
  }
  if(name==="wpp.list_styles"){if(copy.maxItems!==undefined&&!int(copy.maxItems,1,500)||copy.budgetMs!==undefined&&!int(copy.budgetMs,100,8000))fail("Style read budget exceeded.");copy.maxItems??=200;copy.budgetMs??=5000;}
  if(name==="word.resolve_table_sync_anchor"&&!string(copy.anchorTag,128))fail("Explicit existing content-control tag required.");
  if(name==="word.read_merged_cells"){if(!int(copy.tableIndex,0,49)||copy.target!==undefined&&copy.target!=="tableIndex")fail("Explicit zero-based native tableIndex required.");copy.target="tableIndex";}
  return {...copy,__externalBoundedRead:true};
}
const WRITE = new Set(INCREMENTAL_TOOLS);
const DELETE_BLANK="et.delete_worksheet";
const VIEW = new Set(policyGroup("VIEW"));
const VISIBILITY = new Set(policyGroup("VISIBILITY"));
const NAV = new Set(policyGroup("NAV"));
const SAFE_DOC = new Set(policyGroup("SAFE_DOC"));
const STRUCTURE = new Set(policyGroup("STRUCTURE"));
const SAVE = new Set(policyGroup("SAVE"));
// Save tools require edit-save scope; Excel supports native existing-workbook save only.
const SCHEMAS = new Map(registryEntries().map(t=>[t.id,t.schema]));
const SCOPES = new Set(['read','edit','edit-save']);
const ROUTING = new Set(['sessionId','documentId','threadId','conversationId','projectId','projectName','projectPath','threadCwd','threadTitle','documentRole','bindingId','documentKey','documentName','documentIdentity','binding','host','agentProvider','operationScope','actor','authScope','target','__wpsConnectorTarget','requestId','idempotencyKey','commandId']);
const DOCUMENT_DEMAND = Object.freeze({kind:'document',areas:[],reason:'external-single-writer'});
const MAX_GRANTS = 128, MAX_REQUESTS = 256;
const token = () => randomBytes(32).toString('hex');
const eq=(a,b)=>{if(typeof a!=='string'||typeof b!=='string')return false;const x=Buffer.from(a),y=Buffer.from(b);return x.length===y.length&&timingSafeEqual(x,y);};
const own=(obj,k)=>Object.prototype.hasOwnProperty.call(obj,k);
const plain=x=>x!==null&&typeof x==='object'&&!Array.isArray(x);
function assertFields(value, allowed) {
  if(!plain(value)||Object.keys(value).some(k=>!allowed.includes(k)))throw FAIL('EXTERNAL_INVALID_REQUEST','Unexpected external request fields.');
}
function ident(session) {
  const exact=trustedDocumentIdentity(session);
  if(!exact)return null;
  const fingerprint=canonicalRequestDigest({...exact,clientBuild:session.clientBuild,clientVersion:session.clientVersion??null,commandProtocol:session.commandProtocol,registeredAt:session.registeredAt??null,sessionStartedAt:session.sessionStartedAt??null,documentName:session.documentName??null});
  return {...exact, fingerprint};
}
function sameTarget(command,session) {
  return command.target?.host===session.host&&command.target?.documentKey===canonicalDocumentKey(documentKeyFor(session));
}
function isOccupied(store,session) {
  // Existing or stale binding is occupancy, not authorization. No automatic handoff.
  return !!session.binding||!!findBindingForSession(store,session)||deepseekBindingStatus(store,session,null)!=='unbound'||!!savedAgentThread(store,session,'codex')||!!savedAgentThread(store,session,'zcode');
}
function allowedNames(host,scope) {
  return mcpToolNames(host,scope);
}
export function externalToolSchemas(host, scope) {
  return allowedNames(host,scope).map(name=>{
    const original=SCHEMAS.get(name),source=original.inputSchema||{};
    const {properties={},required=[],...rest}=source;
    const safeProps=Object.fromEntries(Object.entries(properties).filter(([k])=>!ROUTING.has(k)));
    if(BOUNDED_READ.has(name)){const need=new Set(required.filter(k=>!ROUTING.has(k)));if((name.startsWith("et.")||name.startsWith("excel."))&&name!=="excel.read_named_range")need.add("sheetName");if(/\.(?:find_cells|read_merged_cells|get_data_validation|list_comments)$/.test(name)&&/^(et|excel)\./.test(name))need.add("address");if(WPP_TABLE_READ.has(name)||name==="word.read_merged_cells")need.add("tableIndex");if(name==="wpp.read_text_format"){need.add("start");need.add("end");}return {name,description:original.description+" Bounded external read on explicitly authorized native document; actual coverage/warnings remain visible.",inputSchema:{...rest,type:"object",properties:safeProps,required:[...need],additionalProperties:false}};}
    if(NAV.has(name))return {name,description:"Explicit visible worksheet and local A1 range navigation only; native active sheet/selection verified. Does not alter contents; never used automatically for background writes.",inputSchema:{type:"object",properties:{sheetName:{type:"string"},address:{type:"string"}},required:["sheetName","address"],additionalProperties:false}};
    if(name===DELETE_BLANK)return {name,description:'Delete only an explicitly confirmed, proven-empty default Sheet1 in the authorized ET workbook; native content/formula/object checks, last-sheet protection, before/after worksheet lists. No force or arbitrary deletion. Only user requested removal.',inputSchema:{type:'object',properties:{sheetName:{type:'string',enum:['Sheet1']},confirmBlank:{type:'boolean',const:true}},required:['sheetName','confirmBlank'],additionalProperties:false}};
    if(STRUCTURE.has(name))return {name,description:'Add one explicitly named worksheet, no overwrite/delete/rename; native baseline and readback verify all existing sheet names preserved. Duplicate names rejected before native write.',inputSchema:{type:'object',properties:{name:{type:'string'},activate:{type:'boolean'}},required:['name'],additionalProperties:false}};
    return {name,description:original.description,inputSchema:{...rest,type:'object',properties:safeProps,required:required.filter(k=>!ROUTING.has(k)),additionalProperties:false}};
  });
}
function allowedInput(toolName,input) {
  if(!plain(input)||Object.keys(input).some(k=>ROUTING.has(k)||k.startsWith('__')))throw FAIL('EXTERNAL_ROUTING_REFUSED','Document and caller identity only come from the grant; routing fields are forbidden.');
  const schema=SCHEMAS.get(toolName)?.inputSchema;
  if(!schema||Object.keys(input).some(k=>!own(schema.properties||{},k)))throw FAIL('EXTERNAL_INVALID_ARGUMENT','Input contains a field outside the tool contract.');
  for(const k of schema.required||[])if(!ROUTING.has(k)&&!own(input,k))throw FAIL('EXTERNAL_INVALID_ARGUMENT','Missing required field: '+k);
  let copy=JSON.parse(JSON.stringify(input));
  if(BOUNDED_READ.has(toolName))return boundedReadInput(toolName,copy);
  if(NAV.has(toolName)){
    if(Object.keys(copy).some(k=>!["sheetName","address"].includes(k))||typeof copy.sheetName!=="string"||!copy.sheetName.trim()||copy.sheetName!==copy.sheetName.trim()||typeof copy.address!=="string"||!(/^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?$/i).test(copy.address))throw FAIL("EXTERNAL_NAVIGATION_ARGUMENT","Explicit sheetName and local A1 address required.");
    return {...copy,verifySelection:true};
  }
  if(VISIBILITY.has(toolName)){
    if(Object.keys(copy).some(k=>!["sheetName","visible"].includes(k))||typeof copy.sheetName!=="string"||!copy.sheetName.trim()||copy.sheetName!==copy.sheetName.trim()||typeof copy.visible!=="boolean")throw FAIL("EXTERNAL_VISIBILITY_ARGUMENT","Exact sheetName and boolean visible required.");
    return copy;
  }
  if(VIEW.has(toolName)){
    if(Object.keys(copy).some(k=>!["sheetName","showGridlines"].includes(k))||typeof copy.sheetName!=="string"||!copy.sheetName.trim()||copy.sheetName!==copy.sheetName.trim()||typeof copy.showGridlines!=="boolean")throw FAIL("EXTERNAL_GRIDLINES_ARGUMENT","Explicit sheetName and boolean showGridlines required.");
    return copy;
  }
  if(toolName===DELETE_BLANK){
    if(Object.keys(copy).some(k=>!['sheetName','confirmBlank'].includes(k))||copy.sheetName!=='Sheet1'||copy.confirmBlank!==true)throw FAIL('EXTERNAL_BLANK_DELETE_REFUSED','Only explicitly confirmed default Sheet1 is supported; arbitrary force/delete is forbidden.');
    return {sheetName:copy.sheetName,confirmBlank:true};
  }
  if(STRUCTURE.has(toolName)){
    if(Object.keys(copy).some(k=>!['name','activate'].includes(k))||typeof copy.name!=='string'||copy.name!==copy.name.trim()||!copy.name||copy.name.length>31||/[\[\]:*?\\/\x00-\x1f]/.test(copy.name)||copy.name.startsWith("'")||copy.name.endsWith("'")||copy.name.toLowerCase()==='history'||(copy.activate!==undefined&&typeof copy.activate!=='boolean'))throw FAIL('EXTERNAL_INVALID_SHEET_NAME','Provide one explicit valid worksheet name (1–31 chars) and optional boolean activate; no write.');
    return {name:copy.name,activate:copy.activate??false};
  }
  if(WRITE.has(toolName)){
    if(copy.executionMode!==undefined&&copy.executionMode!=='incremental')throw FAIL('EXTERNAL_INCREMENTAL_REQUIRED','External writes require the verified incremental mode.');
    if(copy.treatLeadingEqualsAsFormula===true)throw FAIL('EXTERNAL_FORMULA_IN_VALUES','Leading-equals inference is not safe in incremental mode. Use formulas/formulasJson/formulaTemplate and an explicit non-text number format; no write dispatched.');
    if(copy.overwriteConfirmed===true||copy.continueOnError===true||copy.verifyAfterBatch===false||copy.forceText===false)throw FAIL('EXTERNAL_UNSAFE_PLAN','Blanket overwrite, disabling verification, or legacy write flags are forbidden.');
    // Preserve stricter implicit tablePlanJson normalization; explicit reviewed blocks remain supported.
    if(copy.tablePlanJson===undefined)copy.executionMode='incremental';
    if(copy.executionMode==='incremental'&&copy.tablePlanJson!==undefined)delete copy.executionMode;
  }
  const explicitLiteralEquals=copy.treatLeadingEqualsAsFormula===false;
  copy=normalizeDocumentMatrixInput(toolName,copy);
  if(['et.write_blocks','excel.write_blocks'].includes(toolName)){
    for(const b of copy.blocks||[]){
      if(b.treatLeadingEqualsAsFormula===true)throw FAIL('EXTERNAL_FORMULA_IN_VALUES','Leading-equals inference is not safe in incremental mode. Use formulas/formulasJson/formulaTemplate and an explicit non-text number format; no write dispatched.');
      if(b.values?.some?.(row=>row.some?.(v=>typeof v==='string'&&v.trimStart().startsWith('=')))&&b.treatLeadingEqualsAsFormula!==false&&!explicitLiteralEquals)throw FAIL('EXTERNAL_FORMULA_IN_VALUES','Values contain leading-equals strings. Supply an explicit formula matrix/template with number format, or treatLeadingEqualsAsFormula:false for intentional literal text; no write dispatched.');
      if(b.formulas!==undefined||b.formulaTemplate!==undefined||b.formulaRanges?.length){
        const valid=v=>typeof v==='string'&&v.trim()!==''&&v.trim()!=='@';
        if(!valid(b.format?.numberFormat)&&!(Array.isArray(b.numberFormats)&&b.numberFormats.length&&b.numberFormats.every(row=>Array.isArray(row)&&row.length&&row.every(valid))))throw FAIL('EXTERNAL_FORMULA_FORMAT_REQUIRED','Formula blocks require an explicit non-text format.numberFormat or numberFormats matrix (e.g. General or 0.00); no write dispatched.');
      }
    }
  }
  if(WRITE.has(toolName)&&copy.executionMode!=='incremental')throw FAIL('EXTERNAL_INCREMENTAL_REQUIRED','External writes require the verified incremental mode.');
  if(WRITE.has(toolName)&&copy.blocks?.some?.(b=>b?.continueOnError===true||b?.verifyAfterBatch===false||b?.forceText===false||b?.treatLeadingEqualsAsFormula===true))throw FAIL('EXTERNAL_UNSAFE_PLAN','Unsafe legacy block flags.');
  return copy;
}
function safeCommandStatus(command) {
  const s=publicCommand(command);
  // Operator/status can inspect outcome only; no document contents or payload.
  return {commandId:s.commandId,toolName:s.toolName,status:s.status,error:s.error,lateReceiptCount:s.lateReceiptCount,holdsWriteLock:s.holdsWriteLock,reconciled:s.reconciled,createdAt:s.createdAt,lastHeartbeatAt:s.lastHeartbeatAt,progress:s.progress,receiptAt:s.receiptAt,imageMaterialRetained:s.imageMaterialRetained||false,...(s.hostTempMaterial?{hostTempMaterial:s.hostTempMaterial}:{}),businessStatus:command.result?.status??null,blocksOk:command.result?.blocksOk??null,verified:command.result?.verification?.ok??null};
}
function requestKey(requestId) {
  if(typeof requestId!=='string'||!/^[-A-Za-z0-9_.:]{1,128}$/.test(requestId)||requestId.startsWith('__structure:'))throw FAIL('EXTERNAL_REQUEST_ID_REQUIRED','A stable requestId is required (1–128 safe characters). Reuse it only for the identical request.');
  return requestId;
}
export function createExternalAccess({store, operatorToken=token(), now=()=>Date.now(), wait=waitForCommand, canGrant=()=>true,versionInfo=()=>serviceVersionSnapshot(store)}={}) {
  if(!store||typeof operatorToken!=='string'||operatorToken.length!==64)throw new Error('External authority needs the existing in-process store and independent operator capability.');
  const grants=new Map();
  const privilege=req=>{if(!eq(req.operatorToken,operatorToken))throw FAIL('EXTERNAL_OPERATOR_REQUIRED','Only the local operator can list/grant/revoke.');};
  function summary(g) {return {grantId:g.id,documentId:g.documentId,host:g.host,documentName:g.documentName,client:g.client,scope:g.scope,expiresAt:new Date(g.expiresAt).toISOString(),state:g.revoked?'revoked':g.expiresAt<=now()?'expired':'active',busy:!!g.pending,commands:[...store.commands.values()].filter(c=>c.authScope===g.scopeKey).map(safeCommandStatus)};}
  function target(g, {allowInactive=false}={}) {
    if(g.revoked||g.expiresAt<=now())throw FAIL('EXTERNAL_GRANT_EXPIRED','Grant expired/revoked; ask operator to explicitly authorize the next task.');
    pruneOfflineSessions(store);
    const s=store.sessions.get(g.documentId), identity=ident(s);
    if(!identity||identity.fingerprint!==g.fingerprint||s.host!==g.host||s.status!=='online') {g.revoked=true;throw FAIL('EXTERNAL_DOCUMENT_CHANGED','Document/session/build changed or is offline. Grant invalidated; renew explicitly.');}
    if(isOccupied(store,s)||s.operationScope?.mode==='selection'){g.revoked=true;throw FAIL('EXTERNAL_DOCUMENT_BOUND','Document is bound or scoped to another DSH task. Explicit handoff required; grant invalidated.');}
    if(!allowInactive&&(!incrementalCapabilities(s,commandPumpStatus(store,s)).incrementalReady))throw FAIL('EXTERNAL_CHANNEL_NOT_READY','Verified current host channel is not active. Reopen this document connector.');
    return s;
  }
  function lookup(req) {
    const g=grants.get(req.grantId);
    if(!g||!eq(req.grantToken,g.token))throw FAIL('EXTERNAL_GRANT_REQUIRED','A valid external document grant is required.');
    if(req.documentId!==g.documentId)throw FAIL('EXTERNAL_DOCUMENT_MISMATCH','Grant does not authorize this document.');
    return g;
  }
  function hasActiveGrant(session) {
    const identity=ident(session);
    return !!identity&&[...grants.values()].some(g=>g.documentKey===identity.documentKey&&g.host===session.host&&(!g.revoked&&g.expiresAt>now()||g.pending));
  }
  function listDocs() {
    pruneOfflineSessions(store);
    return [...store.sessions.values()].filter(s=>s.status==='online'&&ident(s)).map(s=>{
      const occupied=isOccupied(store,s)||s.operationScope?.mode==='selection';
      const existing=[...grants.values()].some(g=>g.documentKey===ident(s).documentKey&&(!g.revoked&&g.expiresAt>now()||g.pending));
      const cap=incrementalCapabilities(s,commandPumpStatus(store,s));
      return {documentId:s.sessionId,documentName:s.documentName,host:s.host,identityFingerprint:ident(s).fingerprint,clientBuild:s.clientBuild,occupied,existingGrant:existing,incrementalReady:cap.incrementalReady,eligible:!occupied&&!existing&&cap.incrementalReady&&canGrant(s)};
    });
  }
  function grant(req) {
    assertFields(req,['op','operatorToken','documentId','identityFingerprint','scope','client','minutes','confirmedDocumentId']);
    privilege(req);
    if(!SCOPES.has(req.scope)||!['codex','dot'].includes(req.client)||!Number.isInteger(req.minutes)||req.minutes<1||req.minutes>60||req.confirmedDocumentId!==req.documentId)throw FAIL('EXTERNAL_EXPLICIT_CONFIRMATION_REQUIRED','Confirm the exact document, choose client codex/dot and read/edit/edit-save, TTL 1–60 minutes.');
    const entry=listDocs().find(x=>x.documentId===req.documentId);
    if(!entry||!entry.eligible||entry.identityFingerprint!==req.identityFingerprint)throw FAIL('EXTERNAL_DOCUMENT_NOT_ELIGIBLE','Document missing, occupied, changed, or channel not ready. No authorization created.');
    const s=store.sessions.get(req.documentId);
    if(peekDocumentLock(store,s).lock||[...store.commands.values()].some(c=>sameTarget(c,s)&&(c.status===COMMAND_STATUS.QUEUED||commandHoldsWriteLock(c))))throw FAIL('EXTERNAL_BUSY','Document has queued/active/unknown work; do not grant until reconciled.');
    if(grants.size>=MAX_GRANTS)throw FAIL('EXTERNAL_GRANT_LIMIT','Too many grants since bridge start; restart only after all work has settled.');
    const id=randomUUID(),g={id,token:token(),scopeKey:'external:'+id,documentId:entry.documentId,host:entry.host,documentName:entry.documentName,documentKey:ident(s).documentKey,fingerprint:entry.identityFingerprint,client:req.client,scope:req.scope,expiresAt:now()+req.minutes*60000,revoked:false,requests:new Map(),pending:null};
    grants.set(id,g);
    return {...summary(g),grantToken:g.token};
  }
  async function command(req) {
    assertFields(req,['op','grantId','grantToken','documentId','tool','input','requestId']);
    const g=lookup(req),s=target(g),id=requestKey(req.requestId);
    if(!allowedNames(g.host,g.scope).includes(req.tool))throw FAIL('EXTERNAL_TOOL_NOT_AUTHORIZED','This tool is not granted for this document/host/scope.');
    const input=allowedInput(req.tool,req.input),digest=canonicalRequestDigest({tool:req.tool,input});
    const prior=g.requests.get(id);
    if(prior){
      if(prior.digest!==digest)throw FAIL('IDEMPOTENCY_CONFLICT','Request ID already used with a different payload.');
      if(prior.promise)return prior.promise;
      if(STRUCTURE.has(req.tool)){
        if(prior.result)return prior.result;
        throw FAIL(prior.error?.code||'EXTERNAL_STRUCTURE_UNVERIFIED',prior.error?.message||'Worksheet operation has no verified final receipt; inspect sheet names, never replay.',prior.error?.details||{commandId:prior.commandId,replay:false});
      }
      if(prior.commandId){const existing=store.commands.get(prior.commandId);if(!existing)throw FAIL('IDEMPOTENCY_RESULT_EVICTED','Original command receipt was evicted; do not replay.');const result=await wait(existing);try{target(g,{allowInactive:true});}catch{throw FAIL("EXTERNAL_GRANT_INVALIDATED_AFTER_EXECUTION","Grant invalidated after execution; operator can inspect outcome without disclosing document contents.",{commandId:existing.commandId,possiblyApplied:true});}return {commandId:existing.commandId,documentId:g.documentId,...result};}
      throw FAIL(prior.error?.code||'EXTERNAL_REQUEST_CONSUMED',prior.error?.message||'This request ID is already consumed; no dispatch.');
    }
    if(g.pending)throw FAIL('EXTERNAL_BUSY','One execution owner per document; wait for the current request.');
    if(g.requests.size>=MAX_REQUESTS)throw FAIL('EXTERNAL_REQUEST_LIMIT','Grant request limit reached; release and authorize next task.');
    // Reject other queue/unknown work, rather than silently waiting or adopting another writer.
    if([...store.commands.values()].some(c=>sameTarget(c,s)&&(c.status===COMMAND_STATUS.QUEUED||commandHoldsWriteLock(c))))throw FAIL('EXTERNAL_BUSY','Document has unresolved work; inspect status, never replay.');
    const actor={actingThreadId:g.scopeKey,rootThreadId:g.scopeKey,delegationDepth:0,inherited:false,principalKind:'external',externalGrantId:g.id,externalClient:g.client};
    const structural=STRUCTURE.has(req.tool),writes=WRITE.has(req.tool)||SAVE.has(req.tool)||structural||VIEW.has(req.tool)||VISIBILITY.has(req.tool)||NAV.has(req.tool)||SAFE_DOC.has(req.tool);
    const entry={digest,promise:null,commandId:null,error:null};
    const execute=async()=>{
      let locked=false,keepLock=false;
      try{
        // Every external operation uses conservative document-exclusive locking. This
        // also prevents a DSH writer from executing while an external read is in flight.
        await acquireDocumentLock(store,s,actor,DOCUMENT_DEMAND,{waitMs:0});
        locked=true;
        const current=target(g);
        if(current!==s)throw FAIL('EXTERNAL_DOCUMENT_CHANGED','Document session object changed; no dispatch.');
        const send=(tool,payload,requestId,hold=false)=>{
          const session=target(g);
          if(session!==s)throw FAIL('EXTERNAL_DOCUMENT_CHANGED','Document session changed.');
          const cmd=enqueueCommand(store,session,tool,{...payload,sessionId:g.documentId},{authScope:g.scopeKey,requestId});
          cmd.actor=actor;cmd.documentDemand=DOCUMENT_DEMAND;
          cmd.externalHoldUntilVerified=hold;
          cmd.externalAuthorizationCheck=selected=>{
            const i=ident(selected);
            return !g.revoked&&g.expiresAt>now()&&store.sessions.get(g.documentId)===selected&&selected.status==='online'&&i?.fingerprint===g.fingerprint&&!isOccupied(store,selected)&&selected.operationScope?.mode!=='selection';
          };
          return cmd;
        };
        const namesFrom=r=>{
          if(!Array.isArray(r?.worksheets)||r.worksheets.some(x=>typeof x?.name!=='string'||!x.name)||Number(r.count??r.worksheetCount)!==r.worksheets.length)throw FAIL('EXTERNAL_STRUCTURE_UNVERIFIED','Invalid native worksheet-list receipt; no further mutation.');
          return r.worksheets.map(x=>x.name);
        };
        let before;
        if(structural){
          const scan=send(g.host+'.list_worksheets',{},'__structure:'+canonicalRequestDigest(id)+':before');
          before=namesFrom(await wait(scan));
          if(req.tool===DELETE_BLANK){
            if(before.length<2||before.filter(n=>n===input.sheetName).length!==1)throw FAIL('EXTERNAL_BLANK_DELETE_REFUSED','Exact default Sheet1 and another worksheet are required; no write dispatched.');
          }else if(before.some(n=>n.toLowerCase()===input.name.toLowerCase()))throw FAIL('EXTERNAL_SHEET_EXISTS','Worksheet name already exists; no write dispatched.');
          if(!renewDocumentLock(store,s,actor.actingThreadId))throw FAIL('EXTERNAL_BUSY','Document lock no longer held; no write dispatched.');
        }
        const cmd=send(req.tool,input,id,structural);
        entry.commandId=cmd.commandId;
        if(writes) recordDocumentWriteAudit(store,{commandId:cmd.commandId,toolName:req.tool,sessionId:g.documentId,documentName:current.documentName||'',demandSummary:DOCUMENT_DEMAND,...actor});
        try {
          const result=await wait(cmd);
          try{target(g,{allowInactive:true});}catch{throw FAIL("EXTERNAL_GRANT_INVALIDATED_AFTER_EXECUTION","Grant invalidated after execution; operator can inspect outcome without disclosing document contents.",{commandId:cmd.commandId,possiblyApplied:writes});}
          if(!structural)return {commandId:cmd.commandId,documentId:g.documentId,...result};
          if(!renewDocumentLock(store,s,actor.actingThreadId))throw FAIL('EXTERNAL_STRUCTURE_UNVERIFIED','Document lock lost after mutation; inspect actual sheets, never replay.',{commandId:cmd.commandId,replay:false,possiblyApplied:true});
          const scan=send(g.host+'.list_worksheets',{},'__structure:'+canonicalRequestDigest(id)+':after');
          const after=namesFrom(await wait(scan));
          target(g,{allowInactive:true});
          const deleting=req.tool===DELETE_BLANK;
          const others=deleting?before.filter(x=>x!==input.sheetName):after.filter(x=>x!==input.name);
          const ok=deleting?result.deleted===true&&result.blankVerified===true&&result.sheetName===input.sheetName&&after.length===before.length-1&&!after.includes(input.sheetName)&&JSON.stringify(others)===JSON.stringify(after):result.added===true&&result.sheetName===input.name&&after.length===before.length+1&&after.filter(x=>x===input.name).length===1&&JSON.stringify(others)===JSON.stringify(before);
          if(!ok)throw FAIL('EXTERNAL_STRUCTURE_UNVERIFIED','Native worksheet receipt or before/after verification mismatch; inspect actual sheets, never replay.',{commandId:cmd.commandId,replay:false,possiblyApplied:true});
          return entry.result={commandId:cmd.commandId,documentId:g.documentId,...result,verification:{ok:true,status:'passed',existingSheetNamesPreserved:true,beforeCount:before.length,afterCount:after.length,worksheetName:deleting?input.sheetName:input.name,...(deleting?{blankVerified:true,deletedOnlyConfirmedSheet:true}:{})}};
        }catch(e){keepLock=cmd.status===COMMAND_STATUS.UNKNOWN&&!cmd.reconciled&&writes;throw e;}
      }finally{if(locked&&!keepLock)releaseDocumentLock(store,s,actor.actingThreadId);}
    };
    // Reserve before awaiting anything. Same request ID returns the exact promise
    // even if the first transport timed out; failed/unknown IDs cannot replay.
    g.pending=id;
    const promise=execute().catch(error=>{if(!entry.commandId||structural)entry.error={code:error?.code,message:error?.message,details:error?.details};throw error;}).finally(()=>{entry.promise=null;if(g.pending===id)g.pending=null;});
    entry.promise=promise;g.requests.set(id,entry);
    return promise;
  }
  async function handle(req) {
    if(!plain(req))throw FAIL('EXTERNAL_INVALID_REQUEST','Expected a JSON request object.');
    if(req.op==='version'){assertFields(req,['op']);return versionInfo();}
    if(req.op==='list'){assertFields(req,['op','operatorToken']);privilege(req);return {documents:listDocs()};}
    if(req.op==='operator-status'){assertFields(req,['op','operatorToken']);privilege(req);return {grants:[...grants.values()].map(summary)};}
    if(req.op==='grant')return grant(req);
    if(req.op==='revoke'){assertFields(req,['op','operatorToken','grantId']);privilege(req);const g=grants.get(req.grantId);if(!g)throw FAIL('EXTERNAL_GRANT_REQUIRED','Grant unavailable (possibly bridge restart).');g.revoked=true;return summary(g);}
    if(req.op==='status'||req.op==='tools'){
      assertFields(req,['op','grantId','grantToken','documentId']);const g=lookup(req);target(g,{allowInactive:true});
      return req.op==='tools'?{...summary(g),tools:externalToolSchemas(g.host,g.scope)}:summary(g);
    }
    if(req.op==='command')return command(req);
    throw FAIL('EXTERNAL_INVALID_REQUEST','Unknown external operation.');
  }
  return {handle,operatorToken,hasActiveGrant,close(){for(const g of grants.values())g.revoked=true;}};
}

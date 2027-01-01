// Adapter-only authority. Separate credential from host and external MCP grants.
// All commands/locks/bindings use the standalone process's single existing store.
import { randomBytes,timingSafeEqual } from 'node:crypto';
import { unlink } from 'node:fs/promises';
import { writePrivateJson,readPrivateJson } from './externalTransport.js';
import { dshToolNames } from './capabilityRegistry.js';
import { listDocuments,listThreadBindings,bindDocument,unbindDocument } from './bindTools.js';
import { runTool,PRODUCT_VERSION } from './routes.js';
import { buildCommandChannel } from './statusTool.js';
import { reconcileAgentCommand } from './toolRunner.js';
import { commandIsActive,commandHoldsWriteLock,canonicalDocumentKey,documentKeyFor,commandPumpStatus } from './sessionStore.js';
import { peekDocumentLock,deepseekBindingStatus } from './bindingStore.js';
import { incrementalCapabilities } from './capabilities.js';
const allowed=new Set(dshToolNames());
const fail=(code,message)=>Object.assign(Error(message),{code});
const plain=x=>x!==null&&typeof x==='object'&&!Array.isArray(x);
const keys=(value,allowed)=>{if(!plain(value)||Object.keys(value).some(k=>!allowed.includes(k)))throw fail('DSH_ADAPTER_ARGUMENT','Unexpected adapter request fields.');};
const equal=(a,b)=>{if(typeof a!=='string'||typeof b!=='string')return false;const x=Buffer.from(a),y=Buffer.from(b);return x.length===y.length&&timingSafeEqual(x,y);};
const idFields=['threadId','threadTitle','projectId','projectName','projectPath','threadCwd','ungrouped','actingThreadId','rootThreadId','parentSessionId','delegationDepth','inherited'];
function identity(value){
 keys(value,idFields);
 for(const k of ['threadId','projectId','projectPath'])if(typeof value[k]!=='string'||!value[k].trim()||value[k].length>4096)throw fail('DSH_ADAPTER_IDENTITY_REQUIRED','Trusted DSH execution identity required.');
 for(const [k,v] of Object.entries(value))if(!['inherited','ungrouped','delegationDepth'].includes(k)&&(typeof v!=='string'||v.length>4096))throw fail('DSH_ADAPTER_IDENTITY_REQUIRED','Invalid DSH identity field.');
 if(value.inherited===true){
   if(value.rootThreadId!==value.threadId||!value.actingThreadId||value.actingThreadId===value.threadId||!value.parentSessionId||!Number.isInteger(value.delegationDepth)||value.delegationDepth<1||value.delegationDepth>16)throw fail('DSH_ADAPTER_IDENTITY_REQUIRED','Malformed inherited thread identity.');
 }else if(value.inherited!==undefined&&value.inherited!==false||value.rootThreadId&&value.rootThreadId!==value.threadId||value.actingThreadId&&value.actingThreadId!==value.threadId||value.delegationDepth&&value.delegationDepth!==0)throw fail('DSH_ADAPTER_IDENTITY_REQUIRED','Malformed root thread identity.');
 return value;
}
export function createDshAuthority({store,external,instanceId,file,httpPort,httpsPort}){
 let token=null,calls=0,mutating=false,changing=false;
 const active=()=>[...store.commands.values()].filter(c=>commandIsActive(c)||commandHoldsWriteLock(c));
 const isDshActive=()=>active().some(c=>String(c.authScope||'').startsWith('agent:'));
 const assertTarget=session=>{
   if(!session||external.hasActiveGrant(session))throw fail('DSH_DOCUMENT_EXTERNAL_GRANTED','An external grant owns this document. Revoke and reconcile it before DSH binding.');
   if(!incrementalCapabilities(session,commandPumpStatus(store,session)).incrementalReady)throw fail('DSH_HOST_NOT_READY','Reload the exact current native add-in build and wait for host channel.');
   const docKey=canonicalDocumentKey(documentKeyFor(session));
   if(peekDocumentLock(store,session).lock||active().some(c=>c.target?.host===session.host&&c.target?.documentKey===docKey))throw fail('DSH_DOCUMENT_BUSY','Document has queued, active or unknown commands; no binding change.');
 };
 const remove=async()=>{try{const old=await readPrivateJson(file);if(old.instanceId!==instanceId)throw Error('DSH adapter key belongs to another authority.');await unlink(file);}catch(e){if(e.code!=='ENOENT')throw e;}};
 async function enable(){
   if(token)return {enabled:true,alreadyEnabled:true};
   if(changing)throw fail('DSH_ADAPTER_BUSY','Adapter authorization changing.');
   changing=true;
   try{const next=randomBytes(32).toString('hex');await writePrivateJson(file,{schema:1,instanceId,adapterToken:next});token=next;return {enabled:true};}finally{changing=false;}
 }
 async function disable(){
   if(calls||isDshActive()||changing)throw fail('DSH_ADAPTER_BUSY','DSH calls or unknown commands must settle before disabling the client.');
   changing=true;try{token=null;await remove();return {enabled:false};}finally{changing=false;}
 }
 async function handle(req){
   keys(req,['op','adapterToken','instanceId','identity','args']);
   if(!token||changing||req.instanceId!==instanceId||!equal(req.adapterToken,token))throw fail('DSH_ADAPTER_AUTH_REQUIRED','Independent DSH adapter authorization required; external grants and host token cannot authenticate it.');
   const args=req.args;const op=req.op;
   if(op==='dsh-status'){
     keys(args,[]);const who=req.identity===null?null:identity(req.identity);
     const channel=who?buildCommandChannel(store,who):{available:false};
     if(channel.documentLocks){const own=new Set(channel.sessions.map(s=>s.sessionId));channel.documentLocks=channel.documentLocks.filter(l=>own.has(l.sessionId));}
     return {plugin:'connector-suite-dsh',authorityMode:'standalone-client',version:PRODUCT_VERSION,running:true,fixedPort:httpPort,httpsPort,commandChannel:channel,documentToolCount:allowed.size,note:'Single standalone service; DSH binding and MCP grant are distinct.'};
   }
   const who=identity(req.identity);
   if(mutating)throw fail('DSH_ADAPTER_BUSY','Binding mutation in progress.');
   const binding=op==='dsh-bind'||op==='dsh-unbind';
   if(binding){
     if(calls||isDshActive())throw fail('DSH_DOCUMENT_BUSY','DSH has active or unknown work; no binding change.');
     mutating=true;
   }
   calls++;
   try{
    if(op==='dsh-list'){keys(args,[]);return await listDocuments({threadId:who.threadId,identity:who});}
    if(op==='dsh-bindings'){keys(args,[]);return await listThreadBindings({threadId:who.threadId,identity:who});}
    if(op==='dsh-bind'){
      keys(args,['sessionId','threadTitle']);return await bindDocument({threadId:who.threadId,identity:who,...args,assertTarget});
    }
    if(op==='dsh-unbind'){
      keys(args,['sessionId','documentKey']);return await unbindDocument({threadId:who.threadId,identity:who,...args});
    }
    if(op==='dsh-reconcile'){
      keys(args,['commandId','decision','digest','reason','confirmedStopped','confirmed']);
      if(args.decision!=='accept')throw fail('DSH_ADAPTER_RECONCILE_RESTRICTED','Standalone only accepts actual matching late receipts; no abandon/force-unlock.');
      return reconcileAgentCommand(store,who,args);
    }
    if(op==='dsh-command'){
      keys(args,['tool','input']);if(!allowed.has(args.tool)||!plain(args.input))throw fail('DSH_ADAPTER_TOOL_REFUSED','Only registered native document tool IDs accepted.');
      // DocumentTools authenticated identity before RPC. Reject attempted
      // nested control-plane injection or reserved target fields.
      if(Object.keys(args.input).some(k=>k.startsWith('__')||['threadId','projectId','documentKey','documentIdentity','binding','bindingId','actor','authScope','grantToken','operatorToken','adapterToken'].includes(k)))throw fail('DSH_ADAPTER_ROUTING_REFUSED','Caller identity is never a model input.');
      const authorizeSession=session=>{
        const docKey=canonicalDocumentKey(documentKeyFor(session));
        if(!incrementalCapabilities(session,commandPumpStatus(store,session)).incrementalReady)throw fail('DSH_HOST_NOT_READY','Current exact native add-in build and active channel required.');
        if(!token||deepseekBindingStatus(store,session,who)!=='this-thread'||external.hasActiveGrant(session)||active().some(c=>String(c.authScope||'').startsWith('external:')&&c.target?.host===session.host&&c.target?.documentKey===docKey))throw fail('DSH_DOCUMENT_EXTERNAL_GRANTED','DSH binding or external ownership changed; no native dispatch.');
      };
      return await runTool(args.tool,args.input,{identity:who,authorizeSession});
    }
    throw fail('DSH_ADAPTER_ARGUMENT','Unknown DSH adapter operation.');
   }finally{calls--;if(binding)mutating=false;}
 }
 return {enable,disable,handle,close:disable,get enabled(){return !!token;},get busy(){return calls>0||changing;},get bindingMutation(){return mutating;}};
}

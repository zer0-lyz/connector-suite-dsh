// DSH is a client of the one standalone authority, never an additional host server.
// No operator token / grant token / arbitrary HTTP tool route is exposed here.
import { externalPaths, readPrivateJson, externalRpc } from './externalTransport.js';
import { registerDocumentTools } from './documentTools.js';
import { registerBindTools } from './bindTools.js';
import { registerStatusTool } from './statusTool.js';
import { registerBundledSkills } from './skillRegistration.js';
import { join } from 'node:path';
import { PRODUCT_VERSION } from './releaseVersion.js';
import { PANE_ROUTES, handlePaneFetch } from './paneRoutes.js';
export const dshClientPath=dir=>join(externalPaths(dir).dir,'dsh-adapter.json');
export function createDshClient({dir}={}){
 const paths=externalPaths(dir),file=dshClientPath(dir);
 async function rpc(op,identity,args={}){
  let cred;try{cred=await readPrivateJson(file);}catch{throw Object.assign(Error("DSH client not authorized or independent authority is offline. Enable the local adapter first."),{code:"DSH_ADAPTER_AUTH_REQUIRED"});}
  if(typeof cred.adapterToken!=='string'||typeof cred.instanceId!=='string')throw Error('DSH adapter is not independently authorized. Use the standalone operator to enable it.');
  return externalRpc(paths,{op,adapterToken:cred.adapterToken,instanceId:cred.instanceId,identity,args});
 }
 return {
   runner:(tool,input,{identity})=>rpc('dsh-command',identity,{tool,input}),
   listDocuments:({identity})=>rpc('dsh-list',identity),
   listThreadBindings:({identity})=>rpc('dsh-bindings',identity),
   bindDocument:({identity,sessionId,threadTitle})=>rpc('dsh-bind',identity,{...(sessionId?{sessionId}:{}),...(threadTitle?{threadTitle}:{})}),
   unbindDocument:({identity,sessionId,documentKey})=>rpc('dsh-unbind',identity,{...(sessionId?{sessionId}:{}),...(documentKey?{documentKey}:{})}),
   status:async identity=>{const actual=await rpc('dsh-status',identity);return {...actual,clientVersion:PRODUCT_VERSION,serviceVersion:actual.version,versionMatch:PRODUCT_VERSION===actual.version};},
   reconcile:(identity,args)=>rpc('dsh-reconcile',identity,args),
 };
}
export function registerDshClientAdapter(ctx,config={}, {admit=null}={}){
 const backend=createDshClient(),state={startedAt:new Date().toISOString(),authorityMode:'standalone-client'};
 ctx.effect(()=>registerBundledSkills(ctx),'connector-suite: standalone client skills');
 ctx.effect(()=>registerStatusTool(ctx,state,{backend}),'connector-suite: standalone client status');
 ctx.effect(()=>registerBindTools(ctx,state,{backend}),'connector-suite: standalone client bind tools');
 ctx.effect(()=>{let disposed=false,off=()=>{};registerDocumentTools(ctx,state,{runner:backend.runner,registerLegacyAliases:config.registerLegacyAliases}).then(disposer=>{if(disposed)disposer();else off=disposer;}).catch(e=>ctx.logger?.warn?.('Standalone DSH client tools unavailable: '+String(e.message||e)));return()=>{disposed=true;off();};},'connector-suite: standalone client document tools');
 // Existing DSH same-origin panel may show status and document metadata
 // from the authority, but cannot bind/execute from a caller-declared HTTP
 // thread ID. Explicit bind/unbind stays in the trusted DSH dialog tools.
 ctx.effect(()=>{
   const reg=ctx.connection?.fetch;if(typeof reg?.register!=='function'||typeof admit!=='function')return()=>{};
   const offs=[];
   for(const [path,methods] of PANE_ROUTES){offs.push(reg.register({path:'/api/connector/'+path,methods,requestBody:methods.some(m=>m!=='GET'&&m!=='HEAD')?'streaming':'buffered',fetch:req=>handlePaneFetch(req,{admit,state,dshContext:ctx,backend,config})}));}
   return()=>{for(const off of offs)try{off();}catch{}};
 },'connector-suite: standalone client read-only panel');
 // No local store, fixed ports, native endpoints, external bridge or setup writes.
 ctx.logger?.info?.('Connector Suite DSH is a client of the independent local authority; document grants and DSH bindings remain distinct.');
}

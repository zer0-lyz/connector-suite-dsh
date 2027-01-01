// Standalone host authority. The exact same registry, execution engine, adapters,
// and MCP grants as the DSH plugin; only its process/lifecycle/HTTP surface differ.
import { join } from 'node:path';
import { readFile, unlink } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { createExternalAccess } from './externalAccess.js';
import { externalPaths, listenExternal, secureDirectory, writePrivateJson, readPrivateJson } from './externalTransport.js';
import { bindingsPath, agentProviderStatePath } from './bindingStore.js';
import { commandIsActive, commandHoldsWriteLock, pruneCommands } from './sessionStore.js';
import { isStaticPath } from './addinStatic.js';
import { ensureLoaded, getStore, handleConnectorFetch, listenFixedPort, listenFixedPortHttps, PRODUCT_VERSION } from './routes.js';
import { resolvePaths } from './setup.js';
import { createDshAuthority } from './dshAuthority.js';
import { serviceVersionSnapshot } from './serviceVersion.js';

const exactGet=new Set(['/api/health','/api/handshake','/api/update/check','/api/ping','/api/sessions','/api/metrics/commands']);
const exactPost=new Set(['/api/sessions/register','/api/sessions/reconcile','/api/update/apply']);
export function standaloneHostRoute(method,path){
  if((method==='GET'||method==='HEAD')&&isStaticPath(path))return true;
  if(method==='GET'&&exactGet.has(path))return true;
  if(method==='POST'&&exactPost.has(path))return true;
  if(method==='GET'&&/^\/api\/sessions\/[^/]+\/(?:commands\/next|binding|binding\/current-thread|context|pane-view)$/.test(path))return true;
  if(method==='POST'&&/^\/api\/sessions\/[^/]+\/(?:heartbeat|pane-view)$/.test(path))return true;
  if(method==='POST'&&/^\/api\/commands\/[^/]+\/(?:heartbeat|result|reconcile)$/.test(path))return true;
  return method==='DELETE'&&/^\/api\/sessions\/[^/]+$/.test(path);
}
const refusal=(code,status=403)=>new Response(JSON.stringify({ok:false,error:{code,message:'Standalone host endpoint is restricted. Use document-authorized local MCP.'}}),{status,headers:{'content-type':'application/json','cache-control':'no-store'}});
export function standaloneRequestHandler(request,ready){
  if(!ready())return refusal('STANDALONE_NOT_READY',503);
  const path=new URL(request.url).pathname,method=request.method.toUpperCase();
  if(method==='OPTIONS'){
    const intended=request.headers.get('access-control-request-method')?.toUpperCase();
    if(!intended||!standaloneHostRoute(intended,path))return refusal('STANDALONE_HOST_ROUTE_REFUSED');
  }else if(!standaloneHostRoute(method,path))return refusal('STANDALONE_HOST_ROUTE_REFUSED');
  return handleConnectorFetch(request,{standalone:true});
}
export const standalonePaths=(dir)=>{const p=externalPaths(dir);return {...p,marker:join(p.dir,'standalone-running.json'),dshAdapter:join(p.dir,'dsh-adapter.json'),log:join(p.dir,'standalone.log')};};
async function requireValidBindingState(){
  // Never make an unreadable prior DSH binding file look like an unbound document.
  for(const [file,key,array] of [[bindingsPath,'bindings',true],[agentProviderStatePath,'threads',false]]){
    let raw;try{raw=await readFile(file,'utf8');}catch(e){if(e.code==='ENOENT')continue;throw Error('Cannot read existing binding registry; refuse authority startup.');}
    try{const val=JSON.parse(raw)[key];if(array?!Array.isArray(val):!val||typeof val!=='object'||Array.isArray(val))throw Error();}catch{throw Error('Existing binding registry invalid; refuse authority startup.');}
  }
}
export async function startStandalone({dir, httpPort=40260,httpsPort=40261,tls, onStopped=()=>{}}={}){
  if(process.platform==='win32')throw Error('Standalone Windows local authority is not yet supported. No service started.');
  const paths=standalonePaths(dir);await secureDirectory(paths.dir);
  await requireValidBindingState();
  const instanceId=randomUUID(),store=getStore();
  // A crash leaves this marker in place, preventing automatic lock loss by restart.
  // No CLI force/recovery bypass. A human must reconcile and explicitly resolve it.
  try{await writePrivateJson(paths.marker,{schema:1,instanceId,pid:process.pid,startedAt:new Date().toISOString(),version:PRODUCT_VERSION});}
  catch(e){if(e.code==='EEXIST')throw Error('Standalone authority marker exists: running or unclean shutdown. Do not restart; reconcile unknown work first.');throw e;}
  let httpClose,httpsClose,bridge,ready=false,closing=false,timer;
  let adapter;
  const access=createExternalAccess({store,canGrant:()=>!adapter?.bindingMutation});
  adapter=createDshAuthority({store,external:access,instanceId,file:paths.dshAdapter,httpPort,httpsPort});
  const active=()=>[...store.commands.values()].filter(c=>commandIsActive(c)||commandHoldsWriteLock(c));
  const removeMarker=async()=>{const m=await readPrivateJson(paths.marker);if(m.instanceId!==instanceId)throw Error('Authority marker identity changed.');await unlink(paths.marker);};
  async function stop(){
    if(closing)return;
    const previousReady=ready;ready=false;
    const r=await access.handle({op:'operator-status',operatorToken:access.operatorToken});
    if(active().length||adapter.busy||r.grants.some(g=>g.state==='active'||g.busy)){ready=previousReady;throw Object.assign(Error('Revoke all grants and reconcile queued/active/unknown commands before stopping.'),{code:'STANDALONE_BUSY'});}
    closing=true;clearInterval(timer);
    // One unique authority; never close either network listener until grants/work
    // have settled, and keep crash marker until all resources have closed.
    await adapter.close();await bridge.close();await Promise.all([httpClose(),httpsClose()]);await removeMarker();onStopped();
  }
  const wrapped={operatorToken:access.operatorToken,close:()=>access.close(),async handle(req){
    if(req?.op==='version'){if(Object.keys(req).join(',')!=='op')throw Error('Invalid version request.');return serviceVersionSnapshot(store,{mode:'standalone',dshClientEnabled:adapter.enabled,ready});}
    if(req?.op==='standalone-status'||req?.op==='standalone-stop'){
      if(Object.keys(req).sort().join(',')!=='op,operatorToken')throw Error('Invalid lifecycle request.');
      const status=await access.handle({op:'operator-status',operatorToken:req.operatorToken});
      const busy=active().length>0||adapter.busy||status.grants.some(g=>g.state==='active'||g.busy);
      if(req.op==='standalone-stop'){
        if(busy)throw Object.assign(Error('Revoke grants and reconcile all queued/active/unknown commands first.'),{code:'STANDALONE_BUSY'});
        if(closing||!ready)throw Error('Authority is not ready.');
        // Disable new external operations immediately (before the RPC reply).
        ready=false;
        setTimeout(()=>{stop().catch(e=>{process.stderr.write('Standalone stop refused: '+String(e.code||e.message)+'\n');});},30);
        return {state:'stopping',version:PRODUCT_VERSION};
      }
      return {state:ready?'ready':'stopping',version:PRODUCT_VERSION,instanceId,pid:process.pid,httpPort,httpsPort,activeOrUnknown:active().length,dshAdapterEnabled:adapter.enabled,dshAdapterBusy:adapter.busy,activeGrants:status.grants.filter(g=>g.state==='active').length};
    }
    if(!ready)throw Object.assign(Error('Standalone authority is not ready; no dispatch.'),{code:'STANDALONE_NOT_READY'});
    if(req?.op==='dsh-enable'||req?.op==='dsh-disable'){
      if(Object.keys(req).sort().join(',')!=='op,operatorToken')throw Error('Invalid DSH operator request.');
      await access.handle({op:'operator-status',operatorToken:req.operatorToken});
      if(!ready)throw Error('Authority stopping.');
      return req.op==='dsh-enable'?adapter.enable():adapter.disable();
    }
    if(typeof req?.op==='string'&&req.op.startsWith('dsh-'))return adapter.handle(req);
    return access.handle(req);
  }};
  try{
    await ensureLoaded();
    const handler=request=>standaloneRequestHandler(request,()=>ready);
    const certDir=resolvePaths().certDir;
    const material=tls??{certPath:join(certDir,'localhost.pem'),keyPath:join(certDir,'localhost-key.pem')};
    // Both fixed ports MUST be available; don't expose a partial authority.
    httpClose=await listenFixedPort(httpPort,'127.0.0.1',null,null,handler);
    httpsClose=await listenFixedPortHttps(httpsPort,{...material,host:'127.0.0.1',requestHandler:handler});
    if(!httpsClose.loopbackServers.length&&httpsClose.loopbackNote?.includes('EADDRINUSE')) throw Error('HTTPS IPv6 authority already occupied.');
    bridge=await listenExternal({access:wrapped,dir:paths.dir});
    ready=true;timer=setInterval(()=>pruneCommands(store),60000);timer.unref?.();
    return {paths,instanceId,stop,store};
  }catch(e){
    ready=false;await bridge?.close();await Promise.allSettled([httpClose?.(),httpsClose?.()]);await removeMarker();throw e;
  }
}

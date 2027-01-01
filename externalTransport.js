// Local Unix-domain transport. No HTTP listener, CORS, host token or DSH identity.
import net from 'node:net';
import { homedir } from 'node:os';
import { join, dirname } from 'node:path';
import { mkdir, lstat, chmod, readFile, writeFile, rename, unlink } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { redactImageMaterial,isImageMaterialTool } from './imageMaterial.js';
export const MAX_MESSAGE = 8*1024*1024;
export const MAX_RESPONSE = 16*1024*1024;
export function externalPaths(dir=join(homedir(),'.local','share','connector-suite-dsh','external')) {
  if(process.platform==='win32')throw new Error('External Unix-socket bridge is not supported on Windows yet.');
  const socket=join(dir,'bridge.sock');
  if(Buffer.byteLength(socket)>100)throw new Error('External Unix socket path exceeds safe native length; use a shorter private home path.');
  return {dir,socket,operator:join(dir,'operator.json'),grant:join(dir,'active-grant.json')};
}
async function secureStat(path, kind) {
  const s=await lstat(path);
  const valid=kind==='directory'?s.isDirectory():kind==='socket'?s.isSocket():s.isFile();
  if(!valid||s.isSymbolicLink()||s.uid!==process.getuid()||(s.mode&0o077)!==0)throw new Error('External authority path must be private, owned and not a symlink: '+path);
  return s;
}
export async function secureDirectory(dir) {
  try{await mkdir(dir,{recursive:true,mode:0o700});}catch(e){if(e.code!=='EEXIST')throw e;}
  await secureStat(dir,'directory');
}
export async function readPrivateJson(path) {
  await secureStat(dirname(path),'directory');
  const s=await secureStat(path,'file');
  if(s.size>65536)throw Error('Private authorization record too large.');
  // Prevent read-through if a same-user process changes the directory entry.
  const {open}=await import('node:fs/promises'),{constants}=await import('node:fs');
  const f=await open(path,constants.O_RDONLY|constants.O_NOFOLLOW);
  try{const a=await f.stat();if(a.ino!==s.ino||a.dev!==s.dev||a.uid!==process.getuid()||(a.mode&0o077)!==0)throw Error('Authorization record changed.');return JSON.parse(await f.readFile('utf8'));}
  finally{await f.close();}
}
export async function writePrivateJson(path,value,{replace=false}={}) {
  await secureDirectory(dirname(path));
  if(!replace){await writeFile(path,JSON.stringify(value,null,2)+'\n',{flag:'wx',mode:0o600});return;}
  try{await secureStat(path,'file');}catch(e){if(e.code!=='ENOENT')throw e;}
  const temp=path+'.'+randomUUID()+'.tmp';
  await writeFile(temp,JSON.stringify(value,null,2)+'\n',{flag:'wx',mode:0o600});
  try{await rename(temp,path);}finally{await unlink(temp).catch(()=>{});}
}
function responseError(error,source) {return {ok:false,error:redactImageMaterial({code:error?.code||'EXTERNAL_ERROR',message:String(error?.message||error),details:error?.details||{}},source)};}
function respond(socket,value) {
  let data=JSON.stringify(value);
  if(Buffer.byteLength(data)>MAX_RESPONSE)data=JSON.stringify({ok:false,error:{code:'EXTERNAL_RESULT_TOO_LARGE',message:'Result too large for local bridge. Command may already have completed; inspect local status, do not replay.',details:{possiblyApplied:true}}});
  if(!socket.destroyed)socket.end(data+'\n');
}
async function testExistingSocket(path) {
  const s=await secureStat(path,'socket');
  const active=await new Promise((resolve,reject)=>{
    const client=net.createConnection(path),timer=setTimeout(()=>{client.destroy();reject(Error('Cannot safely prove stale external socket.'));},1500);
    client.once('connect',()=>{clearTimeout(timer);client.destroy();resolve(true);});
    client.once('error',e=>{clearTimeout(timer);if(e.code==='ECONNREFUSED')resolve(false);else reject(e);});
  });
  if(active)throw new Error('External bridge already running; refusing a second authority.');
  const current=await secureStat(path,'socket');
  if(s.ino!==current.ino||s.dev!==current.dev)throw new Error('Socket identity changed; refuse cleanup.');
  await unlink(path);
}
export async function listenExternal({access,dir,logger=()=>{}}) {
  const paths=externalPaths(dir);await secureDirectory(paths.dir);
  try{await testExistingSocket(paths.socket);}catch(e){if(e.code!=='ENOENT')throw e;}
  let closed=false;
  const instanceId=randomUUID(),server=net.createServer(socket=>{
    let chunks=[],length=0,handled=false;
    socket.setTimeout(10000,()=>socket.destroy());socket.on('error',()=>{});
    socket.on('data',chunk=>{
      if(handled)return;
      length+=chunk.length;if(length>MAX_MESSAGE){handled=true;respond(socket,responseError(Object.assign(Error('External request too large.'),{code:'EXTERNAL_REQUEST_TOO_LARGE'})));return;}
      chunks.push(chunk);
      const data=Buffer.concat(chunks);
      const index=data.indexOf(10);if(index===-1)return;
      handled=true;socket.setTimeout(0);
      if(data.subarray(index+1).toString().trim()){respond(socket,responseError(Error('Exactly one request per connection.')));return;}
      let req;try{req=JSON.parse(data.subarray(0,index).toString('utf8'));}catch{respond(socket,responseError(Error('Invalid JSON.')));return;}
      // Do not log request contents, capability tokens, or document results.
      Promise.resolve().then(()=>{if(closed)throw Error('External bridge closed.');return access.handle(req);}).then(result=>respond(socket,{ok:true,result:isImageMaterialTool(req?.tool||req?.args?.tool)?redactImageMaterial(result,req):result}),e=>respond(socket,responseError(e,req)));
    });
  });
  await new Promise((resolve,reject)=>{server.once('error',reject);server.listen(paths.socket,()=>{server.removeListener('error',reject);resolve();});});
  try{
    await chmod(paths.socket,0o600);
    await writePrivateJson(paths.operator,{schema:1,instanceId,operatorToken:access.operatorToken},{replace:true});
  }catch(e){server.close();await unlink(paths.socket).catch(()=>{});throw e;}
  server.on('error',e=>logger('External bridge listener: '+e.code));
  return {paths,instanceId,async close(){
    closed=true;access.close();
    // Stop accepting new calls without cancelling an in-flight native write.
    server.close();
    try{const owner=await readPrivateJson(paths.operator);if(owner.instanceId===instanceId)await unlink(paths.operator);}catch{}
  }};
}
export async function externalRpc(paths,request,{timeoutMs=600000}={}) {
  await secureDirectory(paths.dir);await secureStat(paths.socket,'socket');
  const data=JSON.stringify(request)+'\n';
  if(Buffer.byteLength(data)>MAX_MESSAGE)throw Error('External request too large.');
  return new Promise((resolve,reject)=>{
    const socket=net.createConnection(paths.socket);let buffer=[],length=0,settled=false;
    const finish=(fn,v)=>{if(settled)return;settled=true;clearTimeout(timer);socket.destroy();fn(v);};
    const timer=setTimeout(()=>finish(reject,Object.assign(Error('External transport timed out; outcome may be unknown. Query status; do not replay a new request ID.'),{code:'EXTERNAL_TRANSPORT_UNKNOWN'})),timeoutMs);
    socket.once('connect',()=>socket.write(data));
    socket.on('data',chunk=>{
      length+=chunk.length;if(length>MAX_RESPONSE){finish(reject,Error('External response limit exceeded; query status, do not replay.'));return;}
      buffer.push(chunk);const bytes=Buffer.concat(buffer),nl=bytes.indexOf(10);if(nl<0)return;
      try{const msg=JSON.parse(bytes.subarray(0,nl).toString('utf8'));if(msg.ok===true)finish(resolve,msg.result);else finish(reject,Object.assign(Error(msg.error?.message||'External request rejected.'),{code:msg.error?.code,details:msg.error?.details}));}
      catch(e){finish(reject,e);}
    });
    socket.once('error',e=>finish(reject,e));
    socket.once('end',()=>{if(!settled)finish(reject,Object.assign(Error('External bridge disconnected; outcome may be unknown. Query status before retry.'),{code:'EXTERNAL_TRANSPORT_UNKNOWN'}));});
  });
}

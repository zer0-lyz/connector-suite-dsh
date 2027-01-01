#!/usr/bin/env node
// Local operator CLI + read/write stdio MCP. No grant creation tool in the MCP server.
import { readFile, unlink, lstat } from 'node:fs/promises';
import { realpathSync } from 'node:fs';
import { PRODUCT_VERSION } from './releaseVersion.js';
import { INCREMENTAL_CLIENT_BUILD } from './capabilities.js';
import { resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { createInterface as promptInterface } from 'node:readline/promises';
import { fileURLToPath } from 'node:url';
import { externalPaths, readPrivateJson, writePrivateJson, externalRpc, secureDirectory } from './externalTransport.js';
import { redactImageMaterial } from './imageMaterial.js';
const paths=process.platform==='win32'?null:externalPaths();
const errObj=e=>({error:redactImageMaterial({code:e?.code||'EXTERNAL_ERROR',message:String(e?.message||e),details:e?.details||{}})});
const output=x=>process.stdout.write(JSON.stringify(x,null,2)+'\n');
const parse=(argv)=>{
  const [mode,...args]=argv,flags={};
  for(let i=0;i<args.length;i+=2){const k=args[i];if(!k.startsWith('--')||args[i+1]===undefined||Object.hasOwn(flags,k))throw Error('Invalid or repeated option.');flags[k]=args[i+1];}
  return {mode,flags};
};
function checkFlags(flags,allowed) {if(Object.keys(flags).some(k=>!allowed.includes(k)))throw Error('Unknown CLI option.');}
const grantPath=flags=>resolve(flags['--grant-file']||paths.grant);
async function opRequest(op,extra={}) {
  const owner=await readPrivateJson(paths.operator);
  return externalRpc(paths,{op,operatorToken:owner.operatorToken,...extra});
}
async function grantRequest(op,file,extra={}) {
  const grant=await readPrivateJson(file);
  if(typeof grant.grantToken!=='string'||!grant.grantId||!grant.documentId)throw Error('Invalid grant file.');
  return externalRpc(paths,{op,grantId:grant.grantId,grantToken:grant.grantToken,documentId:grant.documentId,...extra});
}
async function authorize(flags) {
  checkFlags(flags,['--document-id','--scope','--client','--minutes','--grant-file']);
  const documentId=flags['--document-id'],scope=flags['--scope'],client=flags['--client'],minutes=Number(flags['--minutes']||30),file=grantPath(flags);
  if(!documentId||!['read','edit','edit-save'].includes(scope)||!['codex','dot'].includes(client)||!Number.isInteger(minutes)||minutes<1||minutes>60)throw Error('Provide --document-id, --scope read|edit|edit-save, --client codex|dot, --minutes 1..60.');
  if(!process.stdin.isTTY||!process.stderr.isTTY)throw Error('Grant authorization requires an interactive local operator terminal. No unattended approval option.');
  try{await lstat(file);throw Error('Grant file already exists. Revoke the previous explicit grant first.');}catch(e){if(e.code!=='ENOENT')throw e;}
  const r=await opRequest('list'),doc=r.documents.find(x=>x.documentId===documentId);
  if(!doc||!doc.eligible)throw Error('Document cannot be granted: offline, bound, already granted or channel not ready. Explicit handoff first.');
  const confirm='AUTHORIZE '+documentId+' '+scope+' '+client;
  process.stderr.write('文档: '+doc.documentName+'\n宿主: '+doc.host+'\n文档ID: '+documentId+'\n授权外部客户端: '+client+'\n范围: '+scope+' (仅此文档，'+minutes+'分钟；一次一个执行者)\n');
  const rl=promptInterface({input:process.stdin,output:process.stderr});
  let answer;try{answer=await rl.question('确认授权请输入：'+confirm+'\n> ');}finally{rl.close();}
  if(answer!==confirm)throw Error('Authorization not confirmed; no grant created.');
  const g=await opRequest('grant',{documentId,identityFingerprint:doc.identityFingerprint,scope,client,minutes,confirmedDocumentId:documentId});
  try{await writePrivateJson(file,{schema:1,grantId:g.grantId,grantToken:g.grantToken,documentId,host:g.host,client:g.client,scope:g.scope,expiresAt:g.expiresAt});}
  catch(error){try{await opRequest('revoke',{grantId:g.grantId});}catch{}throw error;}
  const {grantToken,...safe}=g;output({...safe,grantFile:file});
}
async function revoke(flags) {
  checkFlags(flags,['--grant-file','--grant-id']);
  if(flags['--grant-id']){output(await opRequest('revoke',{grantId:flags['--grant-id']}));return;}
  const file=grantPath(flags),g=await readPrivateJson(file);
  try{output(await opRequest('revoke',{grantId:g.grantId}));}
  catch(e){if(e.code!=='EXTERNAL_GRANT_REQUIRED')throw e;output({state:'unavailable',grantId:g.grantId,note:'Original bridge has no such grant; local stale capability removed.'});}
  await unlink(file);
}
async function command(flags) {
  checkFlags(flags,['--grant-file','--document-id','--tool','--request-id','--input-json','--input-file']);
  const documentId=flags['--document-id'],tool=flags['--tool'],requestId=flags['--request-id'];
  if(!documentId||!tool||!requestId||flags['--input-json']!==undefined&&flags['--input-file']!==undefined)throw Error('Command requires --document-id, --tool, --request-id and optional --input-json OR --input-file.');
  const input=JSON.parse(flags['--input-file']?await readFile(flags['--input-file'],'utf8'):flags['--input-json']||'{}');
  const result=await grantRequest('command',grantPath(flags),{documentId,tool,requestId,input});output(result);if(result?.blocksOk===false||result?.verification?.ok===false)process.exitCode=2;
}
const safeVersion=v=>typeof v==='string'&&/^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9.-]+)?$/.test(v)?v:null;
const safeBuild=v=>typeof v==='string'&&/^[A-Za-z0-9.-]{1,100}$/.test(v)?v:null;
const safeMode=v=>['standalone','dsh-hosted'].includes(v)?v:null;
async function legacyHealth(){
  try{
    const fetchLocal=path=>fetch('http://127.0.0.1:40260'+path,{redirect:'error',signal:AbortSignal.timeout(1200),cache:'no-store'}).then(r=>r.ok?r.json():null);
    const health=await fetchLocal('/api/health');
    if(health?.ok!==true||health.name!=='connector-suite-dsh')return null;
    if(safeVersion(health.version)&&safeMode(health.serviceMode))return {version:health.version,mode:health.serviceMode,requiredHostBuild:safeBuild(health.requiredHostBuild),ready:true};
    const update=await fetchLocal('/api/update/check');
    if(update?.ok===true&&safeVersion(update.current?.version)&&['dsh-plugin','standalone-local'].includes(update.channel))return {version:update.current.version,mode:update.channel==='dsh-plugin'?'dsh-hosted':'standalone',requiredHostBuild:safeBuild(update.current?.build),ready:true};
  }catch{}
  return null;
}
export function compareVersions(service,source){
  const valid=service&&safeVersion(service.version)&&safeMode(service.mode);
  const hosts=valid&&Array.isArray(service.hosts)?service.hosts.filter(h=>['et','excel','wpp','word'].includes(h?.host)&&Number.isInteger(h.onlineCount)&&h.onlineCount>=0&&Array.isArray(h.observedBuilds)).map(h=>({host:h.host,onlineCount:h.onlineCount,observedBuilds:h.observedBuilds.map(safeBuild),match:typeof h.match==='boolean'?h.match:null})):null;
  return {client:{version:PRODUCT_VERSION,requiredHostBuild:INCREMENTAL_CLIENT_BUILD},service:valid?{version:service.version,mode:service.mode,ready:service.ready===true,requiredHostBuild:safeBuild(service.requiredHostBuild),dshClientEnabled:typeof service.dshClientEnabled==='boolean'?service.dshClientEnabled:null,hosts}:null,serviceReachable:!!valid,source:valid?source:null,versionMatch:valid?service.version===PRODUCT_VERSION:null,requiredHostBuildMatch:valid&&safeBuild(service.requiredHostBuild)?service.requiredHostBuild===INCREMENTAL_CLIENT_BUILD:null,observedHostBuildsMatch:hosts?.some(h=>h.onlineCount>0)?hosts.filter(h=>h.onlineCount>0).every(h=>h.match===true):null};
}
export async function readConnectorVersion({socketPaths=paths,rpc=externalRpc,health=legacyHealth}={}){
  if(socketPaths)try{await lstat(socketPaths.socket);const service=await rpc(socketPaths,{op:'version'},{timeoutMs:1200});const result=compareVersions(service,'local_socket');if(result.serviceReachable)return result;}catch{}
  // Compatibility with older running services that lack the read-only socket
  // operation. Do not fabricate a host build or infer running service from files.
  return compareVersions(await health(),'loopback_health');
}
const basicTools=[
  {name:'connector_external_version',description:'Read local client release and actually running connector service version, mode and observed host builds; no document grant needed, no identities or document data.',inputSchema:{type:'object',properties:{},additionalProperties:false}},
  {name:'connector_external_status',description:'Read the one local document grant status. No new permission is granted; user must authorize in terminal.',inputSchema:{type:'object',properties:{},additionalProperties:false}},
  {name:'connector_external_tools',description:'List only tools allowed for the current explicitly authorized document. No general connector access.',inputSchema:{type:'object',properties:{},additionalProperties:false}},
  {name:'connector_external_call',description:'Run an authorized native connector tool for the explicit documentId. Use tools to get exact schema. Supply stable requestId. Confirmed complete receipts are terminal; never replay or re-read successful work absent a concrete coverage gap.',inputSchema:{type:'object',properties:{documentId:{type:'string'},tool:{type:'string'},requestId:{type:'string'},input:{type:'object',additionalProperties:true}},required:['documentId','tool','requestId','input'],additionalProperties:false}},
];
function nativeMcpTool(t){
  const s=t.inputSchema||{}, {properties={},required=[],...rest}=s;
  return {name:'connector_external_'+t.name.replace('.','_'),description:t.description,inputSchema:{...rest,type:'object',properties:{documentId:{type:'string',description:'Exact authorized document ID from connector_external_status.'},requestId:{type:'string',description:'Stable operation ID; same ID only for identical operation.'},...properties},required:['documentId','requestId',...required],additionalProperties:false}};
}
export function makeMcpHandler({rpc,write,version=readConnectorVersion}) {
  const send=x=>write(x);
  return async message=>{
    const id=message?.id,base={jsonrpc:'2.0',id};
    if(!message||message.jsonrpc!=='2.0'||typeof message.method!=='string'){if(id!==undefined)send({...base,error:{code:-32600,message:'Invalid request'}});return;}
    if(id===undefined)return;
    try{
      let result;
      if(message.method==='initialize'){
        const supported=['2024-11-05','2025-03-26','2025-06-18','2025-11-25'];
        result={protocolVersion:supported.includes(message.params?.protocolVersion)?message.params.protocolVersion:'2024-11-05',capabilities:{tools:{listChanged:false}},serverInfo:{name:'connector-suite-external',version:PRODUCT_VERSION},instructions:'Local explicit one-document grant only. Authorization is an operator action outside MCP. Use existing verified engine; never repeat successful work.'};
      } else if(message.method==='ping')result={};
      else if(message.method==='tools/list') {
        // Permit the Codex MCP process to initialize before the next task grant.
        let current=[];try{current=(await rpc('tools')).tools.map(nativeMcpTool);}catch{}
        result={tools:[...basicTools,...current]};
      } else if(message.method==='resources/list')result={resources:[]};
      else if(message.method==='prompts/list')result={prompts:[]};
      else if(message.method==='tools/call'){
        const name=message.params?.name,args=message.params?.arguments||{};
        try{
          let contents;
          if(name==='connector_external_version'){checkFlags(args,[]);contents=await version();}
          else if(name==='connector_external_status')contents=await rpc('status');
          else if(name==='connector_external_tools')contents=await rpc('tools');
          else if(name==='connector_external_call')contents=await rpc('command',{documentId:args.documentId,tool:args.tool,requestId:args.requestId,input:args.input});
          else{
            const match=/^connector_external_(et|wpp|excel|word)_([a-z_]+)$/.exec(name);
            if(!match)throw Error('Unknown external tool.');
            const {documentId,requestId,...input}=args;
            contents=await rpc('command',{documentId,tool:match[1]+'.'+match[2],requestId,input});
          }
          result={...(contents?.blocksOk===false||contents?.verification?.ok===false?{isError:true}:{}),content:[{type:'text',text:JSON.stringify(contents)}]};
        }catch(e){result={isError:true,content:[{type:'text',text:JSON.stringify(errObj(e))}]};}
      } else{send({...base,error:{code:-32601,message:'Method not found'}});return;}
      send({...base,result});
    }catch(e){send({...base,error:{code:-32603,message:redactImageMaterial(String(e?.message||e))}});}
  };
}
async function mcp(flags){
  checkFlags(flags,['--grant-file']);
  const file=grantPath(flags),rl=createInterface({input:process.stdin,crlfDelay:Infinity});
  const handle=makeMcpHandler({rpc:(op,args={})=>grantRequest(op,file,args),write:x=>process.stdout.write(JSON.stringify(x)+'\n')});
  rl.on('line',line=>{let request;try{request=JSON.parse(line);}catch{process.stdout.write(JSON.stringify({jsonrpc:'2.0',id:null,error:{code:-32700,message:'Parse error'}})+'\n');return;}void handle(request);});
}
export async function main(argv) {
  if(!paths)throw Error("External local Unix socket bridge is not available on Windows.");
  const {mode,flags}=parse(argv);
  if(mode==='version'){checkFlags(flags,[]);output(await readConnectorVersion());}
  else if(mode==='list'){checkFlags(flags,[]);output(await opRequest('list'));}
  else if(mode==='operator-status'){checkFlags(flags,[]);output(await opRequest('operator-status'));}
  else if(mode==='authorize')await authorize(flags);
  else if(mode==='revoke')await revoke(flags);
  else if(mode==='status'||mode==='tools'){checkFlags(flags,['--grant-file']);output(await grantRequest(mode,grantPath(flags)));}
  else if(mode==='command')await command(flags);
  else if(mode==='mcp')await mcp(flags);
  else throw Error('Usage: version | list | operator-status | authorize | revoke | status | tools | command | mcp. See candidate configuration guide.');
}
function directEntry(argvPath){try{return !!argvPath&&realpathSync(resolve(argvPath))===realpathSync(fileURLToPath(import.meta.url));}catch{return false;}}
if(directEntry(process.argv[1])){
  main(process.argv.slice(2)).catch(e=>{process.stderr.write(JSON.stringify(errObj(e))+'\n');process.exitCode=1;});
}

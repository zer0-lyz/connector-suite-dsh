#!/usr/bin/env node
// Operator-only service lifecycle. Never invoked as an MCP tool.
import { spawn } from 'node:child_process';
import { open, readFile, lstat } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { standalonePaths, startStandalone } from './standalone-service.js';
import { secureDirectory, readPrivateJson, externalRpc } from './externalTransport.js';
import { runSetup, inspectSetup } from './setup.js';
const out=v=>process.stdout.write(JSON.stringify(v,null,2)+'\n');
async function main(){
 if(process.platform==='win32')throw Error('Windows independent local authority unavailable; no changes.');
 const [mode,...args]=process.argv.slice(2),p=standalonePaths();
 if(mode==='setup'||mode==='setup-status'){
   if(mode==='setup-status'&&args.length===0){out(await inspectSetup());return;}
   if(mode!=='setup'||args.length!==1||!['--dry-run','--apply'].includes(args[0]))throw Error('Use setup --dry-run first; setup --apply explicitly changes local add-in registrations and may request certificate trust.');
   if(args[0]==='--apply'&&(!process.stdin.isTTY||!process.stderr.isTTY))throw Error('Setup apply requires interactive local operator.');
   const result=await runSetup({manifestText:await readFile(new URL('./assets/office/manifest.xml',import.meta.url),'utf8'),dryRun:args[0]==='--dry-run'});out(result);if(result.ok===false)process.exitCode=2;return;
 }
 if(args.length)throw Error('No lifecycle overrides accepted.');
 const rpc=async op=>{const owner=await readPrivateJson(p.operator);return externalRpc(p,{op,operatorToken:owner.operatorToken},{timeoutMs:3000});};
 if(mode==='run'){
   let service=await startStandalone({onStopped:()=>process.exit(0)});
   for(const signal of ['SIGTERM','SIGINT'])process.on(signal,()=>service.stop().catch(e=>process.stderr.write('Stop refused: '+String(e.code||e.message)+'\n')));
   out({state:'ready',pid:process.pid});return;
 }
 if(mode==='status'){
   try{out(await rpc('standalone-status'));}catch(e){try{const marker=await readPrivateJson(p.marker);out({state:'unclean_or_starting',pid:marker.pid,reason:'Authority not responding. Do not remove marker or restart to bypass unknown command.'});process.exitCode=2;}catch(x){if(x.code!=='ENOENT')throw x;out({state:'not_running_or_dsh_owned'});}}
   return;
 }
 if(mode==='enable-dsh'||mode==='disable-dsh'){
   if(!process.stdin.isTTY||!process.stderr.isTTY)throw Error('DSH adapter authorization requires interactive local operator.');
   const {createInterface}=await import('node:readline/promises');
   const confirm=mode==='enable-dsh'?'ENABLE DSH CLIENT':'DISABLE DSH CLIENT',rl=createInterface({input:process.stdin,output:process.stderr});
   let answer;try{answer=await rl.question('DSH uses its own bound-dialog identity; no external document grant is created. Type '+confirm+' to confirm: ');}finally{rl.close();}
   if(answer!==confirm)throw Error('Not confirmed; no change.');
   out(await rpc(mode==='enable-dsh'?'dsh-enable':'dsh-disable'));return;
 }
 if(mode==='stop'){out(await rpc('standalone-stop'));return;}
 if(mode==='start'){
   await secureDirectory(p.dir);
   try{await lstat(p.marker);throw Error('Authority already running or unclean shutdown; inspect status.');}catch(e){if(e.code!=='ENOENT')throw e;}
   // Log is created exclusively or checked as a private regular file, never
   // following an arbitrary symlink. Child is current-user (no elevation).
   const {constants}=await import('node:fs');const log=await open(p.log,constants.O_CREAT|constants.O_APPEND|constants.O_WRONLY|constants.O_NOFOLLOW,0o600);
   const st=await log.stat();if(!st.isFile()||st.uid!==process.getuid()||(st.mode&0o077)!==0){await log.close();throw Error('Private service log required.');}
   let child;try{child=spawn(process.execPath,[fileURLToPath(import.meta.url),'run'],{detached:true,stdio:['ignore',log.fd,log.fd]});child.unref();}finally{await log.close();}
   for(let i=0;i<40;i++){await new Promise(r=>setTimeout(r,150));try{const status=await rpc('standalone-status');if(status.pid===child.pid&&status.state==='ready'){out(status);return;}}catch{}if(child.exitCode!==null)break;}
   throw Error('Standalone service did not become ready; inspect private service log and occupied ports. Do not force unlock.');
 }
 throw Error('Usage: standalone.js setup --dry-run|--apply | setup-status | start | run | status | stop | enable-dsh | disable-dsh');
}
main().catch(e=>{out({error:{code:e.code||'STANDALONE_ERROR',message:String(e.message||e)}});process.exitCode=1;});

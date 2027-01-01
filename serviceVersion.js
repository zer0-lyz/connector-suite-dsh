// No document contents, identities, tokens, paths, session IDs or grant metadata.
import { PRODUCT_VERSION } from './releaseVersion.js';
import { INCREMENTAL_CLIENT_BUILD } from './capabilities.js';
import { pruneOfflineSessions } from './sessionStore.js';
const families=['et','excel','wpp','word'];
export function serviceVersionSnapshot(store,{mode='dsh-hosted',dshClientEnabled=false,ready=true}={}){
 pruneOfflineSessions(store);
 const hosts=families.map(host=>{
   const sessions=[...store.sessions.values()].filter(s=>s.status==='online'&&s.host===host);
   const builds=[...new Set(sessions.map(s=>typeof s.clientBuild==='string'&&/^[A-Za-z0-9.-]{1,100}$/.test(s.clientBuild)?s.clientBuild:null))].sort();
   return {host,onlineCount:sessions.length,observedBuilds:builds,match:sessions.length?builds.every(b=>b===INCREMENTAL_CLIENT_BUILD):null};
 });
 return {version:PRODUCT_VERSION,mode,ready,requiredHostBuild:INCREMENTAL_CLIENT_BUILD,dshClientEnabled:mode==='standalone'?Boolean(dshClientEnabled):null,hosts};
}

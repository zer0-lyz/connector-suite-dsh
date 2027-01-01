// SINGLE policy registry used by both adapters. Adding a schema without an
// explicit exposure decision fails closed; never automatically expose a write.
import { tools as wps } from './assets/shared/toolSchemas.js';
import { tools as office } from './assets/shared/officeToolSchemas.js';
import { capabilityPolicy } from './capability-policy.js';
const groups=['READ','BOUNDED_READ','WRITE','STRUCTURE','VIEW','VISIBILITY','NAV','SAFE_DOC','SAVE'];
const schemas=[...wps,...office],schemaMap=new Map(schemas.map(t=>[t.name,t]));
if(schemaMap.size!==schemas.length)throw Error('Duplicate native capability schema.');
const records=new Map();
for(const [id,dshOrder,group,order,scope,verification,partialSubstitute,restriction] of capabilityPolicy){
  if(records.has(id)||!schemaMap.has(id))throw Error('Duplicate or unknown capability policy: '+id);
  const host=id.split('.')[0],documentHost=['et','excel','wpp','word'].includes(host);
  if(group==='NONE'){
    if(scope!=='none'||!restriction||order!==-1)throw Error('Explicit restriction required: '+id);
  }else{
    const expected=['READ','BOUNDED_READ'].includes(group)?'read':group==='SAVE'?'edit-save':'edit';
    if(!groups.includes(group)||scope!==expected||!documentHost||dshOrder<0||!verification||order<0)throw Error('Invalid shared exposure policy: '+id);
  }
  records.set(id,Object.freeze({id,host,dshOrder,group,order,scope,verification,partialSubstitute,restriction,schema:schemaMap.get(id),handler:documentHost&&dshOrder>=0?id:null,hostCapability:documentHost&&dshOrder>=0?"nativeHandlerRegistered":"schemaOnlyOrManagement",permission:scope==='none'?'restricted':scope==='read'?'read':'write'}));
}
if(records.size!==schemas.length)throw Error('Unclassified native capabilities: '+schemas.filter(s=>!records.has(s.name)).map(s=>s.name).join(', '));
for(const r of records.values())if(r.partialSubstitute&&(!records.has(r.partialSubstitute)||records.get(r.partialSubstitute).scope==='none'))throw Error('Invalid safe partial substitute: '+r.id);
const all=Object.freeze([...records.values()]);
export const registryEntries=()=>all;
export const schemaFor=id=>records.get(id)?.schema;
export const dshToolNames=()=>all.filter(x=>x.dshOrder>=0).sort((a,b)=>a.dshOrder-b.dshOrder).map(x=>x.id);
export const policyGroup=group=>all.filter(x=>x.group===group).sort((a,b)=>a.order-b.order).map(x=>x.id);
export const mcpToolNames=(host,scope)=>!["read","edit","edit-save"].includes(scope)?[]:groups.flatMap(policyGroup).filter(id=>{const r=records.get(id);return r.host===host&&(r.scope==='read'||scope!=='read'&&(r.scope==='edit'||scope==='edit-save'&&r.scope==='edit-save'));});

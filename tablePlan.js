// Compile a single compact, typed table plan into independent strict host blocks.
export function compileTablePlan(raw) {
  const fail = msg => {throw Object.assign(new Error(msg), {code:'PLAN_INVALID_TABLE'});};
  if(typeof raw!=='string'||raw.length>4000000)fail('tablePlanJson must be a JSON object string.');
  let p;try{p=JSON.parse(raw);}catch{fail('tablePlanJson has invalid JSON.');}
  const obj=v=>v!==null&&typeof v==='object'&&!Array.isArray(v);
  const keys=(v,allowed,label)=>{if(!obj(v)||Object.keys(v).some(k=>!allowed.includes(k)))fail('Invalid '+label+' fields.');};
  keys(p,['sheetName','start','title','titleFormat','headers','headerFormat','rows','columns','extraBlocks'],'tablePlan');
  if(typeof p.sheetName!=='string'||!p.sheetName.trim())fail('Explicit sheetName required.');
  const m=/^([A-Z]{1,3})([1-9][0-9]{0,6})$/i.exec(p.start||'');if(!m)fail('start must be one local A1 cell.');
  const col=[...m[1].toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0), row=Number(m[2]);
  const n=p.headers?.length;
  if(!Array.isArray(p.headers)||!n||n>64||p.headers.some(v=>typeof v!=='string'||!v.trim()))fail('headers must contain 1–64 nonempty strings.');
  if(!Array.isArray(p.rows)||!p.rows.length||p.rows.length*n>19900||p.rows.some(r=>!Array.isArray(r)||r.length!==n||r.some(v=>v!==null&&!['string','boolean','number'].includes(typeof v))||r.some(v=>typeof v==='number'&&!Number.isFinite(v))))fail('rows must be an exact scalar matrix, at most 19,900 data cells.');
  if(!Array.isArray(p.columns)||p.columns.length!==n)fail('columns must have one object per header (use {} for default).');
  const hasTitle=p.title!==undefined;
  if(hasTitle&&(typeof p.title!=='string'||!p.title.trim()))fail('title must be a nonempty string.');
  if(!hasTitle&&p.titleFormat!==undefined)fail('titleFormat requires title.');
  const head=row+(hasTitle?1:0), last=head+p.rows.length;
  if(col+n-1>16384||last>1048576)fail('table exceeds worksheet bounds.');
  function a(c,r){let s='';for(;c;c=Math.floor((c-1)/26))s=String.fromCharCode(65+(c-1)%26)+s;return s+r;}
  const range=(c1,r1,c2,r2)=>a(c1,r1)===a(c2,r2)?a(c1,r1):a(c1,r1)+':'+a(c2,r2);
  const blocks=[],base={sheetName:p.sheetName};
  const fmt=v=>v===undefined?{}:{format:v};
  if(hasTitle)blocks.push({...base,address:a(col,row),values:[[p.title]],...fmt(p.titleFormat)});
  blocks.push({...base,address:range(col,head,col+n-1,head),values:[p.headers],...fmt(p.headerFormat)});
  p.columns.forEach((v,i)=>{
    keys(v,['format','formulaTemplate'],'columns['+i+']');
    const values=p.rows.map(r=>[r[i]]), address=range(col+i,head+1,col+i,last);
    if(v.formulaTemplate!==undefined){
      if(typeof v.formulaTemplate!=='string'||!v.formulaTemplate.startsWith('=')||values.some(r=>r[0]!==null))fail('Formula columns require a formulaTemplate and null placeholders in every row.');
      blocks.push({...base,address,formulaTemplate:v.formulaTemplate,...fmt(v.format)});
    }else blocks.push({...base,address,values,...fmt(v.format)});
  });
  if(p.extraBlocks!==undefined){if(!Array.isArray(p.extraBlocks)||p.extraBlocks.some(v=>!obj(v)))fail('extraBlocks must be explicit blocks.');blocks.push(...p.extraBlocks.map(b=>({...base,...b})));}
  if(blocks.length>100)fail('Compiled plan exceeds 100 blocks.');
  return blocks;
}

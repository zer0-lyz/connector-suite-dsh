// Strict inline image bytes supplied by the authorized caller, never a path/URL read.
// The only WPP file path is generated from validated bytes in a private local directory.
import {createHash,randomUUID} from 'node:crypto';
import {mkdtempSync,chmodSync,writeFileSync,unlinkSync,rmdirSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
const MAX_BYTES=2*1024*1024,MAX_PIXELS=16_000_000;
const err=(msg)=>Object.assign(Error(msg),{code:'PLAN_IMAGE_MATERIAL_INVALID'});
let stagingDir=null;const active=new Set();
export function verifiedImageMaterial(base64){
  if(typeof base64!=="string"||!base64.length||base64.length>Math.ceil(MAX_BYTES/3)*4||!(/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/).test(base64))throw err("Only bounded canonical PNG/JPEG base64 bytes supplied by the caller are allowed; no path/URL.");
  const bytes=Buffer.from(base64,'base64');if(!bytes.length||bytes.length>MAX_BYTES||bytes.toString('base64')!==base64)throw err("Invalid or too-large image material.");
  let width=0,height=0,ext;
  if(bytes.length>=45&&bytes.subarray(0,8).equals(Buffer.from([137,80,78,71,13,10,26,10]))){
    ext='png';let off=8,seenIHDR=false,seenIDAT=false,ended=false;
    while(off+12<=bytes.length){
      const n=bytes.readUInt32BE(off),name=bytes.toString('ascii',off+4,off+8),end=off+12+n;
      if(end>bytes.length)throw err("Truncated PNG chunk.");
      if(!seenIHDR){if(name!=='IHDR'||n!==13)throw err("Invalid PNG header.");width=bytes.readUInt32BE(off+8);height=bytes.readUInt32BE(off+12);seenIHDR=true;}
      else if(name==='IHDR'||name==='acTL')throw err("Duplicate/animated PNG not permitted.");
      if(name==='IDAT')seenIDAT=true;
      if(name==='IEND'){if(n!==0||end!==bytes.length)throw err("PNG trailing bytes or invalid end.");ended=true;break;}
      off=end;
    }
    if(!ended||!seenIDAT)throw err("Incomplete PNG.");
  }else if(bytes.length>12&&bytes[0]===255&&bytes[1]===216&&bytes.at(-2)===255&&bytes.at(-1)===217){
    ext='jpg';let off=2;
    while(off+3<bytes.length){
      if(bytes[off++]!==255)throw err("Invalid JPEG marker.");
      while(bytes[off]===255)off++;const marker=bytes[off++];
      if(marker===218)break;
      if(marker===216||marker===217||marker===1||(marker>=208&&marker<=215))throw err("Unexpected JPEG marker.");
      if(off+2>bytes.length)break;const length=bytes.readUInt16BE(off);
      if(length<2||off+length>bytes.length)throw err("Invalid JPEG segment.");
      if([192,193,194,195,197,198,199,201,202,203,205,206,207].includes(marker)){
        if(length<8)throw err("Invalid JPEG frame.");height=bytes.readUInt16BE(off+3);width=bytes.readUInt16BE(off+5);break;
      }
      off+=length;
    }
  }else throw err("Only PNG and JPEG image bytes are allowed.");
  if(!width||!height||width>8192||height>8192||width*height>MAX_PIXELS)throw err("Image pixel dimensions exceed verified material budget.");
  return {bytes,ext,width,height,sha256:createHash('sha256').update(bytes).digest('hex')};
}
export function prepareVerifiedImagePayload(tool,input){
  if(!['wpp.insert_image_verified','word.insert_image_verified','et.insert_picture_verified','excel.add_image_verified'].includes(tool))return {payload:input,cleanup:null};
  const sheetImage=tool==='et.insert_picture_verified'||tool==='excel.add_image_verified';
  const allowed=new Set(sheetImage?['sessionId','documentKey','bindingId','sheetName','name','address','imageBase64','width','height']:['sessionId','documentKey','bindingId','location','imageBase64','width','height','lockAspectRatio','altTextTitle','materialPresentation','diagnosticOnly']);
  if(sheetImage){
    const a=/^([A-Z]{1,3})([1-9][0-9]{0,6})$/i.exec(input.address||'');const col=a?[...a[1].toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0):0;
    if(Object.keys(input).some(k=>!allowed.has(k))||typeof input.sheetName!=='string'||!input.sheetName.trim()||input.sheetName!==input.sheetName.trim()||typeof input.name!=='string'||!input.name.trim()||input.name.length>100||input.name!==input.name.trim()||/[\r\n\x00-\x1f]/.test(input.name)||!a||col>16384||Number(a[2])>1048576||['width','height'].some(k=>!Number.isFinite(input[k])||input[k]<8||input[k]>720))throw err("Exact sheet/name, single local A1 address and width/height 8–720pt required. Only supplied image bytes accepted.");
  } else {
  if(input.diagnosticOnly!==undefined&&(input.diagnosticOnly!==true||tool!=='wpp.insert_image_verified'||input.materialPresentation!=='hostTemp'))throw err('diagnosticOnly:true is available only for explicit WPP hostTemp material staging; no document write.');
  if(input.materialPresentation!==undefined&&(!tool.startsWith("wpp.")||!["nativePath","fileUri","hostTemp"].includes(input.materialPresentation)))throw err("Only WPP accepts the explicit local material presentation nativePath/fileUri/hostTemp; no arbitrary URI or path.");
  if(Object.keys(input).some(k=>!allowed.has(k))||input.location!=='DocumentEnd'||tool.startsWith("wpp.")&&input.altTextTitle!==undefined)throw err("Explicit DocumentEnd and supplied imageBase64 only; arbitrary file/URL/selection/identity fields forbidden.");
  if(['width','height'].some(k=>input[k]!==undefined&&(!Number.isFinite(input[k])||input[k]<8||input[k]>720))||input.lockAspectRatio!==undefined&&typeof input.lockAspectRatio!=='boolean'||input.width!==undefined&&input.height!==undefined&&input.lockAspectRatio!==false||input.altTextTitle!==undefined&&(typeof input.altTextTitle!=='string'||!input.altTextTitle.trim()||input.altTextTitle.length>100))throw err("Image dimensions 8–720pt; both dimensions require explicit lockAspectRatio:false; optional nonempty altTextTitle ≤100.");
  }
  const material=verifiedImageMaterial(input.imageBase64);
  const materialMeta={sha256:material.sha256,format:material.ext,pixelWidth:material.width,pixelHeight:material.height,byteLength:material.bytes.length};
  if(tool==='wpp.insert_image_verified'&&input.materialPresentation==='hostTemp')return {payload:{...input,materialMeta:{...materialMeta,hostStageId:randomUUID()}},cleanup:null};
  if(tool.startsWith('word.')||tool.startsWith('excel.'))return {payload:{...input,materialMeta},cleanup:null};
  if(active.size>=32)throw err("Private image staging limit reached; reconcile unresolved image commands first.");
  if(!stagingDir){stagingDir=mkdtempSync(join(tmpdir(),'connector-suite-img-'));chmodSync(stagingDir,0o700);}
  const file=join(stagingDir,randomUUID()+'.'+material.ext);
  writeFileSync(file,material.bytes,{flag:'wx',mode:0o600});active.add(file);
  const {imageBase64,...rest}=input;
  return {payload:{...rest,materialPath:file,materialMeta},cleanup:()=>{try{unlinkSync(file);}catch(e){if(e.code!=='ENOENT')return;}active.delete(file);if(!active.size&&stagingDir){try{rmdirSync(stagingDir);stagingDir=null;}catch{}}}};
}

// Diagnostic copies only: never pass this object to the native execution queue.
const imageSecretKey=key=>/^(?:imagebase64|base64|dataurl|materialpath|binarystring|imagebytes|materialbytes|imagedata)$/i.test(String(key).replace(/[_-]/g,''));
export const isImageMaterialTool=name=>/^(?:wpp\.insert_image(?:_verified)?|word\.insert_image(?:_verified)?|et\.insert_picture(?:_verified)?|excel\.add_image(?:_verified)?)$/.test(String(name||''));
export function redactImageMaterial(value,source=null,{opaqueStrings=true}={}){
  const secrets=new Set(),seen=new WeakSet();
  const collect=(obj,depth=0)=>{if(!obj||typeof obj!=='object'||depth>32||seen.has(obj))return;seen.add(obj);for(const [k,v] of Object.entries(obj)){if(imageSecretKey(k)&&typeof v==='string'&&v.length>=8)secrets.add(v);else collect(v,depth+1);}};
  collect(source);collect(value);
  const sanitizeString=v=>{let out=v;for(const secret of secrets)if(out.includes(secret))out=out.split(secret).join('[image material redacted]');if(opaqueStrings)out=out.replace(/data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=]+/gi,'[image material redacted]').replace(/[A-Za-z0-9+/]{128,}={0,2}/g,'[opaque material redacted]');return out;};
  const summary=(key,v,meta)=>{const out={redacted:true};if(v&&typeof v==='object'&&v.redacted===true){if(Number.isInteger(v.encodedLength)&&v.encodedLength>=0)out.encodedLength=v.encodedLength;if(Number.isInteger(v.byteLength)&&v.byteLength>=0)out.byteLength=v.byteLength;if(/^[a-f0-9]{64}$/i.test(v.sha256||''))out.sha256=v.sha256;}if(typeof v==='string')out.encodedLength=v.length;else if(Array.isArray(v)||ArrayBuffer.isView(v))out.byteLength=v.length;
    if(String(key).replace(/[_-]/g,'').toLowerCase()==='materialpath')return out;
    if(meta&&/^[a-f0-9]{64}$/i.test(meta.sha256||''))out.sha256=meta.sha256;
    if(Number.isInteger(meta?.byteLength)&&meta.byteLength>=0&&meta.byteLength<=MAX_BYTES)out.byteLength=meta.byteLength;
    if(!out.sha256&&typeof v==='string'&&v.length<=Math.ceil(MAX_BYTES/3)*4&&/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(v)){const bytes=Buffer.from(v,'base64');if(bytes.toString('base64')===v){out.sha256=createHash('sha256').update(bytes).digest('hex');out.byteLength=bytes.length;}}
    return out;};
  const active=new WeakSet();const clone=(obj,depth=0)=>{if(typeof obj==='string')return sanitizeString(obj);if(!obj||typeof obj!=='object')return obj;if(depth>32||active.has(obj))return '[diagnostic nesting omitted]';active.add(obj);let out;
    if(Array.isArray(obj))out=obj.map(v=>clone(v,depth+1));else out=Object.fromEntries(Object.entries(obj).map(([k,v])=>[k,imageSecretKey(k)?summary(k,v,obj.materialMeta):clone(v,depth+1)]));active.delete(obj);return out;};
  return clone(value);
}

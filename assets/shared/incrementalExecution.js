/* Shared, deterministic incremental execution. Browser classic script; no dynamic code. */
(function (root) {
  "use strict";
  const ERR = (code, message) => Object.assign(new Error(message), { code });
  const col = s => [...s.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  function letters(n) { let s=""; for (;n;n=Math.floor((n-1)/26)) s=String.fromCharCode(65+(n-1)%26)+s; return s; }
  function rect(s) {
    const m=/^\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?$/i.exec(String(s||"").trim());
    if (!m) throw ERR("PLAN_INVALID_ADDRESS","Use an explicit local rectangular A1 range, never a sheet-qualified address.");
    const a={c1:col(m[1]),r1:Number(m[2]),c2:col(m[3]||m[1]),r2:Number(m[4]||m[2])};
    if(a.r1<1||a.c1<1||a.r2<a.r1||a.c2<a.c1||a.r2>1048576||a.c2>16384)throw ERR("PLAN_INVALID_ADDRESS","Invalid or reversed rectangle.");
    return a;
  }
  const address = r=>{const a=letters(r.c1)+r.r1,b=letters(r.c2)+r.r2;return a===b?a:a+":"+b};
  const overlaps=(a,b)=>a.r1<=b.r2&&b.r1<=a.r2&&a.c1<=b.c2&&b.c1<=a.c2;
  const scalar=x=>x===null||typeof x==="string"||typeof x==="boolean"||(typeof x==="number"&&Number.isFinite(x));
  const contains=(outer,inner)=>outer.r1<=inner.r1&&outer.c1<=inner.c1&&outer.r2>=inner.r2&&outer.c2>=inner.c2;
  // DSH providers may serialize values of unconstrained nested objects as strings.
  // Normalize only unambiguous decimal text; no units, NaN, empty, exponent, booleans or guessing.
  const numericFields=new Set(["fontSize","rowHeight","columnWidth"]);
  const colorFields=new Set(["fillColor","fontColor","borderColor"]);
  function canonicalFormat(format, host, normalizations=[], label="format") {
    if(format===undefined||format===null)return undefined;
    if(!format||typeof format!=="object"||Array.isArray(format))throw ERR("PLAN_INVALID_FORMAT",label+" must be an object.");
    const out={};
    for(const [k,raw] of Object.entries(format)){
      if(raw===null&&["bold","fillColor","fontColor","fontName","fontSize","horizontalAlignment","verticalAlignment","wrapText","rowHeight","columnWidth","numberFormat","columnWidthUnit","border","borderStyle","borderColor"].includes(k)){normalizations.push({field:label+"."+k,kind:"optional_null_omitted"});continue;}
      let v=raw;
      if(numericFields.has(k)&&typeof v==="string"&&/^[0-9]+(?:\.[0-9]+)?$/.test(v.trim())){v=Number(v.trim());normalizations.push({field:label+"."+k,kind:"decimal_text_to_number",value:v});}
      if(colorFields.has(k)&&typeof v==="string"){
        const c=v.trim();if(/^#?[0-9a-f]{6}$/i.test(c))v="#"+c.replace(/^#/,"").toUpperCase();
        else if(/^#[0-9a-f]{3}$/i.test(c))v="#"+Array.from(c.slice(1),x=>x+x).join("").toUpperCase();
        if(v!==raw)normalizations.push({field:label+"."+k,kind:"hex_color_normalized",value:v});
      }
      if(k==="horizontalAlignment"||k==="verticalAlignment"){
        if(typeof v==="string") {const c=v.trim().toLowerCase();const allowed=k==="horizontalAlignment"?["left","center","centre","right","justify","distributed","general"]:["top","center","centre","middle","bottom"];
          if(allowed.includes(c)){const x=c==="centre"||c==="middle"?"center":c;v=host==="excel"?x[0].toUpperCase()+x.slice(1):x;}}
      }
      out[k]=v;
    }
    return Object.keys(out).length?out:undefined;
  }
  function normalizeInput(input,host){
    if(!Array.isArray(input?.blocks))return {input,normalizations:[]};
    const normalizations=[];
    return {input:{...input,blocks:input.blocks.map((b,index)=>{
      if(!b||typeof b!=="object"||Array.isArray(b))return b;
      const out={...b};if(out.format!==undefined){const format=canonicalFormat(out.format,host,normalizations,`blocks[${index}].format`);if(format)out.format=format;else delete out.format;}
      if(Array.isArray(out.numberFormats))out.numberFormats=out.numberFormats.map((row,r)=>Array.isArray(row)?row.map((v,c)=>{if(v===""){normalizations.push({field:`blocks[${index}].numberFormats[${r}][${c}]`,kind:"blank_format_preserved"});return null;}return v;}):row);
      return out;
    })},normalizations};
  }
  // Native locales may normalize yyyy-mm-dd to yyyy/m/d, but never silently accept a different calendar date or month-first format.
  function calendarFormat(value){return typeof value==="string"&&/^yyyy[-/.]m{1,2}[-/.]d{1,2}$/i.test(value.trim());}
  function calendarDisplay(value){
    const m=/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(String(value??"").trim());if(!m)return null;
    const iso=`${m[1]}-${m[2].padStart(2,"0")}-${m[3].padStart(2,"0")}`;return isoDate(iso)?iso:null;
  }
  function numberFormatMatches(expected,actual){return typeof actual==="string"&&(String(expected).trim().toLowerCase()===actual.trim().toLowerCase()||calendarFormat(expected)&&calendarFormat(actual));}
  // Group equal formats into maximal vertical rectangles. Null cells are explicitly preserved.
  function formatRectangles(matrix){
    const complete=[],active=new Map();
    for(let r=0;r<matrix.length;r++){
      const next=new Map();for(let c=0;c<matrix[r].length;){const value=matrix[r][c];if(value===null||value===undefined||value===""){c++;continue;}let end=c+1;while(end<matrix[r].length&&matrix[r][end]===value)end++;
        const key=JSON.stringify([c,end,value]),old=active.get(key);if(old){old.rows++;next.set(key,old);}else next.set(key,{r,c,rows:1,cols:end-c,value});c=end;}
      for(const [key,v]of active)if(!next.has(key))complete.push(v);active.clear();for(const [key,v]of next)active.set(key,v);
    }complete.push(...active.values());return complete;
  }
  function formulaMatrix(item, box) {
    const rows=box.r2-box.r1+1,cols=box.c2-box.c1+1;
    if(rows*cols>20000)throw ERR("PLAN_TOO_LARGE","Formula range exceeds 20,000 cells.");
    if(item.formulaTemplate!==undefined){
      if(item.formulas!==undefined||typeof item.formulaTemplate!=="string"||!item.formulaTemplate.startsWith("=")||item.formulaTemplate.length>4096||item.formulaTemplate.length*rows*cols>4000000)
        throw ERR("PLAN_FORMULA_TEMPLATE","Provide either formulas or an A1 formulaTemplate using explicit {row}/{col} placeholders.");
      return Array.from({length:rows},(_,r)=>Array.from({length:cols},(_,c)=>item.formulaTemplate.replace(/\{row\}/g,String(box.r1+r)).replace(/\{col\}/g,letters(box.c1+c))));
    }
    const m=item.formulas;
    if(!Array.isArray(m)||m.length!==rows||!m.every(row=>Array.isArray(row)&&row.length===cols&&row.every(x=>x===null||x===""||typeof x==="string"&&x.startsWith("="))))
      throw ERR("PLAN_MATRIX_SHAPE","Formula matrix must exactly match "+address(box)+" ("+rows+"×"+cols+").");
    return m.map(row=>row.slice());
  }
  // Expand only declared A1 ranges. A contained formula range overlays the main matrix;
  // a disjoint range is another independent chunk; partial overlap is rejected before writes.
  function expandBlocks(input) {
    const expanded=[];let budget=0;
    for(const original of input.blocks){
      if(!original||typeof original!=="object"||Array.isArray(original))throw ERR("PLAN_INVALID_BLOCK","Invalid block.");
      const b={...original};const box=rect(b.address), rows=box.r2-box.r1+1,cols=box.c2-box.c1+1;
      budget+=rows*cols;if(budget>20000)throw ERR("PLAN_TOO_LARGE","Incremental plan limit is 20,000 cells.");
      if(b.formulas!==undefined||b.formulaTemplate!==undefined)b.formulas=formulaMatrix(b,box);
      delete b.formulaTemplate;
      const ranges=b.formulaRanges;delete b.formulaRanges;
      const disjoint=[];const used=[];
      if(ranges!==undefined){
        if(!Array.isArray(ranges)||ranges.length>100)throw ERR("PLAN_INVALID_BLOCKS","Provide at most 100 explicit formulaRanges.");
        for(const item of ranges){
          if(!item||typeof item!=="object"||Array.isArray(item)||Object.keys(item).some(k=>!["address","formulas","formulaTemplate"].includes(k)))throw ERR("PLAN_INVALID_BLOCK","Invalid formula range fields.");
          const sub=rect(item.address);
          if(used.some(x=>overlaps(x,sub)))throw ERR("PLAN_OVERLAP","Overlapping formulaRanges require one unambiguous formula matrix.");
          used.push(sub);
          const matrix=formulaMatrix(item,sub);
          if(contains(box,sub)){
            if(!b.formulas)b.formulas=Array.from({length:rows},()=>Array(cols).fill(null));
            for(let r=0;r<matrix.length;r++)for(let c=0;c<matrix[r].length;c++){
              const f=matrix[r][c];if(!f)continue;
              const rr=sub.r1-box.r1+r,cc=sub.c1-box.c1+c;
              if(b.formulas[rr][cc])throw ERR("PLAN_OVERLAP","Conflicting explicit formula targets in main block and formulaRanges.");
              b.formulas[rr][cc]=f;
            }
          }else{
            if(overlaps(box,sub))throw ERR("PLAN_OVERLAP","Partial formula range overlap is ambiguous.");
            budget+=(sub.r2-sub.r1+1)*(sub.c2-sub.c1+1);if(budget>20000)throw ERR("PLAN_TOO_LARGE","Incremental plan limit is 20,000 cells.");
            disjoint.push({sheetName:b.sheetName,address:address(sub),formulas:matrix,overwriteConfirmed:b.overwriteConfirmed});
          }
        }
      }
      // Scalar format.numberFormat is broadcast once to the exact target rectangle.
      if(b.format?.numberFormat!==undefined){
        if(b.numberFormats!==undefined)throw ERR("PLAN_INVALID_FORMAT","Use either numberFormats or format.numberFormat, not both.");
        const f=b.format.numberFormat;if(typeof f!=="string"||!f.trim())throw ERR("PLAN_INVALID_FORMAT","Scalar numberFormat must be a nonempty string.");b.numberFormats=Array.from({length:rows},()=>Array(cols).fill(f));
        b.format={...b.format};delete b.format.numberFormat;if(!Object.keys(b.format).length)delete b.format;
      }
      const baseWrites=b.values!==undefined||b.formulas!==undefined||b.numberFormats!==undefined||b.format!==undefined;
      // Reject unknown keys even on an envelope containing only disjoint formula ranges.
      if(!baseWrites&&disjoint.length&&Object.keys(b).every(k=>["sheetName","address","overwriteConfirmed","forceText","treatLeadingEqualsAsFormula"].includes(k)))budget-=rows*cols;
      else expanded.push(b);
      expanded.push(...disjoint);
      if(expanded.length>200)throw ERR("PLAN_TOO_MANY_CHUNKS","Too many expanded formula targets.");
    }
    return expanded;
  }
  function isoDate(value) {
    if(typeof value!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(value))return false;
    const parsed=new Date(value+"T00:00:00Z");return Number.isFinite(parsed.valueOf())&&parsed.toISOString().slice(0,10)===value;
  }
  // Explicit format yyyy-mm-dd means a native calendar date. Otherwise ISO text is literal.
  function dateIntent(block,row,col) {
    const value=block.values?.[row]?.[col];if(!isoDate(value)||block.formulas?.[row]?.[col])return null;
    return calendarFormat(block.numberFormats?.[row]?.[col])?"native":"text";
  }
  function plan(input, host) {
    const normalized=normalizeInput(input,host);input=normalized.input;
    const modeOverrides=[];
    if(input.continueOnError===true)modeOverrides.push("continueOnError=false");
    if(input.verifyAfterBatch===false)modeOverrides.push("verifyAfterBatch=true");
    if(input.overwriteConfirmed===true)modeOverrides.push("top-level overwriteConfirmed ignored; use explicit block confirmation");
    if(input.treatLeadingEqualsAsFormula===true)modeOverrides.push("values never intentionally treated as formulas; use formulas");

    if (input.verifyRanges?.length) throw ERR("PLAN_UNSUPPORTED_FIELD","Incremental mode verifies each changed chunk; use existing strict batch for additional verifyRanges.");
    const size=input.chunkCells===undefined?200:Number(input.chunkCells);
    if (!Number.isInteger(size)||size<20||size>1000) throw ERR("PLAN_INVALID_CHUNK","chunkCells must be 20–1000.");
    if (!Array.isArray(input.blocks)||!input.blocks.length||input.blocks.length>100) throw ERR("PLAN_INVALID_BLOCKS","Provide 1–100 explicit blocks.");
    const blocks=expandBlocks(input);
    const matrices=["values","formulas","numberFormats"];
    const standard=["bold","fillColor","fontColor","fontName","fontSize","horizontalAlignment","verticalAlignment","wrapText","rowHeight","columnWidth"];
    const formatAllowed=host==="et"?[...standard,"border","borderColor"]:[...standard,"columnWidthUnit","borderStyle","borderColor"];
    const fields=new Set(["sheetName","address","values","formulas","numberFormats","format","overwriteConfirmed","forceText","treatLeadingEqualsAsFormula"]);
    const seen=[], chunks=[], axes=[];let totalCells=0;
    for (let index=0;index<blocks.length;index++){
      const b=blocks[index];
      if (!b||typeof b!=="object"||Array.isArray(b))throw ERR("PLAN_INVALID_BLOCK","Invalid block.");
      for(const k of Object.keys(b))if(!fields.has(k))throw ERR("PLAN_UNSUPPORTED_FIELD","Incremental mode does not support "+k+"; use legacy tools for structural operations.");
      const sheetName=String(b.sheetName||input.sheetName||"").trim();
      if(!sheetName)throw ERR("PLAN_SHEET_REQUIRED","Explicit sheetName is required for every block.");
      const box=rect(b.address),rows=box.r2-box.r1+1,cols=box.c2-box.c1+1;
      if(seen.some(x=>x.sheetName.toLowerCase()===sheetName.toLowerCase()&&overlaps(x.box,box)))throw ERR("PLAN_OVERLAP","Overlapping blocks must be combined into one explicit block.");
      seen.push({sheetName,box});
      if(!matrices.some(k=>b[k]!==undefined)&&!b.format)throw ERR("PLAN_EMPTY_BLOCK","Nothing to write.");

      if(b.format!==undefined){
        if(!b.format||typeof b.format!=="object"||Array.isArray(b.format)||!Object.keys(b.format).length)throw ERR("PLAN_INVALID_FORMAT","Invalid format.");
        for(const [k,v] of Object.entries(b.format)){
          if(!formatAllowed.includes(k))throw ERR("PLAN_UNSUPPORTED_FIELD","Incremental mode cannot fully verify format."+k);
          if (["bold","wrapText"].includes(k) && typeof v!=="boolean") throw ERR("PLAN_INVALID_FORMAT",k+" must be boolean.");
          if (["fillColor","fontColor","borderColor"].includes(k) && (typeof v!=="string"||!/^#[0-9a-f]{6}$/i.test(v))) throw ERR("PLAN_INVALID_FORMAT",k+" must be #RRGGBB.");
          if(k==="border"&&v!==true)throw ERR("PLAN_INVALID_FORMAT","WPS border must be true; use dedicated remove-border workflow.");
          if(k==="borderStyle"&&(!["continuous","dash","dot","dashdot","dashdotdot","double","none"].includes(String(v).toLowerCase())))throw ERR("PLAN_INVALID_FORMAT","Supply an Excel border line style (e.g. Continuous), not a weight.");
          if(k==="columnWidthUnit"&&!["officeJs","excelUi","auto"].includes(v))throw ERR("PLAN_INVALID_FORMAT","Invalid Excel columnWidthUnit.");
          if(["rowHeight","columnWidth"].includes(k)&&(!Number.isFinite(v)||v<=0||v>1000))throw ERR("PLAN_INVALID_FORMAT","Invalid axis dimension.");
          if(k==="fontSize"&&(!Number.isFinite(v)||v<1||v>100))throw ERR("PLAN_INVALID_FORMAT","Invalid font size.");
          if(["fontName","horizontalAlignment","verticalAlignment","numberFormat"].includes(k)&&(typeof v!=="string"||!v.trim()))throw ERR("PLAN_INVALID_FORMAT",k+" must be nonempty text.");
        }
      }
      for(const k of matrices)if(b[k]!==undefined){
        const m=b[k]; if(!Array.isArray(m)||m.length!==rows||!m.every(row=>Array.isArray(row)&&row.length===cols&&row.every(scalar)))throw ERR("PLAN_MATRIX_SHAPE",k+" must exactly match "+sheetName+"!"+address(box)+" ("+rows+"×"+cols+"). Nothing was written.");
        if(host==="excel"&&k==="values"&&m.some(row=>row.some(x=>typeof x==="string"&&x.trimStart().startsWith("="))))throw ERR("PLAN_FORMULA_IN_VALUES","Excel incremental values may not contain formula-like strings; put formulas in the formulas matrix, or use the dedicated literal-text tool.");
        if(k==="formulas"&&m.some(row=>row.some(x=>x!==null&&x!==""&&!(typeof x==="string"&&x.startsWith("=")))))throw ERR("PLAN_MATRIX_SHAPE","Formula cells must start with = or be null/empty holes.");
        if(k==="numberFormats"&&m.some(row=>row.some(x=>x!==null&&(typeof x!=="string"||!x.trim()))))throw ERR("PLAN_INVALID_FORMAT","Number format cells must be nonempty format strings or null (preserve).");
        if(host==="et"&&k==="values"&&m.some(row=>row.some(x=>typeof x==="string"&&x.trimStart().startsWith("=")))&&b.numberFormats)throw ERR("PLAN_LITERAL_CONFLICT","Formula-like literal strings with numberFormats need a separate text block.");
      }
      if(!b.values&&!b.format&&!b.formulas?.some(row=>row.some(x=>x))&&!b.numberFormats?.some(row=>row.some(x=>x!==null)))throw ERR("PLAN_EMPTY_BLOCK","No meaningful values, formulas or formats to write.");
      if(b.numberFormats&&b.formulas)for(let r=0;r<rows;r++)for(let c=0;c<cols;c++)if(b.formulas[r][c]&&b.numberFormats[r][c]==="@")throw ERR("PLAN_FORMULA_FORMAT_CONFLICT","A formula cell must not be explicitly formatted as literal text.");
      if(b.values)for(let r=0;r<rows;r++)for(let c=0;c<cols;c++){
        if(dateIntent(b,r,c)==="text"&&b.numberFormats?.[r]?.[c]!=null&&b.numberFormats[r][c]!=="@")throw ERR("PLAN_DATE_FORMAT","ISO calendar text requires @ (literal) or explicit year-month-day format (native date), with semantic readback.");
      }
      totalCells+=rows*cols;if(totalCells>20000)throw ERR("PLAN_TOO_LARGE","Incremental plan limit is 20,000 target cells.");
      const axisFields=["rowHeight","columnWidth"].filter(k=>b.format?.[k]!==undefined);
      if(b.format?.columnWidthUnit&&!axisFields.includes("columnWidth"))throw ERR("PLAN_INVALID_FORMAT","columnWidthUnit requires columnWidth.");
      if(host==="et"&&b.format?.borderColor&&!b.format?.border)throw ERR("PLAN_INVALID_FORMAT","WPS borderColor requires border:true.");
      // Axis formats affect all cells in the corresponding rows/columns; don't duplicate an axis or split its checkpoint.
      for(const field of axisFields){
        const a={sheetName:sheetName.toLowerCase(),field,start:field==="rowHeight"?box.r1:box.c1,end:field==="rowHeight"?box.r2:box.c2};
        if(axes.some(x=>x.sheetName===a.sheetName&&x.field===a.field&&a.start<=x.end&&x.start<=a.end))throw ERR("PLAN_OVERLAP","Repeated row/column dimensions in one plan must be consolidated.");
        axes.push(a);
      }
      const axisOrBorder=axisFields.length||b.format?.border||b.format?.borderStyle||b.format?.borderColor;
      if(axisOrBorder && rows*cols>1000)throw ERR("PLAN_TOO_LARGE","A dimension/border checkpoint must contain at most 1000 cells; use independent disjoint format rectangles.");
      const effectiveSize=axisOrBorder?rows*cols:size;
      const colStep=Math.min(cols,effectiveSize), rowStep=Math.max(1,Math.floor(effectiveSize/colStep));
      for(let r=0;r<rows;r+=rowStep)for(let c=0;c<cols;c+=colStep){
        const nr=Math.min(rowStep,rows-r),nc=Math.min(colStep,cols-c);
        const sub={r1:box.r1+r,r2:box.r1+r+nr-1,c1:box.c1+c,c2:box.c1+c+nc-1};
        const block={...b,sheetName,address:address(sub),overwriteConfirmed:b.overwriteConfirmed===true};
        if(host==="et"){block.treatLeadingEqualsAsFormula=false;if(block.numberFormats)delete block.forceText;else block.forceText=true;}

        for(const k of matrices)if(b[k]!==undefined)block[k]=b[k].slice(r,r+nr).map(row=>row.slice(c,c+nc));
        chunks.push({index:chunks.length,blockIndex:index,cellCount:nr*nc,block});
      }
    }
    if(chunks.length>200)throw ERR("PLAN_TOO_MANY_CHUNKS","Incremental plan limit is 200 chunks.");
    return {chunks,totalCells,blockCount:input.blocks.length,modeOverrides,normalizations:normalized.normalizations};
  }
  function signature(values,formulas,formats) {
    const matrix=v=>Array.isArray(v)?(Array.isArray(v[0])?v:[v]):[[v]];
    const v=matrix(values), f=matrix(formulas);
    // Formula results can legitimately change as earlier chunks write inputs. Compare formula text instead of cached result.
    return JSON.stringify([v.map((row,r)=>row.map((value,c)=>{const formula=f[r]?.[c];return typeof formula==="string"&&formula.startsWith("=")?["f",formula]:["v",value??null]})),formats??null]);
  }
  function report(p) {
    try { const el=root.document?.getElementById("incrementalProgress"); if(el)el.textContent=p.phase==="preflight"?"正在预检…":p.phase==="stopped"?"已暂停："+p.verified+"/"+p.total+" "+(p.unit==="targets"?"处":"格"):p.phase==="done"?"已核验完成："+p.verified+"/"+p.total+" "+(p.unit==="targets"?"处":"格"):"正在处理："+p.verified+"/"+p.total+" "+(p.unit==="targets"?"处":"格")+" 已核验"; }catch{}
  }
  const yieldUI=()=>new Promise(resolve=>setTimeout(resolve,0));
  async function execute({input,host,preflight,apply,finalCheck,guard=()=>{},onProgress=report,yieldStep=yieldUI}) {
    const started=Date.now();let p;
    // Validate every independent block first so the model receives all deterministic errors in one zero-write reply.
    const errors=[];
    if(Array.isArray(input?.blocks)&&input.blocks.length<=100)for(let i=0;i<input.blocks.length;i++){
      try{plan({...input,blocks:[input.blocks[i]]},host);}catch(e){errors.push({blockIndex:i,address:input.blocks[i]?.address||null,code:e.code||"PLAN_INVALID",message:e.message});}
    }
    if(!errors.length)try{p=plan(input,host);}catch(e){errors.push({code:e.code||"PLAN_INVALID",message:e.message});}
    if(errors.length)return {host,executionMode:"incremental",status:"preflight_failed",blocksOk:false,verification:{ok:false,status:"incomplete",verifiedCells:0},verifiedChunks:0,preflightErrors:errors,failure:{code:"PLAN_PRECHECK_FAILED",message:"Nothing written; correct all listed plan errors once.",possiblyApplied:false},timings:{totalMs:Date.now()-started}};
    let verifiedCells=0, verifiedChunks=0, repairedChunks=0, failure=null;
    const results=[];
    const emit=phase=>{try{onProgress({phase,verified:verifiedCells,total:p.totalCells,unit:"cells",chunks:verifiedChunks,totalChunks:p.chunks.length});}catch{}};
    const finish=(status,extra={})=>({host,executionMode:"incremental",status,blocksOk:status==="completed",verification:{ok:status==="completed",status:status==="completed"?"passed":"incomplete",verifiedCells,expectedCells:p.totalCells},blockCount:p.blockCount,totalChunks:p.chunks.length,verifiedChunks,repairedChunks,modeOverrides:p.modeOverrides,normalizations:p.normalizations,results,remaining:p.chunks.slice(verifiedChunks).map(c=>({index:c.index,blockIndex:c.blockIndex,sheetName:c.block.sheetName,address:c.block.address})),timings:{totalMs:Date.now()-started},...extra});
    emit("preflight");
    let checked;
    try { await guard(); checked=await preflight(p.chunks.map(c=>c.block)); } catch(e){emit("stopped");return finish("preflight_failed",{failure:{code:e.code||"PREFLIGHT_FAILED",message:e.message}});}
    if(!checked?.ok||!Array.isArray(checked.snapshots)||checked.snapshots.length!==p.chunks.length){emit("stopped");return finish("preflight_failed",{failure:checked?.failure||{code:"PREFLIGHT_FAILED",message:"Preflight did not validate all targets."}});}
    for(const c of p.chunks){
      let result;
      try{
        await yieldStep(); await guard();
        result=await apply(c.block,checked.snapshots[c.index]);
      }catch(e){failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,code:e.code||"CHUNK_FAILED",message:e.message,possiblyApplied:true};break;}
      const canRepair=result?.verification?.status==="mismatch" && typeof result.repairSnapshot==="string" &&
        (result.verification.missingCount||0)===0 && (result.verification.unknownCount||0)===0 &&
        !result.verification.truncated && !result.verification.warnings?.length &&
        ["VERIFICATION_MISMATCH","WRITE_NOT_APPLIED"].includes(result.results?.[0]?.error?.code);
      let repaired=false;
      if(canRepair){
        try{
          await yieldStep(); await guard();
          // The first attempt was terminal. Repair may overwrite only the exact
          // authorized failed chunk, and only if current contents still match
          // the host's post-write snapshot. The native host preflight rechecks.
          result=await apply({...c.block,overwriteConfirmed:true},result.repairSnapshot);
          repaired=result?.blocksOk===true&&result?.verification?.ok===true&&result?.verification?.status==="passed";
          if(repaired)repairedChunks++;
        }catch(e){failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,code:e.code||"REPAIR_FAILED",message:e.message,possiblyApplied:true};break;}
      }
      if(result?.blocksOk!==true||result?.verification?.ok!==true||result?.verification?.status!=="passed"){
        failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,code:result?.results?.[0]?.error?.code||result?.status||"CHUNK_VERIFICATION_FAILED",possiblyApplied:result?.preflightFailed!==true&&result?.status!=="preflight_failed",details:result?.results?.[0]?.error||result?.verification||null};
        break;
      }
      verifiedChunks++; verifiedCells+=c.cellCount;
      results.push({index:c.index,blockIndex:c.blockIndex,sheetName:c.block.sheetName,address:c.block.address,ok:true,repaired,cellCount:c.cellCount,verification:{status:result.verification.status,checkedCount:result.verification.checkedCount,...(result.verification.formatNormalizations?.length?{formatNormalizations:result.verification.formatNormalizations}: {})}});
      emit("writing");
    }
    if(failure){emit("stopped");return finish("stopped",{failure,failedChunk:p.chunks[verifiedChunks]?.index,repairPolicy:"Read back only failed chunk; never replay verified chunks or unknown writes."});}
    let calculationCheck;
    if (finalCheck) {
      const formulaChunks=p.chunks.filter(c=>c.block.formulas?.some(row=>row.some(x=>typeof x==="string"&&x.startsWith("="))));
      if(formulaChunks.length){
        try {await guard();calculationCheck=await finalCheck(formulaChunks.map(c=>c.block),guard);}
        catch(e){calculationCheck={ok:false,code:e.code||"CALCULATION_CHECK_UNAVAILABLE",message:e.message};}
        if(calculationCheck?.ok!==true){emit("stopped");return finish("formula_check_failed",{calculationCheck,failure:{code:"FORMULA_CHECK_FAILED",message:"Assignments completed, but formula results require review. Do not rewrite verified chunks."}});}
      }
    }
    emit("done");return finish("completed",calculationCheck?{calculationCheck}:{});
  }
  async function executeText({input,host,preflight,apply,applyGroup,budgetMs=null,guard=()=>{},onProgress=report,yieldStep=yieldUI}) {
    if(input.trackRevisions===true)throw ERR("PLAN_MODE_CONFLICT","Explicitly changing revision mode requires the legacy reviewed workflow.");
    const items=input.items;
    if(!Array.isArray(items)||!items.length||items.length>100)throw ERR("PLAN_INVALID_ITEMS","Provide 1–100 exact independent replacements.");
    for(const a of items) {
      if(typeof a?.findText!=="string"||!a.findText.trim()||typeof a.replaceText!=="string")throw ERR("PLAN_INVALID_ITEMS","Explicit findText and replaceText required.");
      for(const b of items)if(a!==b&&(a.findText.toLowerCase().includes(b.findText.toLowerCase())||a.replaceText.toLowerCase().includes(b.findText.toLowerCase())))throw ERR("PLAN_CHAINED_TARGET","Overlapping or chained text terms require a separately reviewed workflow.");
      if(a.replaceText.toLowerCase().includes(a.findText.toLowerCase()))throw ERR("PLAN_CHAINED_TARGET","Replacement contains its own source term; cannot safely re-resolve.");
    }
    const started=Date.now(),results=[],deadline=Number.isFinite(budgetMs)&&budgetMs>0?started+budgetMs:Infinity;
    let total=items.length,verified=0,completed=0,failed=null,baseline,checkpointCount=0;
    const emit=phase=>{try{onProgress({phase,unit:"targets",verified,total});}catch{}};
    const finish=(status,extra={})=>({host,executionMode:"incremental",status,blocksOk:status==="completed",verification:{ok:status==="completed",status:status==="completed"?"passed":"incomplete",verifiedTargets:verified,expectedTargets:total},verifiedItems:completed,checkpointCount,modeOverrides:input.verifyAfterBatch===false?["verifyAfterBatch=true"]:[],results,remaining:items.slice(completed).map((x,i)=>({index:i+completed,opId:x.opId,...(baseline?.counts?{expectedCount:baseline.counts[i+completed]}:{})})),timings:{totalMs:Date.now()-started},...extra});
    try{await guard();baseline=await preflight(items,deadline);}catch(e){emit("stopped");return finish("preflight_failed",{failure:{code:e.code||"PREFLIGHT_FAILED",message:e.message}});}
    if(!baseline?.ok||typeof baseline.snapshot!=="string"||!Array.isArray(baseline.counts)||baseline.counts.length!==items.length||baseline.counts.some(n=>!Number.isInteger(n)||n<1||n>20)){
      emit("stopped");return finish("preflight_failed",{failure:{code:"PLAN_TEXT_TARGET_LIMIT",message:"Preflight requires 1–20 proven matches per item; split larger replacements into reviewed plans."}});
    }
    total=baseline.counts.reduce((a,b)=>a+b,0);emit("preflight");
    let snapshot=baseline.snapshot,lastCheckpointMs=0;
    const groupLimit=Number.isInteger(baseline.groupSize)&&baseline.groupSize>0?Math.min(5,baseline.groupSize):5;
    for(let i=0;i<items.length;){
      // A terminal pause before the next write permits safe continuation of only the remaining items.
      // Never claim cancellation inside a synchronous host method; unknown writes still require reconciliation.
      if(Date.now()>=deadline||lastCheckpointMs>0&&Date.now()+lastCheckpointMs>=deadline){emit("stopped");return finish("paused",{searchMode:baseline.searchMode||null,safeToResume:true,nextItemIndex:i,failure:{code:"PLAN_BUDGET_REACHED",possiblyApplied:false,message:"Terminal pause before next checkpoint; submit only remaining independent items with expected counts after verifying current target. Never replay completed groups."}});}

      // Bounded groups: keep at most five independent items and twenty target replacements in one checkpoint.
      let end=i+1,count=baseline.counts[i];
      if(applyGroup)while(end<items.length&&end-i<groupLimit&&count+baseline.counts[end]<=20)count+=baseline.counts[end++];
      const group=items.slice(i,end),counts=baseline.counts.slice(i,end);let r;
      const checkpointStarted=Date.now();
      try{await yieldStep();await guard();checkpointCount++;r=group.length>1?await applyGroup(group,snapshot,counts):await apply(items[i],snapshot,counts[0]);}
      catch(e){failed={index:i,lastIndex:end-1,code:e.code||"TEXT_CHECKPOINT_FAILED",message:e.message,possiblyApplied:true};break;}
      const exactGroup=group.length===1||Array.isArray(r?.items)&&r.items.length===group.length&&r.items.every((item,k)=>item.replacedCount===counts[k]);
      if(r?.blocksOk!==true||r.verification?.ok!==true||r.verification?.status!=="passed"||typeof r.incrementalSnapshot!=="string"||r.replacedCount!==count||!exactGroup){
        failed={index:i,lastIndex:end-1,code:r?.error?.code||r?.verification?.status||"TEXT_CHECKPOINT_FAILED",possiblyApplied:true,verification:r?.verification||null};break;
      }
      lastCheckpointMs=Date.now()-checkpointStarted;
      snapshot=r.incrementalSnapshot;verified+=count;completed+=group.length;
      for(let k=i;k<end;k++)results.push({index:k,opId:items[k].opId,replacedCount:counts[k-i],ok:true});
      emit("writing");i=end;
    }
    if(failed){emit("stopped");return finish("stopped",{failure:failed,repairPolicy:"Verify the failed target and amend remaining items only; never replay proven writes."});}
    emit("done");return finish("completed",{searchMode:baseline.searchMode||null});
  }
  root.ConnectorIncremental=Object.freeze({plan,signature,execute,executeText,report,yieldUI,isoDate,dateIntent,calendarFormat,calendarDisplay,numberFormatMatches,formatRectangles});
})(globalThis);

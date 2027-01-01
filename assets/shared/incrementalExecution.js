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
  function numberFormatMatches(expected,actual){
    const general=v=>typeof v==="string"&&["general","g","通用格式","g/通用格式"].includes(v.trim().toLowerCase());
    return typeof actual==="string"&&(String(expected).trim().toLowerCase()===actual.trim().toLowerCase()||general(expected)&&general(actual)||calendarFormat(expected)&&calendarFormat(actual));
  }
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
    if(input.treatLeadingEqualsAsFormula===true)modeOverrides.push("formula inference is not permitted in incremental value matrices; explicit formula matrix required");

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
        if(k==="values"&&(host==="excel"|| (b.treatLeadingEqualsAsFormula??input.treatLeadingEqualsAsFormula)===true)&&m.some(row=>row.some(x=>typeof x==="string"&&x.trimStart().startsWith("="))))throw ERR("PLAN_FORMULA_IN_VALUES","Incremental formula intent in values is unsupported: use formulas/formulasJson/formulaTemplate, or explicit literal-text input (ET). Nothing was written.");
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
  // A chart is linked to explicit local worksheet cells, never external
  // references, literal data arrays or inferred series layout.
  function verifiedChartPlan(input){
    const {sheetName,name,chartType,title,sourceRange,anchor,width=360,height=240}=input||{};
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||/[\[\]\x00-\x1f]/.test(sheetName)||/^__(WPS|DSH)_.*__$/i.test(sheetName))throw ERR("CHART_ARGUMENT","Explicit ordinary worksheet required.");
    if(typeof name!=="string"||!name.trim()||name!==name.trim()||name.length>80||/[\x00-\x1f]/.test(name)||typeof title!=="string"||!title.trim()||title.length>200||/[\x00-\x1f]/.test(title))throw ERR("CHART_ARGUMENT","Exact unique chart name and nonempty title required.");
    if(!["column","bar","line","pie"].includes(chartType)||![width,height].every(v=>typeof v==="number"&&Number.isFinite(v)&&v>=100&&v<=1000))throw ERR("CHART_ARGUMENT","Use column/bar/line/pie and dimensions 100–1000 points.");
    const box=rect(sourceRange),a=rect(anchor),rows=box.r2-box.r1+1,cols=box.c2-box.c1+1;
    if(rows<3||rows>201||cols<2||cols>9||chartType==="pie"&&cols!==2||a.r1!==a.r2||a.c1!==a.c2||overlaps(a,box))throw ERR("CHART_ARGUMENT","Source: first row headers, first column categories, 2–200 rows and 1–8 numeric series; pie one series; anchor single cell outside source.");
    const category=address({...box,r1:box.r1+1,c2:box.c1});
    const series=Array.from({length:cols-1},(_,i)=>{const c=box.c1+i+1;return {nameCell:address({r1:box.r1,r2:box.r1,c1:c,c2:c}),valueRange:address({r1:box.r1+1,r2:box.r2,c1:c,c2:c})}});
    const abs=a=>a.replace(/([A-Z]+)([0-9]+)/g,"$$$1$$$2");
    const ref=a=>"'"+sheetName.replaceAll("'","''")+"'!"+abs(a);
    return {sheetName,name,chartType,title,sourceRange:address(box),anchor:address(a),width,height,rows,cols,category,series:series.map((x,i)=>({...x,categoryRange:category,formula:"=SERIES("+ref(x.nameCell)+","+ref(category)+","+ref(x.valueRange)+","+(i+1)+")"}))};
  }
  function chartRefMatches(actual,sheetName,expected){
    if(typeof actual!=="string")return false;
    const m=/^=?('(?:[^']|'')+'|[^!]+)!([\$A-Z0-9:]+)$/i.exec(actual.trim());
    if(!m)return false;
    const s=m[1].startsWith("'")?m[1].slice(1,-1).replaceAll("''","'"):m[1];
    if(s!==sheetName||/[\[\]]/.test(s))return false;
    try{return address(rect(m[2]))===address(rect(expected));}catch{return false;}
  }
  function chartSeriesFormulaMatches(actual,plan,index){
    if(typeof actual!=="string"||!/^=SERIES\(/i.test(actual)||!actual.endsWith(")"))return false;
    const body=actual.slice(8,-1),parts=[];let q=false,start=0;
    for(let i=0;i<body.length;i++){if(body[i]==="'"){if(q&&body[i+1]==="'"){i++;continue;}q=!q;}else if(body[i]===","&&!q){parts.push(body.slice(start,i));start=i+1;}}
    parts.push(body.slice(start));const s=plan.series[index];
    return !q&&parts.length===4&&Number(parts[3])===index+1&&chartRefMatches(parts[0],plan.sheetName,s.nameCell)&&chartRefMatches(parts[1],plan.sheetName,s.categoryRange)&&chartRefMatches(parts[2],plan.sheetName,s.valueRange);
  }
  // Bounded structural column insertion: verify a whole workbook with
  // ordinary local A1 formula grammar; reject unknown names, dynamic/external
  // references, arrays and unsupported functions instead of guessing.
  function verifiedInsertColumnPlan(input){
    const {sheetName,column,count=1,confirmInsert}=input||{};
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||/^__(WPS|DSH)_.*__$/i.test(sheetName)||typeof column!=="string"||!(/^[A-Z]{1,3}$/).test(column)||!Number.isInteger(count)||count<1||count>3||confirmInsert!==true)throw ERR("STRUCTURE_ARGUMENT","Exact ordinary sheetName, uppercase column, count 1–3 and confirmInsert:true required.");
    const at=col(column);if(at<1||at+count-1>16384)throw ERR("STRUCTURE_ARGUMENT","Column out of bounds.");
    return {sheetName,column,at,count,range:column+":"+letters(at+count-1)};
  }
  function verifiedRenameWorksheetPlan(input){
    const {oldName,newName,confirmRename}=input||{};
    const valid=n=>typeof n==="string"&&n.trim()===n&&n.length>0&&n.length<=31&&!/[\[\]:*?\\/\x00-\x1f]/.test(n)&&!n.startsWith("'")&&!n.endsWith("'")&&!/^__(WPS|DSH)_.*__$/i.test(n);
    if(!valid(oldName)||!valid(newName)||oldName.toLowerCase()===newName.toLowerCase()||confirmRename!==true)throw ERR("STRUCTURE_ARGUMENT","Explicit distinct ordinary names and confirmRename:true required.");
    return {sheetName:oldName,renameTo:newName};
  }
  const structuralFunctions=new Set("SUM AVERAGE MIN MAX IF IFERROR IFNA COUNT COUNTA AND OR NOT ABS ROUND ROUNDUP ROUNDDOWN INT TRUNC MOD POWER EXP LN LOG LOG10 SQRT NPV IRR XNPV XIRR SUMPRODUCT MEDIAN STDEV STDEV.S STDEV.P VAR VAR.S VAR.P AVERAGEIF AVERAGEIFS SUMIF SUMIFS COUNTIF COUNTIFS".split(" "));
  function structuralFormula(formula,owner,sheets,plan=null){
    if(typeof formula!=="string"||!formula.startsWith("=")||formula.length>4000)throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Ordinary bounded local A1 formula required.");
    const known=new Map(sheets.map(x=>[x.toLowerCase(),x])),resolve=s=>{const actual=known.get(s.toLowerCase());if(!actual)throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Unknown sheet or external reference.");return actual;};
    const qualifier=/^('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/u,cell=/^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})(?![\p{L}\p{N}_.!])/u;
    let i=1,out="=";
    const readRef=(source,defaultSheet)=>{
      const q=qualifier.exec(source);let sheet=defaultSheet,offset=0;
      if(q){const name=q[1].startsWith("'")?q[1].slice(1,-1).replaceAll("''","'"):q[1];if(/[\[\]:]/.test(name))throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","External or 3D sheet reference.");sheet=resolve(name);offset=q[0].length;}
      const m=cell.exec(source.slice(offset));if(!m)return null;
      let c=col(m[2]),r=Number(m[4]);if(c>16384||r>1048576)return null;
      if(plan&&sheet===plan.sheetName&&c>=plan.at)c+=plan.count;if(c>16384)throw ERR("STRUCTURE_REFERENCE_OVERFLOW","Column insertion would overflow an existing reference.");
      const outputSheet=plan?.renameTo&&sheet===plan.sheetName?plan.renameTo:sheet;
      return {length:offset+m[0].length,sheet,token:"'"+outputSheet.replaceAll("'","''")+"'!"+m[1]+letters(c)+m[3]+r};
    };
    while(i<formula.length){
      const rest=formula.slice(i),ch=rest[0];
      if(/\s/.test(ch)){i++;continue;}
      if(ch==='"'){const m=/^"(?:[^"]|"")*"/.exec(rest);if(!m)throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Unterminated formula string.");out+=m[0];i+=m[0].length;continue;}
      const func=/^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/.exec(rest);
      if(func){const name=func[1].toUpperCase();if(!structuralFunctions.has(name))throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Unsupported or dynamic formula function: "+name);out+=name+"(";i+=func[0].length;continue;}
      const ref=readRef(rest,owner);
      if(ref){out+=ref.token;i+=ref.length;if(formula[i]===":"){const right=readRef(formula.slice(i+1),ref.sheet);if(!right||right.sheet!==ref.sheet)throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Unsupported cross-sheet or non-A1 range.");out+=":"+right.token;i+=1+right.length;}continue;}
      const number=/^(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?/.exec(rest);if(number){out+=number[0].toUpperCase();i+=number[0].length;continue;}
      const bool=/^(TRUE|FALSE)(?![\p{L}\p{N}_.])/iu.exec(rest);if(bool){out+=bool[0].toUpperCase();i+=bool[0].length;continue;}
      if(/[+\-*/^&%=<>,;()]/.test(ch)){out+=ch;i++;continue;}
      throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Unsupported formula token (named, external, array, whole-axis, or dynamic reference).");
    }return out;
  }
  function verifiedStructuralContent(snapshots,plan=null){
    const sheets=snapshots.map(s=>s.name),outputSheets=sheets.map(n=>plan?.renameTo&&n===plan.sheetName?plan.renameTo:n),records=[];let formulas=0,cells=0;
    if(plan?.renameTo&&sheets.some(n=>n.toLowerCase()===plan.renameTo.toLowerCase()))throw ERR("STRUCTURE_NAME_EXISTS","Destination worksheet name already exists; nothing written.");
    if(!sheets.length||new Set(sheets).size!==sheets.length||plan&&!sheets.includes(plan.sheetName))throw ERR("STRUCTURE_SNAPSHOT_UNAVAILABLE","Exact worksheet inventory required.");
    for(const s of snapshots){
      if(!Number.isInteger(s.row)||!Number.isInteger(s.column)||s.row<1||s.column<1||!Array.isArray(s.values)||!Array.isArray(s.formulas)||s.values.length!==s.formulas.length||s.values.some((row,i)=>!Array.isArray(row)||row.length!==s.formulas[i]?.length))throw ERR("STRUCTURE_SNAPSHOT_UNAVAILABLE","Complete native row/column matrices required.");
      for(let r=0;r<s.values.length;r++)for(let c=0;c<s.values[r].length;c++){
        cells++;const value=s.values[r][c],formula=s.formulas[r][c],row=s.row+r,oldColumn=s.column+c;
        if(cells>10000||!scalar(value)||!scalar(formula))throw ERR("STRUCTURE_SNAPSHOT_UNAVAILABLE","Native workbook matrix exceeds 10,000 cells or contains unreadable values.");
        const targetColumn=plan&&s.name===plan.sheetName&&oldColumn>=plan.at?oldColumn+plan.count:oldColumn,outputSheet=plan?.renameTo&&s.name===plan.sheetName?plan.renameTo:s.name;
        if(targetColumn>16384)throw ERR("STRUCTURE_REFERENCE_OVERFLOW","Used range would overflow.");
        if(typeof formula==="string"&&formula.startsWith("=")){
          if(value===formula)throw ERR("STRUCTURE_FORMULA_UNSUPPORTED","Ambiguous literal leading equals or unevaluated native formula.");
          const f=structuralFormula(formula,s.name,sheets,plan);records.push([outputSheet,row,targetColumn,"formula",f,value]);formulas++;
        }else if(value!==null&&value!=="")records.push([outputSheet,row,targetColumn,"value",value]);
      }
    }
    records.sort((a,b)=>outputSheets.indexOf(a[0])-outputSheets.indexOf(b[0])||a[1]-b[1]||a[2]-b[2]);return {sheets:outputSheets,records,formulas,cells};
  }
  function verifiedStructuralCompare(expected,actual){
    if(JSON.stringify(expected.sheets)!==JSON.stringify(actual.sheets)||expected.records.length!==actual.records.length)return {ok:false,reason:"worksheet_or_nonempty_cell_count",expectedCells:expected.records.length,actualCells:actual.records.length};
    let mismatches=0,resultChanges=0;const differences=[];
    for(let i=0;i<expected.records.length;i++){
      const a=expected.records[i],b=actual.records[i],formula=a[3]==="formula";
      const same=JSON.stringify(a.slice(0,formula?5:undefined))===JSON.stringify(b.slice(0,formula?5:undefined));
      if(!same){mismatches++;if(differences.length<20)differences.push({sheetName:a[0],row:a[1],column:a[2],kind:a[3]});}
      if(same&&formula){const x=a[5],y=b[5],matches=typeof x==="number"&&typeof y==="number"?Math.abs(x-y)<=Math.max(1,Math.abs(x))*1e-10:x===y;if(!matches)resultChanges++;}
    }
    return {ok:mismatches===0&&resultChanges===0,verifiedNonemptyCells:expected.records.length-mismatches,verifiedFormulas:expected.formulas,mismatches,resultChanges,differences};
  }
  function verifiedSheetImagePlan(input,insert){
    const {sheetName,name,address,width,height,expectedWidth,expectedHeight}=input||{};
    const dimension=v=>Number.isFinite(v)&&v>=8&&v<=720;
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName.trim()!==sheetName||typeof name!=="string"||!name.trim()||name!==name.trim()||name.length>100||/[\r\n\x00-\x1f]/.test(name)||!dimension(width)||!dimension(height))throw ERR("SHEET_IMAGE_ARGUMENT","Exact worksheet, nonempty name <=100 and width/height 8–720pt required.");
    if(insert){const box=rect(address);if(box.r1!==box.r2||box.c1!==box.c2||expectedWidth!==undefined||expectedHeight!==undefined)throw ERR("SHEET_IMAGE_ARGUMENT","Insert at one explicit local A1 cell, with no resize fields.");}
    else if(!dimension(expectedWidth)||!dimension(expectedHeight)||address!==undefined)throw ERR("SHEET_IMAGE_ARGUMENT","Exact prior width/height and target width/height required for resizing only.");
    return {sheetName,name,address,width,height,expectedWidth,expectedHeight};
  }
  const sheetImageClose=(actual,expected)=>typeof actual==="number"&&Number.isFinite(actual)&&Math.abs(actual-expected)<=0.5;
  function verifiedExcelStructuredTablePlan(input,create){
    const {sheetName,tableName,address,expectedValues,expectedFormulas,format}=input||{};
    const validName=typeof tableName==="string"&&/^[\p{L}_][\p{L}\p{N}_.]{0,127}$/u.test(tableName)&&!/^([A-Z]{1,3}[1-9][0-9]*|R[0-9]*C[0-9]*|R|C)$/i.test(tableName);
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!validName||!Array.isArray(expectedValues)||!expectedValues.length||!Array.isArray(expectedValues[0])||!expectedValues[0].length||expectedValues.length*expectedValues[0].length>1000||expectedValues.some(row=>!Array.isArray(row)||row.length!==expectedValues[0].length||row.some(v=>!scalar(v))))throw ERR("STRUCTURED_TABLE_ARGUMENT","Exact worksheet, valid tableName, bounded 1000-cell rectangular expectedValues required.");
    if(expectedFormulas!==undefined&&(!Array.isArray(expectedFormulas)||expectedFormulas.length!==expectedValues.length||expectedFormulas.some(row=>!Array.isArray(row)||row.length!==expectedValues[0].length||row.some(v=>!scalar(v)))))throw ERR("STRUCTURED_TABLE_ARGUMENT","Exact expectedFormulas matrix must match values shape.");
    let box=null;if(create){box=rect(address);if(box.r2-box.r1+1!==expectedValues.length||box.c2-box.c1+1!==expectedValues[0].length||expectedValues.length<2||expectedValues[0].some(v=>typeof v!=="string"||!v.trim())||new Set(expectedValues[0].map(v=>v.toLowerCase())).size!==expectedValues[0].length)throw ERR("STRUCTURED_TABLE_ARGUMENT","Exact local range with unique nonempty text headers and data row required.");}
    const styling=format??{};
    const allowed=["style","showBandedRows","showBandedColumns","highlightFirstColumn","highlightLastColumn"];
    if(!styling||typeof styling!=="object"||Array.isArray(styling)||Object.keys(styling).some(k=>!allowed.includes(k))||!create&&!Object.keys(styling).length||styling.style!==undefined&&(typeof styling.style!=="string"||!/^TableStyle(?:Light(?:[1-9]|1[0-9]|2[01])|Medium(?:[1-9]|1[0-9]|2[0-8])|Dark(?:[1-9]|1[01]))$/.test(styling.style))||allowed.slice(1).some(k=>styling[k]!==undefined&&typeof styling[k]!=="boolean"))throw ERR("STRUCTURED_TABLE_ARGUMENT","Only built-in table styles and explicit band/highlight booleans allowed.");
    return {sheetName,tableName,address:box?address:null,expectedValues,expectedFormulas,format:styling};
  }
  function verifiedMergePlan(input){
    const {sheetName,address:requested}=input||{};
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim())throw ERR("MERGE_ARGUMENT","Exact worksheet required.");
    const target=rect(requested);
    const size=(target.r2-target.r1+1)*(target.c2-target.c1+1);
    if(size<2||size>100)throw ERR("MERGE_ARGUMENT","One explicit local A1 rectangle of 2–100 cells required.");
    const halo={r1:Math.max(1,target.r1-1),c1:Math.max(1,target.c1-1),r2:Math.min(1048576,target.r2+1),c2:Math.min(16384,target.c2+1)};
    return {sheetName,address:address(target),target,halo,haloAddress:address(halo)};
  }
  const mergeBlank=x=>x===null||x==="";
  function verifiedMergeGeometry(plan,areas,merge,after=false){
    if(!Array.isArray(areas))throw ERR("MERGE_GEOMETRY_UNAVAILABLE","Exact native merged rectangles unavailable.");
    const sorted=areas.map(a=>typeof a==="string"?rect(a):a);
    if(sorted.some(a=>!a||!Number.isInteger(a.r1)||!Number.isInteger(a.r2)||!Number.isInteger(a.c1)||!Number.isInteger(a.c2)||a.r2<a.r1||a.c2<a.c1||a.r1===a.r2&&a.c1===a.c2))throw ERR("MERGE_GEOMETRY_UNAVAILABLE","Native merge anchor alone is not proof of full geometry.");
    const overlap=sorted.filter(a=>overlaps(a,plan.target));
    const exact=overlap.length===1&&address(overlap[0])===plan.address;
    if(overlap.length&&!exact)throw ERR("MERGE_OVERLAP","Requested range intersects an existing differently sized merged region.");
    if(after&&merge!==exact)throw ERR("MERGE_NOT_VERIFIED","Native merged state did not match request.");
    const outside=sorted.filter(a=>!overlaps(a,plan.target)).map(address).sort();
    return {exact,outside};
  }
  function verifiedMergeContents(plan,values,formulas,checkNonanchor=true){
    const rows=plan.halo.r2-plan.halo.r1+1,cols=plan.halo.c2-plan.halo.c1+1;
    for(const matrix of [values,formulas])if(!Array.isArray(matrix)||matrix.length!==rows||matrix.some(row=>!Array.isArray(row)||row.length!==cols||row.some(v=>!scalar(v))))throw ERR("MERGE_CONTENT_UNAVAILABLE","Complete native value and formula matrices including neighboring cells required.");
    if(checkNonanchor)for(let r=plan.target.r1;r<=plan.target.r2;r++)for(let c=plan.target.c1;c<=plan.target.c2;c++){
      if(r===plan.target.r1&&c===plan.target.c1)continue;
      const rr=r-plan.halo.r1,cc=c-plan.halo.c1;
      if(!mergeBlank(values[rr][cc])||!mergeBlank(formulas[rr][cc]))throw ERR("MERGE_WOULD_DISCARD_VALUES","Non-anchor cell is not proven empty: "+address({r1:r,r2:r,c1:c,c2:c}));
    }
    return {values:values.map(row=>row.map(x=>mergeBlank(x)?null:x)),formulas:formulas.map(row=>row.map(x=>mergeBlank(x)?null:x))};
  }
  function verifiedFreezePlan(input){
    const {sheetName,rows,columns}=input||{};
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!Number.isInteger(rows)||rows<0||rows>200||!Number.isInteger(columns)||columns<0||columns>100)throw ERR("VIEW_ARGUMENT","Exact sheetName and explicit rows 0–200, columns 0–100; both 0 clears.");
    return {sheetName,rows,columns};
  }
  function verifiedTabColorPlan(input){
    const {sheetName,color}=input||{};
    if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||color!==null&&(typeof color!=="string"||!/^#[0-9a-f]{6}$/i.test(color)))throw ERR("VIEW_ARGUMENT","Exact sheetName and #RRGGBB or null (clear) required.");
    return {sheetName,color:color===null?null:color.toUpperCase()};
  }
  const yieldUI=()=>new Promise(resolve=>setTimeout(resolve,0));
  // ET's hidden add-in runtime can throttle even zero-ms browser timers to
  // roughly one minute. Small native batches should not require a timer per
  // block; only yield a task after real elapsed work, using MessageChannel
  // where available. If unavailable, keep checkpoints on the microtask queue
  // rather than making an outstanding native edit depend on a hidden timer.
  function createNativeBatchYield({now=()=>Date.now(),channelFactory=typeof MessageChannel==="function"?()=>new MessageChannel():null,isHidden=()=>typeof document!=="undefined"&&document.visibilityState==="hidden",intervalMs=100}={}){
    let last=now();
    return () => {
      if(now()-last<intervalMs||!channelFactory||isHidden())return Promise.resolve();
      return new Promise((resolve,reject)=>{
        let channel;
        try{
          channel=channelFactory();
          channel.port1.onmessage=()=>{channel.port1.close();channel.port2.close();last=now();resolve();};
          channel.port2.postMessage(0);
        }catch(error){
          try{channel?.port1.close();channel?.port2.close();}catch{}
          last=now();reject(error);
        }
      });
    };
  }
  async function execute({input,host,preflight,apply,finalCheck,guard=()=>{},onProgress=report,yieldStep=yieldUI,budgetMs,preflightBudgetMs,preflightChunked=false}) {
    const started=Date.now();const deadline=Number.isFinite(budgetMs)&&budgetMs>0?started+budgetMs:Infinity;const preflightDeadline=Math.min(deadline,Number.isFinite(preflightBudgetMs)&&preflightBudgetMs>0?started+preflightBudgetMs:Infinity);let p;
    // Validate every independent block first so the model receives all deterministic errors in one zero-write reply.
    const errors=[];
    if(Array.isArray(input?.blocks)&&input.blocks.length<=100)for(let i=0;i<input.blocks.length;i++){
      try{plan({...input,blocks:[input.blocks[i]]},host);}catch(e){errors.push({blockIndex:i,address:input.blocks[i]?.address||null,code:e.code||"PLAN_INVALID",message:e.message});}
    }
    if(!errors.length)try{p=plan(input,host);}catch(e){errors.push({code:e.code||"PLAN_INVALID",message:e.message});}
    if(errors.length)return {host,executionMode:"incremental",status:"preflight_failed",blocksOk:false,verification:{ok:false,status:"incomplete",verifiedCells:0},verifiedChunks:0,preflightErrors:errors,failure:{code:"PLAN_PRECHECK_FAILED",message:"Nothing written; correct all listed plan errors once.",possiblyApplied:false},timings:{totalMs:Date.now()-started}};
    let verifiedCells=0, verifiedChunks=0, repairedChunks=0, failure=null;
    const results=[];let checkedChunks=0;
    const stageTimings={preflightMs:0,applyVerifyMs:0,finalCheckMs:0};
    const emit=(phase,extra={})=>{try{onProgress({phase,verified:verifiedCells,total:p.totalCells,unit:"cells",chunks:verifiedChunks,totalChunks:p.chunks.length,preflightChunks:checkedChunks,...extra});}catch{}};
    const paused=()=>{emit("stopped");return finish("paused",{safeToResume:true,calculationCheckPending:p.chunks.slice(0,verifiedChunks).some(c=>c.block.formulas?.some(r=>r.some(Boolean))),failure:{code:"PLAN_BUDGET_REACHED",message:"Stopped before the next native write. Reconcile verified chunks and submit only remaining independent chunks; never replay an unknown write.",possiblyApplied:false}});};
    const finish=(status,extra={})=>({host,executionMode:"incremental",status,blocksOk:status==="completed",verification:{ok:status==="completed",status:status==="completed"?"passed":"incomplete",verifiedCells,expectedCells:p.totalCells},blockCount:p.blockCount,totalChunks:p.chunks.length,verifiedChunks,repairedChunks,modeOverrides:p.modeOverrides,normalizations:p.normalizations,results,remaining:p.chunks.slice(verifiedChunks).map(c=>({index:c.index,blockIndex:c.blockIndex,sheetName:c.block.sheetName,address:c.block.address})),timings:{totalMs:Date.now()-started,...stageTimings},...extra});
    emit("preflight");
    let checked;
    try {
      await guard();
      const phaseStarted=Date.now();
      if(preflightChunked){
        const snapshots=[];
        for(const c of p.chunks){
          if(Date.now()>=preflightDeadline){stageTimings.preflightMs=Date.now()-phaseStarted;return paused();}
          emit("preflight",{stage:"yield",currentChunk:c.index});await yieldStep();
          if(Date.now()>=preflightDeadline){stageTimings.preflightMs=Date.now()-phaseStarted;return paused();}
          if(checkedChunks){emit("preflight",{stage:"target_guard",currentChunk:c.index});await guard();}
          if(Date.now()>=preflightDeadline){stageTimings.preflightMs=Date.now()-phaseStarted;return paused();}
          emit("preflight",{stage:"snapshot",currentChunk:c.index});
          const r=await preflight([c.block],stage=>emit("preflight",{stage,currentChunk:c.index}));
          if(!r?.ok||!Array.isArray(r.snapshots)||r.snapshots.length!==1){checked=r;break;}
          snapshots.push(r.snapshots[0]);checkedChunks++;
        }
        if(Date.now()>=preflightDeadline){stageTimings.preflightMs=Date.now()-phaseStarted;return paused();}
        if(snapshots.length===p.chunks.length)checked={ok:true,snapshots};
      }else{checked=await preflight(p.chunks.map(c=>c.block));checkedChunks=checked?.ok?p.chunks.length:0;}
      stageTimings.preflightMs=Date.now()-phaseStarted;
    }catch(e){emit("stopped");return finish("preflight_failed",{failure:{code:e.code||"PREFLIGHT_FAILED",message:e.message,possiblyApplied:false}});}
    if(!checked?.ok||!Array.isArray(checked.snapshots)||checked.snapshots.length!==p.chunks.length){emit("stopped");return finish("preflight_failed",{failure:{...(checked?.failure||{code:"PREFLIGHT_FAILED",message:"Preflight did not validate all targets."}),possiblyApplied:false}});}
    let lastChunkMs=0;
    for(const c of p.chunks){
      if(Date.now()>=deadline||(lastChunkMs>0&&Date.now()+lastChunkMs>=deadline))return paused();
      const chunkStarted=Date.now();
      let result;
      try{
        await yieldStep(); await guard();
        if(preflightChunked)emit("writing",{stage:"apply_verify",currentChunk:c.index});
        result=await apply(c.block,checked.snapshots[c.index],stage=>emit("writing",{stage,currentChunk:c.index}));
      }catch(e){stageTimings.applyVerifyMs+=Date.now()-chunkStarted;failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,code:e.code||"CHUNK_FAILED",message:e.message,details:e.details||null,possiblyApplied:e.code!=="PLAN_TARGET_CHANGED"};break;}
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
          result=await apply({...c.block,overwriteConfirmed:true},result.repairSnapshot,stage=>emit("writing",{stage,currentChunk:c.index}));
          repaired=result?.blocksOk===true&&result?.verification?.ok===true&&result?.verification?.status==="passed";
          if(repaired)repairedChunks++;
        }catch(e){stageTimings.applyVerifyMs+=Date.now()-chunkStarted;failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,code:e.code||"REPAIR_FAILED",message:e.message,details:e.details||null,possiblyApplied:true};break;}
      }
      if(result?.blocksOk!==true||result?.verification?.ok!==true||result?.verification?.status!=="passed"){
        stageTimings.applyVerifyMs+=Date.now()-chunkStarted;failure={index:c.index,sheetName:c.block.sheetName,address:c.block.address,timings:result?.timings||null,code:result?.results?.[0]?.error?.code||result?.status||"CHUNK_VERIFICATION_FAILED",possiblyApplied:result?.preflightFailed!==true&&result?.status!=="preflight_failed",details:result?.results?.[0]?.error||result?.verification||null};
        break;
      }
      lastChunkMs=Date.now()-chunkStarted;stageTimings.applyVerifyMs+=lastChunkMs;
      verifiedChunks++; verifiedCells+=c.cellCount;
      const fontVerification=result?.results?.[0]?.steps?.find(x=>x.step==="format")?.result?.fontVerification;
      results.push({...(fontVerification?{formatVerification:{fontName:fontVerification}}:{}),index:c.index,blockIndex:c.blockIndex,sheetName:c.block.sheetName,address:c.block.address,ok:true,repaired,cellCount:c.cellCount,...(result.axisOnly?{axisOnly:true,timings:result.timings}:{}),verification:{...(result.axisOnly?{verifiedAxisCount:result.verification.verifiedAxisCount,axisReadback:result.verification.axisReadback}:{}),status:result.verification.status,checkedCount:result.verification.checkedCount,...(result.verification.formatNormalizations?.length?{formatNormalizations:result.verification.formatNormalizations}: {})}});
      emit("writing");
    }
    if(failure){emit("stopped");return finish("stopped",{failure,failedChunk:p.chunks[verifiedChunks]?.index,repairPolicy:"Read back only failed chunk; never replay verified chunks or unknown writes."});}
    let calculationCheck;
    if (finalCheck) {
      const formulaChunks=p.chunks.filter(c=>c.block.formulas?.some(row=>row.some(x=>typeof x==="string"&&x.startsWith("="))));
      if(formulaChunks.length){
        try {const phaseStarted=Date.now();if(preflightChunked)emit("writing",{stage:"calculation_check"});await guard();calculationCheck=await finalCheck(formulaChunks.map(c=>c.block),guard);stageTimings.finalCheckMs=Date.now()-phaseStarted;}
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
  function verifiedParagraphFormatPlan(input,host){
    const targets=input?.targets,format=input?.format;
    const first=host==="wpp"?1:0;
    if(!Array.isArray(targets)||!targets.length||targets.length>50||targets.some(t=>!t||typeof t!=="object"||Object.keys(t).some(k=>!["index","expectedText"].includes(k))||!Number.isInteger(t.index)||t.index<first||typeof t.expectedText!=="string"||!t.expectedText.length||t.expectedText.length>4000||/[\r\n\x07]/.test(t.expectedText))||new Set(targets.map(t=>t.index)).size!==targets.length)throw ERR("PLAN_PARAGRAPH_TARGET_INVALID","Provide 1–50 distinct native paragraph indexes and complete exact expectedText (no selection or text replacement); nothing written.");
    if(!format||typeof format!=="object"||Array.isArray(format)||!Object.keys(format).length||Object.keys(format).some(k=>!["fontSize","bold","italic","alignment","spaceBefore","spaceAfter","firstLineIndent","firstLineIndentChars","leftIndent","rightIndent","keepWithNext",...(host==="wpp"?["pageBreakBefore"]:[])].includes(k)))throw ERR("PLAN_PARAGRAPH_FORMAT_INVALID","Allowed fields: fontSize, bold, italic, alignment, spaceBefore, spaceAfter, firstLineIndent (points) or firstLineIndentChars, leftIndent, rightIndent and keepWithNext; WPP additionally supports paragraph pageBreakBefore (visual layout, not a structural page-break character).");
    if(["bold","italic","keepWithNext","pageBreakBefore"].some(k=>format[k]!==undefined&&typeof format[k]!=="boolean")||format.fontSize!==undefined&&(!Number.isFinite(format.fontSize)||format.fontSize<6||format.fontSize>72)||format.alignment!==undefined&&!["left","center","right","justify"].includes(format.alignment)||["spaceBefore","spaceAfter","leftIndent","rightIndent"].some(k=>format[k]!==undefined&&(!Number.isFinite(format[k])||format[k]<0||format[k]>120))||format.firstLineIndent!==undefined&&(!Number.isFinite(format.firstLineIndent)||format.firstLineIndent<0||format.firstLineIndent>120)||format.firstLineIndentChars!==undefined&&(!Number.isFinite(format.firstLineIndentChars)||format.firstLineIndentChars<0||format.firstLineIndentChars>4)||format.firstLineIndent!==undefined&&format.firstLineIndentChars!==undefined)throw ERR("PLAN_PARAGRAPH_FORMAT_INVALID","Strict format: fontSize 6–72, bold boolean, alignment left/center/right/justify, spacing 0–120 points.");
    return {targets:targets.map(t=>({...t})),format:{...format}};
  }
  function verifiedParagraphFormatsMatch(expected,actual){
    return Object.entries(expected).every(([k,v])=>typeof v==="number"?typeof actual?.[k]==="number"&&Number.isFinite(actual[k])&&Math.abs(actual[k]-v)<0.01:actual?.[k]===v);
  }
  function verifiedTableMatrix(matrix,json){
    if(json!==undefined){if(matrix!==undefined||typeof json!=="string"||json.length>48000)throw ERR("PLAN_TABLE_MATRIX_INVALID","Use exactly one values matrix or JSON string.");try{matrix=JSON.parse(json);}catch{throw ERR("PLAN_TABLE_MATRIX_INVALID","Invalid JSON.");}}
    if(!Array.isArray(matrix)||!matrix.length||matrix.length>30||!Array.isArray(matrix[0])||!matrix[0].length||matrix[0].length>15||matrix.length*matrix[0].length>200||matrix.some(r=>!Array.isArray(r)||r.length!==matrix[0].length||r.some(v=>v!==null&&typeof v!=="string"&&typeof v!=="number"&&typeof v!=="boolean"||typeof v==="number"&&!Number.isFinite(v)||typeof v==="string"&&(/[\r\n\x07\x01]/.test(v)||v.length>1000))))throw ERR("PLAN_TABLE_MATRIX_INVALID","Exact rectangular table, 1–30 rows, 1–15 columns, at most 200 scalar cells, no embedded paragraph or control marks.");
    const values=matrix.map(row=>row.map(v=>String(v??"")));
    if(values.flat().join("").length>12000)throw ERR("PLAN_TABLE_MATRIX_INVALID","Table text exceeds 12,000 character limit.");
    return values;
  }
  function verifiedTableReplacePlan(input,host){
    const index=input.tableIndex;if(!Number.isInteger(index)||index<(host==="wpp"?1:0))throw ERR("PLAN_TABLE_TARGET_INVALID","Explicit native tableIndex required.");
    const before=verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),after=verifiedTableMatrix(input.values,input.valuesJson);
    if(before.length!==after.length||before[0].length!==after[0].length)throw ERR("PLAN_TABLE_MATRIX_INVALID","Exact same-size table expected and desired matrices required; no shape change.");
    const changes=[];before.forEach((row,r)=>row.forEach((value,c)=>{if(value!==after[r][c])changes.push({r,c,expected:value,value:after[r][c]});}));
    return {index,before,after,changes};
  }
  function verifiedApplyStylePlan(input,host){
    const {index,expectedText,styleName}=input||{};
    if(!Number.isInteger(index)||index<(host==="wpp"?1:0)||index>=(host==="wpp"?2001:2000)||typeof expectedText!=="string"||!expectedText.length||expectedText.length>8000||/[\x00-\x08\x0a-\x1f]/.test(expectedText)||typeof styleName!=="string"||!styleName.length||styleName.length>128||styleName.trim()!==styleName||/[\x00-\x1f]/.test(styleName)||input.operationScope?.mode==="selection")throw ERR("PLAN_STYLE_ARGUMENT","Exact native body paragraph index/text and existing localized paragraph style name required; no selection or style definition changes.");
    return {index,offset:host==="wpp"?index-1:index,expectedText,styleName};
  }
  function verifiedAnchorParagraphPlan(input,host){
    const {index,expectedText,position}=input||{};
    if(!Number.isInteger(index)||index<(host==="wpp"?1:0)||index>=(host==="wpp"?2001:2000)||typeof expectedText!=="string"||!expectedText.length||expectedText.length>8000||/[\x00-\x08\x0a-\x1f]/.test(expectedText)||!["before","after"].includes(position)||input.text!==undefined||input.operationScope?.mode==="selection")throw ERR("PLAN_ANCHOR_ARGUMENT","Exact native anchor index and nonempty full expectedText, before/after, document scope required.");
    let items=input.paragraphs;
    if(input.paragraphsJson!==undefined){if(items!==undefined||typeof input.paragraphsJson!=="string"||input.paragraphsJson.length>48000)throw ERR("PLAN_ANCHOR_ARGUMENT","Provide one paragraph array only.");try{items=JSON.parse(input.paragraphsJson)}catch{throw ERR("PLAN_ANCHOR_ARGUMENT","Invalid paragraphsJson.");}}
    if(!Array.isArray(items)||!items.length||items.length>50||items.some(v=>typeof v!=="string"||(!v.length&&items.length!==1)||/[\x00-\x08\x0a-\x1f]/.test(v))||items.join("\n").length>8000)throw ERR("PLAN_ANCHOR_ARGUMENT","1–50 independent nonempty paragraph strings, or exactly [''] for one explicit blank paragraph; at most 8000 characters, no embedded separators or structural control characters.");
    return {index,offset:host==="wpp"?index-1:index,expectedText,position,items};
  }
  function verifiedAnchorTablePlan(input,host){
    const base=host==="wpp"?1:0,index=input.paragraphIndex,expectedText=input.expectedText,position=input.position;
    if(input.operationScope?.mode==="selection"||!Number.isInteger(index)||index<base||index>=base+2000||typeof expectedText!=="string"||!expectedText.length||expectedText.length>4000||/[\x00-\x1f]/.test(expectedText)||!["before","after"].includes(position))throw ERR("PLAN_ANCHOR_INVALID","Explicit native paragraphIndex, exact complete plain paragraph text and before/after required; no selection.");
    return {index,offset:index-base,expectedText,position,values:verifiedTableMatrix(input.values,input.valuesJson)};
  }
  function verifiedTableInsertAxesPlan(input,host){
    const base=host==="wpp"?1:0,index=input.tableIndex,axis=input.axis,slot=input.insertIndex-base,count=input.count;
    if(!Number.isInteger(index)||index<base)throw ERR("PLAN_TABLE_TARGET_INVALID","Explicit native tableIndex required.");
    const before=verifiedTableMatrix(input.expectedValues,input.expectedValuesJson);
    if(!["row","column"].includes(axis)||!Number.isInteger(input.insertIndex)||!Number.isInteger(count)||count<1||count>3)throw ERR("PLAN_TABLE_AXIS_INVALID","Explicit row or column, native insertIndex, and count 1–3 required.");
    const length=axis==="row"?before.length:before[0].length;
    // WPS documents only a native BeforeRow/BeforeColumn argument. No guessed append method.
    if(slot<0||slot>length||host==="wpp"&&slot===length)throw ERR("PLAN_TABLE_AXIS_INVALID",host==="wpp"?"WPS insertion is before an existing 1-based row/column; append is not yet verified.":"Insert index must be between zero and the current axis length inclusive.");
    const withCount=n=>{const after=before.map(r=>r.slice());if(axis==="row")after.splice(slot,0,...Array.from({length:n},()=>Array(before[0].length).fill("")));else for(const row of after)row.splice(slot,0,...Array(n).fill(""));return verifiedTableMatrix(after);};
    return {index,axis,slot,count,before,after:withCount(count),withCount};
  }
  function verifiedTableAxisXml(xml,expectedValues){
    // Exclude editable structures that might be copied, recalculate, or relocate independently.
    if(typeof xml!=="string"||xml.length>2000000||/<w:(?:fldSimple|fldChar|instrText|drawing|pict|object|sdt|ins|del|moveFrom|moveTo|customXml|bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|hyperlink|footnoteReference|endnoteReference)\b/.test(xml))return false;
    // Zero/malformed spans can occur in damaged WPS layout XML; only a
    // proven ordinary unit-sized span is eligible for structural insertion.
    if((xml.match(/<w:gridSpan\b[^>]*>/g)||[]).some(tag=>!/(?:^|\s)(?:w:)?val\s*=\s*(["'])1\1/.test(tag)))return false;
    return verifiedTableLayoutXml(xml,{expectedValues},true).ok;
  }
  function verifiedTableHorizontalMergePlan(input,host){
    const base=host==="wpp"?1:0,index=input.tableIndex,expectedValues=verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),row=input.row-base,start=input.startColumn-base,end=input.endColumn-base;
    if(!Number.isInteger(index)||index<base||index>=base+50||![row,start,end].every(Number.isInteger)||row<0||row>=expectedValues.length||start<0||end<=start||end>=expectedValues[0].length||end-start>4||input.operationScope?.mode==="selection")throw ERR("PLAN_TABLE_MERGE_ARGUMENT","One explicit row of 2–5 adjacent columns, native table index, exact logical matrix required.");
    if(expectedValues[row].slice(start+1,end+1).some(v=>v!==""))throw ERR("PLAN_TABLE_MERGE_CONTENT","All logical non-anchor cells must be exactly empty.");
    return {base,index,expectedValues,row,start,end,span:end-start+1};
  }
  function verifiedTableHorizontalMergeXml(xml,plan){
    const fail=()=>{throw ERR("PLAN_TABLE_MERGE_UNVERIFIABLE","Simple single-table native OOXML with exact grid and plain cell text required.");};
    if(typeof xml!=="string"||xml.length>2000000||(xml.match(/<w:tbl\b/g)||[]).length!==1||/<w:(?:vMerge|hMerge|fldSimple|fldChar|instrText|drawing|pict|object|sdt|ins|del|moveFrom|moveTo|customXml|bookmarkStart|bookmarkEnd|tab|br|cr|gridBefore|gridAfter)\b/.test(xml))fail();
    const table=xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/)?.[0];if(!table)fail();
    const rows=table.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g)||[],cols=plan.expectedValues[0].length;
    const grid=table.match(/<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/)?.[1];
    if(rows.length!==plan.expectedValues.length||!grid||(grid.match(/<w:gridCol\b/g)||[]).length!==cols)fail();
    const decode=text=>text.replace(/&(#x[0-9a-f]+|#[0-9]+|amp|lt|gt|apos|quot);/gi,(_,e)=>e[0]==="#"?String.fromCodePoint(e[1].toLowerCase()==="x"?parseInt(e.slice(2),16):parseInt(e.slice(1),10)):({amp:"&",lt:"<",gt:">",apos:"'",quot:'"'})[e.toLowerCase()]);
    let merged=false;const untouched=[],values=[],layout=[];
    for(let r=0;r<rows.length;r++){
      const cells=rows[r].match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g)||[];let col=0;const row=[],envelope=[];let marked=false;
      for(const cell of cells){
        const spans=[...cell.matchAll(/<w:gridSpan\b[^>]*w:val=["'](\d+)["'][^>]*>/g)];
        if(spans.length>1||/<w:gridSpan\b/.test(cell)&&spans.length!==1)fail();
        const n=spans.length?Number(spans[0][1]):1;if(n<1||col+n>cols)fail();
        const hit=r===plan.row&&col<=plan.end&&col+n-1>=plan.start;
        if(n>1&&(!hit||col!==plan.start||n!==plan.span||merged))fail();
        if(hit&&col<plan.start||hit&&col+n-1>plan.end)fail();
        if(n>1)merged=true;
        const paragraphs=cell.match(/<w:p\b[^>]*(?:\/>|>[\s\S]*?<\/w:p>)/g)||[];
        if(!paragraphs.length)fail();
        const textParts=paragraphs.map(p=>[...p.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map(m=>decode(m[1])).join(""));
        if(textParts.slice(1).some(x=>x!=="")||!hit&&textParts.length!==1)fail();
        row.push(textParts[0],...Array(n-1).fill(""));
        if(hit){if(!marked){envelope.push("<TARGET/>");marked=true;}}else{untouched.push(cell);envelope.push("<CONTROL/>");}
        col+=n;
      }
      if(col!==cols||r===plan.row&&!marked)fail();
      values.push(row);layout.push({rowProperties:rows[r].replace(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g,"").replace(/>\s+</g,"><"),positions:envelope});
    }
    if(JSON.stringify(values)!==JSON.stringify(plan.expectedValues))throw ERR("PLAN_TABLE_TARGET_CHANGED","Native OOXML logical cell values disagree with full expected matrix.");
    return {merged,untouched,layout,tableEnvelope:table.replace(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g,"<ROW/>")};
  }
  function verifiedTableTargetStylePlan(input,host){
    const index=input.tableIndex,base=host==="wpp"?1:0,format=input.format;
    if(!Number.isInteger(index)||index<base||index>=base+50||input.operationScope?.mode==="selection")throw ERR("PLAN_TABLE_TARGET_INVALID","Explicit native table index and document scope required.");
    const expectedValues=verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),targets=input.targets,seen=new Set();
    if(!Array.isArray(targets)||!targets.length||targets.length>100)throw ERR("PLAN_TABLE_TARGET_INVALID","Explicit list of 1–100 native table cell coordinates required.");
    const positions=targets.map(t=>{
      if(!t||typeof t!=="object"||Array.isArray(t)||Object.keys(t).sort().join(",")!=="column,row"||!Number.isInteger(t.row)||!Number.isInteger(t.column)||t.row<base||t.row>=base+expectedValues.length||t.column<base||t.column>=base+expectedValues[0].length)throw ERR("PLAN_TABLE_TARGET_INVALID","Exact bounded native row and column indices required.");
      const key=(t.row-base)+":"+(t.column-base);if(seen.has(key))throw ERR("PLAN_TABLE_TARGET_INVALID","Duplicate cell target.");seen.add(key);return {r:t.row-base,c:t.column-base};
    });
    const fields=["fontSize","bold","italic","alignment"];
    if(!format||typeof format!=="object"||Array.isArray(format)||!Object.keys(format).length||Object.keys(format).some(k=>!fields.includes(k))||format.fontSize!==undefined&&(!Number.isFinite(format.fontSize)||format.fontSize<6||format.fontSize>72)||format.bold!==undefined&&typeof format.bold!=="boolean"||format.italic!==undefined&&typeof format.italic!=="boolean"||format.alignment!==undefined&&!["left","center","right","justify"].includes(format.alignment))throw ERR("PLAN_TABLE_FORMAT_INVALID","Only concrete fontSize, bold, italic and left/center/right/justify alignment allowed.");
    return {index,base,expectedValues,positions,format:{...format},keys:seen};
  }
  function verifiedTableTargetXml(xml,plan){
    if(!verifiedTableLayoutXml(xml,plan,true).ok)throw ERR("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native single rectangular unmerged table OOXML required.");
    const table=xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/)?.[0];
    const rows=table.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g);
    const cells=rows.map(row=>row.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g));
    const untouched=[];for(let r=0;r<cells.length;r++)for(let c=0;c<cells[r].length;c++){
      const cell=cells[r][c];
      if(!plan.keys.has(r+":"+c))untouched.push(cell);
      else if((cell.match(/<w:p\b/g)||[]).length!==1||/<w:(?:fldSimple|fldChar|instrText|drawing|pict|object|sdt|ins|del|moveFrom|moveTo)\b/.test(cell))throw ERR("PLAN_TABLE_FORMAT_UNVERIFIABLE","Target cell has mixed paragraph or complex contents.");
    }
    return {untouched,layout:table.replace(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g,"<CELL/>")};
  }
  function verifiedTableStylePlan(input,host){
    const index=input.tableIndex,format=input.format;
    if(!Number.isInteger(index)||index<(host==="wpp"?1:0))throw ERR("PLAN_TABLE_TARGET_INVALID","Explicit native tableIndex required.");
    const expectedValues=verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),cols=expectedValues[0].length;
    const alignment=v=>["left","center","right","justify"].includes(v);
    const color=v=>typeof v==="string"&&/^#[0-9a-f]{6}$/i.test(v);
    const keys=["headerBold","fontSize","cellAlignment","columnWidths","columnAlignments","headerAlignment","border","headerFillColor","cellPadding","rowHeights","headerRowCount"];
    if(!format||typeof format!=="object"||Array.isArray(format)||!Object.keys(format).length||Object.keys(format).some(k=>!keys.includes(k))||format.headerBold!==undefined&&typeof format.headerBold!=="boolean"||format.fontSize!==undefined&&(!Number.isFinite(format.fontSize)||format.fontSize<6||format.fontSize>72)||format.cellAlignment!==undefined&&!alignment(format.cellAlignment)||format.headerAlignment!==undefined&&!alignment(format.headerAlignment)||format.columnAlignments!==undefined&&(!Array.isArray(format.columnAlignments)||format.columnAlignments.length!==cols||!format.columnAlignments.every(alignment))||format.cellAlignment!==undefined&&format.columnAlignments!==undefined)throw ERR("PLAN_TABLE_FORMAT_INVALID","Explicit widths and column/header alignments must match the exact rectangular table.");
    const w=format.columnWidths;
    if(w!==undefined&&(!Array.isArray(w)||w.length!==cols||w.some(v=>!Number.isFinite(v)||v<24||v>500)||w.reduce((a,b)=>a+b,0)>720))throw ERR("PLAN_TABLE_FORMAT_INVALID","One 24–500pt width for every column; total at most 720 points.");
    const border=format.border;
    if(border!==undefined&&(!border||typeof border!=="object"||Array.isArray(border)||Object.keys(border).sort().join(",")!=="color,width"||!color(border.color)||![0.25,0.5,0.75,1,1.5].includes(border.width)))throw ERR("PLAN_TABLE_FORMAT_INVALID","Explicit single border color #RRGGBB and supported point width.");
    if(format.headerFillColor!==undefined&&!color(format.headerFillColor))throw ERR("PLAN_TABLE_FORMAT_INVALID","Header fill must be #RRGGBB.");
    const pad=format.cellPadding;
    if(pad!==undefined&&(!pad||typeof pad!=="object"||Array.isArray(pad)||Object.keys(pad).sort().join(",")!=="bottom,left,right,top"||Object.values(pad).some(v=>!Number.isFinite(v)||v<0||v>18)))throw ERR("PLAN_TABLE_FORMAT_INVALID","Exact top/bottom/left/right padding 0–18pt.");
    const heights=format.rowHeights;
    if(heights!==undefined&&(!Array.isArray(heights)||heights.length!==expectedValues.length||heights.some(v=>!v||typeof v!=="object"||Array.isArray(v)||Object.keys(v).sort().join(",")!=="height,rule"||!Number.isFinite(v.height)||v.height<12||v.height>180||!["atLeast","exactly"].includes(v.rule))))throw ERR("PLAN_TABLE_FORMAT_INVALID","One explicit {height:12–180pt,rule:atLeast|exactly} per row; use atLeast to permit content growth.");
    if(format.headerRowCount!==undefined&&(!Number.isInteger(format.headerRowCount)||format.headerRowCount<0||format.headerRowCount>=expectedValues.length))throw ERR("PLAN_TABLE_FORMAT_INVALID","Header repeat count must leave at least one data row.");
    const advanced=["columnWidths","border","headerFillColor","cellPadding","rowHeights","headerRowCount"].some(k=>format[k]!==undefined);
    return {index,expectedValues,format:{...format},advanced};
  }
  function verifiedTableCellStyle(format,row,column){
    const out={};if(format.fontSize!==undefined)out.fontSize=format.fontSize;if(row===0&&format.headerBold!==undefined)out.headerBold=format.headerBold;
    const align=row===0&&format.headerAlignment!==undefined?format.headerAlignment:format.columnAlignments?.[column]??format.cellAlignment;
    if(align!==undefined)out.cellAlignment=align;return out;
  }
  // Read native range OOXML as an independent serialization proof. This
  // intentionally supports only one rectangular non-merged table.
  // WPS may serialize a physically rectangular table as an irregular union
  // grid (or gridSpan=0). It is not enough to infer a merged or uniform table
  // from gridSpan alone. Host must separately prove each native physical cell.
  function verifiedWppWidthXml(xml,expectedValues,requested){
    if(typeof xml!=="string"||xml.length>2000000||(xml.match(/<w:tbl\b/g)||[]).length!==1)return {available:false,ok:false,reason:"single_table_xml_unavailable"};
    const table=xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/)?.[0];if(!table)return {available:false,ok:false,reason:"table_xml_unavailable"};
    const attr=(tag,k)=>{const m=new RegExp("(?:"+"^|\\s"+")(?:w:)?"+k+"\\s*=\\s*([\"'])((?:(?!\\1).)*)\\1").exec(tag||"");return m?.[2]??null;};
    const open=(b,n)=>b?.match(new RegExp("<w:"+n+"\\b[^>]*>"))?.[0]||"";
    const inner=(b,n)=>b?.match(new RegExp("<w:"+n+"\\b[^>]*>([\\s\\S]*?)<\\/w:"+n+">"))?.[1]||"";
    const width=tag=>{const w=Number(attr(tag,"w"));return attr(tag,"type")==="dxa"&&attr(tag,"w")!==null&&Number.isFinite(w)&&w>=0?w/20:null;};
    const close=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=1;
    const rows=table.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g)||[],cells=rows.map(r=>r.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g)||[]),cols=expectedValues[0].length;
    const spans=cells.map(row=>row.map(c=>{const tag=open(inner(c,"tcPr"),"gridSpan"),v=attr(tag,"val");return !tag?1:v!==null&&/^\d+$/.test(v)&&Number(v)<=256?Number(v):null;}));
    const widths=cells.map(row=>row.map(c=>width(open(inner(c,"tcPr"),"tcW"))));
    const grid=(inner(table,"tblGrid").match(/<w:gridCol\b[^>]*>/g)||[]).map(t=>{const w=attr(t,"w");return w!==null&&/^\d+$/.test(w)?Number(w)/20:null;});
    const tblPr=inner(table,"tblPr"),tableWidth=width(open(tblPr,"tblW")),layout=attr(open(tblPr,"tblLayout"),"type"),zeroSpanCount=spans.flat().filter(x=>x===0).length;
    const physical=rows.length===expectedValues.length&&cells.every(r=>r.length===cols)&&spans.flat().every(x=>x!==null)&&!/<w:(?:vMerge|hMerge)\b/.test(table);
    // Only authorized width-related serialization nodes are removed. All
    // other target XML must remain identical in width-only repair.
    const widthIndependent=table.replace(/<w:tblGrid\b[^>]*\/>|<w:tblGrid\b[^>]*>[\s\S]*?<\/w:tblGrid>/g,"").replace(/<w:(?:tblW|tcW|gridSpan|tblLayout)\b[^>]*\/>|<w:(tblW|tcW|gridSpan|tblLayout)\b[^>]*>[\s\S]*?<\/w:\1>/g,"").replace(/>\s+</g,"><");
    // A malformed union grid may include an implicit trailing row gap.
    // Preserve its exact XML unless a separate before/after proof establishes
    // that the gap is exclusively geometric and was eliminated by canonicalization.
    const tailGeometry=rows.map(row=>{
      const props=[...row.matchAll(/<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/g)];
      if(props.length>1)return {valid:false};
      const pr=props[0]?.[0]??"",tags=[...pr.matchAll(/<w:(gridAfter|wAfter)\b[^>]*\/>/g)],all=[...row.matchAll(/<w:(?:gridAfter|wAfter)\b/g)];
      const g=tags.filter(x=>x[1]==="gridAfter"),w=tags.filter(x=>x[1]==="wAfter");
      if(all.length!==tags.length||g.length>1||w.length>1)return {valid:false};
      const count=g.length?attr(g[0][0],"val"):"0",tail=w.length?attr(w[0][0],"w"):"0",type=w.length?attr(w[0][0],"type"):"auto";
      // Do not strip any other attribute or content, including extension metadata.
      const standard=tags.every(t=>t[0].replace(/^<w:(?:gridAfter|wAfter)\b/,"").replace(/\s+w:(?:val|w|type)\s*=\s*(?:"[^"]*"|'[^']*')/g,"").replace(/\s*\/>$/,"")==="");
      const valid=standard&&count!==null&&/^\d+$/.test(count)&&tail!==null&&/^\d+$/.test(tail)&&Number(count)<=grid.length&&Number.isSafeInteger(Number(tail))&&(Number(count)===0?Number(tail)===0&&["auto","dxa"].includes(type):w.length===1&&type==="dxa"&&grid.slice(-Number(count)).every(v=>typeof v==="number")&&Math.abs(grid.slice(-Number(count)).reduce((a,b)=>a+b,0)*20-Number(tail))<=1);
      return {valid,count:Number(count),widthTwips:Number(tail),type};
    });
    const tailIndependent=widthIndependent.replace(/<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/g,pr=>pr.replace(/<w:(?:gridAfter|wAfter)\b[^>]*\/>/g,"")).replace(/<w:trPr\s*>\s*<\/w:trPr>/g,"").replace(/<w:trPr\s*\/>/g,"");
    const result={available:true,physical,physicalRows:rows.length,physicalColumns:cells.map(r=>r.length),grid,widths,spans,zeroSpanCount,tableWidth,layout,widthIndependent,tailGeometry,tailIndependent,ok:physical};
    if(requested){const total=requested.reduce((a,b)=>a+b,0),checks={physical,tableWidth:close(tableWidth,total)&&layout==="fixed",columnGrid:grid.length===cols&&grid.every((v,c)=>close(v,requested[c])),cellWidths:widths.every(r=>r.every((v,c)=>close(v,requested[c]))),singlePhysicalSpans:spans.flat().every(v=>v===0||v===1),noTrailingRowGap:tailGeometry.every(v=>v.valid&&v.count===0&&v.widthTwips===0)};result.checks=checks;result.ok=Object.values(checks).every(Boolean);}
    return result;
  }
  function verifiedWppWidthPreservation(before,after){
    if(before.widthIndependent===after.widthIndependent)return true;
    return before.physical===true&&after.ok===true&&after.checks?.columnGrid===true&&after.checks?.cellWidths===true&&after.checks?.tableWidth===true&&after.spans.every(row=>row.every(v=>v===1))&&
      before.tailGeometry.length===after.tailGeometry.length&&before.tailGeometry.some(v=>v.valid&&v.count>0)&&before.tailGeometry.every(v=>v.valid)&&after.tailGeometry.every(v=>v.valid&&v.count===0&&v.widthTwips===0)&&before.tailIndependent===after.tailIndependent;
  }
  // Only table-/row-level justification may change; never remove cell
  // paragraph justification or other layout/width data from the proof.
  function verifiedWppAlignmentXml(xml){
    if(typeof xml!=="string"||xml.length>2000000||(xml.match(/<w:tbl\b/g)||[]).length!==1)return {available:false};
    const table=xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/)?.[0];if(!table)return {available:false};
    const alignment=[],jc=(scope)=>[...(scope||"").matchAll(/<w:jc\b[^>]*\/>|<w:jc\b[^>]*>[\s\S]*?<\/w:jc>/g)].map(m=>/(?:^|\s)(?:w:)?val\s*=\s*["']([^"']+)["']/.exec(m[0])?.[1]??null);
    const tablePr=table.match(/<w:tblPr\b[^>]*>[\s\S]*?<\/w:tblPr>/)?.[0],tableAlign=jc(tablePr),rows=table.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g)||[];
    const rowExplicit=rows.map(row=>[...row.matchAll(/<w:(tblPrEx|trPr)\b[^>]*>[\s\S]*?<\/w:\1>/g)].flatMap(m=>jc(m[0])));
    const ambiguous=tableAlign.length>1||rowExplicit.some(v=>v.length>1)||[...tableAlign,...rowExplicit.flat()].some(v=>v===null);
    const effectiveRowAlignments=rowExplicit.map(v=>v[0]??tableAlign[0]??null);
    const independent=table.replace(/<w:(tblPr|tblPrEx|trPr)\b[^>]*>[\s\S]*?<\/w:\1>/g,scope=>scope.replace(/<w:jc\b[^>]*\/>|<w:jc\b[^>]*>[\s\S]*?<\/w:jc>/g,tag=>{
      const m=/(?:^|\s)(?:w:)?val\s*=\s*["']([^"']+)["']/.exec(tag);alignment.push(m?.[1]??null);return "";
    })).replace(/<w:(trPr|tblPrEx)\s*\/>|<w:(trPr|tblPrEx)\s*>\s*<\/w:\2>/g,"").replace(/>\s+</g,"><");
    return {available:true,alignment,independent,effectiveRowAlignments,ambiguous};
  }
  function verifiedWppMainDocumentAlignmentXml(xml,targetIndex,tableCount){
    if(typeof xml!=="string"||!xml.length||xml.length>8000000)return {available:false};
    const main=xml.match(/<w:document\b[^>]*>[\s\S]*?<\/w:document>/)?.[0]??xml.match(/<w:body\b[^>]*>[\s\S]*?<\/w:body>/)?.[0];
    if(!main||(main.match(/<w:tbl\b/g)||[]).length!==tableCount)return {available:false};
    const tables=[...main.matchAll(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g)];if(tables.length!==tableCount||targetIndex<1||targetIndex>tableCount)return {available:false};
    const target=tables[targetIndex-1],proof=verifiedWppAlignmentXml(target[0]);if(!proof.available)return {available:false};
    return {available:true,independent:(main.slice(0,target.index)+proof.independent+main.slice(target.index+target[0].length)).replace(/>\s+</g,"><")};
  }
  function verifiedTableLayoutXml(xml,plan,preflight=false,allowWpsZeroSpan=false){
    if(typeof xml!=="string"||xml.length>2000000||(xml.match(/<w:tbl\b/g)||[]).length!==1)return {available:false,ok:false,reason:"single_table_xml_unavailable"};
    const table=xml.match(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/)?.[0];if(!table)return {available:false,ok:false,reason:"table_xml_unavailable"};
    const attr=(tag,k)=>{const m=new RegExp("(?:^|\\s)(?:w:)?"+k+"\\s*=\\s*([\"'])((?:(?!\\1).)*)\\1").exec(tag||"");return m?.[2]??null;};
    const open=(body,name)=>body?.match(new RegExp("<w:"+name+"\\b[^>]*>"))?.[0]||"";
    const inner=(body,name)=>body?.match(new RegExp("<w:"+name+"\\b[^>]*>([\\s\\S]*?)<\\/w:"+name+">"))?.[1]||"";
    const rows=table.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g)||[],cells=rows.map(row=>row.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g)||[]);
    const cols=plan.expectedValues[0].length;
    const rectangular=rows.length===plan.expectedValues.length&&cells.every(row=>row.length===cols)&&!/<w:(?:vMerge|hMerge)\b/.test(table)&&cells.flat().every(c=>{const span=open(inner(c,"tcPr"),"gridSpan");return !span||["1","0"].includes(attr(span,"val"));});
    if(!rectangular)return {available:true,ok:false,reason:"nonrectangular_or_merged_xml"};
    if(preflight)return {available:true,ok:true,rectangular:true};
    const f=plan.format,tablePr=inner(table,"tblPr"),checks={rectangular:true};
    const close=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=1;
    const dxa=(tag)=>attr(tag,"type")==="dxa"&&attr(tag,"w")!==null?Number(attr(tag,"w"))/20:NaN;
    if(f.columnWidths){
      const grid=inner(table,"tblGrid"),gridWidths=(grid.match(/<w:gridCol\b[^>]*>/g)||[]).map(x=>attr(x,"w")===null?NaN:Number(attr(x,"w"))/20);
      const total=f.columnWidths.reduce((a,b)=>a+b,0),width=dxa(open(tablePr,"tblW"));
      checks.fixedTableWidth=attr(open(tablePr,"tblLayout"),"type")==="fixed"&&close(width,total);
      checks.columnGrid=gridWidths.length===cols&&gridWidths.every((w,c)=>close(w,f.columnWidths[c]));
      checks.cellWidths=cells.every(row=>row.every((cell,c)=>{const pr=inner(cell,"tcPr"),span=open(pr,"gridSpan");return (!span||attr(span,"val")==="1"||allowWpsZeroSpan&&attr(span,"val")==="0")&&close(dxa(open(pr,"tcW")),f.columnWidths[c]);}));
    }
    if(f.border){const borders=inner(tablePr,"tblBorders");checks.borders=["top","left","bottom","right","insideH","insideV"].filter(edge=>edge!=="insideH"||rows.length>1).filter(edge=>edge!=="insideV"||cols>1).every(edge=>{const b=open(borders,edge);return attr(b,"val")==="single"&&String(attr(b,"color")).toUpperCase()===f.border.color.slice(1).toUpperCase()&&Number(attr(b,"sz"))===f.border.width*8;});}
    if(f.headerFillColor)checks.headerFill=cells[0].every(cell=>String(attr(open(inner(cell,"tcPr"),"shd"),"fill")).toUpperCase()===f.headerFillColor.slice(1).toUpperCase());
    if(f.cellPadding){const defaults=inner(tablePr,"tblCellMar");checks.cellPadding=cells.every(row=>row.every(cell=>Object.entries(f.cellPadding).every(([edge,value])=>{const own=inner(inner(cell,"tcPr"),"tcMar"),tag=open(own,edge)||open(defaults,edge);return close(dxa(tag),value)})));}
    if(f.rowHeights)checks.rowHeights=rows.every((row,i)=>{const tag=open(inner(row,"trPr"),"trHeight"),rule=attr(tag,"hRule");return !!tag&&attr(tag,"val")!==null&&Math.abs(Number(attr(tag,"val"))/20-f.rowHeights[i].height)<=0.05&&(f.rowHeights[i].rule==="exactly"?rule==="exact":rule==="atLeast"||rule===null);});
    if(f.headerRowCount!==undefined)checks.headerRows=rows.every((row,i)=>{const tag=open(inner(row,"trPr"),"tblHeader"),value=attr(tag,"val");const actual=!!tag&&(value===null||["1","true","on"].includes(value));const valid=!tag||value===null||["1","true","on","0","false","off"].includes(value);return valid&&actual===(i<f.headerRowCount);});
    return {available:true,ok:Object.values(checks).every(Boolean),checks};
  }
  function verifiedImageDimensions(input){
    if(["width","height"].some(k=>input[k]!==undefined&&(!Number.isFinite(input[k])||input[k]<8||input[k]>720))||input.lockAspectRatio!==undefined&&typeof input.lockAspectRatio!=="boolean"||input.width!==undefined&&input.height!==undefined&&input.lockAspectRatio!==false)throw ERR("PLAN_IMAGE_FORMAT_INVALID","Dimensions 8–720pt; both dimensions require explicit lockAspectRatio:false.");
    return Object.fromEntries(["width","height","lockAspectRatio"].filter(k=>input[k]!==undefined).map(k=>[k,input[k]]));
  }
  function verifiedImageDimensionsMatch(expected,actual){
    return Object.entries(expected).every(([k,v])=>typeof v==="number"?typeof actual[k]==="number"&&Math.abs(actual[k]-v)<=0.5:actual[k]===v);
  }
  function redactImageDiagnostic(value,source){
    const key=k=>/^(?:imagebase64|base64|dataurl|materialpath|binarystring|imagebytes|materialbytes|imagedata)$/i.test(String(k).replace(/[_-]/g,"")),secrets=new Set(),seen=new WeakSet();
    const collect=(v,d=0)=>{if(!v||typeof v!=="object"||d>32||seen.has(v))return;seen.add(v);for(const [k,x] of Object.entries(v)){if(key(k)&&typeof x==="string"&&x.length>=8)secrets.add(x);else collect(x,d+1);}};collect(source);collect(value);
    const text=s=>{for(const secret of secrets)if(s.includes(secret))s=s.split(secret).join("[image material redacted]");return s.replace(/data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=]+/gi,"[image material redacted]").replace(/[A-Za-z0-9+/]{128,}={0,2}/g,"[opaque material redacted]");};
    const active=new WeakSet(),copy=(v,d=0)=>{if(typeof v==="string")return text(v);if(!v||typeof v!=="object")return v;if(d>32||active.has(v))return "[diagnostic nesting omitted]";active.add(v);const out=Array.isArray(v)?v.map(x=>copy(x,d+1)):Object.fromEntries(Object.entries(v).map(([k,x])=>[k,key(k)?{redacted:true,...(typeof x==="string"?{encodedLength:x.length}:{}),...(String(k).replace(/[_-]/g,"").toLowerCase()!=="materialpath"&&/^[a-f0-9]{64}$/i.test(v.materialMeta?.sha256||"")?{sha256:v.materialMeta.sha256,byteLength:v.materialMeta.byteLength}:{})}:copy(x,d+1)]));active.delete(v);return out;};return copy(value);
  }
  root.ConnectorIncremental=Object.freeze({redactImageDiagnostic,verifiedApplyStylePlan,verifiedAnchorParagraphPlan,plan,signature,execute,executeText,verifiedParagraphFormatPlan,verifiedParagraphFormatsMatch,verifiedTableMatrix,verifiedTableReplacePlan,verifiedAnchorTablePlan,verifiedTableInsertAxesPlan,verifiedTableAxisXml,verifiedTableHorizontalMergePlan,verifiedTableHorizontalMergeXml,verifiedTableTargetStylePlan,verifiedTableTargetXml,verifiedTableStylePlan,verifiedTableCellStyle,verifiedWppWidthXml,verifiedWppWidthPreservation,verifiedWppAlignmentXml,verifiedWppMainDocumentAlignmentXml,verifiedTableLayoutXml,verifiedImageDimensions,verifiedImageDimensionsMatch,report,yieldUI,verifiedMergePlan,verifiedMergeGeometry,verifiedMergeContents,verifiedSheetImagePlan,sheetImageClose,verifiedExcelStructuredTablePlan,verifiedFreezePlan,verifiedTabColorPlan,verifiedInsertColumnPlan,verifiedRenameWorksheetPlan,structuralFormula,verifiedStructuralContent,verifiedStructuralCompare,createNativeBatchYield,verifiedChartPlan,chartRefMatches,chartSeriesFormulaMatches,isoDate,dateIntent,calendarFormat,calendarDisplay,numberFormatMatches,formatRectangles});
})(globalThis);

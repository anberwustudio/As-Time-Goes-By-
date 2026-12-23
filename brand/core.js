'use strict';
const ConsignCore = (() => {
  const clean = value => String(value ?? '').normalize('NFKC').trim();
  const key = value => clean(value).replace(/\s+/g, '').toUpperCase();
  const safe = value => {
    const text = clean(value);
    if (!text || /[<>"\x00-\x1f]/.test(text)) throw Error('請填寫名稱並移除尖括號、雙引號或控制字元。');
    return text;
  };
  function nextCode(groups, group) {
    const prefix = group.consign.prefix;
    let last = group.consign.last || 0;
    for (const category of groups) for (const item of category.items || []) {
      const code = key(item.id);
      if (code.startsWith(prefix) && /^\d+$/.test(code.slice(prefix.length)))
        last = Math.max(last, Number(code.slice(prefix.length)));
    }
    group.consign.last = last + 1;
    return prefix + String(last + 1).padStart(3, '0');
  }
  const signature = row => JSON.stringify([key(row.ref),key(row.name),clean(row.price),clean(row.qty),key(row.note)]);
  function sourceRows(rows) {
    const counts = new Map();
    return rows.filter(row=>clean(row.name)||clean(row.price)||clean(row.qty)).map(row=>{
      const sig=signature(row), count=(counts.get(sig)||0)+1;counts.set(sig,count);
      return {...row,source:sig+'#'+count};
    });
  }
  function candidates(group,row) {
    return (group.items||[]).filter(item=>key(item.n)===key(row.name) ||
      (row.ref && (key(item.brandRef)===key(row.ref)||key(item.id)===key(row.ref))));
  }
  const processed = group => new Set((group.consign.batches||[]).flatMap(b=>(b.rows||[]).map(r=>r.source)));
  function validNumbers(price,qty) {
    if(clean(price)==='' || !Number.isSafeInteger(Number(price)) || Number(price)<0 ||
       !Number.isSafeInteger(Number(qty)) || Number(qty)<=0) throw Error('售價須為非負整數，進貨量須為正整數。');
  }
  function commit(groups,group,plan,batch) {
    if(group.consign.retired) throw Error('品牌已退櫃。');
    const done=processed(group), recorded=[], targets=new Set();
    group.items ||= [];
    for(const row of plan) {
      if(done.has(row.source)) throw Error('這一列已處理，請重新預覽。');
      done.add(row.source);validNumbers(row.price,row.qty);
      const name=safe(row.name), price=Number(row.price), qty=Number(row.qty);
      let item;
      if(row.action==='new') {
        item={id:nextCode(groups,group),n:name,p:price,c:0,s:qty,color:'#FFFFFF',brandRef:clean(row.ref)};
        group.items.push(item);
      } else {
        item=group.items.find(i=>i.id===row.id);
        if(!item || price!==Number(item.p) && row.action==='baseline') throw Error('舊清冊價格與現有商品不符，請核對。');
        if(row.action==='restock') {
          if(row.expectedPrice!==Number(item.p)) throw Error('商品售價已變動，請重新預覽。');
          if(targets.has(item.id) && item.p!==price) throw Error('同批商品有不同售價，請分批核對。');
          item.s=Number(item.s||0)+qty;item.p=price;
        } else if(row.action!=='baseline') throw Error('請指定每列的處理方式。');
        if(!item.brandRef) item.brandRef=clean(row.ref);
      }
      targets.add(item.id);
      recorded.push({id:item.id,name:item.n,price,qty,action:row.action,source:row.source});
    }
    if(!recorded.length) throw Error('請選擇至少一列。');
    group.consign.batches ||= [];
    group.consign.batches.push({...batch,rows:recorded,printed:false});
  }
  async function word(file) {
    const buffer=await file.arrayBuffer(), bytes=new Uint8Array(buffer), view=new DataView(buffer);
    let end=bytes.length-22;
    while(end>=0 && view.getUint32(end,true)!==0x06054b50) end--;
    if(end<0) throw Error('無法讀取 Word 壓縮檔。');
    let pos=view.getUint32(end+16,true);
    for(let i=0;i<view.getUint16(end+10,true);i++) {
      if(view.getUint32(pos,true)!==0x02014b50)break;
      const len=view.getUint16(pos+28,true), name=new TextDecoder().decode(bytes.subarray(pos+46,pos+46+len));
      if(name==='word/document.xml'){
        const start=view.getUint32(pos+42,true);
        const off=start+30+view.getUint16(start+26,true)+view.getUint16(start+28,true);
        const blob=new Blob([bytes.subarray(off,off+view.getUint32(pos+20,true))]);
        const xml=view.getUint16(pos+10,true)===0?await blob.text():await new Response(blob.stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
        const doc=new DOMParser().parseFromString(xml,'application/xml'), all=(e,n)=>[...e.getElementsByTagNameNS('*',n)];
        const out=[];
        for(const table of all(doc,'tbl')) {
          const rows=all(table,'tr').map(tr=>all(tr,'tc').map(td=>all(td,'p').map(p=>all(p,'t').map(t=>t.textContent).join('')).join(' ').trim()));
          const headers=rows.shift()||[];
          const idx=term=>headers.findIndex(h=>key(h).includes(term));
          if(idx('商品名稱')<0||idx('數量')<0||idx('售價')<0)continue;
          if(rows.some(r=>/^商品\s*A$/i.test(r[idx('商品名稱')])))continue;
          for(const r of rows)out.push({ref:r[idx('編號')],name:r[idx('商品名稱')],price:r[idx('售價')],qty:r[idx('數量')],note:r[idx('備註')]});
        }
        return sourceRows(out);
      }
      pos+=46+len+view.getUint16(pos+30,true)+view.getUint16(pos+32,true);
    }
    throw Error('找不到 Word 文件內容。');
  }
  // Columns come from the headings on the shop's own consignment form.
  function pdfRows(pages) {
    let columns=null, row=null, table=[], example=false;
    const result=[];
    const flush=()=>{if(row)table.push(row);row=null;};
    function finish(){flush();if(!example&&!table.some(r=>/^商品A$/i.test(key(r.name))))result.push(...table);table=[];example=false;}
    for(const tokens of pages) {
      const lines=[];
      for(const t of [...tokens].sort((a,b)=>a.y-b.y||a.x-b.x)){
        let line=lines.at(-1);
        if(!line||Math.abs(line.y-t.y)>5){line={y:t.y,parts:[]};lines.push(line);}
        line.parts.push(t);
      }
      for(const line of lines){
        const parts=line.parts.sort((a,b)=>a.x-b.x), joined=parts.map(t=>key(t.text)).join('');
        if(joined.includes('範例')&&!columns){example=true;continue;}
        if(joined.includes('商品名稱')&&joined.includes('售價')&&joined.includes('數量')){
          const isExample=example&&!columns;
          finish();example=isExample;
          const start=term=>parts.find(t=>key(t.text).includes(term))?.x;
          const xs=['編號','商品名稱','照片','售價','數量','備註'].map(start);
          if(xs.some(x=>!Number.isFinite(x)))throw Error('欄位無法辨識，請使用店內清冊格式。');
          columns=xs.slice(1).map((v,i)=>(xs[i]+v)/2);
          columns[1]=xs[2]-6;continue;
        }
        if(!columns)continue;
        const cells=['','','','','',''];
        for(const t of parts){let c=columns.findIndex(limit=>t.x<limit);if(c<0)c=5;cells[c]+=t.text.trim();}
        if(/^\d+$/.test(cells[0].trim())){flush();row={ref:cells[0],name:'',price:'',qty:'',note:''};}
        if(!row)continue;
        row.name+=cells[1];row.price+=cells[3];row.qty+=cells[4];row.note+=cells[5];
      }
      flush();
    }
    finish();return sourceRows(result);
  }
  let resourceCache;
  class FormPdfResources {
    async fetch({filename}) {
      resourceCache ||= fetch(new URL('./brand/vendor/pdf-resources.json',document.baseURI))
        .then(response=>{if(!response.ok)throw Error('讀取 PDF 字型失敗');return response.json()})
        .catch(error=>{resourceCache=null;throw error});
      const data=(await resourceCache)[filename];
      if(!data)throw Error('缺少 PDF 資源 '+filename);
      return Uint8Array.from(atob(data),char=>char.charCodeAt(0));
    }
  }
  async function pdf(file){
    const lib=await import('./vendor/pdf.min.mjs');
    lib.GlobalWorkerOptions.workerSrc=new URL('./brand/vendor/pdf.worker.min.mjs',document.baseURI).href;
    const doc=await lib.getDocument({data:new Uint8Array(await file.arrayBuffer()),BinaryDataFactory:FormPdfResources,useWorkerFetch:false,cMapPacked:true,isEvalSupported:false}).promise;
    try{
      const pages=[];
      for(let n=1;n<=doc.numPages;n++){
        const page=await doc.getPage(n), box=page.view, content=await page.getTextContent();
        pages.push(content.items.filter(t=>t.str?.trim()&&t.transform[5]>box[1]+50).map(t=>({x:t.transform[4],y:box[3]-t.transform[5],text:t.str})));
      }
      return pdfRows(pages);
    }finally{await doc.destroy();}
  }
  return {safe,key,validNumbers,nextCode,candidates,processed,commit,pdfRows,word,pdf,sourceRows};
})();

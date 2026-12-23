'use strict';
const BrandOutput=(()=>{
  const stamp=()=>new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Taipei'});
  const money=n=>'$'+Number(n).toLocaleString('en-US');
  function download(blob,name){
    const url=URL.createObjectURL(blob),link=document.createElement('a');
    link.href=url;link.download=name;document.body.append(link);link.click();link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  }
  function labels(brand,rows){
    if(!window.XLSX)throw Error('Excel 元件尚未載入，請重新連線。');
    const values=[['品牌','商品編號','商品名稱','單價','數量']];
    for(const r of rows)if(r.copies>0)values.push(['時光造所 | '+brand,r.id,r.name,'$'+Number(r.price),r.copies]);
    if(values.length===1)throw Error('請輸入至少一張標籤。');
    const sheet=XLSX.utils.aoa_to_sheet(values),book=XLSX.utils.book_new();
    sheet['!cols']=[{wch:27},{wch:18},{wch:45},{wch:12},{wch:10}];
    XLSX.utils.book_append_sheet(book,sheet,'本批條碼');XLSX.writeFile(book,brand+'-本批條碼-'+stamp()+'.xlsx');
  }
  const width=1240,height=1754,margin=70,columns=[205,405,235,145,110];
  function wrap(ctx,value,max){
    const lines=[''];for(const ch of String(value??'—')){
      if(ch==='\n'||(lines.at(-1)&&ctx.measureText(lines.at(-1)+ch).width>max)){
        lines.push(ch==='\n'?'':ch);
      }else lines[lines.length-1]+=ch;
    }
    return lines;
  }
  function inventoryPages(group){
    const items=group.items||[],pages=[];
    let ctx,y,pageNo=0;
    const font='Arial,"PingFang TC","Microsoft JhengHei",sans-serif';
    function cellRow(cells,rowHeight,header=false){
      let x=margin;
      cells.forEach((lines,i)=>{
        if(header){ctx.fillStyle='#e6eee8';ctx.fillRect(x,y,columns[i],rowHeight);}
        ctx.strokeStyle='#61796d';ctx.lineWidth=1.6;ctx.strokeRect(x,y,columns[i],rowHeight);
        ctx.fillStyle='#223d32';
        lines.forEach((line,n)=>ctx.fillText(line,x+10,y+12+n*27));
        x+=columns[i];
      });y+=rowHeight;
    }
    function newPage(){
      const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;
      pages.push(canvas);ctx=canvas.getContext('2d');ctx.fillStyle='white';ctx.fillRect(0,0,width,height);
      ctx.fillStyle='#253f36';ctx.textBaseline='top';ctx.font='24px '+font;ctx.fillText('時光造所　AS TIME GOES BY',margin,67);
      ctx.font='bold 42px '+font;ctx.fillText(group.consign.name+' 寄售庫存清單',margin,122,width-2*margin);
      ctx.font='23px '+font;ctx.fillText('匯出日期　'+stamp(),margin,201);
      ctx.fillText(String(++pageNo),width-margin-40,height-60);
      y=270;cellRow(['商品編號','商品名稱','規格／款式','單價','庫存'].map(s=>[s]),54,true);
    }
    newPage();
    for(const item of items){
      const split=item.n.split(/\s+-\s+/),spec=item.spec||split.slice(1).join(' - ')||'—';
      const values=[item.id,item.spec?item.n:split[0],spec,money(item.p),String(item.s??0)];
      const cells=values.map((v,i)=>wrap(ctx,v,columns[i]-20));let count=Math.max(...cells.map(c=>c.length));
      while(count>0){
        let available=Math.floor((height-130-y-24)/27);
        if(available<Math.min(count,40)){newPage();available=Math.floor((height-130-y-24)/27);}
        const take=Math.min(available,count);cellRow(cells.map(c=>c.splice(0,take)),Math.max(50,take*27+24));count-=take;
      }
    }
    ctx.font='bold 25px '+font;ctx.fillText(items.length+' 款商品　／　現存合計 '+items.reduce((s,i)=>s+Number(i.s||0),0)+' 件',margin,y+24);
    return pages;
  }
  // Embed the same JPEG bytes shown in preview onto A4 PDF pages.
  async function pdfBlob(images){
    const pieces=[],offsets=[0],encode=new TextEncoder();let size=0;
    const put=part=>{part=typeof part==='string'?encode.encode(part):part;pieces.push(part);size+=part.byteLength;};
    const object=(id,content)=>{offsets[id]=size;put(id+' 0 obj\n');put(content);put('\nendobj\n');};
    put('%PDF-1.4\n');object(1,'<< /Type /Catalog /Pages 2 0 R >>');
    object(2,'<< /Type /Pages /Count '+images.length+' /Kids ['+images.map((_,i)=>(3+i*3)+' 0 R').join(' ')+'] >>');
    for(let i=0;i<images.length;i++){
      const id=3+i*3, image=new Uint8Array(await images[i].arrayBuffer());
      object(id,'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /XObject << /Im '+(id+1)+' 0 R >> >> /Contents '+(id+2)+' 0 R >>');
      offsets[id+1]=size;put((id+1)+' 0 obj\n<< /Type /XObject /Subtype /Image /Width '+width+' /Height '+height+' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length '+image.length+' >>\nstream\n');
      put(image);put('\nendstream\nendobj\n');const commands='q 595.28 0 0 841.89 0 0 cm /Im Do Q\n';
      object(id+2,'<< /Length '+commands.length+' >>\nstream\n'+commands+'endstream');
    }
    const position=size;put('xref\n0 '+offsets.length+'\n0000000000 65535 f \n');
    offsets.slice(1).forEach(o=>put(String(o).padStart(10,'0')+' 00000 n \n'));
    put('trailer\n<< /Size '+offsets.length+' /Root 1 0 R >>\nstartxref\n'+position+'\n%%EOF');
    return new Blob(pieces,{type:'application/pdf'});
  }
  async function preview(group){
    const canvases=inventoryPages(group),images=[];
    for(const canvas of canvases){
      const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/jpeg',0.94));
      if(!blob)throw Error('影像產生失敗。');images.push(blob);
    }
    const dialog=document.createElement('dialog');dialog.id='brand-preview';dialog.className='brand-window';
    const heading=document.createElement('h2');heading.textContent='品牌庫存清單';
    const controls=document.createElement('div');controls.className='brand-actions';
    const button=(name,fn)=>{const b=document.createElement('button');b.textContent=name;b.onclick=async()=>{try{await fn()}catch(e){alert(e.message)}};controls.append(b);};
    const page=document.createElement('select');page.setAttribute('aria-label','預覽頁碼');controls.append(page);
    const picture=document.createElement('img');picture.alt=group.consign.name+' 庫存清單';picture.style.width='100%';
    const urls=images.map(b=>URL.createObjectURL(b));urls.forEach((u,i)=>page.add(new Option('第 '+(i+1)+' / '+images.length+' 頁',i)));
    page.onchange=()=>picture.src=urls[page.selectedIndex];page.onchange();
    const name=group.consign.name+'-庫存-'+stamp();
    button('下載 PDF',async()=>download(await pdfBlob(images),name+'.pdf'));
    button('儲存本頁 JPG',async()=>{
      const i=page.selectedIndex,file=new File([images[i]],name+'-'+(i+1)+'.jpg',{type:'image/jpeg'});
      if(navigator.canShare?.({files:[file]})){try{await navigator.share({files:[file]});return}catch(e){if(e.name==='AbortError')return;}}
      download(file,file.name);
    });
    button('關閉',()=>dialog.close());dialog.append(heading,controls,picture);
    dialog.onclose=()=>{urls.forEach(URL.revokeObjectURL);dialog.remove();};document.body.append(dialog);dialog.showModal();
  }
  return {preview,labels,pdfBlob};
})();

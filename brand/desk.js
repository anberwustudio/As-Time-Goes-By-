'use strict';
const BrandDesk=(()=>{
  const C=ConsignCore;
  let panel,body,status,selected='',draft=null,legacy=[],busy=false;
  const value=id=>panel.querySelector('#'+id).value;
  const h=value=>String(value??'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const day=()=>new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Taipei'});
  const groupFor=(groups,prefix)=>groups.find(c=>c.consign?.prefix===prefix);
  const current=()=>groupFor(inv,selected);
  const retired=cat=>Boolean(inv.find(g=>g.cat===cat)?.consign?.retired);
  const option=(v,label,sel=false)=>'<option value="'+h(v)+'" '+(sel?'selected':'')+'>'+h(label)+'</option>';
  const button=(id,label)=>'<button type="button" id="'+id+'">'+h(label)+'</button>';
  const checks=['合約','廠商資料表','寄賣清冊','登錄 POS','列印條碼'];
  function bind(id,event,handler){
    const node=panel.querySelector('#'+id);
    if(node)node.addEventListener(event,async e=>{if(busy)return;busy=true;status.textContent='';
      try{await handler(e)}catch(err){status.textContent=err.message||String(err)}finally{busy=false}
    });
  }
  async function transaction(change){
    if(!db)throw Error('請連線至 POS 資料庫後再操作。');
    const result=await db.ref('inventory').transaction(raw=>{
      if(!raw)return;
      const groups=JSON.parse(JSON.stringify(raw));change(groups);return groups;
    },undefined,false);
    if(!result.committed)throw Error('庫存尚未同步，請重新開啟品牌總表。');
    inv=result.snapshot.val();initUI();
  }
  function open(){
    if(!panel){
      panel=document.createElement('dialog');panel.id='brand-desk';panel.className='brand-window';
      panel.innerHTML='<div class="b-head"><h2>品牌總表</h2><button type="button" data-close>關閉</button></div><p role="status" class="status"></p><div class="brand-body"></div>';
      panel.querySelector('[data-close]').onclick=()=>{if(!busy)panel.close();};
      panel.addEventListener('cancel',e=>{if(busy)e.preventDefault()});
      document.body.append(panel);body=panel.querySelector('.brand-body');status=panel.querySelector('.status');
    }
    if(!panel.open)panel.showModal();draft=null;selected='';status.textContent='';overview();
  }
  function overview(){
    selected='';draft=null;
    const registered=inv.filter(g=>g.consign);
    body.innerHTML='<div class="brand-actions">'+button('b-add','新增／連結品牌')+'<label>帶入舊品牌總表 <input id="b-master" type="file" accept=".xlsx"></label></div>'+
      (legacy.length?'<p>已讀取 '+legacy.length+' 個品牌。選「新增／連結品牌」可帶入前綴、交件紀錄及既有流水號。</p>':'')+
      '<div class="brand-scroll"><table><thead><tr><th>品牌</th><th>前綴</th><th>編號／櫃位</th><th>合約日期／租金</th><th>狀態</th>'+checks.map(s=>'<th>'+s+'</th>').join('')+'<th>管理</th></tr></thead><tbody>'+
      registered.map(g=>{const b=g.consign, batches=b.batches||[], flags=b.checks||[];
        return '<tr><td>'+h(b.name)+'</td><td>'+h(b.prefix)+'</td><td>'+h([b.number,b.shelf].filter(Boolean).join(' · '))+'</td><td>'+h([b.contract,b.rent].filter(Boolean).join(' · '))+'</td><td>'+ (b.retired?'已退櫃 '+h(b.retired):'寄售中')+'</td>'+
        checks.map((c,i)=>'<td>'+((i===4&&batches.length?batches.every(x=>x.printed):flags[i])?'✓':'待辦')+'</td>').join('')+
        '<td><button data-brand="'+h(b.prefix)+'">開啟</button></td></tr>'}).join('')+'</tbody></table></div>';
    if(!registered.length)body.insertAdjacentHTML('beforeend','<p>首次使用可連結現有 POS 分類，例如「🌞Rabuu」，即可沿用原商品和現存庫存。</p>');
    body.querySelectorAll('[data-brand]').forEach(b=>b.onclick=()=>{selected=b.dataset.brand;detail()});
    bind('b-add','click',createForm);bind('b-master','change',async e=>{
      if(!window.XLSX)throw Error('Excel 元件尚未載入。');
      const workbook=XLSX.read(await e.target.files[0].arrayBuffer(),{type:'array'}),sheet=workbook.Sheets['品牌列表'];
      if(!sheet)throw Error('找不到「品牌列表」工作表。');
      const rows=XLSX.utils.sheet_to_json(sheet,{header:1}),header=rows.shift(),col=k=>header.indexOf(k);
      if(col('品牌名')<0||col('品牌編號')<0)throw Error('總表缺少品牌名或品牌編號。');
      const allCodes=Object.values(workbook.Sheets).flatMap(s=>XLSX.utils.sheet_to_json(s,{header:1}).map(r=>C.key(r[1])));
      let oldCategory='';
      for(const row of rows){oldCategory=row[col('分類')]||oldCategory;row.wasRetired=oldCategory==='已退櫃';}
      legacy=rows.filter(r=>r[col('品牌名')]&&r[col('品牌編號')]).map(r=>{
        const prefix=C.key(r[col('品牌編號')]),suffix=allCodes.filter(code=>code.startsWith(prefix)).map(code=>code.slice(prefix.length)).filter(s=>/^\d+$/.test(s));
        return {name:r[col('品牌名')],prefix,retired:r.wasRetired,number:r[col('編號')]||'',contract:r[col('合約日期')]||'',shelf:r[col('櫃位')]||'',rent:r[col('櫃位租金')]??'',last:Math.max(0,...suffix.map(Number)),checks:['合約','廠商資料表','寄賣清冊','登錄POS系統','列印條碼'].map(k=>['✓','✔','TRUE','V','☑'].includes(C.key(r[col(k)])))};
      });
      overview();
    });
  }
  function createForm(){
    body.innerHTML='<h3>新增／連結品牌</h3><div class="brand-actions">'+(legacy.length?'<label>舊總表 <select id="b-old">'+option('','自行填寫')+legacy.map((b,i)=>option(i,b.name+' · '+b.prefix)).join('')+'</select></label>':'')+
      '<label>品牌名稱 <input id="b-name"></label><label>商品編號前綴 <input id="b-prefix" placeholder="RABUU"></label></div>'+
      '<label>POS 商品分類 <select id="b-cat">'+option('','建立同名新分類')+inv.filter(g=>!g.consign).map(g=>option(g.cat,g.cat)).join('')+'</select></label><p><small>已有商品請選原分類。這個分類的所有商品都會歸入該品牌。</small></p>'+button('b-create','儲存品牌')+button('b-back','回總表');
    bind('b-old','change',()=>{
      const b=legacy[value('b-old')];if(!b)return;
      panel.querySelector('#b-name').value=b.name;panel.querySelector('#b-prefix').value=b.prefix;
      const groups=inv.filter(g=>!g.consign&&(C.key(g.cat).endsWith(C.key(b.name))||(g.items||[]).some(i=>C.key(i.id).startsWith(b.prefix))));
      panel.querySelector('#b-cat').value=groups.length===1?groups[0].cat:'';
    });
    bind('b-create','click',async()=>{
      const name=C.safe(value('b-name')), prefix=C.key(value('b-prefix')),cat=value('b-cat');
      if(!/^[A-Z0-9]+$/.test(prefix)||!/[A-Z]/.test(prefix))throw Error('請輸入含英文字母的英數前綴。');
      const prior=legacy.find(b=>b.prefix===prefix);
      if(prior?.retired&&!confirm('原總表標示已退櫃，連結後將從結帳選單隱藏。繼續？'))return;
      await transaction(groups=>{
        if(groupFor(groups,prefix)||groups.some(g=>C.key(g.consign?.name)===C.key(name)))throw Error('品牌名稱或前綴已使用。');
        const owner=groups.find(g=>(g.items||[]).some(i=>C.key(i.id).startsWith(prefix)&&/^\d+$/.test(C.key(i.id).slice(prefix.length)))&&g.cat!==cat);
        if(owner)throw Error('前綴已有商品位於「'+owner.cat+'」，請先確認對應分類。');
        let g=groups.find(g=>g.cat===(cat||name));
        if(g?.consign||!cat&&g)throw Error('分類已存在，請選取原分類。');
        if(!g){if(cat)throw Error('分類已變更');g={cat:name,items:[]};groups.push(g);}
        g.consign={name,prefix,number:prior?.number||'',contract:prior?.contract||'',shelf:prior?.shelf||'',rent:prior?.rent??'',retired:prior?.retired?'（原總表）':'',checks:prior?.checks||[false,false,false,false,false],last:Math.max(prior?.last||0,...(g.items||[]).map(i=>C.key(i.id).startsWith(prefix)?Number(C.key(i.id).slice(prefix.length))||0:0))};
      });
      selected=prefix;detail();
    });bind('b-back','click',overview);
  }
  async function changeBrand(action){
    const prefix=selected;await transaction(groups=>{const g=groupFor(groups,prefix);if(!g)throw Error('找不到品牌');action(g);});detail();
  }
  function detail(){
    const g=current();if(!g)return overview();const b=g.consign,batches=b.batches||[],flags=b.checks||[];
    body.innerHTML='<div class="brand-actions">'+button('b-back','回總表')+'<h3>'+h(b.name)+'</h3><span>'+h(b.prefix)+' · '+(b.retired?'已退櫃 '+h(b.retired):'寄售中')+'</span></div>'+
      '<section><h3>品牌交件</h3>'+checks.map((label,i)=>'<label><input type="checkbox" data-check="'+i+'" '+((i===4&&batches.length?batches.every(x=>x.printed):flags[i])?'checked':'')+' '+(i===4&&batches.length?'disabled':'')+'>'+label+'</label>').join('')+'</section>'+
      '<div class="brand-actions">'+button('b-list','品牌庫存清單')+button('b-retire',b.retired?'恢復上櫃':'已退櫃')+'</div>'+
      ((!b.retired)?'<section><h3>清冊入庫</h3><label>品牌回傳的清冊 <input type="file" accept=".docx,.pdf" id="b-file"></label><p><small>使用店內表格的 Word (.docx) 或文字型 PDF。第一次帶入已建檔清冊可選「舊清冊登錄」，保留目前庫存。</small></p></section>':'')+
      '<div id="b-draft"></div><section><h3>進貨批次</h3>'+(!batches.length?'<p>尚無批次</p>':batches.map((a,i)=>'<div class="brand-actions"><span>'+h(a.date)+'　'+h(a.file)+' · '+(a.rows||[]).length+' 項 · 已入庫／已登錄</span><button data-batch="'+i+'">本批條碼列印檔</button><label><input type="checkbox" data-print="'+i+'" '+(a.printed?'checked':'')+'>已列印</label></div>').reverse().join(''))+'</section>'+
      '<details><summary>查看品牌商品（'+(g.items||[]).length+' 款）</summary><div class="brand-scroll"><table><tr><th>商品編號</th><th>商品名稱</th><th>售價</th><th>庫存</th></tr>'+(g.items||[]).map(i=>'<tr>'+[i.id,i.n,i.p,i.s].map(v=>'<td>'+h(v)+'</td>').join('')+'</tr>').join('')+'</table></div></details>';
    bind('b-back','click',overview);bind('b-list','click',()=>BrandOutput.preview(current()));
    bind('b-retire','click',async()=>{const isRetired=!!b.retired;
      if(confirm((isRetired?'恢復上櫃 ':'將品牌標示已退櫃，從收銀選單移除 ')+b.name+'？'))await changeBrand(g=>g.consign.retired=isRetired?'':day());
    });
    body.querySelectorAll('[data-check],[data-print]').forEach(box=>box.onchange=async()=>{
      const checked=box.checked,idx=Number(box.dataset.check??box.dataset.print),batch=batches[idx]?.id;
      try{await changeBrand(g=>{
        if(box.dataset.check!==undefined){g.consign.checks ||= [false,false,false,false,false];g.consign.checks[idx]=checked;}
        else{const target=g.consign.batches.find(b=>b.id===batch);target.printed=checked;}
      });}catch(e){detail();status.textContent=e.message}
    });
    body.querySelectorAll('[data-batch]').forEach(btn=>btn.onclick=()=>labelForm(batches[Number(btn.dataset.batch)]));
    bind('b-file','change',async e=>{
      const file=e.target.files[0];if(!file)return;
      status.textContent='正在讀取清冊…';
      let rows;
      try{rows=/\.docx$/i.test(file.name)?await C.word(file):await C.pdf(file);}
      finally{e.target.value='';}
      if(!rows.length)throw Error('沒有讀到正式商品列。請確認為已填寫的店內表格；掃描檔請使用原始 Word。');
      draft={rows,file:file.name};status.textContent='';draftForm();
    });
  }
  function draftForm(){
    const g=current(),seen=C.processed(g),items=g.items||[];
    const mount=panel.querySelector('#b-draft');
    mount.innerHTML='<section><h3>確認入庫 · '+h(draft.file)+'</h3><p><small>補貨會累加數量，並採用此列售價。舊清冊登錄保留現價和現存庫存。品名含顏色或尺寸時請保留完整規格。</small></p><div class="brand-actions"><button id="b-baselines">相同品名與售價：登錄舊清冊</button><button id="b-restocks">相同品名與售價：本次補貨</button></div><div class="brand-scroll"><table class="draft"><tr><th>原編號</th><th>名稱／規格</th><th>單價</th><th>數量</th><th>處理方式</th><th>對應商品</th></tr>'+
    draft.rows.map((r,i)=>{
      const matches=C.candidates(g,r),id=matches.length===1?matches[0].id:'',done=seen.has(r.source);
      const mode=done?'done':matches.length?'skip':'new';
      return '<tr data-i="'+i+'"><td>'+h(r.ref)+'</td><td><input class="name" value="'+h(r.name)+'"></td><td><input class="price" type="number" value="'+h(r.price)+'"></td><td><input class="qty" type="number" value="'+h(r.qty)+'"></td><td><select class="action" '+(done?'disabled':'')+'>'+ (done?option('done','已處理'): [['skip',matches.length?'待確認／略過':'略過'],['new','建立新品'],['restock','沿用／補貨'],['baseline','舊清冊登錄']].map(([v,l])=>option(v,l,v===mode)).join(''))+'</select></td>'+
      '<td><select class="target">'+option('','選擇原商品')+items.map(t=>option(t.id,t.id+' '+t.n+' $'+t.p,t.id===id)).join('')+'</select></td></tr>';
    }).join('')+'</table></div><button id="b-commit" class="primary">確認本批入庫</button></section>';
    for(const [buttonId,action] of [['b-baselines','baseline'],['b-restocks','restock']]){
      bind(buttonId,'click',()=>{
        let count=0;
        for(const tr of mount.querySelectorAll('[data-i]')){
          const selector=tr.querySelector('.action');
          if(selector.disabled)continue;
          const row=draft.rows[Number(tr.dataset.i)],found=C.candidates(current(),row);
          if(found.length===1 && C.key(found[0].n)===C.key(tr.querySelector('.name').value) && Number(found[0].p)===Number(tr.querySelector('.price').value)){
            selector.value=action;tr.querySelector('.target').value=found[0].id;count++;
          }
        }
        status.textContent='已設定 '+count+' 列，請確認後入庫。';
      });
    }
    bind('b-commit','click',async()=>{
      const plan=[];
      for(const tr of mount.querySelectorAll('[data-i]')){
        const read=cls=>tr.querySelector('.'+cls).value, action=read('action');if(['done','skip'].includes(action))continue;
        const r=draft.rows[Number(tr.dataset.i)],id=read('target'),item=items.find(i=>i.id===id);
        if(action!=='new'&&!item)throw Error('請選擇原商品。');
        plan.push({...r,id,action,expectedPrice:item?.p,name:read('name'),price:read('price'),qty:read('qty')});
      }
      if(!plan.length)throw Error('沒有要處理的品項，請選擇處理方式。');
      if(!confirm('確認登錄 '+plan.length+' 列？請核對新品、補貨、舊清冊登錄的選項。'))return;
      const batch={id:db.ref('inventory').push().key,date:day(),file:draft.file},prefix=selected;
      await transaction(groups=>{const group=groupFor(groups,prefix);C.commit(groups,group,plan,batch);
        group.consign.checks ||= [false,false,false,false,false];group.consign.checks[2]=true;group.consign.checks[3]=true;
      });draft=null;detail();status.textContent='本批登錄完成。';
    });
  }
  function labelForm(batch){
    body.innerHTML='<h3>本批條碼列印檔</h3><p>'+h(batch.date)+' · '+h(batch.file)+'</p><div class="brand-scroll"><table><tr><th>商品編號</th><th>名稱</th><th>單價</th><th>列印張數</th></tr>'+
      batch.rows.map((r,i)=>'<tr><td>'+h(r.id)+'</td><td>'+h(r.name)+'</td><td>$'+h(r.price)+'</td><td><input data-copies="'+i+'" type="number" min="0" value="'+h(r.qty)+'"></td></tr>').join('')+'</table></div>'+button('b-labels','下載 Excel')+button('b-detail','回品牌');
    bind('b-detail','click',detail);bind('b-labels','click',()=>{
      const rows=batch.rows.map((r,i)=>{const n=body.querySelector('[data-copies="'+i+'"]').valueAsNumber;
        if(!Number.isSafeInteger(n)||n<0)throw Error('張數請填零或正整數');return {...r,copies:n};});
      BrandOutput.labels(current().consign.name,rows);
    });
  }
  async function manual(cat,product){
    try{
      const name=C.safe(product.n);
      if(!Number.isSafeInteger(product.s)||!Number.isFinite(product.p)||product.p<0)throw Error('請確認數量和售價');
      await transaction(groups=>{const g=groups.find(c=>c.cat===cat);if(!g?.consign||g.consign.retired)throw Error('品牌狀態已變更');
        const id=C.key(product.id)||C.nextCode(groups,g);
        if(!/^[A-Z0-9_-]+$/.test(id)||groups.some(c=>(c.items||[]).some(i=>C.key(i.id)===id)))throw Error('商品編號重複或格式不符');
        if(id.startsWith(g.consign.prefix)&&/^\d+$/.test(id.slice(g.consign.prefix.length)))g.consign.last=Math.max(g.consign.last||0,Number(id.slice(g.consign.prefix.length)));
        g.items ||= [];g.items.push({...product,id,n:name});
      });['new-id','new-n','new-c','new-p','new-s'].forEach(id=>document.getElementById(id).value='');
    }catch(e){alert(e.message)}
  }
  return {open,retired,manual};
})();

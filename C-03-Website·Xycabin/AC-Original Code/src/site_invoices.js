// File selection is local to this signed-in browser tab. Export never changes ZIP/delete selection.
function cabinInvoiceDesk(doc,win,api){
 "use strict";
 const el=(tag,text,cls)=>{const a=doc.createElement(tag);if(text!==undefined)a.textContent=text;if(cls)a.className=cls;return a};
 const row=(...els)=>{const a=el('div','','iv-row');a.append(...els);return a};
 const box=(...els)=>{const a=el('div','','iv-box');a.append(...els);return a};
 const msg=(s,cls='')=>el('p',s,cls?'iv-note '+cls:'iv-note');
 const post=(op,data={})=>api.request('/api/invoices/'+op+'/',{method:'POST',data});
 const url=(kind,id,page)=>'/downloads/invoices/'+kind+'/'+id+'/'+(page?'?page='+page:'');
 const link=(label,href)=>{const a=el('a',label,'iv-link');return cabinLink(a,href)};
 const formatBytes=(n)=>typeof cabinFileSize==='function'?cabinFileSize(n):((n||0)<1024?(n||0)+' B':((n||0)/1024).toFixed(1)+' KB');
 function btn(label,run,variant=false){
  const cls=variant===true?'iv-btn iv-main':typeof variant==='string'&&variant?'iv-btn '+variant:'iv-btn';
  const b=el('button',label,cls);b.type='button';
  b.onclick=async function(){
   const root=b.closest('.iv-scope'), alert=root?.querySelector('.iv-alert');
   if(alert)alert.textContent='';
   b.disabled=true;
   try{await run(b)}catch(e){if(alert){alert.textContent=e.message;alert.scrollIntoView({block:'nearest'})}else win.alert(e.message)}
   finally{if(b.isConnected&&b.dataset.lockDisabled!=='1')b.disabled=false}
  };return b;
 }
 function setFieldReq(input,required){
  const tag=input&&input._reqTag;
  if(!tag)return;
  tag.textContent=required?'必填':'选填';
  tag.className='iv-req-tag '+(required?'is-req':'is-opt');
 }
 function field(parent,label,value='',choices=null,type='text',opts=null){
  const group=el('label','','iv-field'+(opts?.full?' iv-field-full':'')),input=el(choices?'select':'input');
  if(choices)for(const [k,v] of Object.entries(choices)){const opt=el('option',v);opt.value=k;input.append(opt)}
  else input.type=type;
  if(type==='checkbox')input.checked=!!value;else input.value=value??'';
  if(opts?.placeholder)input.placeholder=opts.placeholder;
  input.setAttribute('aria-label',label);
  let head;
  if(opts&&typeof opts.req==='boolean'){
   head=el('span','','iv-field-head');
   const title=el('span',label,'iv-field-title');
   const tag=el('span',opts.req?'必填':'选填','iv-req-tag '+(opts.req?'is-req':'is-opt'));
   head.append(title,tag);
   input._reqTag=tag;
  }else{
   head=el('span',label);
  }
  input._fieldGroup=group;
  group.append(head,input);parent.append(group);return input;
 }
 function mount(host){
  const error=el('p','','iv-alert');error.setAttribute('role','alert');
  host.classList.add('iv-scope');host.replaceChildren(error);return host;
 }
 function popup(title,extraCls=''){
  const d=mount(el('dialog','','iv-modal'+(extraCls?' '+extraCls:'')));d.setAttribute('aria-label',title);
  const close=btn('关闭',()=>d.close());
  d.prepend(row(el('h2',title),close));
  d.addEventListener('close',()=>{
   d.remove();
   if(typeof win.Event==='function'&&win.dispatchEvent)win.dispatchEvent(new win.Event('cabin-modal-closed'));
  },{once:true});
  doc.body.append(d);d.showModal();return d;
 }
 const wait=ms=>new Promise(ok=>win.setTimeout(ok,ms));
 async function poll(d,id,onProgress){
  let delay=650,previous;
  while(d.open){
   const job=await post('job',{job:id});
   if(typeof onProgress==='function')onProgress(job);
   else if(onProgress)onProgress.textContent=(job.message||'正在处理')+' · '+job.progress+'%';
   if(job.status==='done')return job;
   if(['failed','cancelled'].includes(job.status))throw Error(job.message||'任务已取消');
   delay=job.progress===previous?Math.min(3000,delay*1.5):650;
   previous=job.progress;
   await wait(doc.hidden?Math.max(3000,delay):delay);
  }
  return null;
 }
 function setup(bar,controls,reload,ordinaryUpload){
  let info={},owner=null,policy=null,authorized=false;
  const selected=new Map(),local=new Map();
  const open=btn('批量导出',exportDialog,true),mine=btn('我的发票',()=>listing(popup('我的发票'),true));
  const config=btn('发票规则',async()=>settings(popup('发票规则'),info.folder));
  const download=Array.from(bar.querySelectorAll('button')).find(b=>b.textContent==='批量下载');
  download.after(open);controls.append(row(config,mine));open.hidden=mine.hidden=config.hidden=true;
  function sync(){
   open.textContent='批量导出'+(selected.size?' · '+selected.size:'');
   for(const [id,{input}] of local)input.title=selected.has(id)?'已加入导出清单':'';
  }
  function folders(add){
   for(const [id,{item,input}] of local){
    if(add===undefined?input.checked:add)selected.set(id,item);
    else selected.delete(id);
   }
   sync();
  }
  bar.querySelector('input').addEventListener('change',()=>{if(authorized)folders()});
  function watch(item,input){
   if(item.kind==='folder'){
    const ref={id:item.id,name:item.name,path:[...info.trail,item.name].join(' / ')};
    local.set(item.id,{input,item:ref});
    input.addEventListener('change',()=>{if(authorized){if(input.checked)selected.set(item.id,ref);else selected.delete(item.id);sync()}});
   }
   return input;
  }
  function reset(user){
   if(owner!==user){selected.clear();owner=user}
   policy=null;local.clear();
   doc.querySelectorAll('dialog.iv-modal[open]').forEach(d=>d.close());
  }
  function attach(data,folder,library,params){
   const u=api.getUser(),has=k=>u?.is_superuser||u?.permissions?.includes(k);
   info={folder,library,q:params.get('q'),filter:params.toString(),trail:data.trail.map(x=>x.name),rule:data.active_rule||null};
   policy=data.invoice_policy||null;
   const hasInvoiceRule=!!(folder&&policy);
   authorized=hasInvoiceRule&&has('folder_export');
   open.hidden=!authorized;
   mine.hidden=!hasInvoiceRule||!u;
   config.hidden=!hasInvoiceRule||!((has('rules')&&has('review'))||['invoice_ocr','invoice_verify','invoice_cost'].some(has));
   local.clear();sync();
  }
  function exportDialog(){
   const d=popup('批量导出'),left=box(),right=box(),panels=row(left,right);
   panels.className='iv-grid';d.append(panels);
   const mode=field(left,'工作表排版','flat',{flat:'标准明细式 · 可筛选',tree:'层级分组式 · 可折叠'});
   const layoutHint=msg('首行合计随筛选更新。关联附件排在主票下方，金额不重复计入。');
   left.append(layoutHint);
   const empty=field(left,'保留空文件夹',true,null,'checkbox'),list=el('div','','iv-list');
   const counter=el('strong'),preview=el('div'),status=msg('');
   let options=null,seq=0,current=null;
   const start=btn('确认导出',async()=>{
    if(!options)return;
    const job=await post('export',options);current=job.job;
    const cancel=btn('取消任务',async()=>{await post('cancel',{job:job.job});cancel.remove()});
    right.append(cancel);
    try{
     const data=await poll(d,job.job,status);
     if(data){status.textContent='工作簿已生成 · ';status.append(link('下载 Excel',url('export',job.job)))}
    }finally{cancel.remove();current=null}
   },true);
   const invalidate=()=>{options=null;seq++;preview.replaceChildren(msg('确认导出范围后，预览工作表和文件明细。'));start.disabled=true};
   function refresh(){
    invalidate();sync();counter.textContent='导出清单 · '+selected.size+' 个目录';
    list.replaceChildren();
    selected.forEach((v,k)=>list.append(row(el('span',v.path||v.name),btn('移除',()=>{selected.delete(k);refresh()}))));
   }
   mode.onchange=()=>{layoutHint.hidden=mode.value!=='flat';invalidate()};
   empty.onchange=invalidate;
   left.append(row(btn('添加本页目录',()=>{folders(true);refresh()}),btn('全选筛选结果',async()=>{
    const r=await post('select',info);if(!d.open)return;
    for(const item of r.items)selected.set(item.id,item);refresh();
   }),btn('清空',()=>{selected.clear();refresh()})),counter,list);
   right.append(el('h3','范围预览'),preview,row(btn('预览并检查权限',async()=>{
    const ticket=++seq;
    const payload={ids:[...selected.keys()],flat:mode.value==='flat',empty:empty.checked};
    const r=await post('preview',payload);
    if(ticket!==seq)return;
    options={...payload,stamp:r.stamp};
    preview.replaceChildren(el('h3',r.sheets.length+' 张表 · '+r.rows+' 条明细'),
      msg(r.folders+' 个目录，'+r.pending+' 条待核对'),msg(r.sheets.join(' / ')),
      msg(r.excluded?'已排除无导出权限的可见内容，仅统计授权范围。':'已检查目录权限，父子重叠项已合并。'));
    start.disabled=false;
   }),start),status);
   d.addEventListener('close',()=>{if(current)post('cancel',{job:current}).catch(()=>{})});
   refresh();
  }
  function offerInvoice(initialFiles,rule,ordinary){
   if(!policy)return false;
   const cfg=policy,folder=info.folder,ruleFields=rule?.fields||[];
   const invoiceExts=new Set(['.pdf','.ofd','.png','.jpg','.jpeg','.bmp']);
   const isInvoiceExt=f=>{
    const dot=(f.name||'').lastIndexOf('.');
    return dot>0&&invoiceExts.has(f.name.slice(dot).toLowerCase());
   };
   const d=popup('上传发票','iv-modal-compact');
   const activeJobs=new Set();
   let submittedAny=false;
   d.addEventListener('close',()=>{
    activeJobs.forEach(id=>post('cancel',{job:id}).catch(()=>{}));
    if(submittedAny)reload();
   });
   let uploadMethod=cfg.invoice_method||'ocr';
   const fileList=[];
   const fileKey=f=>[f.name,f.size,f.lastModified].join(':');
   const setIntroAlert=text=>{
    const alert=d.querySelector('.iv-alert');
    if(alert)alert.textContent=text||'';
   };
   const appendFiles=(incoming)=>{
    let added=0,rejected=0;
    const seen=new Set(fileList.map(fileKey));
    for(const f of incoming||[]){
     if(!isInvoiceExt(f)){rejected++;continue}
     if(seen.has(fileKey(f)))continue;
     seen.add(fileKey(f));fileList.push(f);added++;
    }
    if(rejected){
     setIntroAlert('已忽略 '+rejected+' 个非发票格式文件（上传发票支持 PDF、OFD、PNG、JPG、BMP；如需上传其他文件请使用「上传附件」）');
    }else if(added){
     setIntroAlert('');
    }
    return added;
   };
   appendFiles(Array.from(initialFiles||[]));

   // Phase 1: Invoice upload chooser (OCR recognition or Manual fill)
   const stage=el('div','','iv-ocr-intro');
   const hero=el('div','','iv-hero');
   const badge=el('span','上传发票 · 发票专用通道','iv-hero-badge');
   const lead=el('p','上传发票原件支持 OCR 智能识别（自动提取票号、开票日期、价税合计与购销方信息）或手动填写上传。','iv-hero-lead');
   const tags=el('div','','iv-policy-tags');
   tags.append(
    el('span',cfg.verify?'支持 OCR 识别验真 / 手动填写':'支持智能识别 / 手动填写','iv-pill '+(cfg.verify?'iv-pill-accent':'iv-pill-ok')),
    el('span',cfg.cloud?'本地识别 + 百度云端补充':'仅本地离线识别','iv-pill'),
    el('span',rule?'规则自动命名 · '+rule.name:'保留原始文件名','iv-pill')
   );
   hero.append(badge,lead,tags);

   function makeChoiceCard(title,badgeText,desc,attrs,onClick){
    const card=el('button','','iv-choice-card');card.type='button';
    for(const [k,v] of Object.entries(attrs))card.setAttribute(k,v);
    const head=el('div','','iv-choice-card-head');
    head.append(el('strong',title),el('span',badgeText,'iv-choice-badge'));
    card.append(head,el('small',desc));
    card.onclick=onClick;
    return card;
   }
   const methodSection=el('div','','iv-upload-section');
   methodSection.append(el('div','选择填写方式','iv-upload-section-title'));
   const methodChoices=el('div','','iv-upload-choices');
   const ocrMethodCard=makeChoiceCard('OCR 智能识别','推荐','自动提取票号、日期、价税合计与购销方，支持批量核对入库',{'data-upload-method':'ocr'},()=>{
    uploadMethod='ocr';renderModeState();renderPreQueue();
   });
   const manualMethodCard=makeChoiceCard('手动填写','跳过识别','直接进入手工填写表单，按当前目录命名规则填写并上传',{'data-upload-method':'manual'},()=>{
    uploadMethod='manual';renderModeState();renderPreQueue();
   });
   methodChoices.append(ocrMethodCard,manualMethodCard);
   methodSection.append(methodChoices);

   const picker=el('input');picker.type='file';picker.multiple=true;picker.accept='.pdf,.ofd,.png,.jpg,.jpeg,.bmp';picker.hidden=true;
   const dropzone=el('div','','iv-dropzone');
   const dropTitle=el('strong','点击选择或拖拽发票文件到此处');
   const dropHint=el('span','支持批量上传 PDF、OFD 及常见图片格式，单份不超过 32 MB','iv-dropzone-hint');
   dropzone.append(dropTitle,dropHint,picker);
   dropzone.tabIndex=0;dropzone.setAttribute('role','button');
   dropzone.onclick=()=>picker.click();
   dropzone.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();picker.click()}};
   ['dragenter','dragover'].forEach(ev=>dropzone.addEventListener(ev,e=>{e.preventDefault();dropzone.classList.add('active')}));
   ['dragleave','drop'].forEach(ev=>dropzone.addEventListener(ev,()=>dropzone.classList.remove('active')));
   dropzone.addEventListener('drop',e=>{
    e.preventDefault();
    if(e.dataTransfer?.files?.length){appendFiles(Array.from(e.dataTransfer.files));renderPreQueue()}
   });
   picker.onchange=()=>{if(picker.files?.length){appendFiles(Array.from(picker.files));picker.value='';renderPreQueue()}};

   const queueHeader=el('div','','iv-file-list-head');
   const queueCount=el('strong','');
   const clearAllBtn=el('button','清空清单','iv-link-btn');clearAllBtn.type='button';
   clearAllBtn.onclick=()=>{fileList.length=0;setIntroAlert('');renderPreQueue()};
   queueHeader.append(queueCount,clearAllBtn);
   const preList=el('div','','iv-file-list');

   const footer=el('div','','iv-modal-footer');
   const footHint=el('span','','iv-footer-hint');
   const cancelBtn=btn('取消',()=>d.close());
   const startBtn=btn('开始 OCR 智能识别',async()=>{
    if(!fileList.length){
     setIntroAlert('请先添加至少一份发票文件');
     return;
    }
    if(uploadMethod==='manual'){
     if(ordinary){const chosen=[...fileList];d.close();ordinary(chosen);return}
     d.close();return;
    }
    stage.remove();
    startBatchWorkbench([...fileList]);
   },true);
   const footActions=row(cancelBtn,startBtn);
   footer.append(footHint,footActions);

   function renderModeState(){
    ocrMethodCard.classList.toggle('is-active',uploadMethod==='ocr');
    ocrMethodCard.setAttribute('aria-pressed',String(uploadMethod==='ocr'));
    manualMethodCard.classList.toggle('is-active',uploadMethod==='manual');
    manualMethodCard.setAttribute('aria-pressed',String(uploadMethod==='manual'));
    footHint.textContent=uploadMethod==='ocr'
     ?'支持多页 PDF 自动逐页拆分，批量识别后可统一校对并一键提交'
     :'将跳过 OCR 识别，进入手工填写表单按当前目录规则命名上传';
   }

   function updateStartLabel(){
    const n=fileList.length;
    if(uploadMethod==='ocr'){
     startBtn.textContent=n>1?'开始批量 OCR 识别（共 '+n+' 份）':n===1?'开始 OCR 智能识别':'请先添加发票文件';
     startBtn.disabled=!n;
    }else{
     startBtn.textContent=n?'下一步 · 手动填写上传（共 '+n+' 份）':'请先添加发票文件';
     startBtn.disabled=!n||!ordinary;
    }
    startBtn.dataset.lockDisabled=startBtn.disabled?'1':'0';
   }
   function renderPreQueue(){
    const totalBytes=fileList.reduce((s,f)=>s+(f.size||0),0);
    queueCount.textContent=fileList.length?'已选 '+fileList.length+' 份发票文件 · 共 '+formatBytes(totalBytes):'暂未选择文件';
    clearAllBtn.hidden=!fileList.length;
    preList.hidden=!fileList.length;
    preList.replaceChildren();
    fileList.forEach((f,idx)=>{
     const item=el('div','','iv-file-row');
     const ext=(f.name.split('.').pop()||'').toUpperCase()||'FILE';
     const meta=el('div','','iv-file-meta');
     meta.append(el('span',ext,'iv-ext-tag'),el('span',f.name,'iv-file-name'),el('small',formatBytes(f.size),'iv-file-size'));
     const rm=el('button','移除','iv-link-btn');rm.type='button';
     rm.onclick=()=>{fileList.splice(idx,1);setIntroAlert('');renderPreQueue()};
     item.append(meta,rm);preList.append(item);
    });
    updateStartLabel();
   }
   renderModeState();
   stage.append(hero,methodSection,dropzone,queueHeader,preList,footer);
   d.append(stage);
   renderPreQueue();

   // Phase 2: Full-featured Batch OCR & Unified Review Workbench
   function startBatchWorkbench(initialBatch){
    d.classList.remove('iv-modal-compact');
    d.classList.add('iv-modal-batch');
    const titleEl=d.querySelector('h2');
    if(titleEl)titleEl.textContent='批量发票识别与核对工作台';
    const wb=el('div','','iv-batch-wb');
    d.append(wb);

    const commonFields=ruleFields.filter(f=>cfg.mapping[f.key]==='common');
    const autoMappedFields=ruleFields.filter(f=>cfg.mapping[f.key]&&cfg.mapping[f.key]!=='common'&&cfg.mapping[f.key]!=='page');
    const globalCommon={};
    let commonBox=null,commonStatusPill=null,autoMapBar=null;
    if(commonFields.length){
     commonBox=el('div','','iv-batch-common');
     const headLeft=el('div','','iv-common-head-left');
     headLeft.append(el('strong','全局公共信息（所有发票默认共用）'));
     commonStatusPill=el('span','','iv-pill');
     headLeft.append(commonStatusPill);
     const head=el('div','','iv-common-head');
     head.append(headLeft);
     const inputsWrap=el('div','','iv-fields iv-common-fields');
     for(const f of commonFields){
      const inp=field(inputsWrap,f.label,'',null,'text',{req:!!f.required,placeholder:'自动应用到未单独修改的发票'});
      inp.oninput=()=>{
       inp.classList.remove('iv-focus-pulse');
       const alert=d.querySelector('.iv-alert');
       if(alert&&alert.dataset.kind==='missing-common')alert.textContent='';
       refreshAllStates();
      };
      globalCommon[f.key]=inp;
     }
     commonBox.append(head,inputsWrap);
    }
    if(autoMappedFields.length){
     autoMapBar=el('div','','iv-auto-map-bar');
     autoMapBar.append(el('strong','命名规则自动填充'));
     for(const f of autoMappedFields){
      const targetKey=cfg.mapping[f.key];
      const targetLabel=(cfg.labels&&cfg.labels[targetKey])||targetKey;
      autoMapBar.append(el('span',f.label+' ← '+targetLabel,'iv-pill iv-pill-ok'));
     }
     if(!commonFields.length){
      autoMapBar.append(el('span','全部命名字段均由 OCR 自动填充，无需手动输入','iv-pill iv-pill-accent'));
     }
    }

    const progBar=el('div','','iv-batch-progress');
    const progText=el('div','','iv-progress-text');
    const progTrack=el('div','','iv-progress-track'),progFill=el('div','','iv-progress-fill');
    progTrack.append(progFill);
    const moreInput=el('input');moreInput.type='file';moreInput.multiple=true;moreInput.accept='.pdf,.ofd,.png,.jpg,.jpeg,.bmp';moreInput.hidden=true;
    const addMoreBtn=btn('+ 追加发票',()=>moreInput.click());
    const retryFailedBtn=btn('重试失败项',()=>retryFailed());retryFailedBtn.hidden=true;
    const progActions=row(addMoreBtn,retryFailedBtn,moreInput);
    progBar.append(row(progText,progActions),progTrack);

    const split=el('div','','iv-batch-layout');
    const leftCol=el('div','','iv-batch-queue'),rightCol=el('div','','iv-batch-detail');
    const filterBar=el('div','','iv-queue-filters'),queueList=el('div','','iv-queue-list');
    leftCol.append(filterBar,queueList);
    split.append(leftCol,rightCol);

    const bottomBar=el('div','','iv-batch-footer');
    const summaryText=el('div','','iv-batch-summary');
    const myBtn=btn('查看我的发票',()=>{d.close();listing(popup('我的发票'),true)});myBtn.hidden=true;
    const submitAllBtn=btn('一键批量上传',()=>submitBatch(),true);
    const doneBtn=btn('完成关闭',()=>d.close());doneBtn.hidden=true;
    const footerActions=el('div','','iv-batch-actions');
    footerActions.append(myBtn,doneBtn,submitAllBtn);
    bottomBar.append(summaryText,footerActions);

    wb.append(progBar);
    if(commonBox)wb.append(commonBox);
    if(autoMapBar)wb.append(autoMapBar);
    wb.append(split,bottomBar);

    const items=[];
    let nextId=1,selectedId=null,activeFilter='all',submittingBatch=false,runningScans=0;
    let detailSubtitleEl=null,detailRenderedKey='';
    const MAX_CONCURRENCY=2;
    const FULL_WIDTH_KEYS=new Set(['buyer','seller']);
    const PREFERRED_ORDER=['number','date','total','type','buyer','seller','buyer_tax','seller_tax','net','tax','code','check'];

    function orderedLabelKeys(){
     const known=Object.keys(cfg.labels||{});
     const out=PREFERRED_ORDER.filter(k=>known.includes(k));
     for(const k of known)if(!out.includes(k))out.push(k);
     return out;
    }
    function requiredInvoiceKeys(invoiceType){
     const req=new Set(['number','date','total','type']);
     const digital=String(invoiceType||'').startsWith('elec_invoice_');
     if(!digital){
      req.add('code');
      if(invoiceType==='special')req.add('net');
      else req.add('check');
     }
     for(const f of ruleFields){
      const mapped=cfg.mapping[f.key];
      if(f.required&&mapped&&mapped!=='common'&&mapped!=='page'&&Object.prototype.hasOwnProperty.call(cfg.labels||{},mapped)){
       req.add(mapped);
      }
     }
     return req;
    }
    function pulseInput(inp){
     if(!inp)return;
     inp.scrollIntoView({block:'nearest',behavior:'smooth'});
     inp.focus();
     inp.classList.remove('iv-focus-pulse');
     void inp.offsetWidth;
     inp.classList.add('iv-focus-pulse');
    }
    function setAlert(text,kind=''){
     const alert=d.querySelector('.iv-alert');
     if(!alert)return;
     alert.textContent=text||'';
     alert.dataset.kind=kind||'';
     if(text)alert.scrollIntoView({block:'nearest'});
    }
    function createEntry(file){
     return {id:nextId++,file,status:'queued',progress:0,message:'',doc:null,job:null,types:{},editors:[],pageIndex:0,submitResult:null,
      missingCommon:[],missingPageRule:[],missingOcr:[]};
    }
    function evaluateEntry(entry){
     if(['queued','scanning','error','submitting','submitted'].includes(entry.status))return entry.status;
     let hasSplit=false,hasOcrIssue=false;
     const missCommon=new Set(),missPageRule=new Set(),missOcr=new Set();
     for(const ed of entry.editors){
      const payload=ed.read();
      if(ed.p.kind==='split'||payload.kind==='split'){hasSplit=true;continue}
      if(payload.kind==='unknown'){hasOcrIssue=true;missOcr.add('第 '+ed.p.page+' 页类型');continue}
      if(payload.kind==='invoice'){
       const data=payload.data,reqKeys=requiredInvoiceKeys(data.type);
       for(const k of reqKeys){
        if(!String(data[k]||'').trim()){hasOcrIssue=true;missOcr.add(cfg.labels[k]||k)}
       }
       for(const f of ruleFields){
        if(!f.required)continue;
        const target=cfg.mapping[f.key];
        if(target==='common'&&!payload.values[f.key])missCommon.add(f.label);
        if(target==='page'&&!payload.values[f.key])missPageRule.add(f.label);
       }
      }
     }
     entry.missingCommon=[...missCommon];
     entry.missingPageRule=[...missPageRule];
     entry.missingOcr=[...missOcr];
     entry.status=hasSplit?'split':hasOcrIssue?'check':(entry.missingCommon.length||entry.missingPageRule.length)?'missing':'ready';
     return entry.status;
    }
    function entryAmount(entry){
     return entry.editors.reduce((sum,ed)=>{
      const p=ed.read();
      if(p.kind!=='invoice')return sum;
      const n=Number(String(p.data.total||'').replace(/,/g,''));
      return sum+(Number.isFinite(n)?n:0);
     },0);
    }
    function entryInvoiceCount(entry){
     return entry.editors.filter(ed=>ed.read().kind==='invoice').length;
    }
    function detailHintText(item){
     if(item.message)return item.message;
     const prefix='共 '+item.editors.length+' 页 · ';
     if(item.status==='split')return prefix+'检测到同页多张发票，请先拆分为单页后重新上传';
     if(item.status==='missing'){
      const reqNames=[...item.missingCommon,...item.missingPageRule];
      return prefix+'票面已识别完整，请补填必填项：'+reqNames.join('、')+'（点击预览图可放大）';
     }
     if(item.status==='check'){
      const parts=[];
      if(item.missingOcr.length)parts.push('需核对票面字段：'+item.missingOcr.join('、'));
      const reqNames=[...item.missingCommon,...item.missingPageRule];
      if(reqNames.length)parts.push('另缺必填项：'+reqNames.join('、'));
      return prefix+(parts.length?parts.join('；'):'请核对高亮字段')+'（点击预览图可放大）';
     }
     return prefix+'票面与必填项已就绪，可直接上传（点击预览图可放大）';
    }
    function renderCommonStatus(){
     if(!commonBox)return;
     const pending=items.filter(x=>!['submitted','error'].includes(x.status));
     const missingLabels=[];
     for(const f of commonFields){
      const inp=globalCommon[f.key];
      const empty=!inp.value.trim();
      const needed=!!f.required&&empty&&(!pending.length||pending.some(x=>!x.editors.length||x.missingCommon.includes(f.label)));
      inp.classList.toggle('iv-missing-input',needed);
      if(needed)missingLabels.push(f.label);
     }
     commonBox.classList.toggle('has-missing',missingLabels.length>0);
     if(commonStatusPill){
      if(missingLabels.length){
       commonStatusPill.textContent='待填必填项：'+missingLabels.join('、');
       commonStatusPill.className='iv-pill iv-pill-req';
      }else if(commonFields.some(f=>f.required)){
       commonStatusPill.textContent='全局必填项已就绪';
       commonStatusPill.className='iv-pill iv-pill-ok';
      }else{
       commonStatusPill.textContent='全部为选填项';
       commonStatusPill.className='iv-pill iv-pill-accent';
      }
     }
    }
    function buildEditors(entry,found){
     entry.types=found.types||{};
     entry.editors=[];
     const labelKeys=orderedLabelKeys();
     for(const p of found.pages){
      const panel=el('div','','iv-page-editor');
      const kindWrap=el('div','','iv-page-kind-row');
      const kind=field(kindWrap,'第 '+p.page+' 页类型',p.kind,{'invoice':'发票',attachment:'附件',unknown:'待分类',split:'同页多票，请拆分'},'text',{req:true});
      panel.append(kindWrap);
      if(p.kind==='split')kind.disabled=true;
      const section=el('div','','iv-fields iv-fields-2col'),inputs={},values={};
      if(p.message)panel.append(msg(p.message));
      const initialReq=requiredInvoiceKeys(p.data.type);
      for(const k of labelKeys){
       const label=cfg.labels[k];
       inputs[k]=field(section,label,p.data[k]||'',k==='type'?found.types:null,'text',{req:initialReq.has(k),full:FULL_WIDTH_KEYS.has(k)});
      }
      const pageRuleInputs=[];
      for(const f of ruleFields){
       const target=cfg.mapping[f.key];
       if(target==='page'||target==='common'){
        const isPage=target==='page';
        const inp=field(section,f.label+(isPage?'':'（本页覆盖）'),'',null,'text',{
         req:isPage?!!f.required:false,
         placeholder:isPage?'请填写'+f.label:'留空沿用顶部全局「'+f.label+'」'
        });
        values[f.key]=inp;
        if(isPage&&f.required)pageRuleInputs.push(inp);
       }
      }
      function syncFieldStates(){
       const reqKeys=requiredInvoiceKeys(inputs.type?.value||p.data.type);
       for(const k of labelKeys){
        const inp=inputs[k];
        const isReq=reqKeys.has(k);
        setFieldReq(inp,isReq);
        inp.classList.toggle('iv-check',isReq&&!String(inp.value||'').trim());
       }
       for(const inp of pageRuleInputs){
        inp.classList.toggle('iv-missing-input',!inp.value.trim());
       }
      }
      for(const k of labelKeys){
       const onChange=()=>{syncFieldStates();refreshAllStates()};
       inputs[k].oninput=onChange;
       if(k==='type')inputs[k].onchange=onChange;
      }
      for(const inp of Object.values(values)){
       inp.oninput=()=>{syncFieldStates();refreshAllStates()};
      }
      panel.append(section);
      kind.onchange=()=>{
       section.hidden=kind.value!=='invoice';
       kind.classList.toggle('iv-check',kind.value==='unknown');
       syncFieldStates();
       refreshAllStates();
      };
      section.hidden=kind.value!=='invoice';
      kind.classList.toggle('iv-check',kind.value==='unknown');
      syncFieldStates();
      entry.editors.push({
       p,panel,
       read:()=>({
        kind:kind.value,
        data:Object.fromEntries(Object.entries(inputs).map(([k,v])=>[k,v.value])),
        values:Object.fromEntries(Object.entries(values).map(([k,v])=>[k,v.value.trim()||globalCommon[k]?.value.trim()||'']))
       }),
       firstMissingInput:()=>{
        if(kind.value==='unknown')return kind;
        if(kind.value==='invoice'){
         const reqKeys=requiredInvoiceKeys(inputs.type?.value||p.data.type);
         for(const k of labelKeys)if(reqKeys.has(k)&&!String(inputs[k].value||'').trim())return inputs[k];
         for(const inp of pageRuleInputs)if(!inp.value.trim())return inp;
        }
        return null;
       }
      });
     }
     entry.pageIndex=0;
     entry.status='ready';
     evaluateEntry(entry);
    }
    async function scanEntry(entry){
     if(!d.open||entry.removed)return;
     entry.status='scanning';entry.progress=5;entry.message='正在上传原件…';
     renderAll();
     const form=new win.FormData();
     form.append('file',entry.file);form.append('folder',folder);form.append('token',win.crypto.randomUUID());
     try{
      const job=await api.request('/api/invoices/scan/',{method:'POST',form});
      if(!d.open||entry.removed){await post('cancel',{job:job.job}).catch(()=>{});return}
      entry.job=job.job;entry.doc=job.doc;activeJobs.add(job.job);
      const found=await poll(d,job.job,j=>{
       entry.progress=j.progress||0;entry.message=j.message||'正在识别票面…';
       renderQueue();renderProgress();
       if(selectedId===entry.id)renderDetail();
      });
      activeJobs.delete(job.job);
      if(!found||!d.open||entry.removed)return;
      entry.progress=100;entry.message='';
      buildEditors(entry,found);
      if(!selectedId)selectedId=entry.id;
      renderAll();
     }catch(e){
      if(entry.job)activeJobs.delete(entry.job);
      entry.status='error';entry.message=e.message||'识别失败';
      renderAll();
     }
    }
    function pumpScans(){
     while(runningScans<MAX_CONCURRENCY){
      const next=items.find(x=>x.status==='queued');
      if(!next)break;
      runningScans++;
      scanEntry(next).finally(()=>{runningScans--;if(d.open)pumpScans()});
     }
    }
    function retryFailed(){
     for(const item of items){
      if(item.status==='error'||item.status==='submit_error'){
       if(item.status==='error'){item.status='queued';item.progress=0;item.message=''}
       else{item.message='';evaluateEntry(item)}
      }
     }
     renderAll();pumpScans();
    }
    function focusFirstMissingCommon(entries){
     const missing=[];
     let firstInp=null;
     for(const f of commonFields){
      if(!f.required)continue;
      if(entries.some(x=>x.missingCommon.includes(f.label))){
       missing.push(f.label);
       if(!firstInp)firstInp=globalCommon[f.key];
      }
     }
     if(!missing.length)return false;
     setAlert('请先填写顶部全局必填项：'+missing.join('、')+'（填完后即可直接上传）','missing-common');
     pulseInput(firstInp);
     return true;
    }
    function focusEntryIssue(entry){
     if(!entry)return;
     selectedId=entry.id;
     for(let i=0;i<entry.editors.length;i++){
      if(entry.editors[i].firstMissingInput()){entry.pageIndex=i;break}
     }
     renderCommonStatus();renderProgress();renderQueue();renderDetail(true);
     const target=entry.editors[entry.pageIndex]?.firstMissingInput();
     if(target)pulseInput(target);
    }
    async function submitSingle(entry,interactive=false){
     if(!entry.doc||!entry.editors.length)return false;
     if(interactive){
      evaluateEntry(entry);
      if(entry.status==='missing'&&entry.missingCommon.length&&focusFirstMissingCommon([entry])){
       renderCommonStatus();
       return false;
      }
      if(entry.status==='missing'||entry.status==='check'){
       const labels=[...entry.missingOcr,...entry.missingCommon,...entry.missingPageRule];
       setAlert('当前发票仍有待补填或核对项：'+(labels.join('、')||'请检查高亮字段'));
       focusEntryIssue(entry);
       return false;
      }
      if(entry.status==='split'){
       setAlert('检测到同页多张发票，请先拆分为单页后重新上传');
       return false;
      }
     }
     entry.status='submitting';entry.message='正在上传入库…';
     renderAll();
     try{
      const res=await post('submit',{doc:entry.doc,pages:entry.editors.map(e=>e.read())});
      entry.status='submitted';entry.submitResult=res;
      entry.message=res.state==='released'?'已入库 · '+res.name:'已提交待核验/审核 · '+res.name;
      submittedAny=true;
      renderAll();
      return true;
     }catch(e){
      entry.status='submit_error';entry.message=e.message||'上传失败';
      renderAll();
      return false;
     }
    }
    async function submitBatch(){
     if(submittingBatch)return;
     for(const item of items)if(['ready','missing','check','split','submit_error'].includes(item.status))evaluateEntry(item);
     renderCommonStatus();
     const readyTargets=items.filter(x=>x.status==='ready'&&x.doc);
     const unresolved=items.filter(x=>['missing','check','split','submit_error'].includes(x.status)&&x.doc);
     if(!readyTargets.length){
      if(!unresolved.length)return;
      if(focusFirstMissingCommon(unresolved))return;
      const first=unresolved.find(x=>x.status==='missing')||unresolved.find(x=>x.status==='check')||unresolved[0];
      const labels=[...(first.missingOcr||[]),...(first.missingCommon||[]),...(first.missingPageRule||[])];
      setAlert('暂无可直接上传的发票，请先完善「'+first.file.name+'」'+(labels.length?'（缺：'+labels.join('、')+'）':''));
      focusEntryIssue(first);
      return;
     }
     submittingBatch=true;
     renderProgress();
     let ok=0,fail=0;
     for(const entry of readyTargets){
      if(!d.open)break;
      const passed=await submitSingle(entry,false);
      if(passed)ok++;else fail++;
     }
     submittingBatch=false;
     const leftUnresolved=items.filter(x=>['missing','check','split','submit_error'].includes(x.status)&&x.doc);
     if(fail){
      setAlert('已完成批量上传：成功 '+ok+' 份，失败 '+fail+' 份（请点击左侧红标项修正后重新上传）');
     }else if(leftUnresolved.length){
      setAlert('已成功上传 '+ok+' 份可提交发票；另有 '+leftUnresolved.length+' 份待填必填项或需核对，已为您定位。');
      selectedId=leftUnresolved[0].id;
     }else{
      setAlert('');
     }
     if(ok)reload();
     renderAll();
    }
    function updateDetailHeader(){
     const item=items.find(x=>x.id===selectedId);
     if(!item||!detailSubtitleEl||!detailSubtitleEl.isConnected)return;
     detailSubtitleEl.textContent=detailHintText(item);
     detailSubtitleEl.className='iv-note'+(item.status==='missing'?' iv-missing-text':item.status==='check'?' iv-warn-text':item.status==='submit_error'?' iv-err-text':'');
    }
    function refreshAllStates(){
     for(const item of items)if(['ready','missing','check','split','submit_error'].includes(item.status))evaluateEntry(item);
     renderCommonStatus();
     renderProgress();
     renderQueue();
     updateDetailHeader();
    }
    const statusLabel={queued:'排队中',scanning:'识别中',ready:'可提交',missing:'待填必填项',check:'需核对',split:'待拆分',error:'识别失败',submitting:'上传中',submitted:'已提交',submit_error:'上传失败'};
    function counts(){
     const c={all:items.length,missing:0,check:0,ready:0,submitted:0,failed:0,scanning:0};
     for(const x of items){
      if(x.status==='missing')c.missing++;
      else if(x.status==='check'||x.status==='split')c.check++;
      else if(x.status==='ready')c.ready++;
      else if(x.status==='submitted')c.submitted++;
      else if(x.status==='error'||x.status==='submit_error')c.failed++;
      else if(x.status==='queued'||x.status==='scanning'||x.status==='submitting')c.scanning++;
     }
     return c;
    }
    function renderProgress(){
     const c=counts(),done=items.length-c.scanning;
     const pct=items.length?Math.round(done*100/items.length):0;
     progFill.style.width=pct+'%';
     progText.textContent='共 '+items.length+' 份发票 · 识别完成 '+done+'/'+items.length+
      '（可提交 '+c.ready+(c.missing?' · 待填必填项 '+c.missing:'')+' · 需核对 '+c.check+' · 已提交 '+c.submitted+(c.failed?' · 失败 '+c.failed:'')+'）';
     retryFailedBtn.hidden=!c.failed;
     const totalInv=items.reduce((s,x)=>s+entryInvoiceCount(x),0);
     const totalAmt=items.reduce((s,x)=>s+entryAmount(x),0);
     const readyCount=items.filter(x=>x.status==='ready'&&x.doc).length;
     const pendingCount=items.filter(x=>['ready','missing','check','submit_error'].includes(x.status)&&x.doc).length;
     const parts=['已识别 '+totalInv+' 张发票','票面合计 ¥'+totalAmt.toFixed(2),'可提交 '+readyCount+' 份'];
     if(c.missing)parts.push('待填必填项 '+c.missing+' 份');
     if(c.check)parts.push('需核对 '+c.check+' 份');
     summaryText.textContent=parts.join(' · ');
     if(submittingBatch){
      submitAllBtn.textContent='正在批量上传…';
     }else if(c.scanning>0){
      submitAllBtn.textContent='正在识别（'+done+'/'+items.length+'）…';
     }else if(readyCount>0){
      submitAllBtn.textContent='一键批量上传（'+readyCount+' 份）';
     }else if(c.missing>0){
      submitAllBtn.textContent='一键批量上传（待填必填 '+c.missing+' 份）';
     }else if(pendingCount>0){
      submitAllBtn.textContent='一键批量上传（需核对 '+pendingCount+' 份）';
     }else{
      submitAllBtn.textContent='暂无待上传发票';
     }
     const shouldDisable=submittingBatch||!pendingCount||c.scanning>0;
     submitAllBtn.dataset.lockDisabled=shouldDisable?'1':'';
     submitAllBtn.disabled=shouldDisable;
     myBtn.hidden=!submittedAny;
     doneBtn.hidden=!submittedAny;
    }
    function renderQueue(){
     const c=counts();
     filterBar.replaceChildren();
     [['all','全部',c.all],['missing','待填必填项',c.missing],['check','需核对',c.check],['ready','可提交',c.ready],['submitted','已提交',c.submitted],['failed','失败',c.failed]].forEach(([k,label,n])=>{
      const pill=el('button',label+' '+n,'iv-qfilter'+(activeFilter===k?' active':''));pill.type='button';
      pill.onclick=()=>{activeFilter=k;renderQueue()};
      filterBar.append(pill);
     });
     const filtered=items.filter(x=>{
      if(activeFilter==='all')return true;
      if(activeFilter==='missing')return x.status==='missing';
      if(activeFilter==='check')return x.status==='check'||x.status==='split';
      if(activeFilter==='ready')return x.status==='ready';
      if(activeFilter==='submitted')return x.status==='submitted';
      if(activeFilter==='failed')return x.status==='error'||x.status==='submit_error';
      return true;
     });
     queueList.replaceChildren();
     if(!filtered.length){queueList.append(msg('当前筛选下无文件'));return}
     filtered.forEach(item=>{
      const card=el('div','','iv-queue-item st-'+item.status+(item.id===selectedId?' active':''));
      card.onclick=()=>{selectedId=item.id;renderQueue();renderDetail()};
      const top=el('div','','iv-qi-top');
      top.append(el('span',item.file.name,'iv-qi-name'),el('span',statusLabel[item.status]+(item.status==='scanning'?' '+item.progress+'%':''),'iv-qi-badge'));
      const sub=el('div','','iv-qi-sub');
      if(item.editors.length){
       const amt=entryAmount(item),cnt=entryInvoiceCount(item);
       const base=item.editors.length+' 页 · '+cnt+' 张发票 · ¥'+amt.toFixed(2);
       if(item.message){
        sub.textContent=item.message;
       }else if(item.status==='missing'){
        const reqNames=[...item.missingCommon,...item.missingPageRule];
        sub.textContent=base+' · 缺：'+reqNames.join('、');
       }else if(item.status==='check'){
        const issues=[...item.missingOcr,...item.missingCommon,...item.missingPageRule];
        sub.textContent=issues.length?base+' · 核对：'+issues.join('、'):base;
       }else{
        sub.textContent=base;
       }
      }else{
       sub.textContent=item.message||formatBytes(item.file.size);
      }
      const ops=el('div','','iv-qi-ops');
      if(item.status==='error'){
       const rBtn=el('button','重试','iv-link-btn');rBtn.type='button';
       rBtn.onclick=e=>{e.stopPropagation();item.status='queued';item.progress=0;item.message='';renderAll();pumpScans()};
       ops.append(rBtn);
      }
      if(item.status!=='submitted'&&item.status!=='submitting'){
       const rm=el('button','移除','iv-link-btn');rm.type='button';
       rm.onclick=e=>{
        e.stopPropagation();item.removed=true;
        if(item.job){post('cancel',{job:item.job}).catch(()=>{});activeJobs.delete(item.job)}
        const idx=items.indexOf(item);if(idx>=0)items.splice(idx,1);
        if(selectedId===item.id)selectedId=items[0]?.id||null;
        renderAll();
       };
       ops.append(rm);
      }
      card.append(top,sub);if(ops.childElementCount)card.append(ops);
      queueList.append(card);
     });
    }
    function renderDetail(force=false){
     const item=items.find(x=>x.id===selectedId);
     if(!item){
      detailSubtitleEl=null;detailRenderedKey='';
      rightCol.replaceChildren(box(msg('请在左侧选择一份发票查看识别结果与原件预览。')));
      return;
     }
     if(item.status==='queued'||item.status==='scanning'){
      detailSubtitleEl=null;detailRenderedKey='';
      rightCol.replaceChildren(box(el('h3',item.file.name),msg((item.message||'正在排队等待识别…')+' · '+item.progress+'%')));
      return;
     }
     if(item.status==='error'){
      detailSubtitleEl=null;detailRenderedKey='';
      const b=box(el('h3',item.file.name),msg(item.message||'识别失败','iv-err-text'),
       btn('重新识别此文件',()=>{item.status='queued';item.progress=0;item.message='';renderAll();pumpScans()},true));
      rightCol.replaceChildren(b);return;
     }
     const nextKey=item.id+':'+item.doc+':'+(item.status==='submitted'||item.status==='submitting'?'ro':'rw');
     if(!force&&detailRenderedKey===nextKey&&detailSubtitleEl&&detailSubtitleEl.isConnected){
      updateDetailHeader();
      return;
     }
     const header=el('div','','iv-detail-head');
     const titleWrap=el('div','','iv-detail-title');
     detailSubtitleEl=msg(detailHintText(item));
     titleWrap.append(el('h3',item.file.name),detailSubtitleEl);
     updateDetailHeader();
     const actions=row();
     if(item.status!=='submitted'&&item.status!=='submitting'){
      actions.append(btn('重新识别',async()=>{
       if(item.job){await post('cancel',{job:item.job}).catch(()=>{});activeJobs.delete(item.job)}
       item.editors=[];item.doc=null;item.status='queued';item.progress=0;item.message='';
       renderAll();pumpScans();
      }),btn('单独提交此份',()=>submitSingle(item,true),true));
     }
     header.append(titleWrap,actions);
     const splitPreview=el('div','','iv-grid iv-batch-grid');
     const img=el('img','','iv-preview');
     img.alt='原件预览';img.onerror=()=>{img.alt='此格式暂不支持在线预览，请对照本地原件'};
     img.onclick=()=>img.classList.toggle('zoomed');
     const previewBox=box(img);previewBox.classList.add('iv-preview-box');
     const editorHost=box();editorHost.classList.add('iv-editor-box');
     splitPreview.append(previewBox,editorHost);
     const pager=el('div','','iv-detail-pager');
     const indicator=el('strong');
     function showPage(j){
      item.pageIndex=Math.min(item.editors.length-1,Math.max(0,j));
      indicator.textContent='第 '+(item.pageIndex+1)+' / '+item.editors.length+' 页';
      img.src=url('page',item.doc,item.pageIndex+1)+'&preview=1';
      editorHost.replaceChildren(item.editors[item.pageIndex].panel);
     }
     if(item.editors.length>1){
      pager.append(btn('上一页',()=>showPage(item.pageIndex-1)),indicator,btn('下一页',()=>showPage(item.pageIndex+1)));
     }
     detailRenderedKey=nextKey;
     rightCol.replaceChildren(header,splitPreview);
     if(pager.childElementCount)rightCol.append(pager);
     showPage(item.pageIndex);
    }
    function renderAll(){renderCommonStatus();renderProgress();renderQueue();renderDetail()}
    moreInput.onchange=()=>{
     const incoming=Array.from(moreInput.files||[]);moreInput.value='';
     const seen=new Set(items.map(x=>fileKey(x.file)));
     for(const f of incoming){
      const dot=f.name.lastIndexOf('.'),ext=dot>0?f.name.slice(dot).toLowerCase():'';
      if(!invoiceExts.has(ext)||seen.has(fileKey(f)))continue;
      seen.add(fileKey(f));items.push(createEntry(f));
     }
     if(!selectedId&&items.length)selectedId=items[0].id;
     renderAll();pumpScans();
    };
    for(const f of initialBatch)items.push(createEntry(f));
    if(items.length)selectedId=items[0].id;
    renderAll();pumpScans();
   }
   return true;
  }

  function offerAttachment(initialFiles,rule,ordinary){
   if(!policy)return false;
   const cfg=policy,folder=info.folder,ruleFields=rule?.fields||[];
   const ocrExts=new Set(['.pdf','.png','.jpg','.jpeg','.bmp']);
   const isOcrExt=f=>{
    const dot=(f.name||'').lastIndexOf('.');
    return dot>0&&ocrExts.has(f.name.slice(dot).toLowerCase());
   };
   const attFieldDefs=[
    ['amount','金额（匹配发票价税合计）',true],
    ['date','日期（匹配开票日期）',false],
    ['number','发票号码（直接匹配票号）',false],
    ['seller','销售方 / 商家名称',false],
    ['buyer','购买方名称',false],
    ['tax_id','税号（购/销方税号）',false],
   ];
   const d=popup('上传附件','iv-modal-compact');
   const draftDocs=new Set();
   let submittedAny=false;
   d.addEventListener('close',()=>{
    draftDocs.forEach(docId=>post('cancel',{doc:docId}).catch(()=>{}));
    if(submittedAny)reload();
   });
   const initList=Array.from(initialFiles||[]);
   let attMethod=initList.length&&initList.some(f=>!isOcrExt(f))?'manual':cfg.attachment_method||'ocr';
   const selectedFields=new Set(cfg.attachment_fields||['amount']);
   const fallbackTag=cfg.attachment_tag||'行程单',tagHint='留空默认「'+(rule?.separator||'—')+fallbackTag+'」';
   const fileList=[];
   const fileKey=f=>[f.name,f.size,f.lastModified].join(':');
   const setIntroAlert=text=>{
    const alert=d.querySelector('.iv-alert');
    if(alert)alert.textContent=text||'';
   };
   const appendFiles=(incoming,strictOcr)=>{
    let added=0,rejected=0;
    const seen=new Set(fileList.map(fileKey));
    for(const f of incoming||[]){
     if(strictOcr&&!isOcrExt(f)){rejected++;continue}
     if(seen.has(fileKey(f)))continue;
     seen.add(fileKey(f));fileList.push(f);added++;
    }
    if(rejected){
     setIntroAlert('已忽略 '+rejected+' 个不支持 OCR 的文件（附件 OCR 支持 PDF、PNG、JPG、BMP；如需上传其他格式请切换到「手动填写」）');
    }else if(added){
     setIntroAlert('');
    }
    return added;
   };
   appendFiles(initList,false);

   // Phase 1: Attachment upload chooser (OCR custom-field match or Manual fill)
   const stage=el('div','','iv-ocr-intro');
   const hero=el('div','','iv-hero');
   hero.append(
    el('span','上传附件 · 智能识别匹配发票','iv-hero-badge'),
    el('p','上传行程报销单、水单等附件时，可自定义选择 OCR 识别字段（默认金额）自动匹配同目录发票并继承票号等命名字段，或直接手动填写上传。','iv-hero-lead')
   );
   function makeChoiceCard(title,badgeText,desc,attrs,onClick){
    const card=el('button','','iv-choice-card');card.type='button';
    for(const [k,v] of Object.entries(attrs))card.setAttribute(k,v);
    const head=el('div','','iv-choice-card-head');
    head.append(el('strong',title),el('span',badgeText,'iv-choice-badge'));
    card.append(head,el('small',desc));
    card.onclick=onClick;
    return card;
   }
   const methodSection=el('div','','iv-upload-section');
   methodSection.append(el('div','1. 选择填写方式','iv-upload-section-title'));
   const methodChoices=el('div','','iv-upload-choices');
   const ocrCard=makeChoiceCard('OCR 识别并匹配发票','推荐','自定义识别金额、日期、商家等字段，自动匹配同目录发票并生成规范附件名',{'data-att-method':'ocr'},()=>{
    attMethod='ocr';renderStage();renderQueue();
   });
   const manualCard=makeChoiceCard('手动填写','任意格式','跳过 OCR 识别，支持目录允许的全部文件格式直接手工填报上传',{'data-att-method':'manual'},()=>{
    attMethod='manual';setIntroAlert('');renderStage();renderQueue();
   });
   methodChoices.append(ocrCard,manualCard);
   methodSection.append(methodChoices);

   const customSection=el('div','','iv-upload-section');
   customSection.append(el('div','2. 自定义附件 OCR 识别与匹配字段（可多选组合）','iv-upload-section-title'));
   const chipGrid=el('div','','iv-att-field-grid');
   attFieldDefs.forEach(([key,label,defOn])=>{
    const chip=el('label','','iv-att-chip');
    const cb=el('input');cb.type='checkbox';cb.value=key;cb.checked=selectedFields.has(key);
    cb.onchange=()=>{
     if(cb.checked)selectedFields.add(key);else selectedFields.delete(key);
     updateStartBtn();
    };
    chip.append(cb,el('span',label));
    chipGrid.append(chip);
   });
   const cfgGrid=el('div','','iv-att-config-grid');
   const kwInput=field(cfgGrid,'自定义提取关键词（选填，逗号分隔）',cfg.attachment_keywords||'',null,'text',{placeholder:'例如：实付金额, 行程人'});
   kwInput.setAttribute('data-att-keywords','1');
   const tagInput=field(cfgGrid,'附件后缀标签（'+tagHint+'）',cfg.attachment_tag||'',null,'text',{placeholder:'例如填「行程单」→「—行程单」'});
   tagInput.setAttribute('data-att-tag','1');
   customSection.append(chipGrid,cfgGrid);

   const picker=el('input');picker.type='file';picker.multiple=true;picker.hidden=true;
   const dropzone=el('div','','iv-dropzone');
   const dropTitle=el('strong','');
   const dropHint=el('span','','iv-dropzone-hint');
   dropzone.append(dropTitle,dropHint,picker);
   dropzone.tabIndex=0;dropzone.setAttribute('role','button');
   dropzone.onclick=()=>picker.click();
   dropzone.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();picker.click()}};
   ['dragenter','dragover'].forEach(ev=>dropzone.addEventListener(ev,e=>{e.preventDefault();dropzone.classList.add('active')}));
   ['dragleave','drop'].forEach(ev=>dropzone.addEventListener(ev,()=>dropzone.classList.remove('active')));
   dropzone.addEventListener('drop',e=>{
    e.preventDefault();
    if(e.dataTransfer?.files?.length){appendFiles(Array.from(e.dataTransfer.files),attMethod==='ocr');renderQueue()}
   });
   picker.onchange=()=>{if(picker.files?.length){appendFiles(Array.from(picker.files),attMethod==='ocr');picker.value='';renderQueue()}};

   const queueHeader=el('div','','iv-file-list-head');
   const queueCount=el('strong','');
   const clearAllBtn=el('button','清空清单','iv-link-btn');clearAllBtn.type='button';
   clearAllBtn.onclick=()=>{fileList.length=0;setIntroAlert('');renderQueue()};
   queueHeader.append(queueCount,clearAllBtn);
   const preList=el('div','','iv-file-list');

   const footer=el('div','','iv-modal-footer');
   const footHint=el('span','','iv-footer-hint');
   const cancelBtn=btn('取消',()=>d.close());
   const startBtn=btn('开始识别并匹配发票',async()=>{
    if(!fileList.length){
     setIntroAlert('请先添加至少一份附件文件');
     return;
    }
    if(attMethod==='manual'){
     if(ordinary){const chosen=[...fileList];d.close();ordinary(chosen);return}
     d.close();return;
    }
    if(!selectedFields.size){
     setIntroAlert('请至少勾选一个 OCR 识别匹配字段（例如「金额」）');
     return;
    }
    const invalidCount=fileList.filter(f=>!isOcrExt(f)).length;
    if(invalidCount){
     setIntroAlert('清单中有 '+invalidCount+' 个非 PDF/图片格式文件，请移除后再进行 OCR，或切换至「手动填写」。');
     return;
    }
    const keywords=kwInput.value.split(/[,，、;；]+/).map(s=>s.trim()).filter(Boolean).slice(0,8);
    const defaultTag=tagInput.value.trim()||fallbackTag;
    const chosenFields=Array.from(selectedFields);
    stage.remove();
    startAttachmentWorkbench([...fileList],chosenFields,keywords,defaultTag);
   },true);
   footer.append(footHint,row(cancelBtn,startBtn));

   function renderStage(){
    const isOcr=attMethod==='ocr';
    ocrCard.classList.toggle('is-active',isOcr);
    ocrCard.setAttribute('aria-pressed',String(isOcr));
    manualCard.classList.toggle('is-active',!isOcr);
    manualCard.setAttribute('aria-pressed',String(!isOcr));
    customSection.hidden=!isOcr;
    if(isOcr){
     picker.accept='.pdf,.png,.jpg,.jpeg,.bmp';
     dropTitle.textContent='点击选择或拖拽行程单 / 报销单等附件到此处';
     dropHint.textContent='支持批量上传 PDF、PNG、JPG、BMP，单份不超过 32 MB';
     footHint.textContent='系统将识别所选字段并自动匹配同目录发票；若同金额发票多于 1 张，将弹出提醒框供人工核对';
    }else{
     const allowed=rule&&Array.isArray(rule.allowed_extensions)&&rule.allowed_extensions.length?rule.allowed_extensions:[];
     picker.accept=allowed.length?allowed.map(x=>'.'+x).join(','):'';
     dropTitle.textContent='点击选择或拖拽任意附件文件到此处';
     dropHint.textContent=allowed.length?'当前目录规则允许格式：'+allowed.map(x=>x.toUpperCase()).join('、'):'支持目录允许的各类常见文件格式，下一步直接手动填写上传';
     footHint.textContent='将跳过 OCR 识别，进入手工填写上传表单';
    }
   }
   function updateStartBtn(){
    const n=fileList.length,isOcr=attMethod==='ocr';
    const invalidCount=isOcr?fileList.filter(f=>!isOcrExt(f)).length:0;
    if(invalidCount){
     setIntroAlert('清单中有 '+invalidCount+' 个非 PDF/图片格式文件，请移除后再进行 OCR，或切换至「手动填写」。');
    }
    if(isOcr){
     startBtn.textContent=n>1?'开始批量识别并匹配（共 '+n+' 份）':n===1?'开始识别并匹配发票':'请先添加附件文件';
     startBtn.disabled=!n||invalidCount>0||!selectedFields.size;
    }else{
     startBtn.textContent=n?'下一步 · 手动填写上传（共 '+n+' 份）':'请先添加附件文件';
     startBtn.disabled=!n||!ordinary;
    }
    startBtn.dataset.lockDisabled=startBtn.disabled?'1':'0';
   }
   function renderQueue(){
    const totalBytes=fileList.reduce((s,f)=>s+(f.size||0),0);
    const isOcr=attMethod==='ocr';
    queueCount.textContent=fileList.length?'已选 '+fileList.length+' 份附件 · 共 '+formatBytes(totalBytes):'暂未选择文件';
    clearAllBtn.hidden=!fileList.length;
    preList.hidden=!fileList.length;
    preList.replaceChildren();
    fileList.forEach((f,idx)=>{
     const bad=isOcr&&!isOcrExt(f);
     const item=el('div','','iv-file-row'+(bad?' is-invalid':''));
     const ext=(f.name.split('.').pop()||'').toUpperCase()||'FILE';
     const meta=el('div','','iv-file-meta');
     meta.append(el('span',bad?'非OCR格式 · '+ext:ext,'iv-ext-tag'+(bad?' is-invalid':'')),el('span',f.name,'iv-file-name'),el('small',formatBytes(f.size),'iv-file-size'));
     const rm=el('button','移除','iv-link-btn');rm.type='button';
     rm.onclick=()=>{
      fileList.splice(idx,1);
      if(!fileList.some(x=>!isOcrExt(x)))setIntroAlert('');
      renderQueue();
     };
     item.append(meta,rm);preList.append(item);
    });
    updateStartBtn();
   }
   renderStage();
   stage.append(hero,methodSection,customSection,dropzone,queueHeader,preList,footer);
   d.append(stage);
   renderQueue();

   // Phase 2: Attachment OCR & Same-Folder Invoice Matching Workbench
   function startAttachmentWorkbench(initialBatch,matchFields,keywords,defaultTag){
    d.classList.remove('iv-modal-compact');
    d.classList.add('iv-modal-batch');
    const titleEl=d.querySelector('h2');
    if(titleEl)titleEl.textContent='附件 OCR 识别与同目录发票匹配工作台';
    const wb=el('div','','iv-batch-wb');
    d.append(wb);

    const progBar=el('div','','iv-batch-progress');
    const progText=el('div','','iv-progress-text');
    const progTrack=el('div','','iv-progress-track'),progFill=el('div','','iv-progress-fill');
    progTrack.append(progFill);
    const reviewConflictBtn=btn('人工核对冲突项',()=>openAmbiguityModal(),true);reviewConflictBtn.hidden=true;
    progBar.append(row(progText,row(reviewConflictBtn)),progTrack);

    const split=el('div','','iv-batch-layout');
    const leftCol=el('div','','iv-batch-queue'),rightCol=el('div','','iv-batch-detail');
    const filterBar=el('div','','iv-queue-filters'),queueList=el('div','','iv-queue-list');
    leftCol.append(filterBar,queueList);
    split.append(leftCol,rightCol);

    const bottomBar=el('div','','iv-batch-footer');
    const summaryText=el('div','','iv-batch-summary');
    const doneBtn=btn('完成关闭',()=>d.close());doneBtn.hidden=true;
    const submitAllBtn=btn('一键批量上传附件',()=>submitAllAttachments(),true);
    bottomBar.append(summaryText,el('div','','iv-batch-actions'));
    bottomBar.lastChild.append(doneBtn,submitAllBtn);
    wb.append(progBar,split,bottomBar);

    const items=[];
    let nextId=1,selectedId=null,activeFilter='all',running=0,submitting=false,ambiguityPrompted=false;
    const MAX_CONC=2;

    function normMoney(v){
     const s=String(v||'').replace(/[,，¥￥元\s]/g,'').trim();
     const n=Number(s);
     return s&&Number.isFinite(n)?n.toFixed(2):'';
    }
    function normEnt(s){
     let out=String(s||'').replace(/[\s()（）·\-_]+/g,'').toLowerCase();
     for(const w of ['有限责任公司','股份有限公司','有限公司','科技有限公司','科技','公司','出行','打车'])out=out.split(w).join('');
     return out;
    }
    function recomputeMatches(entry){
     const cands=entry.folderInvoices||[];
     const ex=entry.extracted||{};
     const active=matchFields.filter(k=>String(ex[k]||'').trim());
     if(!active.length){
      entry.matchStatus='none';entry.matchedIds=[];return;
     }
     const hits=[];
     for(const inv of cands){
      let ok=true;
      for(const k of active){
       const val=String(ex[k]||'').trim();
       if(k==='amount'){
        const a1=normMoney(val),a2=normMoney(inv.total);
        if(!a1||!a2||a1!==a2){ok=false;break}
       }else if(k==='date'){
        const d1=val.replace(/\D/g,''),d2=String(inv.date||'').replace(/\D/g,'');
        if(!d1||!d2||d1!==d2){ok=false;break}
       }else if(k==='number'){
        if(!inv.number||val!==String(inv.number).trim()){ok=false;break}
       }else if(k==='tax_id'){
        const up=val.toUpperCase();
        if(up!==String(inv.buyer_tax||'').toUpperCase()&&up!==String(inv.seller_tax||'').toUpperCase()){ok=false;break}
       }else if(k==='seller'||k==='buyer'){
        const tgt=String(inv[k]||'');
        if(!tgt){ok=false;break}
        const n1=normEnt(val),n2=normEnt(tgt);
        const direct=tgt.toLowerCase().includes(val.toLowerCase())||val.toLowerCase().includes(tgt.toLowerCase());
        const fuzzy=n1.length>=2&&n2.length>=2&&(n1.includes(n2)||n2.includes(n1));
        if(!direct&&!fuzzy){ok=false;break}
       }
      }
      if(ok)hits.push(inv.id);
     }
     entry.matchedIds=hits;
     entry.matchStatus=hits.length===1?'unique':hits.length>1?'ambiguous':'none';
    }
    function applyInvoiceToRuleValues(entry,inv){
     entry.chosenInvoiceId=inv?inv.id:'';
     const fields=entry.rule?.fields||ruleFields;
     const map=entry.mapping||cfg.mapping||{};
     if(!inv){evaluateEntry(entry);return}
     for(const f of fields){
      const target=map[f.key]||'common';
      let val='';
      if(target!=='common'&&target!=='page'&&inv.fields&&inv.fields[target]){
       val=String(inv.fields[target]);
      }else if(inv.values&&inv.values[f.key]){
       val=String(inv.values[f.key]);
      }else if(target==='number'&&inv.number){
       val=inv.number;
      }else if(target==='date'&&inv.date){
       val=inv.date;
      }else if(target==='total'&&inv.total){
       val=inv.total;
      }
      if(val)entry.values[f.key]=val;
     }
     evaluateEntry(entry);
    }
    function composePreviewName(entry){
     const r=entry.rule||rule||{separator:'—',fields:ruleFields};
     const sep=r.separator||'—';
     const parts=[];
     for(const f of (r.fields||[])){
      const v=String(entry.values[f.key]||'').trim();
      if(v)parts.push(v);
      else if(f.required)parts.push('['+f.label+']');
     }
     let cleanTag=String(entry.tag||'').trim();
     while(sep&&cleanTag.startsWith(sep))cleanTag=cleanTag.slice(sep.length).trimStart();
     cleanTag=cleanTag.replace(/^[—\-_－·•\s]+/,'').replace(/[\\/:*?"<>|（）()\r\n\t]+/g,'').trim();
     while(sep&&cleanTag.endsWith(sep))cleanTag=cleanTag.slice(0,-sep.length).trimEnd();
     cleanTag=cleanTag.slice(0,20);
     const attSuffix=sep+(cleanTag||fallbackTag);
     const dot=(entry.file.name||'').lastIndexOf('.');
     const ext=dot>0?entry.file.name.slice(dot).toLowerCase():'.pdf';
     return (parts.join(sep)||'附件')+attSuffix+ext;
    }
    function evaluateEntry(entry){
     if(['queued','scanning','error','submitting','submitted'].includes(entry.status))return entry.status;
     const fields=entry.rule?.fields||ruleFields;
     const miss=[];
     for(const f of fields){
      if(f.required&&!String(entry.values[f.key]||'').trim())miss.push(f.label);
     }
     entry.missingFields=miss;
     if(entry.matchStatus==='ambiguous'&&!entry.chosenInvoiceId&&!entry.skipLink){
      entry.status='ambiguous';
     }else if(miss.length){
      entry.status='missing';
     }else if(entry.matchStatus==='none'&&!entry.chosenInvoiceId&&!entry.skipLink){
      entry.status='ready';
     }else{
      entry.status='ready';
     }
     return entry.status;
    }
    function openAmbiguityModal(targetEntries){
     const list=(targetEntries||items).filter(x=>x.matchStatus==='ambiguous'&&!x.chosenInvoiceId&&!x.skipLink&&x.status!=='submitted');
     if(!list.length)return;
     const md=popup('⚠️ 检测到同金额发票冲突，请人工核对','iv-modal-compact iv-ambiguity-modal');
     md.append(msg('以下 '+list.length+' 份附件在当前目录匹配到多张金额/字段一致的发票，无法唯一自动匹配，请人工核对后点选对应发票：'));
     const wrap=el('div','','iv-ambiguity-list');
     const picks=new Map();
     for(const entry of list){
      const group=el('div','','iv-ambiguity-group');
      group.dataset.attName=entry.file.name;
      const amtTxt=entry.extracted?.amount?'识别金额：¥'+entry.extracted.amount:'';
      const dateTxt=entry.extracted?.date?'日期：'+entry.extracted.date:'';
      group.append(
       el('strong','附件：'+entry.file.name),
       msg([amtTxt,dateTxt,'共 '+entry.matchedIds.length+' 张候选发票'].filter(Boolean).join(' · '))
      );
      const grid=el('div','','iv-candidate-grid');
      const radioName='ambig_'+entry.id+'_'+Math.random().toString(36).slice(2,7);
      const matchedCands=entry.folderInvoices.filter(inv=>entry.matchedIds.includes(inv.id));
      matchedCands.forEach((inv,idx)=>{
       const card=el('label','','iv-candidate-card');
       const radio=el('input');radio.type='radio';radio.name=radioName;radio.value=inv.id;
       if(idx===0){radio.checked=true;picks.set(entry.id,inv.id)}
       radio.onchange=()=>{if(radio.checked)picks.set(entry.id,inv.id)};
       const copy=el('div','','iv-candidate-copy');
       const byline=el('small','销售方：'+(inv.seller||'—')+' · 上传人：');
       byline.append(inv.person?cabinPerson(inv,doc):inv.owner||'—');
       copy.append(
        el('strong',inv.filename),
        el('small','发票号码：'+(inv.number||'—')+' · 价税合计：¥'+(inv.total||'—')+' · 开票日期：'+(inv.date||'—')),
        byline
       );
       card.append(radio,copy);
       grid.append(card);
      });
      const skipCard=el('label','','iv-candidate-card');
      const skipRadio=el('input');skipRadio.type='radio';skipRadio.name=radioName;skipRadio.value='__skip__';
      skipRadio.onchange=()=>{if(skipRadio.checked)picks.set(entry.id,'__skip__')};
      const skipCopy=el('div','','iv-candidate-copy');
      skipCopy.append(el('strong','暂不关联以上发票（作为独立附件手动填写）'),el('small','保留原识别结果，可在工作台手工调整命名字段'));
      skipCard.append(skipRadio,skipCopy);
      grid.append(skipCard);
      group.append(grid);
      wrap.append(group);
     }
     const confirmBtn=btn('确认所选匹配',()=>{
      for(const entry of list){
       const picked=picks.get(entry.id);
       if(picked==='__skip__'){
        entry.skipLink=true;entry.chosenInvoiceId='';evaluateEntry(entry);
       }else if(picked){
        const inv=entry.folderInvoices.find(x=>x.id===picked);
        entry.skipLink=false;
        applyInvoiceToRuleValues(entry,inv);
       }
      }
      md.close();
      renderAll();
     },true);
     const foot=el('div','','iv-modal-footer');
     foot.append(el('span','确认后将自动把所选发票的票号与规则字段回填到附件名称中','iv-footer-hint'),row(btn('稍后核对',()=>md.close()),confirmBtn));
     md.append(wrap,foot);
    }
    async function scanOne(entry){
     entry.status='scanning';renderAll();
     try{
      const form=new win.FormData();
      form.append('folder',folder);
      form.append('file',entry.file);
      form.append('match_fields',JSON.stringify(matchFields));
      form.append('keywords',JSON.stringify(keywords));
      const res=await api.request('/api/invoices/attachment_scan/',{method:'POST',form});
      if(!d.open)return;
      entry.doc=res.doc;draftDocs.add(res.doc);
      entry.previewUrl=res.preview_url;
      entry.extracted=res.extracted||{};
      entry.textPreview=res.text_preview||'';
      entry.message=res.message||'';
      entry.folderInvoices=res.folder_invoices||[];
      entry.rule=res.rule||rule;
      entry.mapping=res.mapping||cfg.mapping||{};
      entry.matchStatus=res.match_status||'none';
      entry.matchedIds=res.matched_ids||[];
      entry.status='parsed';
      if(entry.matchStatus==='unique'){
       const inv=entry.folderInvoices.find(x=>x.id===entry.matchedIds[0]);
       applyInvoiceToRuleValues(entry,inv);
      }else{
       evaluateEntry(entry);
      }
     }catch(err){
      entry.status='error';entry.message=err.message||'附件识别失败';
     }
     renderAll();
    }
    function pumpScans(){
     while(running<MAX_CONC){
      const next=items.find(x=>x.status==='queued');
      if(!next)break;
      running++;
      scanOne(next).finally(()=>{
       running--;
       pumpScans();
       if(running===0&&!items.some(x=>x.status==='queued'||x.status==='scanning')){
        const hasConflict=items.some(x=>x.status==='ambiguous');
        if(hasConflict&&!ambiguityPrompted&&d.open){
         ambiguityPrompted=true;
         openAmbiguityModal();
        }
       }
      });
     }
    }
    async function submitOne(entry){
     evaluateEntry(entry);
     if(entry.status!=='ready'||!entry.doc)return false;
     entry.status='submitting';renderAll();
     try{
      const res=await post('attachment_submit',{
       doc:entry.doc,
       matched_invoice_id:entry.chosenInvoiceId||'',
       values:entry.values,
       tag:entry.tag,
       extracted:entry.extracted,
      });
      draftDocs.delete(entry.doc);
      entry.status='submitted';
      entry.finalFilename=res.filename;
      submittedAny=true;
      renderAll();
      return true;
     }catch(err){
      entry.status='error';entry.message=err.message||'附件上传失败';
      renderAll();
      return false;
     }
    }
    async function submitAllAttachments(){
     if(submitting)return;
     const ambiguous=items.filter(x=>x.status==='ambiguous');
     if(ambiguous.length){
      openAmbiguityModal(ambiguous);
      return;
     }
     const readyList=items.filter(x=>x.status==='ready');
     if(!readyList.length)return;
     submitting=true;renderAll();
     try{
      for(const entry of readyList){
       if(!d.open)break;
       await submitOne(entry);
      }
     }finally{
      submitting=false;renderAll();
     }
    }
    function renderProgress(){
     const total=items.length;
     const done=items.filter(x=>!['queued','scanning'].includes(x.status)).length;
     const ambig=items.filter(x=>x.status==='ambiguous').length;
     const readyN=items.filter(x=>x.status==='ready').length;
     const subN=items.filter(x=>x.status==='submitted').length;
     progFill.style.width=(total?Math.round(done*100/total):0)+'%';
     progText.textContent='共 '+total+' 份附件 · 识别完成 '+done+'/'+total+'（可上传 '+readyN+' · 冲突待核对 '+ambig+' · 已上传 '+subN+'）';
     reviewConflictBtn.hidden=!ambig;
     reviewConflictBtn.textContent='人工核对冲突项（'+ambig+'）';
     summaryText.textContent='已匹配 '+items.filter(x=>!!x.chosenInvoiceId).length+' 份 · 冲突待核对 '+ambig+' 份 · 已上传 '+subN+' 份';
     submitAllBtn.disabled=submitting||(!readyN&&!ambig);
     submitAllBtn.dataset.lockDisabled=submitAllBtn.disabled?'1':'0';
     submitAllBtn.textContent=ambig?'先核对冲突项（'+ambig+' 份）':readyN?'一键批量上传附件（'+readyN+' 份）':'暂无可上传附件';
     doneBtn.hidden=subN===0;
    }
    function renderQueue(){
     const counts={
      all:items.length,
      ambiguous:items.filter(x=>x.status==='ambiguous').length,
      unmatched:items.filter(x=>x.matchStatus==='none'&&!x.chosenInvoiceId&&x.status!=='submitted').length,
      ready:items.filter(x=>x.status==='ready').length,
      submitted:items.filter(x=>x.status==='submitted').length,
     };
     filterBar.replaceChildren();
     for(const [k,label] of [['all','全部'],['ambiguous','冲突待核对'],['unmatched','未匹配'],['ready','可上传'],['submitted','已上传']]){
      const fb=el('button',label+' '+counts[k],'iv-qfilter'+(activeFilter===k?' active':''));fb.type='button';
      fb.onclick=()=>{activeFilter=k;renderQueue()};
      filterBar.append(fb);
     }
     const shown=items.filter(x=>{
      if(activeFilter==='all')return true;
      if(activeFilter==='unmatched')return x.matchStatus==='none'&&!x.chosenInvoiceId&&x.status!=='submitted';
      return x.status===activeFilter;
     });
     queueList.replaceChildren();
     for(const x of shown){
      const card=el('div','','iv-queue-item'+(x.id===selectedId?' active':''));
      const pillInfo=x.status==='submitted'?['已上传','iv-pill-ok']
       :x.status==='ambiguous'?['同金额冲突','iv-pill-warn']
       :x.status==='error'?['失败','iv-pill-warn']
       :x.status==='missing'?['待填必填项','iv-pill-req']
       :x.status==='scanning'||x.status==='queued'?['识别中…','iv-pill-accent']
       :x.chosenInvoiceId?['已匹配发票','iv-pill-ok']:['未匹配发票','iv-pill'];
      const top=el('div','','iv-qi-top');
      top.append(el('span',x.file.name,'iv-qi-name'),el('span',pillInfo[0],'iv-pill '+pillInfo[1]));
      const subParts=[];
      if(x.extracted?.amount)subParts.push('识别金额 ¥'+x.extracted.amount);
      if(x.chosenInvoiceId){
       const inv=(x.folderInvoices||[]).find(c=>c.id===x.chosenInvoiceId);
       if(inv)subParts.push('→ '+(inv.number||inv.filename));
      }else if(x.status==='ambiguous'){
       subParts.push(x.matchedIds.length+' 张同金额发票待核对');
      }
      card.append(top,el('small',subParts.join(' · ')||x.message||'等待识别','iv-note'));
      card.onclick=()=>{selectedId=x.id;renderQueue();renderDetail()};
      queueList.append(card);
     }
    }
    function renderDetail(){
     const entry=items.find(x=>x.id===selectedId)||items[0];
     if(!entry){rightCol.replaceChildren();return}
     rightCol.replaceChildren();
     const head=row(el('h3',entry.file.name));
     if(entry.status==='ready'){
      head.append(btn('单独上传此份',()=>submitOne(entry),true));
     }
     rightCol.append(head);
     if(entry.status==='queued'||entry.status==='scanning'){
      rightCol.append(box(msg('正在 OCR 识别附件并检索同目录发票…')));
      return;
     }
     if(entry.status==='error'){
      rightCol.append(box(msg(entry.message||'识别失败','iv-err-text')));
      return;
     }
     if(entry.status==='submitted'){
      rightCol.append(box(msg('已上传并入库：'+(entry.finalFilename||composePreviewName(entry)),'iv-feedback')));
      return;
     }
     const bodyGrid=el('div','','iv-grid');
     if(entry.previewUrl){
      const img=el('img','','iv-preview');img.src=entry.previewUrl;img.alt=entry.file.name;
      img.onclick=()=>img.classList.toggle('zoomed');
      const leftBox=box(img);
      if(entry.textPreview){
       const det=el('details');det.append(el('summary','查看 OCR 提取原文'),el('p',entry.textPreview,'iv-note'));
       leftBox.append(det);
      }
      bodyGrid.append(leftBox);
     }
     const rightStack=el('div','','iv-ocr-intro');
     // Section 1: Extracted custom fields + re-match
     const exBox=el('div','','iv-att-section');
     const exHead=el('div','','iv-att-section-head');
     exHead.append(el('strong','OCR 识别到的匹配字段'),btn('按当前值重新匹配',()=>{
      entry.skipLink=false;entry.chosenInvoiceId='';
      recomputeMatches(entry);
      if(entry.matchStatus==='unique'){
       const inv=entry.folderInvoices.find(x=>x.id===entry.matchedIds[0]);
       applyInvoiceToRuleValues(entry,inv);
      }else{
       evaluateEntry(entry);
      }
      renderAll();
      if(entry.matchStatus==='ambiguous')openAmbiguityModal([entry]);
     }));
     exBox.append(exHead);
     if(entry.message)exBox.append(msg(entry.message,'iv-warn-text'));
     const exGrid=el('div','','iv-fields iv-fields-2col');
     const fieldLabels=Object.fromEntries(attFieldDefs.map(([k,l])=>[k,l]));
     for(const k of matchFields){
      const inp=field(exGrid,fieldLabels[k]||k,entry.extracted[k]||'');
      inp.oninput=()=>{entry.extracted[k]=inp.value};
     }
     if(entry.extracted.custom&&Object.keys(entry.extracted.custom).length){
      for(const [kw,val] of Object.entries(entry.extracted.custom)){
       const inp=field(exGrid,'关键词 · '+kw,val||'');
       inp.oninput=()=>{entry.extracted.custom[kw]=inp.value};
      }
     }
     exBox.append(exGrid);
     if(entry.extracted.amounts&&entry.extracted.amounts.length>1){
      const chipsRow=el('div','','iv-amt-chips');
      chipsRow.append(el('small','识别到的候选金额：','iv-note'));
      entry.extracted.amounts.forEach(a=>{
       const c=el('button','¥'+a,'iv-amt-chip'+(entry.extracted.amount===a?' is-active':''));c.type='button';
       c.onclick=()=>{entry.extracted.amount=a;recomputeMatches(entry);if(entry.matchStatus==='unique'){applyInvoiceToRuleValues(entry,entry.folderInvoices.find(x=>x.id===entry.matchedIds[0]))}else{entry.chosenInvoiceId='';evaluateEntry(entry)}renderAll();if(entry.matchStatus==='ambiguous')openAmbiguityModal([entry])};
       chipsRow.append(c);
      });
      exBox.append(chipsRow);
     }
     rightStack.append(exBox);

     // Section 2: Matched same-folder invoice
     const matchBox=el('div','','iv-att-section');
     matchBox.append(el('strong','同目录发票匹配结果'));
     if(entry.status==='ambiguous'){
      const warn=el('div','','iv-ambiguity-banner');
      warn.append(el('span','⚠️ 识别金额与同目录 '+entry.matchedIds.length+' 张发票一致，请人工核对选择归属发票。'),btn('立即人工核对',()=>openAmbiguityModal([entry]),true));
      matchBox.append(warn);
     }else if(entry.matchStatus==='none'&&!entry.chosenInvoiceId){
      matchBox.append(msg('当前目录未找到完全匹配的发票，可修改上方识别值重新匹配，或直接从下方下拉框手动指定关联发票 / 留空作为独立附件。','iv-warn-text'));
     }
     const invChoices={'':'不关联发票（作为独立附件）'};
     for(const inv of (entry.folderInvoices||[])){
      invChoices[inv.id]=inv.filename+' · '+(inv.number||'无票号')+' · ¥'+(inv.total||'—')+(inv.seller?' · '+inv.seller:'');
     }
     const invSelect=field(matchBox,'关联同目录发票',entry.chosenInvoiceId||'',invChoices);
     invSelect.onchange=()=>{
      entry.skipLink=!invSelect.value;
      const inv=(entry.folderInvoices||[]).find(x=>x.id===invSelect.value)||null;
      applyInvoiceToRuleValues(entry,inv);
      renderAll();
     };
     matchBox.append(invSelect._fieldGroup);
     rightStack.append(matchBox);

     // Section 3: Attachment naming preview & editable rule fields
     const nameBox=el('div','','iv-att-section');
     const previewEl=el('div','','iv-name-preview');
     const previewTitle=el('strong','最终附件文件名预览');
     const previewVal=el('span',composePreviewName(entry));
     previewEl.append(previewTitle,previewVal);
     nameBox.append(previewEl);
     const ruleGrid=el('div','','iv-fields iv-fields-2col');
     for(const f of (entry.rule?.fields||ruleFields)){
      const inp=field(ruleGrid,f.label,entry.values[f.key]||'',null,'text',{req:!!f.required});
      inp.oninput=()=>{
       entry.values[f.key]=inp.value;
       evaluateEntry(entry);
       previewVal.textContent=composePreviewName(entry);
       renderProgress();renderQueue();
      };
     }
     const tagInp=field(ruleGrid,'附件后缀标签',entry.tag||'',null,'text',{req:false,placeholder:tagHint});
     tagInp.oninput=()=>{
      entry.tag=tagInp.value;
      previewVal.textContent=composePreviewName(entry);
     };
     nameBox.append(ruleGrid);
     rightStack.append(nameBox);
     bodyGrid.append(rightStack);
     rightCol.append(bodyGrid);
    }
    function renderAll(){renderProgress();renderQueue();renderDetail()}
    for(const f of initialBatch){
     items.push({
      id:nextId++,file:f,status:'queued',doc:null,previewUrl:'',extracted:{},textPreview:'',message:'',
      folderInvoices:[],rule:rule,mapping:cfg.mapping||{},matchStatus:'none',matchedIds:[],
      chosenInvoiceId:'',skipLink:false,values:{},tag:defaultTag,missingFields:[],finalFilename:''
     });
    }
    if(items.length)selectedId=items[0].id;
    renderAll();
    pumpScans();
   }
   return true;
  }

  function offerDrop(files,rule,ordinary){
   if(!policy)return false;
   const list=Array.from(files||[]);
   if(!list.length)return false;
   const invExts=new Set(['.pdf','.ofd','.png','.jpg','.jpeg','.bmp']);
   const allInv=list.every(f=>{const dot=(f.name||'').lastIndexOf('.');return dot>0&&invExts.has(f.name.slice(dot).toLowerCase())});
   const md=popup('选择上传方式','iv-modal-compact');
   md.append(msg('已拖入 '+list.length+' 个文件，请选择本次上传类型：'));
   const acts=el('div','','iv-upload-choices');
   const invBtn=el('button','','iv-choice-card'+(allInv?' is-active':''));invBtn.type='button';
   invBtn.setAttribute('data-drop-choice','invoice');
   invBtn.append(el('strong','作为发票上传'),el('small','进入「上传发票」窗口（支持发票 OCR 识别或手动填写）'));
   invBtn.onclick=()=>{md.close();offerInvoice(list,rule,ordinary)};
   const attBtn=el('button','','iv-choice-card'+(!allInv?' is-active':''));attBtn.type='button';
   attBtn.setAttribute('data-drop-choice','attachment');
   attBtn.append(el('strong','作为附件上传'),el('small','进入「上传附件」窗口（支持自定义字段 OCR 匹配同目录发票或手动填写）'));
   attBtn.onclick=()=>{md.close();offerAttachment(list,rule,ordinary)};
   acts.append(invBtn,attBtn);
   md.append(acts);
   return true;
  }
  return {attach,watch,reset,offer:offerDrop,offerInvoice,offerAttachment,sync,hasPolicy:()=>!!(info.folder&&policy)};
 }


 function createInvoiceFolderTree(options){
  let folders=Array.isArray(options.folders)?options.folders.slice():[];
  let selectedId=options.selectedId||'';
  const allowAll=!!options.allowAll;
  const checkable=!!options.checkable;
  const onSelect=options.onSelect||(()=>{});
  const onApply=options.onApply||null;
  const state=options.state||{expanded:new Set(),activeLib:'',statusFilter:'all',searchText:''};
  const draft=new Map();
  let applyBusy=false;
  const root=el('div','','iv-tree-panel');
  const summaryBox=el('div','','iv-tree-summary');
  const summaryTitle=el('strong',options.title||'发票规则目录树');
  const summaryMeta=el('div','','iv-tree-summary-meta');
  const summaryStats=el('small','');
  const pendingBadge=el('span','','admin-rule-manage-pending');pendingBadge.hidden=true;
  const applyStatus=el('small','','admin-rule-manage-copy-note');applyStatus.hidden=true;
  summaryMeta.append(summaryStats,pendingBadge,applyStatus);
  summaryBox.append(summaryTitle,summaryMeta);
  const libBar=el('div','','iv-tree-libs');
  const filterRow=el('div','','iv-tree-filter-row');
  const searchInput=el('input');searchInput.type='search';searchInput.placeholder='搜索文件夹名称或路径';
  searchInput.setAttribute('aria-label','搜索文件夹');searchInput.value=state.searchText||'';
  const scopeSelect=el('select');scopeSelect.setAttribute('aria-label','按发票规则状态筛选');
  [['all','全部文件夹'],['active','已生效发票规则'],['inactive','未生效发票规则']].forEach(([v,label])=>{
   const opt=el('option',label);opt.value=v;scopeSelect.append(opt);
  });
  scopeSelect.value=state.statusFilter||'all';
  const treeOps=el('div','','iv-tree-ops');
  const expandAllBtn=btn('全部展开',()=>{
   for(const f of folders){
    if((!state.activeLib||f.library===state.activeLib)&&childrenByParent.has(f.id))state.expanded.add(f.id);
   }
   render();
  });
  const collapseAllBtn=btn('全部收起',()=>{
   for(const f of folders){
    if(!state.activeLib||f.library===state.activeLib)state.expanded.delete(f.id);
   }
   render();
  });
  const applyBtn=checkable?btn('应用规则',async()=>{
   if(!onApply||applyBusy)return;
   const preview=computePreview();
   const plan=collectPlan(preview.map);
   if(!plan.apply_ids.length&&!plan.disable_ids.length&&!plan.clear_ids.length){
    applyStatus.textContent='请先勾选需要应用发票规则的文件夹';
    applyStatus.hidden=false;
    return;
   }
   applyBusy=true;applyBtn.disabled=true;applyBtn.textContent='应用中…';
   applyStatus.hidden=true;
   try{
    const msgText=await onApply(plan,preview);
    if(msgText){applyStatus.textContent=msgText;applyStatus.hidden=false}
   }catch(err){
    applyStatus.textContent=err&&err.message?err.message:'应用规则失败';
    applyStatus.hidden=false;
   }finally{
    applyBusy=false;applyBtn.disabled=false;applyBtn.textContent='应用规则';
   }
  },true):null;
  treeOps.append(expandAllBtn,collapseAllBtn);
  if(applyBtn)treeOps.append(applyBtn);
  filterRow.append(searchInput,scopeSelect,treeOps);
  const treeBox=el('div','','iv-tree-list');
  root.append(summaryBox,libBar,filterRow,treeBox);

  let folderById=new Map(),childrenByParent=new Map(),hasNested=false;
  function origModeOf(f){
   if(f.policy_status==='direct')return 'direct';
   if(f.policy_status==='disabled')return 'disabled';
   return 'inherit';
  }
  function resetDraft(){
   draft.clear();
   folders.forEach(f=>draft.set(f.id,{mode:origModeOf(f)}));
  }
  function rebuildIndex(){
   folderById=new Map();childrenByParent=new Map();
   folders.forEach(f=>folderById.set(f.id,f));
   folders.forEach(f=>{
    if(f.parent_id&&folderById.has(f.parent_id)){
     let kids=childrenByParent.get(f.parent_id);
     if(!kids){kids=[];childrenByParent.set(f.parent_id,kids)}
     kids.push(f.id);
    }
   });
   hasNested=childrenByParent.size>0;
  }
  function visualDepth(f){
   let d=0,cur=f;const seen=new Set();
   while(cur&&cur.parent_id&&folderById.has(cur.parent_id)&&!seen.has(cur.parent_id)){
    seen.add(cur.parent_id);d++;cur=folderById.get(cur.parent_id);
   }
   return d;
  }
  function expandAncestors(id){
   let cur=id&&folderById.get(id);
   const seen=new Set();
   while(cur&&cur.parent_id&&folderById.has(cur.parent_id)&&!seen.has(cur.parent_id)){
    seen.add(cur.parent_id);
    state.expanded.add(cur.parent_id);
    cur=folderById.get(cur.parent_id);
   }
  }
  function computePreview(){
   const result=new Map();
   let directCount=0,inheritedCount=0,addCount=0,removeCount=0;
   for(const f of folders){
    const parentState=f.parent_id&&folderById.has(f.parent_id)?result.get(f.parent_id):null;
    const parentEff=parentState&&parentState.checked?parentState.eff:null;
    const origMode=origModeOf(f);
    const d=checkable?(draft.get(f.id)||{mode:origMode}):{mode:origMode};
    let eff,checked;
    if(checkable){
     if(d.mode==='direct'){
      eff={status:'direct',sourceId:f.id,sourceName:f.name};checked=true;
     }else if(d.mode==='disabled'){
      eff={status:parentEff?'disabled':'none',sourceId:f.id,sourceName:f.name};checked=false;
     }else if(parentEff){
      eff={status:'inherited',sourceId:parentEff.sourceId,sourceName:parentEff.sourceName};checked=true;
     }else{
      eff={status:'none',sourceId:'',sourceName:''};checked=false;
     }
    }else{
     eff={status:f.policy_status||'none',sourceId:'',sourceName:f.policy_source_name||f.name};
     checked=!!f.effective_active;
    }
    if(eff.status==='direct')directCount++;
    else if(eff.status==='inherited')inheritedCount++;
    const changed=checkable&&d.mode!==origMode;
    const rowChanged=checkable&&(changed||(!!f.effective_active!==checked));
    if(changed){
     if(checked)addCount++;
     else removeCount++;
    }
    result.set(f.id,{eff,parentEff,checked,changed,rowChanged,draft:d,origMode});
   }
   const desc=new Map();
   for(let i=folders.length-1;i>=0;i--){
    const f=folders[i],kids=childrenByParent.get(f.id)||[];
    let total=0,active=0,chCount=0;
    for(const cid of kids){
     const cs=result.get(cid),cd=desc.get(cid)||{total:0,active:0,changed:0};
     total+=1+cd.total;
     active+=(cs&&cs.checked?1:0)+cd.active;
     chCount+=(cs&&cs.rowChanged?1:0)+cd.changed;
    }
    desc.set(f.id,{total,active,changed:chCount});
   }
   return {map:result,desc,directCount,inheritedCount,addCount,removeCount};
  }
  function collectPlan(pmap){
   const apply_ids=[],disable_ids=[],clear_ids=[];
   for(const f of folders){
    const st=pmap.get(f.id),d=st.draft,origMode=st.origMode;
    if(st.eff.status==='direct'){
     apply_ids.push(f.id);
    }else if(st.eff.status==='disabled'){
     if(origMode!=='disabled')disable_ids.push(f.id);
    }else if(d.mode==='inherit'&&(origMode==='direct'||origMode==='disabled'||f.own_policy)){
     clear_ids.push(f.id);
    }
   }
   return {apply_ids,disable_ids,clear_ids};
  }
  function toggleFolder(f,wantChecked,pmap){
   const st=pmap.get(f.id),parentActive=!!st.parentEff,origMode=st.origMode;
   if(wantChecked){
    if(parentActive){
     draft.set(f.id,{mode:origMode==='direct'?'direct':'inherit'});
    }else{
     draft.set(f.id,{mode:'direct'});
    }
   }else{
    if(parentActive){
     draft.set(f.id,{mode:'disabled'});
    }else{
     draft.set(f.id,{mode:'inherit'});
    }
   }
  }
  function describePill(f,st){
   if(checkable&&st){
    const eff=st.eff,d=st.draft,origActive=!!f.effective_active;
    if(st.changed){
     if(d.mode==='direct')return {text:'将应用发票规则',cls:'is-apply'};
     if(d.mode==='inherit'&&st.origMode==='disabled'&&st.checked)return {text:'将恢复继承',cls:'is-apply'};
     if(d.mode==='disabled'&&st.parentEff)return {text:'将排除（禁用继承）',cls:'is-remove'};
     return {text:'将取消发票规则',cls:'is-remove'};
    }
    if(origActive&&!st.checked)return {text:'随上级取消',cls:'is-remove'};
    if(!origActive&&st.checked&&eff.status==='inherited')return {text:'将继承自「'+eff.sourceName+'」',cls:'is-apply'};
    if(eff.status==='direct')return {text:f.effective_verify?'直接配置 · 核验':'直接配置 · OCR',cls:'is-direct'};
    if(eff.status==='inherited')return {text:'继承自「'+(eff.sourceName||'上级')+'」',cls:'is-inherited'};
    if(eff.status==='disabled')return {text:'已禁用',cls:'is-disabled'};
    return {text:'未配置',cls:'is-none'};
   }
   if(f.policy_status==='direct'){
    return {text:f.effective_verify?'直接配置 · 核验':'直接配置 · OCR',cls:'is-direct'};
   }
   if(f.policy_status==='inherited'){
    return {text:'继承自「'+(f.policy_source_name||'上级')+'」',cls:'is-inherited'};
   }
   if(f.policy_status==='disabled'){
    return {text:'已禁用',cls:'is-disabled'};
   }
   return {text:'未配置',cls:'is-none'};
  }
  function render(focusKey){
   rebuildIndex();
   const preview=computePreview(),pmap=preview.map,dmap=preview.desc;
   const libOrder=[],libStats=new Map();
   for(const f of folders){
    let info=libStats.get(f.library);
    if(!info){info={id:f.library,name:f.library_name||f.library,total:0,active:0};libStats.set(f.library,info);libOrder.push(info)}
    info.total++;
    if(pmap.get(f.id).checked)info.active++;
   }
   const totalSuffix=checkable?' 个规则文件夹':' 个';
   summaryStats.textContent='当前生效 '+(preview.directCount+preview.inheritedCount)+' 个文件夹（直接配置 '+preview.directCount+' 个，继承 '+preview.inheritedCount+' 个 / 共 '+folders.length+totalSuffix+'）';
   if(checkable&&(preview.addCount||preview.removeCount)){
    const parts=[];
    if(preview.addCount)parts.push('+'+preview.addCount+' 启用');
    if(preview.removeCount)parts.push('-'+preview.removeCount+' 取消');
    pendingBadge.textContent='待应用：'+parts.join(' · ');
    pendingBadge.hidden=false;
   }else{
    pendingBadge.hidden=true;
   }
   libBar.replaceChildren();
   const allChip=el('button','全部栏目 ('+folders.length+')','iv-tree-chip');allChip.type='button';
   allChip.setAttribute('aria-pressed',String(state.activeLib===''));
   allChip.onclick=()=>{state.activeLib='';render()};
   libBar.append(allChip);
   for(const lib of libOrder){
    const label=lib.name+' ('+(lib.active?lib.active+'/':'')+lib.total+')';
    const chip=el('button',label,'iv-tree-chip');chip.type='button';
    chip.setAttribute('aria-pressed',String(state.activeLib===lib.id));
    chip.onclick=()=>{state.activeLib=lib.id;render()};
    libBar.append(chip);
   }
   const kw=(state.searchText||'').trim().toLowerCase(),isFlat=!!(kw||state.statusFilter!=='all');
   expandAllBtn.hidden=!hasNested;
   collapseAllBtn.hidden=!hasNested;
   treeOps.hidden=!hasNested&&!checkable;
   if(hasNested){
    const scopeParents=folders.filter(f=>(!state.activeLib||f.library===state.activeLib)&&childrenByParent.has(f.id));
    expandAllBtn.disabled=isFlat||!scopeParents.length||scopeParents.every(f=>state.expanded.has(f.id));
    collapseAllBtn.disabled=isFlat||!scopeParents.some(f=>state.expanded.has(f.id));
   }
   treeBox.replaceChildren();
   if(allowAll){
    const allRow=el('div','','iv-tree-row is-all-row'+(selectedId===''?' is-selected':''));
    const allBtn=el('button','','iv-tree-select-btn');allBtn.type='button';
    if(selectedId==='')allBtn.setAttribute('aria-current','true');
    allBtn.append(el('strong','全部授权目录'),el('small','不限所在目录，汇总查看全部授权范围内的发票记录'));
    allBtn.onclick=()=>{selectedId='';render();onSelect(null)};
    allRow.append(allBtn,el('span',selectedId===''?'当前筛选':'可选','admin-rule-manage-pill '+(selectedId===''?'is-direct':'is-none')));
    treeBox.append(allRow);
   }
   if(!folders.length){
    treeBox.append(msg(options.emptyText||'当前暂无获授权的目录。'));
    return;
   }
   let visible;
   if(isFlat){
    visible=folders.filter(f=>{
     if(state.activeLib&&f.library!==state.activeLib)return false;
     const checked=pmap.get(f.id).checked;
     if(state.statusFilter==='active'&&!checked)return false;
     if(state.statusFilter==='inactive'&&checked)return false;
     if(kw&&f.name.toLowerCase().indexOf(kw)<0&&(f.path||'').toLowerCase().indexOf(kw)<0&&(f.library_name||'').toLowerCase().indexOf(kw)<0&&(f.folder_rule_name||'').toLowerCase().indexOf(kw)<0)return false;
     return true;
    });
   }else{
    const shownIds=new Set();
    visible=folders.filter(f=>{
     if(state.activeLib&&f.library!==state.activeLib)return false;
     const isRoot=!f.parent_id||!folderById.has(f.parent_id);
     const showRow=isRoot||(shownIds.has(f.parent_id)&&state.expanded.has(f.parent_id));
     if(showRow)shownIds.add(f.id);
     return showRow;
    });
   }
   if(!visible.length){
    treeBox.append(msg('当前筛选条件下没有匹配的文件夹。'));
    return;
   }
   let lastLib='',focusTarget=null;
   const showToggleCol=!isFlat&&hasNested;
   for(const f of visible){
    if(f.library!==lastLib){
     lastLib=f.library;
     treeBox.append(el('div',f.library_name||f.library,'admin-rule-manage-group'));
    }
    const kids=childrenByParent.get(f.id)||[],hasKids=kids.length>0,isOpen=hasKids&&state.expanded.has(f.id);
    const st=pmap.get(f.id),dInfo=dmap.get(f.id)||{total:0,active:0,changed:0};
    const isSel=selectedId===f.id;
    const depthVal=isFlat?0:visualDepth(f);
    const rowCls='iv-tree-row'+(showToggleCol?'':' is-flat')+(checkable?' is-checkable':'')+(st.rowChanged?' is-changed':'')+(isSel?' is-selected':'');
    const rowEl=el('div','',rowCls);
    rowEl.dataset.folderId=f.id;
    rowEl.style.setProperty('--depth',String(depthVal));
    if(showToggleCol){
     if(hasKids){
      const toggleBtn=el('button','▸','admin-rule-manage-toggle'+(isOpen?' is-open':''));toggleBtn.type='button';
      toggleBtn.setAttribute('aria-expanded',String(isOpen));
      toggleBtn.setAttribute('aria-label',(isOpen?'收起子文件夹：':'展开子文件夹：')+(f.short_path||f.name));
      toggleBtn.onclick=()=>{
       if(state.expanded.has(f.id))state.expanded.delete(f.id);else state.expanded.add(f.id);
       render('toggle:'+f.id);
      };
      if(focusKey==='toggle:'+f.id)focusTarget=toggleBtn;
      rowEl.append(toggleBtn);
     }else{
      const spacer=el('span','','admin-rule-manage-toggle-spacer');
      spacer.setAttribute('aria-hidden','true');
      rowEl.append(spacer);
     }
    }
    if(checkable){
     const cb=el('input','','iv-tree-check');cb.type='checkbox';cb.checked=st.checked;
     cb.setAttribute('aria-label',(st.checked?'取消发票规则：':'应用发票规则：')+(f.short_path||f.name));
     cb.onchange=()=>{applyStatus.hidden=true;toggleFolder(f,cb.checked,pmap);render('check:'+f.id)};
     if(focusKey==='check:'+f.id)focusTarget=cb;
     rowEl.append(cb);
    }
    const selectBtn=el('button','','iv-tree-select-btn');selectBtn.type='button';
    if(isSel)selectBtn.setAttribute('aria-current','true');
    const metaParts=[];
    if((isFlat||depthVal===0)&&f.parent_path)metaParts.push(f.parent_path);
    if(checkable&&f.folder_rule_name)metaParts.push('规则：'+f.folder_rule_name);
    if(hasKids&&!isOpen&&!isFlat){
     if(dInfo.total>kids.length)metaParts.push(kids.length+' 个直接子夹 / 共 '+dInfo.total+' 个下级');
     else metaParts.push(kids.length+' 个子夹');
     if(st.checked&&dInfo.active<dInfo.total)metaParts.push('下级未生效 '+(dInfo.total-dInfo.active)+' 个');
     else if(!st.checked&&dInfo.active>0)metaParts.push('含 '+dInfo.active+' 个下级生效');
     if(dInfo.changed>0)metaParts.push('含 '+dInfo.changed+' 处待应用');
    }else if(f.child_folder_count&&!checkable){
     metaParts.push(f.child_folder_count+' 个子夹');
    }
    metaParts.push((f.file_count||0)+' 个文件');
    selectBtn.append(el('strong',f.name),el('small',metaParts.join(' · ')));
    selectBtn.onclick=()=>{selectedId=f.id;render('select:'+f.id);onSelect(f)};
    if(focusKey==='select:'+f.id)focusTarget=selectBtn;
    const pill=describePill(f,st);
    rowEl.append(selectBtn,el('span',pill.text,'admin-rule-manage-pill '+pill.cls));
    treeBox.append(rowEl);
   }
   if(focusTarget)focusTarget.focus({preventScroll:true});
  }
  searchInput.addEventListener('input',()=>{state.searchText=searchInput.value;render()});
  scopeSelect.addEventListener('change',()=>{state.statusFilter=scopeSelect.value;render()});
  rebuildIndex();
  if(checkable)resetDraft();
  if(selectedId)expandAncestors(selectedId);
  render();
  return {
   element:root,
   setSelected(id){selectedId=id||'';if(selectedId)expandAncestors(selectedId);render()},
   update(nextFolders,nextSelected){
    folders=Array.isArray(nextFolders)?nextFolders.slice():[];
    if(nextSelected!==undefined)selectedId=nextSelected||'';
    rebuildIndex();
    if(checkable)resetDraft();
    if(selectedId)expandAncestors(selectedId);
    render();
   }
  };
 }


 async function settings(host,id,all,onChanged){
  all=all||await post('folders');
  const folder=all.folders.find(f=>f.id===id);
  if(!folder)throw Error('当前目录尚未授权');
  const data=await post('policy',{folder:id}),o=data.options,fields={},wrap=box(el('h3',folder.path));
  host.append(wrap);
  const publication=data.can_publish?field(box(el('h3','投稿、资料与演示文件')),'普通用户上传后',data.publication,{inherit:'继承上级（'+(data.inherited_publication==='direct'?'直接发布':'需要审核')+'）',manual:'需要投稿审核',direct:'免审核 · 直接发布'}):null;
  if(publication)wrap.append(publication.closest('.iv-box'));

  const canOcr=folder.caps.includes('invoice_ocr');
  const canVerify=folder.caps.includes('invoice_verify');
  const canInvoice=canOcr||canVerify;
  const maps={},presetChecks=[];
  if(canInvoice){
   const invHeader=el('div','','iv-rule-intro');
   invHeader.append(el('h3','发票识别与核验'),
    msg((data.inherited?'当前规则继承自上级目录。':'当前目录已独立配置发票规则。')+'子目录默认继承，修改后点击左侧「应用规则」批量生效，或点击底部「保存规则」单独保存本目录。'));
   wrap.append(invHeader);

   // Group 1: Checkboxes (toggles) grouped together
   const toggleGroup=el('section','','iv-rule-group');
   toggleGroup.append(el('h4','功能开关（勾选控制）'),msg('集中控制识别、百度云端补充、强制核验与人工审核开关。'));
   const toggleGrid=el('div','','iv-toggle-grid');
   const addToggle=(k,label)=>{fields[k]=field(toggleGrid,label,o[k],null,'checkbox')};
   if(canOcr){
    addToggle('ocr','允许识别填写');
    addToggle('cloud','允许百度云端补充');
   }
   if(canVerify){
    addToggle('verify','强制 OCR 与核验');
    addToggle('manual','发票上传需经管理员审核（关闭则自动通过）');
   }
   toggleGroup.append(toggleGrid);
   wrap.append(toggleGroup);

   // Group 2: Strategy dropdowns grouped together
   const selectGroup=el('section','','iv-rule-group');
   selectGroup.append(el('h4','识别与核验策略（下拉选择）'),msg('统一配置上传范围、核验严格度、查重与异常票据处理策略。'));
   const selectGrid=el('div','','iv-fields');
   const addSelect=(k,label,choices)=>{fields[k]=field(selectGrid,label,o[k],choices)};
   if(canOcr){
    addSelect('material','上传范围',{only:'仅发票',mixed:'发票与附件混合',any:'另允许独立附件'});
   }
   if(canVerify){
    addSelect('mode','核验策略',{smart:'智能',strict:'严格',loose:'宽松'});
    addSelect('duplicate','重复处理',{review:'人工复核',block:'禁止重复',link:'关联留档'});
    addSelect('scope','查重范围',{site:'全站',folder:'当前目录'});
    addSelect('void','作废或全额红冲',{hold:'异常复核',reject:'拒绝入库'});
    addSelect('partial','部分红冲',{hold:'异常复核',reject:'拒绝入库'});
   }
   selectGroup.append(selectGrid);
   wrap.append(selectGroup);

   if(canOcr){
    const section=el('section','','iv-rule-group'),grid=el('div','','iv-fields'),checks=el('div','','iv-toggle-grid');
    const methods={ocr:'OCR 智能识别',manual:'手动填写'};
    fields.invoice_method=field(grid,'上传发票 · 默认填写方式',o.invoice_method,methods);
    fields.attachment_method=field(grid,'上传附件 · 默认填写方式',o.attachment_method,methods);
    fields.attachment_keywords=field(grid,'提取关键词（逗号分隔，最多 8 个）',o.attachment_keywords||'');
    fields.attachment_tag=field(grid,'附件后缀标签（留空默认「—行程单」）',o.attachment_tag||'');
    for(const [key,label] of Object.entries({amount:'金额',date:'日期',number:'发票号码',seller:'销售方',buyer:'购买方',tax_id:'税号'})){
     const input=field(checks,label,(o.attachment_fields||['amount']).includes(key),null,'checkbox');
     presetChecks.push([key,input]);
    }
    section.append(el('h4','上传弹窗默认预设'),msg('用户可在本次上传时调整。后缀留空时使用目录默认值。'),grid,el('strong','附件 OCR 识别与匹配字段'),checks);
    wrap.append(section);
   }

   // Group 3: Naming rule field mappings (dropdowns) with explicit auto-match preview
   if(canOcr&&data.fields.length){
    const mapGroup=el('section','','iv-rule-group');
    const ruleTag=data.folder_rule_name?'（规则文件夹「'+data.folder_rule_name+'」）':'';
    mapGroup.append(el('h4','命名规则字段映射（下拉选择）'+ruleTag),msg('指定文件夹命名规则中的各字段由哪一项票面信息自动填充；括号内显示「自动匹配」当前实际命中项。'));
    const mapGrid=el('div','','iv-fields');
    const autoMap=data.auto_mapping||{};
    for(const f of data.fields){
     const hit=autoMap[f.key]||'common';
     const autoText=hit==='common'?'自动匹配（→ 公共信息手填）':'自动匹配（→ '+(data.labels[hit]||hit)+'）';
     maps[f.key]=field(mapGrid,'字段 · '+f.label,o.mapping[f.key]||'auto',
      {auto:autoText,common:'公共信息（全局手填）',page:'逐页手填',...data.labels});
    }
    mapGroup.append(mapGrid);
    wrap.append(mapGroup);
   }
  }

  function readDraft(){
   const options={};
   for(const [k,v] of Object.entries(fields))options[k]=v.type==='checkbox'?v.checked:v.type==='number'?Number(v.value):v.value;
   if(canOcr)options.attachment_fields=presetChecks.filter(([,input])=>input.checked).map(([key])=>key);
   const mapping=canOcr&&data.fields.length?Object.fromEntries(Object.entries(maps).filter(([,v])=>v.value!=='auto').map(([k,v])=>[k,v.value])):null;
   return {
    options,
    mapping,
    source_rule_id:data.folder_rule_id||'',
    publication:publication?publication.value:undefined
   };
  }

  if(folder.caps.includes('invoice_cost')){
   const limits=box(el('h3','目录调用限额'));
   for(const [key,title] of Object.entries({daily:'每日调用上限（0 不限）',budget:'每月费用上限（元，0 不限）'}))
    fields[key]=field(limits,title,o[key],null,'number');
   wrap.append(limits);
  }
  if(canInvoice||publication||folder.caps.includes('invoice_cost')){
   const note=msg('');
   const actionRow=row(btn('保存规则',async()=>{
    const snap=readDraft();
    const options={...snap.options};
    if(snap.mapping!==null)options.mapping=snap.mapping;
    await post('policy',{folder:id,...(Object.keys(options).length?{options}:{}),...(snap.publication!==undefined?{publication:snap.publication}:{})});
    note.textContent='设置已保存';
    win.dispatchEvent(new win.Event('cabin-invoice-policy'));
    if(onChanged)await onChanged();
   },true));
   if(canInvoice)actionRow.append(btn('恢复继承',async()=>{
    await post('policy',{folder:id,inherit:true});
    const latest=onChanged?(await onChanged())||all:all;
    wrap.remove();await settings(host,id,latest,onChanged);
    win.dispatchEvent(new win.Event('cabin-invoice-policy'));
   }));
   actionRow.append(note);
   wrap.append(actionRow);
  }
  host._readDraft=readDraft;
  return {readDraft};
 }

 async function runForegroundVerify(targets,title,onFinished){
  if(!targets||!targets.length)return;
  const d=popup(title||'发票真伪核验进度','iv-modal-compact');
  const wrap=el('div','','iv-verify-modal');
  const summaryBox=el('div','','iv-verify-summary');
  const statusLine=el('div','准备开始核验，共 '+targets.length+' 张发票…','iv-progress-text');
  const track=el('div','','iv-progress-track'),fill=el('div','','iv-progress-fill');
  track.append(fill);
  const logList=el('div','','iv-verify-log');
  let stopped=false,passed=0,abnormal=0,failed=0,done=0;
  const stopBtn=btn('停止剩余验真',()=>{stopped=true;stopBtn.disabled=true;stopBtn.textContent='正在停止…'});
  const okBtn=btn('知道了',()=>d.close(),true);okBtn.hidden=true;
  const footer=el('div','','iv-modal-footer');
  const footNote=el('span','请勿关闭窗口，系统正在逐张调用百度发票验真接口…','iv-footer-hint');
  footer.append(footNote,row(stopBtn,okBtn));
  wrap.append(summaryBox,statusLine,track,logList,footer);
  d.append(wrap);
  const rows=new Map();
  targets.forEach(item=>{
   const itemRow=el('div','','iv-verify-item');
   const head=el('div','','iv-vi-head');
   const nameText=(item.name||('发票 #'+item.id))+(item.page?' · P'+item.page:'');
   const numText=item.number||'';
   head.append(el('span',nameText+(numText?'（'+numText+'）':''),'iv-vi-name'),el('span','等待中','iv-pill'));
   const detail=el('div','','iv-vi-msg');
   itemRow.append(head,detail);logList.append(itemRow);
   rows.set(item.id,{row:itemRow,pill:head.lastChild,detail});
  });
  function updateSummary(finished){
   const pct=Math.round(done*100/targets.length);
   fill.style.width=pct+'%';
   summaryBox.replaceChildren(
    ...[
     ['总计',String(targets.length)],
     ['已完成',done+' / '+targets.length],
     ['核验通过',String(passed)],
     ['检出异常',String(abnormal)],
     ['调用失败',String(failed)]
    ].map(([k,v])=>{const c=el('div');c.append(el('small',k),el('strong',v));return c})
   );
   if(finished){
    statusLine.textContent=(stopped?'已停止剩余验真：':'全部验真已完成：')+
     '核验通过 '+passed+' 张 · 检出异常 '+abnormal+' 张 · 调用失败 '+failed+' 张';
    footNote.textContent=failed?'部分发票调用百度接口失败，请对照下方具体报错检查百度控制台权限或票面参数。':'已实时同步最新核验状态与核验日期。';
    stopBtn.hidden=true;okBtn.hidden=false;
   }
  }
  updateSummary(false);
  for(let i=0;i<targets.length;i++){
   if(!d.open||stopped)break;
   const item=targets[i],ui=rows.get(item.id);
   statusLine.textContent='正在核验第 '+(i+1)+' / '+targets.length+' 张：'+(item.name||'')+(item.number?'（'+item.number+'）':'');
   ui.pill.textContent='验真中…';ui.pill.className='iv-pill iv-pill-accent';
   ui.row.scrollIntoView({block:'nearest'});
   try{
    const reply=await post('verify',{id:item.id});
    done++;
    if(reply.state==='accepted'){
     passed++;
     ui.pill.textContent=reply.state_label||'核验通过';ui.pill.className='iv-pill iv-pill-ok';
     ui.detail.textContent=reply.reason||'核验通过';
    }else{
     abnormal++;
     ui.pill.textContent=reply.state_label||reply.state;ui.pill.className='iv-pill iv-pill-warn';
     ui.detail.textContent=reply.reason||'核验状态异常';
    }
   }catch(e){
    done++;failed++;
    ui.pill.textContent='调用失败';ui.pill.className='iv-pill iv-pill-warn';
    ui.detail.textContent=e.message||'百度接口调用失败';
    ui.detail.classList.add('iv-err-text');
   }
   updateSummary(false);
  }
  updateSummary(true);
  if(onFinished){try{await onFinished()}catch(_){}}
 }

 // Table header filters share the last successful report query with both exports.
 function invoiceHeaderFilters(runFilter){
  const fields={name:'原件',page:'页码',folder:'所在目录',number:'票号',date:'开票日期',owner:'上传人',created:'上传日期',state:'状态',face:'票面金额',amount:'有效金额',checked:'最近核验',due:'复验日期'};
  const groups={name:['name','page','folder'],number:['number','date'],owner:['owner','created'],state:['state'],amount:['face','amount'],checked:['checked','due']};
  const paths={filter:'M3 5h18l-7 8v6l-4 2v-8z',search:'M20 20l-5-5 M17 10a7 7 0 1 1-14 0 7 7 0 0 1 14 0',
   export:'M12 3v12m-5-5 5 5 5-5M4 15v5h16v-5',close:'M6 6l12 12M18 6 6 18',
   prefs:'M3 7h6m4 0h8M3 17h11m4 0h3M13 7a2 2 0 1 1-4 0 2 2 0 1 1 4 0M18 17a2 2 0 1 1-4 0 2 2 0 1 1 4 0',
   asc:'M6 20V4m-4 4 4-4 4 4M12 6h3m-3 6h6m-6 6h9',desc:'M6 4v16m-4-4 4 4 4-4M12 6h9m-9 6h6m-6 6h3'};
  const icon=name=>{
   const ns='http://www.w3.org/2000/svg',svg=doc.createElementNS(ns,'svg'),path=doc.createElementNS(ns,'path');
   svg.setAttribute('viewBox','0 0 24 24');svg.setAttribute('aria-hidden','true');path.setAttribute('d',paths[name]);svg.append(path);return svg;
  };
  function button(label,action,glyph,style=''){
   const b=el('button',label,'ivf-button '+style);b.type='button';b.onclick=action;
   if(glyph)b.prepend(icon(glyph));
   return b;
  }
  function symbol(label,glyph,action,style=''){
   const b=button('',action,glyph,'ivf-icon '+style);
   b.title=label;b.setAttribute('aria-label',label);return b;
  }
  const prefs={counts:true,pin:false},chips=el('div','','ivf-chips');
  let current=null,columns={},canExport=false;
  const exportBtn=btn('导出明细',()=>download(current,''));
  exportBtn.prepend(icon('export'));exportBtn.classList.add('ivf-export');exportBtn.disabled=true;
  async function download(query,column){
   const blob=await post('report_export',{...query,column});
   const url=win.URL.createObjectURL(blob),a=el('a');
   a.href=url;a.download=(column?fields[column]+'统计':'发票明细')+'.xlsx';
   doc.body.append(a);a.click();a.remove();win.setTimeout(()=>win.URL.revokeObjectURL(url),30000);
  }
  function update(query,res){
   current=query;columns=query.columns;canExport=res.can_export===true;
   exportBtn.disabled=!canExport||!res.items.length;
   exportBtn.title=canExport?'导出所有匹配的明细，包括其他页':'导出需要匹配目录的发票统计或复核权限';
   chips.replaceChildren();
   for(const [key,spec] of Object.entries(columns)){
    const desc=fields[key]+' · '+(spec.exclude?'排除 ':'')+spec.values.length+' 项';
    const b=button(desc,()=>apply(without(columns,key),current.sort,current.direction),null,'ivf-chip');
    b.setAttribute('aria-label','移除'+fields[key]+'筛选');b.append(icon('close'));chips.append(b);
   }
   chips.hidden=!chips.childElementCount;
  }
  function without(obj,key){const copy={...obj};delete copy[key];return copy}
  function apply(next,sort,direction){
   return runFilter({...current,columns:next,sort,direction,page:1});
  }
  function attach(th,key,label){
   const active=groups[key].some(k=>columns[k]);
   const b=symbol('筛选'+label,'filter',()=>open(b,key,label),'ivf-trigger');
   b.setAttribute('aria-expanded','false');b.setAttribute('aria-haspopup','dialog');
   b.classList.toggle('is-filtered',active);
   if(active)b.title='已筛选 · '+label;
   th.append(b);
  }
  function open(anchor,group,title){
   const keys=groups[group];
   let key=keys.find(k=>columns[k])||keys[0],draft={...columns},sort=current.sort,direction=current.direction;
   let items=[],matched=[],selected=new Set(),order='name',reverse=false,seq=0,ready=false,changed=false;
   const panel=el('dialog','','ivf-panel iv-scope');
   panel.setAttribute('aria-label','筛选'+title);
   const dismiss=()=>panel.close();
   const heading=el('div','','ivf-line ivf-title'),tabs=el('div','','ivf-tabs');
   heading.append(icon('filter'),el('strong','筛选'),el('span',title),symbol('关闭筛选','close',dismiss));
   const sorts=el('div','','ivf-line ivf-sorts');
   const asc=button('升序',()=>setSort('asc'),'asc'),desc=button('降序',()=>setSort('desc'),'desc');
   const clear=button('清除本列',()=>{for(const k of keys)delete draft[k];dismiss();apply(draft,current.sort,current.direction)});
   sorts.append(asc,desc,clear);
   const tools=el('div','','ivf-line ivf-tools'),searchBox=el('label','','ivf-search'),input=el('input');
   input.type='search';input.autocomplete='off';input.setAttribute('aria-label','搜索筛选项');searchBox.append(icon('search'),input);
   const byName=button('名称',()=>arrange('name')),byCount=button('计数',()=>arrange('count'));
   const options=el('div','','ivf-options'),settings=symbol('显示设置','prefs',()=>toggle(options,settings));
   const select=el('div','','ivf-line ivf-select'),all=el('input'),allLabel=el('label'),total=el('span');
   all.type='checkbox';all.setAttribute('aria-label','全选匹配项');allLabel.append(all,'全选',total);
   const mass=(test)=>{for(const i of matched){if(test(i))selected.add(i.value);else selected.delete(i.value)}changed=true;render()};
   all.onchange=()=>mass(()=>all.checked);
   select.append(allLabel,button('反选',()=>mass(i=>!selected.has(i.value))),button('重复项',()=>mass(i=>i.count>1)),button('唯一项',()=>mass(i=>i.count===1)));
   const list=el('div','','ivf-list'),status=el('div','','ivf-info'),foot=el('div','','ivf-line ivf-foot');
   status.setAttribute('role','status');
   const exports=el('div','','ivf-options ivf-downloads');
   const save=button('导出',()=>toggle(exports,save),'export');
   const confirm=button('确定',()=>{commit();dismiss();apply(draft,sort,direction)},null,'ivf-confirm');
   const cancel=button('取消',dismiss);
   for(const [field,text] of [['counts','显示项目计数'],['pin','优先显示已选项']]){
    const label=el('label'),c=el('input');c.type='checkbox';c.checked=prefs[field];
    c.onchange=()=>{prefs[field]=c.checked;render()};label.append(c,text);options.append(label);
   }
   for(const [caption,summary] of [['导出筛选明细',false],['导出本项统计',true]]){
    exports.append(button(caption,async()=>{
     toggle(exports,save);commit();save.disabled=true;
     try{await download({...current,columns:draft,sort,direction},summary?key:'')}
     catch(e){status.textContent=e.message}
     finally{save.disabled=false}
    }));
   }
   function toggle(menu,b){
    const show=menu.hidden;hideMenus();
    menu.hidden=!show;b.setAttribute('aria-expanded',String(show));
   }
   function hideMenus(){
    options.hidden=exports.hidden=true;
    for(const b of [settings,save])b.setAttribute('aria-expanded','false');
   }
   hideMenus();
   tools.append(searchBox,byName,byCount,settings);
   foot.append(save,cancel,confirm);
   const extra=el('label','','ivf-add'),add=el('input');
   let baseline=null;
   add.type='checkbox';add.onchange=sync;
   extra.append(add,'将当前所选内容添加到筛选器');extra.hidden=true;
   panel.append(heading,tabs,sorts,tools,select,extra,list,status,foot,options,exports);
   function effective(){
    return add.checked&&baseline?new Set([...baseline,...selected]):selected;
   }
   function place(){
    const rect=anchor.getBoundingClientRect(),w=panel.offsetWidth,h=panel.offsetHeight;
    const top=rect.bottom+7+h<=win.innerHeight-10?rect.bottom+7:rect.top-7-h;
    panel.style.left=Math.max(10,Math.min(rect.right-w+14,doc.documentElement.clientWidth-w-10))+'px';
    panel.style.top=Math.max(10,Math.min(top<10?win.innerHeight-h-10:top,win.innerHeight-h-10))+'px';
   }
   function setSort(dir){
    sort=key;direction=dir;
    asc.setAttribute('aria-pressed',String(dir==='asc'));desc.setAttribute('aria-pressed',String(dir==='desc'));
   }
   function arrange(next){
    reverse=order===next?!reverse:next==='count';order=next;render();
   }
   function commit(){
    if(!ready||!changed)return;
    const chosen=effective();
    if(chosen.size===items.length)delete draft[key];
    else if(chosen.size){
     const exclude=chosen.size>10000&&chosen.size>items.length/2;
     draft[key]={exclude,values:items.filter(i=>chosen.has(i.value)!==exclude).map(i=>i.value)};
    }
   }
   function sync(){
    const hits=matched.filter(i=>selected.has(i.value)).length,chosen=effective();
    const records=items.reduce((n,i)=>n+(chosen.has(i.value)?i.count:0),0);
    all.indeterminate=hits>0&&hits<matched.length;
    all.checked=hits>0&&hits===matched.length;all.disabled=!matched.length;
    total.textContent='('+matched.length+')';
    confirm.disabled=!ready||!chosen.size;
    save.disabled=confirm.disabled||!canExport;
    save.title=exportBtn.title;
    status.textContent='已选 '+chosen.size+' / '+items.length+' 项'+
     (add.checked?'（含原有 '+baseline.size+' 项）':'')+' · 共 '+records+' 条记录';
   }
   function render(){
    if(!ready)return;
    const term=input.value.toLocaleLowerCase();
    matched=items.filter(i=>i.label.toLocaleLowerCase().includes(term));
    matched.sort((a,b)=>{
     if(prefs.pin&&selected.has(a.value)!==selected.has(b.value))return selected.has(a.value)?-1:1;
     const diff=order==='count'?a.count-b.count:a.index-b.index;
     return (reverse?-diff:diff)||a.index-b.index;
    });
    byName.textContent='名称'+(order==='name'?(reverse?' ↓':' ↑'):'');
    byCount.textContent='计数'+(order==='count'?(reverse?' ↓':' ↑'):'');
    byName.setAttribute('aria-pressed',String(order==='name'));byCount.setAttribute('aria-pressed',String(order==='count'));
    list.replaceChildren();list.scrollTop=0;
    if(!matched.length)list.append(msg('没有匹配项'));
    let index=0;
    function batch(){
     const part=doc.createDocumentFragment();
     for(const item of matched.slice(index,index+100)){
      const line=el('label'),box=el('input'),text=el('span',item.label);
      box.type='checkbox';box.checked=selected.has(item.value);text.title=item.label;
      box.onchange=()=>{changed=true;if(box.checked)selected.add(item.value);else selected.delete(item.value);sync()};
      line.append(box,text);if(prefs.counts)line.append(el('small',String(item.count)));const entry=el('div','','ivf-entry');
      const only=button('仅筛选此项',()=>{
       draft[key]={values:[item.value],exclude:false};
       dismiss();apply(draft,sort,direction);
      },null,'ivf-only');
      only.setAttribute('aria-label','仅筛选此项 · '+item.label);
      entry.append(line,only);part.append(entry);
     }
     list.append(part);index+=100;
    }
    list.onscroll=()=>{if(index<matched.length&&list.scrollHeight-list.scrollTop-list.clientHeight<120)batch()};
    batch();sync();
   }
   input.oninput=()=>{
    if(!ready)return;
    const term=input.value.toLocaleLowerCase();
    // Freeze the pre-search set. Only an explicit addition survives a new search.
    if(!baseline||add.checked)baseline=effective();
    add.checked=false;
    extra.hidden=!term||baseline.size===items.length;
    if(term)selected=new Set(items.filter(i=>i.label.toLocaleLowerCase().includes(term)).map(i=>i.value));
    else{selected=baseline;baseline=null}
    changed=true;render();
   };
   input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();confirm.click()}};
   async function selectField(next){
    commit();key=next;ready=false;changed=false;hideMenus();
    baseline=null;extra.hidden=true;add.checked=false;
    const ticket=++seq;
    input.value='';input.placeholder='搜索'+fields[key];input.disabled=true;
    for(const b of tabs.children)b.setAttribute('aria-pressed',String(b.dataset.field===key));
    asc.setAttribute('aria-pressed',String(sort===key&&direction==='asc'));
    desc.setAttribute('aria-pressed',String(sort===key&&direction==='desc'));
    clear.disabled=!keys.some(k=>columns[k]||draft[k]);
    list.replaceChildren(msg('正在读取筛选项…'));status.textContent='';
    all.disabled=confirm.disabled=save.disabled=true;matched=[];total.textContent='';
    try{
     const result=await post('column_values',{...current,column:key,columns:draft});
     if(ticket!==seq||!panel.open)return;
     items=result.items.map((item,index)=>({...item,index}));
     const rule=draft[key],chosen=new Set(rule?.values);
     selected=new Set(items.filter(i=>!rule||chosen.has(i.value)!==rule.exclude).map(i=>i.value));
     ready=true;input.disabled=false;render();
     if(win.innerWidth>600)input.focus({preventScroll:true});
    }catch(e){
     if(ticket===seq&&panel.open)list.replaceChildren(msg(e.message),button('重试',()=>selectField(key)));
    }
   }
   for(const k of keys){
    const b=button(fields[k],()=>selectField(k));b.dataset.field=k;tabs.append(b);
   }
   tabs.hidden=keys.length===1;
   panel.onclick=e=>{
    if(e.target===panel){
     const a=panel.getBoundingClientRect();
     if(e.clientX<a.left||e.clientX>a.right||e.clientY<a.top||e.clientY>a.bottom)dismiss();
    }
    if(!settings.contains(e.target)&&!save.contains(e.target)&&!options.contains(e.target))hideMenus();
   };
   panel.oncancel=e=>{if(!options.hidden||!exports.hidden){e.preventDefault();hideMenus()}};
   panel.onclose=()=>{
    seq++;panel.remove();anchor.setAttribute('aria-expanded','false');
    win.removeEventListener('resize',place);win.removeEventListener('hashchange',dismiss);
    if(anchor.isConnected)anchor.focus({preventScroll:true});
   };
   anchor.setAttribute('aria-expanded','true');doc.body.append(panel);panel.showModal();place();
   win.addEventListener('resize',place);win.addEventListener('hashchange',dismiss);
   selectField(key);
  }
  return {update,attach,exportBtn,chips,group:key=>groups[key],get columns(){return columns}};
 }

 async function listing(host,mine=false,all=null,initial='',mode='overview'){
  const pane=box(),subtabs=el('div','','iv-subtabs'),filters=el('div','','iv-fields'),body=el('div','','iv-scroll'),summary=el('div','','iv-summary'),pager=row();
  const feedback=msg('','iv-feedback'),bulkBar=el('div','','iv-bulk-bar');bulkBar.hidden=true;
  host.append(pane);
  const subDefs=[
   ['issues','全部异常与待处理'],
   ['approval','待投稿审核'],
   ['abnormal','异常复核'],
   ['duplicate_all','重复发票'],
   ['retry','暂存与重试'],
   ['history','历史复验']
  ];
  const subBtns=new Map();
  if(!mine&&mode==='review'){
   subDefs.forEach(([k,label])=>{
    const b=el('button','','iv-subtab');b.type='button';
    const textSpan=el('span',label),badge=el('span','0','iv-badge');
    b.append(textSpan,badge);
    b.onclick=()=>{state.value=k;page=1;syncSubtabs();load()};
    subBtns.set(k,{btn:b,badge});subtabs.append(b);
   });
  }
  const q=field(filters,'查找票据或项目'),state=field(filters,'处理状态','',{'':'全部记录'}),limit=field(filters,'每页条数',30,{30:30,50:50,100:100,200:200});
  q.placeholder='票号、购销双方、税号、上传人';
  const extra=el('details'),more=el('div','','iv-fields'),opts={};
  extra.append(el('summary','高级查询'),more);
  for(const [k,v] of Object.entries({from:'开票起始',to:'开票截止',uploadFrom:'上传起始',uploadTo:'上传截止',min:'最低金额',max:'最高金额'}))
   opts[k]=field(more,v,'',null,['min','max'].includes(k)?'number':'date');
  if(all){
   const folderField=el('div','','iv-field iv-field-full');
   folderField.append(el('span','所在目录'));
   const pickerWrap=el('div','','iv-folder-picker');
   const pickerLabel=el('span','全部授权目录','iv-folder-picker-label is-empty');
   let selectedFolderId='';
   const pickerState={expanded:new Set(),activeLib:'',statusFilter:'all',searchText:''};
   const clearPickBtn=el('button','清除','iv-link-btn');clearPickBtn.type='button';clearPickBtn.hidden=true;
   function syncPickedFolder(id){
    selectedFolderId=id||'';
    const match=selectedFolderId?all.folders.find(f=>f.id===selectedFolderId):null;
    pickerLabel.textContent=match?match.path:'全部授权目录';
    pickerLabel.title=match?match.path:'全部授权目录';
    pickerLabel.classList.toggle('is-empty',!match);
    clearPickBtn.hidden=!match;
   }
   const pickBtn=btn('选择目录',()=>{
    const modal=popup('选择所在目录','iv-modal-compact');
    const tree=createInvoiceFolderTree({
     folders:all.folders,
     selectedId:selectedFolderId,
     allowAll:true,
     title:'按文件夹筛选发票目录',
     state:pickerState,
     onSelect:folder=>{syncPickedFolder(folder?folder.id:'');modal.close()}
    });
    modal.append(tree.element);
   });
   clearPickBtn.onclick=()=>syncPickedFolder('');
   pickerWrap.append(pickerLabel,pickBtn,clearPickBtn);
   folderField.append(pickerWrap);
   more.append(folderField);
   opts.folder={get value(){return selectedFolderId},set value(v){syncPickedFolder(v)}};
  }
  let page=1,seq=0,first=true,sortKey='',sortDir='desc',pageExpandables=[];
  const headers=!mine&&mode==='overview'?invoiceHeaderFilters(applyColumns):null;
  const selectedRows=new Map(),expandedIds=new Set();
  async function applyColumns(query){
   selectedRows.clear();updateBulk();
   try{await load(query)}catch(error){feedback.textContent=error.message}
  }
  const bulkCount=el('strong','');
  function openOwnerModal(items){
   if(!items||!items.length)return;
   cabinOwnerEditor(doc,win,api,{
    targets:items.map(x=>({type:'invoice',id:x.id,name:x.name,kind:x.kind,owner:x.owner,person:x.person})),
    onSaved:async res=>{
     selectedRows.clear();updateBulk();
     const parts=['已修改 '+res.updated+' 份票据上传人为 '+(res.owner||'目标账号')];
     if(res.synced_attachments)parts.push('同步关联附件 '+res.synced_attachments+' 份');
     if(res.failed)parts.push('失败 '+res.failed+' 项');
     feedback.textContent=parts.join('，')+'。';
     await load();
    }
   });
  }
  function openSuppOwnerModal(att){
   cabinOwnerEditor(doc,win,api,{
    targets:[{type:'file_attachment',parent_type:att.parent_kind||'learning',parent_id:att.parent_id,attachment_id:att.attachment_id,name:att.name,kind:'attachment',owner:att.owner,person:att.person}],
    access:api.downloadAccess,
    onSaved:async()=>{feedback.textContent='已修改补充附件「'+att.name+'」的上传人。';await load()}
   });
  }
  function openSuppEditModal(att){
   const d=popup('编辑补充附件'),grid=el('div','','iv-grid');
   const name=field(grid,'附件名称',att.name,null,'text',{full:true}),
         tag=field(grid,'标签（选填）',att.tag||'',null,'text'),
         note=field(grid,'简短说明（选填）',att.note||'',null,'text');
   name.maxLength=160;name.required=true;tag.maxLength=32;note.maxLength=300;
   d.append(grid,msg('支持重命名、标签与说明修改，保存后实时同步回文件库与发票管理下拉附件。'));
   d.append(row(btn('保存',async()=>{
    const reply=await post('supp_edit',{parent_doc:att.doc,attachment_id:att.attachment_id,fields:{name:name.value,tag:tag.value,note:note.value}});
    d.close();feedback.textContent='补充附件「'+(reply.item&&reply.item.name||name.value)+'」已保存。';await load();
   },true)));
  }
  async function previewSupplementary(att){
   if(!att.preview_url)return;
   const d=popup(att.name,'iv-supp-preview');
   if(att.preview==='pdf'){
    const frame=el('iframe');frame.src=att.preview_url;frame.title=att.name;frame.style.cssText='width:100%;height:62vh;border:0;background:#fff';d.append(frame);
   }else if(att.preview==='image'){
    const img=el('img');img.src=att.preview_url;img.alt=att.name;img.style.cssText='max-width:100%;max-height:62vh;display:block;margin:0 auto';d.append(img);
   }else if(att.preview==='video'||att.preview==='audio'){
    const media=el(att.preview);media.controls=true;media.src=att.preview_url;media.style.cssText='max-width:100%;display:block';d.append(media);
   }else if(att.preview==='text'||att.preview==='markdown'){
    const pre=el('pre','正在读取…','iv-preview-text');pre.style.whiteSpace='pre-wrap';d.append(pre);
    try{const text=await api.request(att.preview_url,{attachmentText:true});pre.textContent=typeof text==='string'?text:JSON.stringify(text,null,2)}catch(e){pre.textContent=e.message}
   }
   const dl=link('下载',att.download_url);dl.download=att.name||'';d.append(row(dl));
  }
  const bulkVerifyBtn=btn('批量验真',async()=>{
   const verifiable=Array.from(selectedRows.values()).filter(x=>x.can_verify);
   if(!verifiable.length)return;
   if(!win.confirm('确认对选中的 '+verifiable.length+' 条发票逐一调用百度发票验真 API？'))return;
   selectedRows.clear();updateBulk();
   await runForegroundVerify(verifiable,'批量发票验真进度',load);
  },true);
  const bulkOwnerBtn=btn('批量修改上传人',()=>{
   const targets=Array.from(selectedRows.values()).filter(x=>x.can_correct);
   if(!targets.length)return;
   openOwnerModal(targets);
  });
  const bulkClearBtn=btn('取消勾选',()=>{selectedRows.clear();updateBulk();body.querySelectorAll('input[type=checkbox]').forEach(c=>{c.checked=false;c.indeterminate=false})});
  bulkBar.append(bulkCount,bulkVerifyBtn,bulkOwnerBtn,bulkClearBtn);
  const batchDeleteBtn=btn('批量删除',async()=>{
   const deletable=Array.from(selectedRows.values()).filter(x=>x.can_delete);
   if(!deletable.length)return;
   const docMap=new Map();
   let attTotal=0;
   deletable.forEach(r=>{
    if(!docMap.has(r.doc))docMap.set(r.doc,r);
    attTotal+=(r.attachment_count||0);
   });
   let pubCount=0,unpubCount=0;
   docMap.forEach(r=>{if(r.published)pubCount++;else unpubCount++});
   const detailParts=[];
   if(pubCount)detailParts.push(pubCount+' 份已发布文件将同步从对应文件夹与发票管理中移入回收站');
   if(unpubCount)detailParts.push(unpubCount+' 份未入库异常/重复记录将被彻底清理');
   if(attTotal)detailParts.push('另含 '+attTotal+' 份关联附件将一并移入回收站');
   if(!win.confirm('确认批量删除选中的 '+docMap.size+' 份发票文件（涉及 '+deletable.length+' 条勾选明细'+(attTotal?'，含 '+attTotal+' 份关联附件':'')+'）？\n\n'+detailParts.join('；')+'。'))return;
   const res=await post('delete',{ids:deletable.map(r=>r.id)});
   selectedRows.clear();updateBulk();
   const msgs=[];
   if(res.trashed)msgs.push('移入回收站 '+res.trashed+' 份');
   if(res.deleted)msgs.push('彻底清理 '+res.deleted+' 份');
   if(res.attachments_removed)msgs.push('连同移除关联附件 '+res.attachments_removed+' 份');
   feedback.textContent='批量删除完成：共处理 '+res.total_docs+' 份文件（'+(msgs.join('，')||'0 份')+'）。';
   await load();
  },'iv-danger');
  batchDeleteBtn.disabled=true;
  function updateBulk(){
   const total=selectedRows.size;
   const verifiableCount=Array.from(selectedRows.values()).filter(x=>x.can_verify).length;
   const deletableCount=Array.from(selectedRows.values()).filter(x=>x.can_delete).length;
   const correctableCount=Array.from(selectedRows.values()).filter(x=>x.can_correct).length;
   bulkBar.hidden=!verifiableCount&&!correctableCount;
   const hints=[];
   if(verifiableCount)hints.push('可验真 '+verifiableCount+' 条');
   if(correctableCount)hints.push('可改上传人 '+correctableCount+' 条');
   bulkCount.textContent='已勾选 '+total+' 条'+(hints.length?'（'+hints.join('，')+'）':'');
   bulkVerifyBtn.hidden=!verifiableCount;
   bulkVerifyBtn.textContent='批量验真（'+verifiableCount+' 条）';
   bulkOwnerBtn.hidden=!correctableCount;
   bulkOwnerBtn.textContent='批量修改上传人（'+correctableCount+' 条）';
   batchDeleteBtn.disabled=!deletableCount;
   batchDeleteBtn.textContent=deletableCount?'批量删除（'+deletableCount+'）':'批量删除';
  }
  function syncSubtabs(){
   const current=first?initial:state.value;
   subBtns.forEach(({btn:b},k)=>b.classList.toggle('active',current===k));
  }
  function syncExpandAll(){
   if(!pageExpandables.length){
    expandAllBtn.disabled=true;
    expandAllBtn.textContent='展开附件';
    expandAllBtn.setAttribute('aria-pressed','false');
    return;
   }
   expandAllBtn.disabled=false;
   const allOpen=pageExpandables.every(item=>expandedIds.has(item.id));
   expandAllBtn.textContent=allOpen?'收起附件':'展开附件';
   expandAllBtn.setAttribute('aria-pressed',String(allOpen));
  }
  const expandAllBtn=btn('展开附件',()=>{
   if(!pageExpandables.length)return;
   const shouldOpen=!pageExpandables.every(item=>expandedIds.has(item.id));
   pageExpandables.forEach(item=>{
    if(shouldOpen)expandedIds.add(item.id);else expandedIds.delete(item.id);
    item.toggleBtn.setAttribute('aria-expanded',String(shouldOpen));
    item.toggleBtn.textContent=(shouldOpen?'▾ ':'▸ ')+item.count+' 份附件';
    item.subRows.forEach(sr=>{sr.hidden=!shouldOpen});
   });
   syncExpandAll();
  });
  expandAllBtn.disabled=true;
  expandAllBtn.setAttribute('data-expand-all-att','1');
  const search=()=>{page=1;selectedRows.clear();updateBulk();return load()};
  const actionRow=row(btn('查询',search,true),btn('刷新',()=>load()),btn('清空条件',()=>{
   q.value='';state.value=mode==='review'?'issues':'';Object.values(opts).forEach(x=>x.value='');syncSubtabs();
   if(headers){selectedRows.clear();updateBulk();return load({columns:{},sort:'',direction:'desc',page:1})}
   return search();
  }),expandAllBtn);
  if(!mine)actionRow.append(batchDeleteBtn);
  if(headers)actionRow.append(headers.exportBtn);
  if(!mine&&mode==='review')pane.append(subtabs);
  pane.append(summary,filters,extra,actionRow,bulkBar,feedback,body,pager);
  if(headers)actionRow.after(headers.chips);
  state.onchange=()=>syncSubtabs();
  q.onkeydown=e=>{if(e.key==='Enter')pane.querySelector('.iv-main').click()};
  async function load(overrides={}){
   const ticket=++seq;
   const activeState=first?initial:state.value;
   const query={mine,page,limit:limit.value,q:q.value,state:activeState,sort:sortKey,direction:sortDir,
    ...Object.fromEntries(Object.entries(opts).map(([k,v])=>[k,v.value])),
    ...(headers?{columns:headers.columns,...overrides}:{})};
   const res=await post('list',query);
   if(ticket!==seq)return;
   sortKey=query.sort;sortDir=query.direction;
   if(headers){headers.update(query,res);if(overrides.columns)feedback.textContent=''}
   if(first){
    for(const [k,v] of Object.entries({issues:'全部异常与待处理',abnormal:'异常复核',duplicate_all:'重复发票',unverified:'已入库 · 未验真',history:'有查验记录',...res.states})){
     const opt=el('option',v);opt.value=k;state.append(opt)
    }
    first=false;state.value=initial;
   }
   syncSubtabs();
   if(res.tab_counts){
    const tc=res.tab_counts;
    const map={issues:tc.issues,approval:tc.approval,abnormal:tc.abnormal,duplicate_all:tc.duplicate,retry:tc.retry,history:tc.history};
    subBtns.forEach(({badge},k)=>{badge.textContent=String(map[k]??0)});
   }
   page=res.page;
   const s=res.stats;
   summary.replaceChildren(...Object.entries({明细:s.total,附件:s.attachments??0,已入库:s.ok,待处理:s.waiting,重复:s.duplicate,异常:s.abnormal,有效金额:'¥'+Number(s.amount||0).toFixed(2)})
    .map(([k,v])=>{const a=el('div');a.append(el('small',k),el('strong',v));return a}));
   const showCheck=!mine&&res.items.some(r=>r.can_verify||r.can_delete||r.can_correct);
   const table=el('table','','iv-table'),thead=el('thead'),head=el('tr'),tbody=el('tbody');
   let selectAll=null;
   if(showCheck){
    const th=el('th','','iv-col-check');
    selectAll=el('input');selectAll.type='checkbox';selectAll.setAttribute('aria-label','全选本页发票');
    th.append(selectAll);head.append(th);
   }
   for(const [key,label,defDir] of [['name','原件与页码','asc'],['number','票号 / 开票日期','asc'],['owner','上传人','asc'],['state','状态','asc'],['amount','票面 / 有效金额','desc'],['checked','最近核验','desc']]){
    const th=el('th');
    const activeSort=headers?headers.group(key).includes(sortKey):sortKey===key;
    th.setAttribute('aria-sort',activeSort?(sortDir==='asc'?'ascending':'descending'):'none');
    const trig=el('button',label,'learning-sort');trig.type='button';
    const mark=el('span',activeSort?(sortDir==='asc'?'↑':'↓'):'↕','learning-sort-mark');mark.setAttribute('aria-hidden','true');
    trig.append(mark);
    trig.onclick=()=>{
     sortDir=sortKey===key?(sortDir==='asc'?'desc':'asc'):defDir;
     sortKey=key;page=1;load();
    };
    if(headers){
     const wrapper=el('div','','ivf-heading');wrapper.append(trig);headers.attach(wrapper,key,label);th.append(wrapper);
    }else th.append(trig);
    head.append(th);
   }
   head.append(el('th','操作'));
   thead.append(head);table.append(thead,tbody);
   const pageSelectable=[];
   pageExpandables=[];
   function syncSelectAll(){
    if(!selectAll)return;
    const hit=pageSelectable.filter(item=>selectedRows.has(item.id)).length;
    selectAll.checked=!!hit&&hit===pageSelectable.length;
    selectAll.indeterminate=!!hit&&hit<pageSelectable.length;
   }
   for(const r of res.items){
    const tr=el('tr'),cell=(value,hint,cls='')=>{const td=el('td',value,cls);if(hint)td.append(el('small',hint));tr.append(td);return td};
    const atts=Array.isArray(r.attachments)?r.attachments:[];
    if(r.auto_expand&&atts.length)expandedIds.add(r.id);
    const isOpen=atts.length>0&&expandedIds.has(r.id);
    const rowMeta={id:r.id,doc:r.doc,name:r.name,page:r.page,pages:r.pages,published:r.published,kind:r.kind,owner:r.owner,person:r.person,number:r.fields?.number||'',folder:r.folder,can_verify:r.can_verify,can_delete:r.can_delete,can_correct:r.can_correct,attachment_count:atts.length};
    if(showCheck){
     const td=el('td','','iv-col-check');
     if(r.can_verify||r.can_delete||r.can_correct){
      pageSelectable.push(rowMeta);
      if(selectedRows.has(r.id))selectedRows.set(r.id,rowMeta);
      const cb=el('input');cb.type='checkbox';cb.checked=selectedRows.has(r.id);cb.setAttribute('aria-label','选择 '+r.name);
      cb.onchange=()=>{if(cb.checked)selectedRows.set(r.id,rowMeta);else selectedRows.delete(r.id);updateBulk();syncSelectAll()};
      td.append(cb);
     }
     tr.append(td);
    }
    const nameTd=cell(r.name+' · P'+r.page,r.folder,'iv-col-left');
    const subRows=[];
    if(atts.length){
     const toggleBtn=el('button',(isOpen?'▾ ':'▸ ')+atts.length+' 份附件','iv-att-toggle');
     toggleBtn.type='button';
     toggleBtn.setAttribute('aria-expanded',String(isOpen));
     toggleBtn.setAttribute('data-att-toggle',String(r.id));
     toggleBtn.onclick=()=>{
      const next=!expandedIds.has(r.id);
      if(next)expandedIds.add(r.id);else expandedIds.delete(r.id);
      toggleBtn.setAttribute('aria-expanded',String(next));
      toggleBtn.textContent=(next?'▾ ':'▸ ')+atts.length+' 份附件';
      subRows.forEach(sr=>{sr.hidden=!next});
      syncExpandAll();
     };
     pageExpandables.push({id:r.id,count:atts.length,toggleBtn,subRows});
     nameTd.append(toggleBtn);
    }
    cell(r.fields.number||(r.kind==='attachment'?'独立附件':'—'),r.fields.date);
    const ownerTd=cell('',new Date(r.created).toLocaleDateString());
    if(!mine&&r.can_correct)ownerTd.prepend(cabinOwnerButton(doc,r,()=>openOwnerModal([rowMeta])));
    else ownerTd.prepend(r.person?cabinPerson(r,doc):r.owner||'未记录');
    cell(r.kind==='attachment'?'独立附件':res.states[r.state],r.reason,'iv-status '+r.state);
    cell(r.amount??'—',r.effective??(r.kind==='attachment'?'不计入合计':'未计入'));
    cell(r.checked?new Date(r.checked).toLocaleDateString():'—',r.due?'复验 '+new Date(r.due).toLocaleDateString():'');
    const a=cell('','','iv-col-ops'),ops=el('div','','iv-ops-wrap');a.append(ops);
    if(!mine&&r.detail)ops.append(btn(r.can_correct||r.review?'详情与编辑':'详情',async()=>detail(r,res,load,false)));
    if(mine)ops.append(btn('详情',async()=>detail(r,res,load,true)));
    if(!mine&&r.can_verify)ops.append(btn(r.checked?'复验':'验真',async()=>{
     await runForegroundVerify([rowMeta],'发票真伪核验',load);
    }));
    if(r.original||mine&&r.stage==='released'){
     const dl=link('下载',url('bundle',r.doc));dl.dataset.bundleDownload='1';
     const startBundle=()=>{
      const a=el('a');a.href=url('bundle',r.doc);a.download='';doc.body.append(a);a.click();a.remove();
      if(r.bundle_fallback_hint)feedback.textContent='部分附件格式（如 OFD / Office 等）无法直接合并为 PDF，已自动打包 ZIP（含已合并 PDF 与其余原件）开始下载。';
      else if(atts.length)feedback.textContent='正在下载合并 PDF：主文件与 '+atts.length+' 份附件已合并为单个 PDF 文件。';
     };
     const startOriginal=()=>{
      const a=el('a');a.href=url('original',r.doc);a.download='';doc.body.append(a);a.click();a.remove();
      feedback.textContent='正在下载发票原件（不含附件）。';
     };
     if(atts.length){
      dl.addEventListener('click',e=>{
       e.preventDefault();
       cabinDownloadChoiceDialog(doc,win,{name:r.name,count:atts.length,invoice:true,fallback:!!r.bundle_fallback_hint,
        source:dl,onMerge:startBundle,onOriginal:startOriginal});
      });
     }else{
      dl.addEventListener('click',()=>{
       if(r.bundle_fallback_hint)feedback.textContent='部分附件格式（如 OFD / Office 等）无法直接合并为 PDF，已自动打包 ZIP（含已合并 PDF 与其余原件）开始下载。';
      });
     }
     ops.append(dl);
    }
    if(!mine&&r.can_delete)ops.append(btn('删除',async()=>{
     const multiNote=r.pages>1?'（该文件共 '+r.pages+' 页，整份原件及全部页明细将一并移除）':'';
     const attNote=atts.length?'（另含 '+atts.length+' 份关联附件，将一并移入回收站）':'';
     const prompt=r.published
      ?'确认删除「'+r.name+'」'+multiNote+attNote+'？\n\n该文件'+(atts.length?'及其关联附件':'')+'将同步从所在目录「'+r.folder+'」与发票管理中移入回收站，恢复前不再计入统计与重复查重。'
      :'确认删除未入库记录「'+r.name+'」'+multiNote+attNote+'？\n\n该异常/重复记录及暂存原件将被彻底移除。';
     if(!win.confirm(prompt))return;
     const reply=await post('delete',{id:r.id});
     selectedRows.delete(r.id);expandedIds.delete(r.id);updateBulk();
     const attMsg=reply.attachments_removed?'（连同移除 '+reply.attachments_removed+' 份关联附件）':'';
     feedback.textContent=reply.mode==='trashed'
      ?'已将「'+reply.name+'」移入回收站'+attMsg+'，并同步从所在文件夹与发票管理中移除。'
      :'已彻底删除未入库记录「'+reply.name+'」'+attMsg+'。';
     await load();
    },'iv-danger'));
    tbody.append(tr);
    for(const att of atts){
     const isSupp=att.source==='file';
     const subTr=el('tr','','iv-att-subrow'+(isSupp?' iv-supp-subrow':''));
     subTr.hidden=!isOpen;
     subTr.setAttribute('data-parent-invoice',String(r.id));
     if(isSupp)subTr.dataset.suppAttachment=att.attachment_id;
     const subCell=(value,hint,cls='')=>{const td=el('td',value,cls);if(hint)td.append(el('small',hint));subTr.append(td);return td};
     const attMeta={id:att.id,doc:att.doc,name:att.name,page:att.page,pages:att.pages,published:att.published,kind:att.kind,owner:att.owner,person:att.person,number:att.fields?.number||'',folder:att.folder,can_verify:false,can_delete:att.can_delete,can_correct:att.can_correct,attachment_count:0};
     if(showCheck){
      const td=el('td','','iv-col-check iv-att-indent-cell');
      if(!isSupp&&(att.can_correct||att.can_delete)){
       if(selectedRows.has(att.id))selectedRows.set(att.id,attMeta);
       const cb=el('input');cb.type='checkbox';cb.checked=selectedRows.has(att.id);cb.setAttribute('aria-label','选择 '+att.name);
       cb.onchange=()=>{if(cb.checked)selectedRows.set(att.id,attMeta);else selectedRows.delete(att.id);updateBulk()};
       td.append(cb);
      }
      subTr.append(td);
     }
     const attTd=el('td','','iv-col-left iv-att-name-cell');
     const attLine=el('div','','iv-att-name-line');
     if(isSupp){
      attLine.append(el('span','↳','iv-att-branch'),el('span','补充附件','iv-att-tag-pill'),el('span',att.name,'iv-att-filename'));
      attTd.append(attLine,el('small',[att.tag&&('标签：'+att.tag),att.note,att.folder].filter(Boolean).join(' · ')));
     }else{
      attLine.append(el('span','↳','iv-att-branch'),el('span',(att.fields?.tag||'附件'),'iv-att-tag-pill'),el('span',att.name,'iv-att-filename'));
      attTd.append(attLine,el('small',att.folder));
     }
     subTr.append(attTd);
     if(isSupp){
      subCell('补充附件',att.size!=null?formatBytes(att.size):'');
     }else subCell(att.fields?.number?'关联 '+att.fields.number:'关联附件',att.fields?.date||'');
     const attOwnerTd=subCell('',new Date(att.created).toLocaleDateString());
     if(isSupp){
      if(att.can_change_owner)attOwnerTd.prepend(cabinOwnerButton(doc,att,()=>openSuppOwnerModal(att)));
      else attOwnerTd.prepend(att.person?cabinPerson(att,doc):att.owner||'未记录');
     }else{
      if(!mine&&att.can_correct)attOwnerTd.prepend(cabinOwnerButton(doc,att,()=>openOwnerModal([attMeta])));
      else attOwnerTd.prepend(att.person?cabinPerson(att,doc):att.owner||'未记录');
     }
     if(isSupp){
      subCell('补充附件',att.note||'','iv-status');
      subCell('—','不计入合计');
     }else{
      subCell(res.states[att.state]||'已入库',att.reason,'iv-status '+att.state);
      subCell(att.amount??'—','不计入合计');
     }
     subCell('—','');
     const attOpTd=subCell('','','iv-col-ops'),attOps=el('div','','iv-ops-wrap');attOpTd.append(attOps);
     if(isSupp){
      if(att.preview&&att.preview_url)attOps.append(btn('预览',()=>previewSupplementary(att)));
      const sdl=link('下载',att.download_url);sdl.download=att.name||'';attOps.append(sdl);
      if(att.can_edit)attOps.append(btn('编辑',()=>openSuppEditModal(att)));
      if(att.can_change_owner)attOps.append(btn('修改上传人',()=>openSuppOwnerModal(att)));
      if(att.can_delete)attOps.append(btn('删除',async()=>{
       if(!win.confirm('确认删除补充附件「'+att.name+'」？\n\n该附件将同步从所在目录「'+att.folder+'」与发票管理下拉附件中移除。'))return;
       await post('supp_delete',{parent_doc:att.doc,attachment_id:att.attachment_id});
       feedback.textContent='已删除补充附件「'+att.name+'」，变更已同步回文件库。';await load();
      },'iv-danger'));
     }else{
      if(!mine&&att.detail)attOps.append(btn(att.can_correct||att.review?'详情与编辑':'详情',async()=>detail(att,res,load,false)));
      if(mine)attOps.append(btn('详情',async()=>detail(att,res,load,true)));
      if(att.original||mine&&att.stage==='released')attOps.append(link('下载',url('original',att.doc)));
      if(!mine&&att.can_delete)attOps.append(btn('删除',async()=>{
       const prompt=att.published
        ?'确认删除附件「'+att.name+'」？\n\n该附件将同步从所在目录「'+att.folder+'」与发票管理中移入回收站。'
        :'确认删除未入库附件「'+att.name+'」？';
       if(!win.confirm(prompt))return;
       const reply=await post('delete',{id:att.id});
       feedback.textContent=reply.mode==='trashed'
        ?'已将附件「'+reply.name+'」移入回收站，并同步从所在文件夹与发票管理中移除。'
        :'已彻底删除未入库附件「'+reply.name+'」。';
       await load();
      },'iv-danger'));
     }
     subRows.push(subTr);
     tbody.append(subTr);
    }
   }
   if(selectAll){
    selectAll.onchange=()=>{
     pageSelectable.forEach(item=>selectAll.checked?selectedRows.set(item.id,item):selectedRows.delete(item.id));
     tbody.querySelectorAll('tr:not(.iv-att-subrow) > td.iv-col-check input[type=checkbox]').forEach(c=>c.checked=selectAll.checked);
     updateBulk();syncSelectAll();
    };
    syncSelectAll();
   }
   updateBulk();
   syncExpandAll();
   if(headers&&!res.items.length){
    const empty=el('tr'),text=el('td','当前范围暂无符合条件的记录','ivf-empty');
    text.colSpan=head.children.length;empty.append(text);tbody.append(empty);
   }
   body.replaceChildren((headers||res.items.length)?table:msg('当前范围暂无符合条件的记录'));
   const prev=btn('上一页',()=>{page--;return load()}),next=btn('下一页',()=>{page++;return load()});
   prev.disabled=page<=1;next.disabled=page>=res.pages;
   pager.replaceChildren(prev,msg(page+' / '+res.pages),next);
  }
  await load();
 }

 async function detail(r,res,reload,readOnly=false){
  const isAtt=r.kind==='attachment';
  const title=isAtt?(readOnly?'附件详情':'附件详情与编辑'):((readOnly?'发票详情':'发票详情与编辑')+' · 第 '+r.page+' 页');
  const data=await post('detail',{id:r.id}),d=popup(title),parts=el('div','','iv-grid');
  const info=box(el('h3',r.name),msg(isAtt?(r.reason||'关联附件（不计入有效金额合计）'):('初次入库 '+(r.booked??'—')+'　当前有效 '+(r.effective??'—'))));
  const canDl=!!(r.original||(readOnly&&r.stage==='released'));
  if(canDl){
   const img=el('img','','iv-preview');img.src=url('page',r.doc,r.page)+'&preview=1';img.alt='原件预览';
   const previewBox=box(img);previewBox.classList.add('iv-detail-preview-box');
   img.onerror=()=>{img.hidden=true;previewBox.hidden=true};img.onclick=()=>img.classList.toggle('zoomed');
   parts.append(previewBox);
  }else parts.className='';
  parts.append(info);d.append(parts);
  if(!readOnly&&r.can_correct){
   const editBar=box(el('h3','编辑与修改')),editActions=row();
   editBar.classList.add('iv-detail-edit-bar');
   editActions.append(btn('修改发票信息',()=>{
    cabinInvoiceCorrector(doc,win,api,{record_id:r.id,onSaved:async()=>{d.close();await reload()}});
   },true));
   editActions.append(btn('修改上传人',()=>{
    cabinOwnerEditor(doc,win,api,{targets:[{type:'invoice',id:r.id,name:r.name,kind:r.kind,owner:r.owner,person:r.person}],onSaved:async()=>{d.close();await reload()}});
   }));
   editBar.append(editActions,msg('可在下方查看完整字段对照与处理历史；修改保存后自动刷新明细与列表。'));
   d.insertBefore(editBar,parts);
  }
  if(canDl){
   const dlRow=row(),mainDl=link('下载',isAtt?url('original',r.doc):url('bundle',r.doc)),dlHint=msg('');
   mainDl.classList.add('iv-main-download');
   mainDl.addEventListener('click',()=>{
    if(!isAtt&&r.bundle_fallback_hint)dlHint.textContent='部分附件格式（如 OFD / Office 等）无法直接合并为 PDF，已自动打包为 ZIP（含已合并 PDF 与其余原件）下载。';
    else if(!isAtt&&r.attachment_count)dlHint.textContent='正在下载合并后的 PDF（主文件 + '+r.attachment_count+' 份附件）。';
   });
   dlRow.append(mainDl);
   if(!isAtt){const pureDl=link('仅下载主文件原件',url('original',r.doc));pureDl.classList.add('iv-pure-download');dlRow.append(pureDl)}
   dlHint.textContent=!isAtt&&r.attachment_count?
    '当前票据含 '+r.attachment_count+' 份附件，点击「下载」将主文件与附件合并为一个 PDF（含 OFD/Office 等不可合并格式时自动打包 ZIP）；「仅下载主文件原件」用于单独排障。':
    '当前无关联附件，点击「下载」直接下载原文件（保留原文件名与原格式）。';
   const dlBoxWrap=box(el('h3','下载'),dlRow,dlHint);dlBoxWrap.classList.add('iv-detail-downloads');d.insertBefore(dlBoxWrap,parts);
  }
  const table=el('table','','iv-table'),thead=el('thead'),head=el('tr'),tbody=el('tbody');
  const initData=data.initial?.data||{};
  const detailRows=isAtt
   ?[
     {label:'附件标签',initial:'',submitted:String(r.fields?.tag||'附件')},
     {label:'识别金额',initial:String(initData.amount||''),submitted:String(r.fields?.total||'')},
     {label:'识别日期',initial:String(initData.date||''),submitted:String(r.fields?.date||'')},
     {label:'关联发票号码',initial:'',submitted:String(r.fields?.number||'未关联')},
     {label:'关联发票文件',initial:'',submitted:String(r.fields?.matched_invoice_name||'—')}
    ]
   :Object.entries(res.labels).map(([k,v])=>({label:v,initial:String(initData[k]||''),submitted:String(r.fields[k]||'')}));
  let dSort='',dDir='asc';
  const dHeads=[];
  function renderDetailRows(){
   const ordered=detailRows.slice();
   if(dSort){
    ordered.sort((x,y)=>{
     const cmp=x[dSort].localeCompare(y[dSort],'zh-CN',{numeric:true,sensitivity:'base'});
     return dDir==='desc'?-cmp:cmp;
    });
   }
   tbody.replaceChildren();
   for(const item of ordered){
    const tr=el('tr');tr.append(el('td',item.label),el('td',item.initial,'iv-col-left'),el('td',item.submitted,'iv-col-left'+(item.initial!==item.submitted?' iv-check':'')));tbody.append(tr);
   }
   dHeads.forEach(({key,th,mark})=>{
    const on=dSort===key;
    th.setAttribute('aria-sort',on?(dDir==='asc'?'ascending':'descending'):'none');
    mark.textContent=on?(dDir==='asc'?'↑':'↓'):'↕';
   });
  }
  for(const [key,t] of [['label','字段'],['initial','OCR 初始值'],['submitted','提交值']]){
   const th=el('th'),trig=el('button',t,'learning-sort'),mark=el('span','↕','learning-sort-mark');
   trig.type='button';mark.setAttribute('aria-hidden','true');trig.append(mark);
   trig.onclick=()=>{dDir=dSort===key?(dDir==='asc'?'desc':'asc'):'asc';dSort=key;renderDetailRows()};
   th.append(trig);head.append(th);dHeads.push({key,th,mark});
  }
  thead.append(head);table.append(thead,tbody);
  renderDetailRows();
  info.append(table,el('h3','处理历史'));
  for(const e of data.events){
   const changes=Array.isArray(e.details?.changes)?e.details.changes:[];
   const reasonText=typeof e.details?.reason==='string'?e.details.reason.trim():'';
   if(changes.length||reasonText){
    const ev=el('div','','ic-event-item');
    ev.append(el('div',new Date(e.created).toLocaleString()+' · '+(e.actor__username||'系统')+' · '+e.note,'ic-event-head'));
    if(reasonText&&!String(e.note||'').includes(reasonText))ev.append(el('div','修改原因：'+reasonText,'ic-event-reason'));
    if(changes.length){
     const diffs=el('div','','ic-event-diffs');
     for(const ch of changes){
      const line=el('div','','ic-event-diff');
      line.append(el('b',(ch.label||ch.field||'字段')+'：'),el('span',ch.before||'（空）','ic-diff-old'),' → ',el('span',ch.after||'（空）','ic-diff-new'));
      diffs.append(line);
     }
     ev.append(diffs);
    }
    info.append(ev);
   }else{
    info.append(msg(new Date(e.created).toLocaleString()+' · '+(e.actor__username||'系统')+' · '+e.note+
      (e.details.provider?' · '+e.details.provider.code+' '+e.details.provider.sign+' '+e.details.provider.message:'')+(e.details.offset?' · 冲红 '+e.details.offset:'')));
   }
  }
  if(!readOnly&&(r.review||r.can_verify||r.can_delete)){
   const tools=box();
   const note=(r.review||r.can_verify)?field(tools,'复核依据 / 人工查验记录（严格模式放行至少六字，立即验真可留空）'):null;
   const offset=(r.review&&r.state==='partial')?field(tools,'已确认冲红金额'):null;
   const actions=row();
   if(!isAtt){
    const go=link('税务总局查验平台 ↗','https://inv-veri.chinatax.gov.cn/fpcygzfw/national-invoice-check');go.target='_blank';go.rel='noopener noreferrer';
    actions.append(go);
   }
   tools.append(actions);d.append(tools);
   if(r.can_verify){
    actions.append(btn(r.checked?'立即复验（百度API）':'立即验真（百度API）',async()=>{
     await post('verify',{id:r.id});d.close();await reload();
    },true));
   }
   if(r.review){
    for(const [action,label] of Object.entries({link:'关联留档',reject:'拒绝入库',pass:'确认复核通过'})){
     if(action==='link'&&r.state!=='duplicate'||action==='pass'&&!['partial','review','approval','retry','missing','archived'].includes(r.state))continue;
     actions.append(btn(label,async()=>{
      await post('review',{id:r.id,action,note:note?note.value:'',offset:offset?.value||''});d.close();await reload();
     },action==='pass'&&!r.can_verify));
    }
   }
   if(r.can_delete){
    const attCnt=r.attachment_count||0;
    actions.append(btn(isAtt?'删除附件':'删除票据',async()=>{
     if(!win.confirm('确认删除「'+r.name+'」'+(attCnt?'（含 '+attCnt+' 份关联附件将一并移入回收站）':'')+(r.published?'并同步移入回收站？':'？')))return;
     await post('delete',{id:r.id});d.close();await reload();
    },'iv-danger'));
   }
  }
 }

 async function apiPanel(host){
  const r=await post('usage');
  const b=r.baidu||{};
  const engines=b.ocr_engines||{
   vat_invoice:'增值税发票识别（结构化字段）',
   general_basic:'通用文字识别（标准版）',
   general:'通用文字识别（标准含位置版）',
   accurate_basic:'通用文字识别（高精度版）',
   accurate:'通用文字识别（高精度含位置版）'
  };

  // Card 1: Baidu OCR API Engine & Credentials
  const ocrCard=box();
  const ocrHead=row(el('h3','百度智能云 OCR 接口调用'));
  const consoleLink=link('前往百度智能云控制台 ↗','https://console.bce.baidu.com/ai-engine/ocr/overview/index');
  consoleLink.target='_blank';consoleLink.rel='noopener noreferrer';
  ocrHead.append(consoleLink);
  const statusLine=el('div','','iv-api-status');
  function renderStatus(cfg){
   statusLine.replaceChildren(
    el('span',cfg.configured?(cfg.has_credentials?'已配置页面凭证（'+cfg.ak_hint+'）':'使用服务器环境变量凭证'):'尚未配置百度凭证',
     'iv-pill '+(cfg.configured?'iv-pill-ok':'iv-pill-warn')),
    el('span','当前 OCR 接口：'+(engines[cfg.ocr_engine]||cfg.ocr_engine),'iv-pill'),
    el('span',cfg.verify_configured?'发票验真凭证已就绪':'发票验真凭证未就绪','iv-pill '+(cfg.verify_configured?'iv-pill-ok':'iv-pill-warn'))
   );
  }
  renderStatus(b);
  const ocrGrid=el('div','','iv-fields');
  const engineSel=field(ocrGrid,'百度 OCR 识别接口',b.ocr_engine||'vat_invoice',engines);
  const akInput=field(ocrGrid,'API Key','');
  akInput.placeholder=b.has_credentials?'已加密保存（'+b.ak_hint+'），留空保持不变':'请输入百度智能云 API Key';
  const skInput=field(ocrGrid,'Secret Key','',null,'password');
  skInput.placeholder=b.has_credentials?'已加密保存，留空保持不变':'请输入百度智能云 Secret Key';
  const clearWrap=el('div');
  const clearCred=field(clearWrap,'清除已保存的页面凭证（恢复仅读取环境变量）',false,null,'checkbox');
  clearWrap.hidden=!b.has_credentials;
  const ocrResult=msg('','iv-feedback');
  const saveOcrBtn=btn('保存 OCR 接口与凭证',async()=>{
   const reply=await post('baidu',{ocr_engine:engineSel.value,ak:akInput.value,sk:skInput.value,clear_credentials:clearCred.checked});
   akInput.value='';skInput.value='';clearCred.checked=false;
   clearWrap.hidden=!reply.baidu.has_credentials;
   akInput.placeholder=reply.baidu.has_credentials?'已加密保存（'+reply.baidu.ak_hint+'），留空保持不变':'请输入百度智能云 API Key';
   skInput.placeholder=reply.baidu.has_credentials?'已加密保存，留空保持不变':'请输入百度智能云 Secret Key';
   renderStatus(reply.baidu);
   ocrResult.textContent='百度 OCR 配置已加密保存（当前接口：'+(engines[reply.baidu.ocr_engine]||reply.baidu.ocr_engine)+'）。';
  },true);
  const testOcrBtn=btn('测试连通性',async()=>{
   const reply=await post('baidu_test',{service:'ocr',ak:akInput.value,sk:skInput.value});
   ocrResult.textContent=reply.message;
  });
  ocrCard.append(ocrHead,statusLine,
   msg('密钥在服务端加密存储，不回传明文。选用 4 款「通用文字识别」时将提取文本后自动解析票面字段；选用「增值税发票识别」将直接返回结构化发票字段。'),
   ocrGrid,clearWrap,row(saveOcrBtn,testOcrBtn),ocrResult);

  // Card 2: Baidu Invoice Verification (vat_invoice_verification) & Batch Trigger
  const verifyCard=box(el('h3','百度发票真伪核验（vat_invoice_verification）'));
  verifyCard.append(msg('系统内置百度智能云「增值税发票验真」接口。目录开启强制核验时上传后自动验真；对于已入库但标记为「仅识别，未验真」的发票，管理员可在总览明细单行点击「验真」/勾选「批量验真」，或在此一键发起全站补验。'));
  const unverifiedNote=el('div','','iv-summary');
  const unverifiedStrong=el('strong',String(r.unverified_count||0));
  const uBox=el('div');uBox.append(el('small','当前已入库但未验真发票'),unverifiedStrong);
  const apiModeBox=el('div');apiModeBox.append(el('small','验真接口'),el('strong','vat_invoice_verification'));
  unverifiedNote.append(uBox,apiModeBox);
  const sepWrap=el('div');
  const sepVerify=field(sepWrap,'为发票验真使用独立 API Key / Secret Key（默认与上方 OCR 共用同一组凭证）',!!b.separate_verify,null,'checkbox');
  const verifyGrid=el('div','','iv-fields');
  const vakInput=field(verifyGrid,'验真 API Key','');
  vakInput.placeholder=b.has_verify_credentials?'已加密保存（'+b.verify_ak_hint+'），留空保持不变':'请输入验真应用 API Key';
  const vskInput=field(verifyGrid,'验真 Secret Key','',null,'password');
  vskInput.placeholder=b.has_verify_credentials?'已加密保存，留空保持不变':'请输入验真应用 Secret Key';
  const clearVerifyWrap=el('div');
  const clearVerifyCred=field(clearVerifyWrap,'清除独立验真凭证',false,null,'checkbox');
  const toggleVerifyFields=()=>{
   verifyGrid.hidden=!sepVerify.checked;
   clearVerifyWrap.hidden=!sepVerify.checked||!b.has_verify_credentials;
  };
  sepVerify.onchange=toggleVerifyFields;toggleVerifyFields();
  const verifyResult=msg('','iv-feedback');
  const saveVerifyBtn=btn('保存验真凭证设置',async()=>{
   const reply=await post('baidu',{separate_verify:sepVerify.checked,verify_ak:vakInput.value,verify_sk:vskInput.value,clear_verify_credentials:clearVerifyCred.checked});
   vakInput.value='';vskInput.value='';clearVerifyCred.checked=false;
   b.has_verify_credentials=reply.baidu.has_verify_credentials;
   b.verify_ak_hint=reply.baidu.verify_ak_hint;
   vakInput.placeholder=reply.baidu.has_verify_credentials?'已加密保存（'+reply.baidu.verify_ak_hint+'），留空保持不变':'请输入验真应用 API Key';
   vskInput.placeholder=reply.baidu.has_verify_credentials?'已加密保存，留空保持不变':'请输入验真应用 Secret Key';
   renderStatus(reply.baidu);toggleVerifyFields();
   verifyResult.textContent='验真凭证配置已保存。';
  });
  const testVerifyBtn=btn('测试验真凭证连通性',async()=>{
   const reply=await post('baidu_test',{service:'verify',ak:sepVerify.checked?vakInput.value:akInput.value,sk:sepVerify.checked?vskInput.value:skInput.value});
   verifyResult.textContent=reply.message;
  });
  const verifyAllBtn=btn('一键核验全部未验真发票（'+(r.unverified_count||0)+' 张）',async()=>{
   const listed=await post('verify',{list_unverified:true});
   if(!listed.items||!listed.items.length){
    verifyResult.textContent='当前没有待验真的发票。';
    unverifiedStrong.textContent='0';verifyAllBtn.disabled=true;
    return;
   }
   if(!win.confirm('确认对当前 '+listed.items.length+' 张未验真发票逐一调用百度发票验真接口？'))return;
   await runForegroundVerify(listed.items,'全站未验真发票核验进度',async()=>{
    const latest=await post('usage');
    const n=latest.unverified_count||0;
    unverifiedStrong.textContent=String(n);
    verifyAllBtn.textContent='一键核验全部未验真发票（'+n+' 张）';
    verifyAllBtn.disabled=!(n>0);
    verifyResult.textContent='全站核验流程已结束，当前剩余未验真发票 '+n+' 张。';
   });
  },true);
  verifyAllBtn.disabled=!(r.unverified_count>0);
  verifyCard.append(unverifiedNote,sepWrap,verifyGrid,clearVerifyWrap,row(verifyAllBtn,saveVerifyBtn,testVerifyBtn),verifyResult);

  // Card 3: Cloud Usage Statistics, Local Tools & Flexible Quota Limits
  const quotaCard=box(el('h3','全站云端用量与限额控制'));
  const usageMetrics=el('div','','iv-summary');
  [['本月调用次数',String(r.used.calls)],['今日调用次数',String(r.used.today)],['本月预估费用','¥'+r.used.estimate],
   ['本地解析环境',Object.entries(r.tools).map(([k,v])=>k+(v?' ✓':' ✗')).join(' · ')]].forEach(([k,v])=>{
   const item=el('div');item.append(el('small',k),el('strong',v));usageMetrics.append(item);
  });
  const limitGrid=el('div','','iv-fields'),inputs={};
  for(const [k,v] of Object.entries({daily:'每日调用上限（0 不限）',budget:'每月费用上限（元，0 不限）',ocrPrice:'OCR 单次估价（元，免费填 0）',verifyPrice:'验真单次估价（元，免费填 0）'}))
   inputs[k]=field(limitGrid,v,r.limits[k],null,'number');
  const limitResult=msg('','iv-feedback');
  quotaCard.append(usageMetrics,
   msg('使用百度免费额度时，可将单价和每月费用上限保持为 0（不拦截调用）；填写正数上限后将自动按日次数或月预算限流预警。'+(r.alert?' 当前已触发 '+r.alert+'% 预警线。':'')),
   limitGrid,
   row(btn('保存限额设置',async()=>{
    await post('usage',{limits:Object.fromEntries(Object.entries(inputs).map(([k,x])=>[k,x.value]))});
    limitResult.textContent='限额设置已保存。';
   },true),limitResult));

  host.append(ocrCard,verifyCard,quotaCard);
 }

 async function admin(host,subview){
  mount(host);
  let latestAll=await post('folders');
  const buttons=row(),body=el('div');
  host.append(buttons,body);
  let initial=null;
  function section(label,display){
   const item=btn(label,async b=>{
    for(const child of buttons.children)child.classList.toggle('iv-main',child===b);
    const next=el('div');body.replaceChildren(next);await display(next);
   });buttons.append(item);initial=label==='文件夹规则'&&subview==='rules'?item:initial||item;
   return item;
  }
  const has=k=>api.getUser().is_superuser||api.getUser().permissions?.includes(k);
  const canList=['invoice_review','invoice_stats','invoice_original','invoice_correct'].some(has);
  if(canList){
   section('总览与明细',next=>listing(next,false,latestAll,'','overview'));
   const reviewTab=section('异常与复核',next=>listing(next,false,latestAll,subview==='approval'?'approval':'issues','review'));
   if(['approval','review'].includes(subview))initial=reviewTab;
  }
  const filterConfigurable=list=>(list.folders||[]).filter(f=>f.has_folder_rule&&(f.can_config!==undefined?f.can_config:(list.can_publish||f.caps.some(k=>['invoice_verify','invoice_cost','invoice_ocr'].includes(k)))));
  const hasAnyConfigAccess=latestAll.can_publish||['invoice_verify','invoice_cost','invoice_ocr'].some(has);
  if(hasAnyConfigAccess)section('文件夹规则',async next=>{
   let currentChoices=filterConfigurable(latestAll);
   if(!currentChoices.length){
    next.append(box(el('h3','管理规则 · 发票文件夹'),msg('当前暂无已关联「规则文件夹」的目录。请先在「管理页面 → 资源与管理 → 规则文件夹」中为目标文件夹应用规则，再回到此处配置发票规则。')));
    return;
   }
   let currentId=currentChoices[0]?.id||'';
   let loadSeq=0,editorHolder=null;
   const treeState={expanded:new Set(),activeLib:'',statusFilter:'all',searchText:''};
   const split=el('div','','iv-rules-split');
   const treePane=el('div','','iv-rules-tree-pane');
   const editorPane=el('div','','iv-rules-editor-pane');
   split.append(treePane,editorPane);
   next.append(split);
   let treeCtrl=null;
   async function refreshFolders(freshPayload){
    latestAll=freshPayload||await post('folders');
    currentChoices=filterConfigurable(latestAll);
    if(currentId&&!currentChoices.some(f=>f.id===currentId))currentId=currentChoices[0]?.id||'';
    if(treeCtrl)treeCtrl.update(currentChoices,currentId);
    return latestAll;
   }
   async function openFolder(id){
    currentId=id;editorHolder=null;
    const ticket=++loadSeq;
    editorPane.replaceChildren(box(msg('正在加载目录规则…')));
    try{
     const holder=el('div');
     await settings(holder,id,latestAll,()=>refreshFolders());
     if(ticket!==loadSeq)return;
     editorHolder=holder;
     editorPane.replaceChildren(holder);
    }catch(err){
     if(ticket!==loadSeq)return;
     editorPane.replaceChildren(box(msg(err.message||'目录规则加载失败','iv-err-text')));
    }
   }
   treeCtrl=createInvoiceFolderTree({
    folders:currentChoices,
    selectedId:currentId,
    checkable:has("invoice_ocr")||has("invoice_verify"),
    title:'管理规则 · 发票文件夹',
    emptyText:'当前暂无已关联「规则文件夹」的目录，请先在「资源与管理 → 规则文件夹」中配置。',
    state:treeState,
    onSelect:folder=>{if(folder)openFolder(folder.id)},
    onApply:async(plan)=>{
     const snap=editorHolder&&editorHolder._readDraft?editorHolder._readDraft():{options:{ocr:true},mapping:null,source_rule_id:'',publication:undefined};
     const res=await post('apply_rules',{
      apply_ids:plan.apply_ids,
      disable_ids:plan.disable_ids,
      clear_ids:plan.clear_ids,
      options:snap.options,
      ...(snap.mapping!==null?{mapping:snap.mapping,source_rule_id:snap.source_rule_id}:{}),
      ...(snap.publication!==undefined?{publication:snap.publication}:{})
     });
     await refreshFolders(res);
     if(currentId)await openFolder(currentId);
     win.dispatchEvent(new win.Event('cabin-invoice-policy'));
     const parts=[];
     if(res.applied)parts.push('已应用到 '+res.applied+' 个目录');
     const removed=(res.disabled||0)+(res.cleared||0);
     if(removed)parts.push('已取消 '+removed+' 个目录的发票规则');
     return parts.length?parts.join('，')+'。':'规则已更新。';
    }
   });
   treePane.append(treeCtrl.element);
   if(currentId)await openFolder(currentId);
  });
  if(has('invoice_cost'))section('调用API',next=>apiPanel(next));
  if(initial)initial.click();else body.append(msg('暂无获授权的发票目录。'));
 }
 return {admin,setup};
}

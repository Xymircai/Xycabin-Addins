// Loaded with the library chunk. Only graph definitions go through autosave.
function createFinProjects(doc,win,api,library){
 "use strict";
 const BASE="/api/projects/", W=204,H=92,DX=270,DY=122, keys=new Map();
 let owner=null,area=null,desk=null,epoch=0;
 const copy=value=>JSON.parse(JSON.stringify(value));
 const symbols={
  plus:"M12 5v14M5 12h14",minus:"M5 12h14",back:"m14 6-6 6 6 6",down:"m6 9 6 6 6-6",close:"M6 6l12 12M6 18 18 6",
  child:"M4 4v7q0 3 3 3h6m-3-3 3 3-3 3M18 10v8m-4-4h8",
  parallel:"M4 5h16M4 12h8m4 3h6m-3-3v6M4 19h8",join:"M3 5h5l4 7-4 7H3m9-7h9m0 0-4-4m4 4-4 4",
  layout:"M3 9h6v6H3Zm12-6h6v6h-6Zm0 12h6v6h-6ZM9 12h3m3-6h-3v12h3",
  play:"M6 4 20 12 6 20Z",stop:"M5 5h14v14H5Z",fit:"M4 9V4h5m6 0h5v5m0 6v5h-5m-6 0H4v-5",
  model:"M4 7 12 3l8 4v10l-8 4-8-4Zm0 0 8 5 8-5m-8 5v9",more:"M5 12h.1m6.9 0h.1m6.9 0h.1",
  check:"m4 12 5 5L20 6",file:"M14 3H5v18h14V8Zm0 0v5h5M9 13h6m-6 4h4",
  undo:"m8 5-5 5 5 5m-5-5h11a6 6 0 0 1 6 6v2",redo:"m16 5 5 5-5 5m5-5H10a6 6 0 0 0-6 6v2",
  time:"M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0ZM12 7v5l3 2",pin:"M12 2v20M2 12h20M19 12a7 7 0 1 1-14 0 7 7 0 0 1 14 0",
  trash:"M4 6h16M9 6V3h6v3M6 6l1 15h10l1-15m-8 4v7m4-7v7",edit:"m5 15 12-12 4 4L9 19l-6 2ZM14 6l4 4",
  search:"M16 16l5 5M18 10A8 8 0 1 1 2 10a8 8 0 0 1 16 0",log:"M9 6h12M9 12h12M9 18h12M3 6h1M3 12h1M3 18h1",
  auto:"M13 3 4 14h7l-1 7 10-12h-8Z",help:"M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0ZM9 9a3 3 0 1 1 4 3q-1 .5-1 2m0 3v.1",
  hand:"M9 11V5a1.5 1.5 0 0 1 3 0v6-7a1.5 1.5 0 0 1 3 0v7-5a1.5 1.5 0 0 1 3 0v6-3a1.5 1.5 0 0 1 3 0v6q0 6-6 6h-3q-3 0-5-3l-4-6q0-3 3-2l3 3Z",
  export:"M12 3v11m-4-4 4 4 4-4M4 15v5h16v-5"
 };
 function el(tag,cls,text){
  const e=doc.createElement(tag);if(cls)e.className=cls;if(text!=null)e.textContent=text;return e;
 }
 function icon(id){
  const svg=doc.createElementNS("http://www.w3.org/2000/svg","svg"),p=doc.createElementNS(svg.namespaceURI,"path");
  svg.setAttribute("viewBox","0 0 24 24");svg.setAttribute("aria-hidden","true");svg.classList.add("pm-icon");
  p.setAttribute("d",symbols[id]);svg.append(p);return svg;
 }
 function btn(label,symbol,fn,cls="",compact=false){
  const b=el("button","pm-btn "+cls);b.type="button";b.setAttribute("aria-label",label);b.title=label;
  if(symbol)b.append(icon(symbol));
  if(!compact)b.append(el("span","",label));
  b.addEventListener("click",fn);
  return b;
 }
 function input(value,limit,kind="text"){
  const e=el(kind==="textarea"?"textarea":"input","pm-field");
  if(kind!=="textarea")e.type=kind;
  e.value=value||"";e.maxLength=limit;e.autocomplete=kind==="password"?"new-password":"off";return e;
 }
 function select(options,value){
  const e=el("select","pm-field");
  for(const [id,text] of options){const opt=el("option","",text);opt.value=id;e.append(opt)}
  e.value=value;return e;
 }
 function field(title,element){
  const label=el("label","pm-label");label.append(el("span","",title),element);return label;
 }
 function row(...items){const r=el("div","pm-line");r.append(...items);return r}
 function link(title,route){
  const a=el("a","pm-btn",title);return cabinLink(a,route);
 }
 const copyLimits="TXT、MD、CSV、JSON、Word、Excel、PPT 或文字版 PDF。仅保留提取的文字，每份最多 5 MiB、3 万字。";
 const names={ready:"待执行",locked:"等待前置",running:"执行中",review:"待确认",manual:"待填写",done:"已完成",error:"执行失败",
   start:"启动导图",single:"单独执行",finish:"流程完成",wait:"等待处理",stop:"已停止",interrupted:"运行中断，请核对后继续",busy:"执行通道繁忙，请稍后重试",reset:"已重置相关结果"};
 function note(text){return el("p","pm-note",text)}
 function uid(){
  return "n"+Array.from(win.crypto.getRandomValues(new Uint32Array(3)),x=>x.toString(36)).join("");
 }
 function task(name,after=[],provider="deepseek",model="deepseek-flash"){
  return {id:uid(),kind:"task",name,after,x:0,y:0,prompt:"",files:[],provider,model,review:"inherit"};
 }
 function join(after){return {id:uid(),kind:"join",name:"汇总框",after,x:0,y:0}}
 function byId(nodes,id){return nodes.find(n=>n.id===id)}
 function descendants(nodes,ids){
  const found=new Set(ids);
  for(let i=0;i<nodes.length;i++){
   const count=found.size;
   for(const n of nodes)if(n.after.some(k=>found.has(k)))found.add(n.id);
   if(count===found.size)break;
  }
  return found;
 }
 // Rank by longest path, then center parents over the occupied space of their children.
 function arrange(nodes){
  const ranks=new Map(),groups=[];
  for(let i=0;i<nodes.length&&ranks.size<nodes.length;i++){
   for(const n of nodes){
    if(ranks.has(n.id)||n.after.some(id=>!ranks.has(id)))continue;
    const level=n.after.length?Math.max(...n.after.map(id=>ranks.get(id)))+1:0;
    ranks.set(n.id,level);(groups[level]||=[]).push(n);
   }
  }
  if(ranks.size!==nodes.length)return;
  const full=Math.max(1,...groups.map(g=>g.length))*DY;
  for(let i=groups.length-1;i>=0;i--){
   const group=groups[i];
   group.forEach((n,j)=>{
    n.x=60+i*DX;
    const children=nodes.filter(c=>c.after.includes(n.id));
    n.y=children.length?Math.round(children.reduce((s,k)=>s+k.y,0)/children.length):60+(full-group.length*DY)/2+j*DY;
   });
   group.sort((a,b)=>a.y-b.y);
   const desired=group.reduce((a,b)=>a+b.y,0);
   for(let j=1;j<group.length;j++)group[j].y=Math.max(group[j].y,group[j-1].y+DY);
   const shift=Math.min(group[0].y-60,Math.round((group.reduce((a,b)=>a+b.y,0)-desired)/group.length));
   group.forEach(n=>{n.y-=shift});
  }
  // A single expanding branch at the right edge should remain centered on its parent.
  const last=groups.at(-1);
  if(last?.length&&last[0].after.length===1&&last.every(n=>n.after.length===1&&n.after[0]===last[0].after[0])){
   const parent=byId(nodes,last[0].after[0]),top=Math.max(16,Math.round(parent.y-(last.length-1)*DY/2));
   last.forEach((n,i)=>n.y=top+i*DY);
  }
 }
 function example(){
  const list=[];
  function add(name,prev,prompt){
   const n=task(name,prev?[prev.id]:[]);n.prompt=prompt+"。请用三条简明要点回答。";list.push(n);return n;
  }
  const a=add("A　需求梳理",null,"为一个企业数字化项目整理目标、范围和交付物"),
        b=add("B　资源盘点",null,"列出项目需要的团队角色、资料与工具"),
        gate=join([a.id,b.id]);
  gate.name="A + B 汇总";list.push(gate);
  const c=add("C　项目计划",gate,"结合两份前置结果制定项目计划"),
        d=add("D　执行方案",gate,"结合两份前置结果制定执行方案");
  ["进度安排","职责分配","预算计划","风险清单"].forEach((name,i)=>add("C"+(i+1)+"　"+name,c,"根据项目计划编制"+name));
  const d1=add("D1　数据准备",d,"根据执行方案提出数据准备清单");
  ["任务实施","质量复核","成果交付"].forEach((name,i)=>add("D"+(i+2)+"　"+name,d,"根据执行方案列出"+name+"的关键环节"));
  add("D1.1　数据收集",d1,"根据准备清单制定收集方案");
  add("D1.2　数据校验",d1,"根据准备清单制定数据校验规则");
  arrange(list);
  return {title:"项目协作示例",graph:{mode:"review",nodes:list},progress:{},running:false,revision:0};
 }
 function mount(user,stamp){
  const alive=()=>stamp===epoch;
  const online=!!user&&api.isOnline();
  const root=el("section","pm-desk");root.id="project-desk";root.setAttribute("aria-label","项目集成管理");
  library.before(root);area=root;
  let current=null,config={maps:[],providers:{deepseek:{name:"DeepSeek",model:"deepseek-flash"}},shortcuts:{child:"Tab",parallel:"Enter",join:"Ctrl+R"}},
      selected=[],inspect=false,dirty=false,conflict=false,busy=false,saving=null,saveTimer=0,change=0,pollTimer=0,toastTimer=0,
      history=[],redo=[],scale=1,tx=0,ty=0,gesture=null,modal=null,moreSelect=false,autoFit=true,whichTab="edit",
      defaultProvider="deepseek",models={},defaultMode="review",polling=false,attaching=0;
  const board=el("div","pm-board"),stage=el("div","pm-stage"),surface=el("div","pm-world"),wire=doc.createElementNS("http://www.w3.org/2000/svg","svg");
  wire.classList.add("pm-wires");wire.setAttribute("aria-hidden","true");
  const cards=el("div","pm-cards"),panel=el("aside","pm-panel"),bar=el("div","pm-top"),toolbar=el("div","pm-toolbar"),
    foot=el("div","pm-foot"),feedback=el("div","pm-feedback"),status=el("span","pm-sync"),meter=el("div","pm-meter"),
    zoom=el("div","pm-zoom"),percent=el("span","pm-percent"),empty=el("div","pm-empty");
  feedback.hidden=true;feedback.setAttribute("role","status");panel.hidden=true;panel.setAttribute("aria-label","节点详情");
  stage.tabIndex=0;stage.setAttribute("aria-label","任务画布，选择节点后可使用快捷键。按 Esc 返回普通键盘导航。");
  surface.append(wire,cards);stage.append(surface,empty);
  board.append(stage,panel);
  root.append(bar,toolbar,board,foot,feedback);
  function tell(message,bad=false){
   clearTimeout(toastTimer);feedback.hidden=false;feedback.classList.toggle("bad",bad);feedback.textContent=message;
   toastTimer=setTimeout(()=>feedback.hidden=true,bad?6500:3000);
  }
  function showDialog(title,body,actions=[]){
   if(modal)modal.close();
   const box=el("dialog","pm-dialog"),head=el("div","pm-dialog-head"),close=()=>box.close();
   box.setAttribute("aria-label",title);
   head.append(el("h2","",title),btn("关闭","close",close,"",true));
   box.append(head,body);
   if(actions.length){const tail=row(...actions);tail.classList.add("pm-dialog-foot");box.append(tail)}
   box.addEventListener("close",()=>{if(modal===box)modal=null;box.remove()});
   box.addEventListener("click",e=>{if(e.target===box){const r=box.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)close()}});
   root.append(box);modal=box;box.showModal();return box;
  }
  function confirmAction(title,message,yes,fn,danger=false){
   const body=el("div","pm-dialog-body");body.append(el("p","",message));
   const box=showDialog(title,body,[btn("取消",null,()=>box.close()),btn(yes,null,()=>{box.close();fn()},danger?"pm-danger":"pm-primary")]);
  }
  function signIn(){
   if(!api.isOnline()){tell("离线版提供示例预览，请在网站登录后使用。");return}
   win.cabinRequireLogin(root,()=>{if(alive())open(api.getUser())});
  }
  function editable(){
   if(attaching){tell("请等待附件读取完成。");return false}
   if(!online){signIn();return false}
   if(!current||busy||current.running||conflict){tell(conflict?"请先处理保存冲突。":"请等待运行结束或先停止。");return false}
   return true;
  }
  const drafts=new Map();
  function draftId(n,s){return n.id+"|"+s.at+"|"+s.status}
  function priorResults(n){
   const details=el("details","pm-deps"),seen=new Set(),items=[];
   function gather(id){
    if(seen.has(id))return;
    seen.add(id);
    const prev=byId(nodes(),id);
    if(prev.kind==="join")prev.after.forEach(gather);
    else if(state(prev).status==="done")items.push(prev);
   }
   n.after.forEach(gather);
   if(!items.length)return null;
   details.append(el("summary","","查看前置结果 ("+items.length+")"));
   details.addEventListener("toggle",()=>{
    if(!details.open||details.childElementCount>1)return;
    for(const prev of items)details.append(el("h4","",prev.name),el("pre","pm-text",state(prev).text));
   });
   return details;
  }
  const nodes=()=>current.graph.nodes, state=n=>current.progress?.nodes?.[n.id]||{}, picked=()=>byId(nodes(),selected.at(-1));
  function statusOf(n){return state(n).status||(n.after.every(id=>current.progress?.nodes?.[id]?.status==="done")?"ready":"locked")}
  const providerName=n=>n.kind==="join"?"汇总框":n.provider==="manual"?"人工任务":config.providers[n.provider]?.name||n.provider;
  const graphPayload=()=>({title:current.title,graph:copy(current.graph)});
  const request=(path,data)=>api.request(BASE+path,data?{method:"POST",data}:{});
  function remember(){
   const entry=JSON.stringify(graphPayload());
   if(history.at(-1)!==entry){history.push(entry);if(history.length>25)history.shift()}
   redo=[];
  }
  function updateIndex(){
   if(!current?.id)return;
   const {id,title,revision,updated,running}=current;
   config.maps=[{id,title,revision,updated,running}, ...config.maps.filter(x=>x.id!==id)];
  }
  function saveState(){
   status.textContent=conflict?"版本冲突":attaching?"读取附件":!online?"预览":saving?"保存中":dirty?"待保存":current?.id?"已保存":"示例";
   status.classList.toggle("bad",conflict);
  }
  function changed(reset=[]){
   clearTimeout(saveTimer);dirty=true;change++;
   if(reset.length&&current.progress.nodes)for(const k of descendants(nodes(),reset)){
    const prev=current.progress.nodes[k];
    if(prev)drafts.delete(draftId({id:k},prev));
    delete current.progress.nodes[k];
   }
   saveState();saveTimer=setTimeout(save,650);
  }
  async function save(){
   clearTimeout(saveTimer);
   if(!alive()||conflict)return false;
   if(attaching){tell("附件还在读取，请稍候。");return false}
   if(saving){const ok=await saving;return ok&&dirty?save():ok}
   if(!online||!dirty)return true;
   const seq=change,source=current;
   saving=(async()=>{
    try{
     const data=graphPayload();
     const reply=source.id?await request(source.id+"/",{...data,action:"save",revision:source.revision}):await request("",data);
     if(!alive()||current!==source)return false;
     source.id=reply.id;source.updated=reply.updated;source.revision=reply.revision;
     if(change===seq){source.progress=reply.progress;dirty=false}
     updateIndex();if(change===seq)draw();return true;
    }catch(err){
     conflict=err.status===409;
     tell(err.message,true);return false;
    }finally{
     saving=null;saveState();updateControls();
    }
   })();
   saveState();return saving;
  }
  function resetView(data){
   drafts.clear();current=data;dirty=conflict=busy=false;clearTimeout(saveTimer);clearTimeout(pollTimer);change++;
   selected=[];history=[];redo=[];unlocked="";inspect=false;moreSelect=false;whichTab="edit";autoFit=true;
   updateIndex();render();win.requestAnimationFrame(()=>{if(alive())fit(false)});
   if(data.running)poll();
  }
  async function openMap(id,force=false){
   if(!alive()||busy)return;
   if((!force&&!await save())||!alive())return;
   busy=true;
   try{
    const data=await request(id+"/");
    if(alive()){modal?.close();resetView(data)}
   }catch(err){tell(err.message,true)}
   finally{busy=false}
  }
  async function create(data){
   if(!online)return signIn();
   if(busy||!await save()||!alive())return;
   busy=true;
   try{
    const next=await request("",data);
    if(alive()){modal?.close();resetView(next);tell("已创建「"+next.title+"」")}
   }catch(err){if(modal)modal.close();tell(err.message,true)}
   finally{busy=false}
  }
  function newMap(type="empty"){
   if(!online)return signIn();
   const body=el("div","pm-dialog-body"),name=input(type==="copy"?current.title.slice(0,76)+" 副本":type==="sample"?"项目协作示例":"新项目",80);
   body.append(field("导图名称",name),note(type==="copy"?"复制任务、连线和附件文字，不复制密钥与执行结果。":type==="sample"?"A、B 汇总后并行执行 C 和 D，D1 继续分支。示例默认逐项确认。":"从一个独立任务开始，按需拆分成并行任务。"));
   const add=()=>{
    if(!name.value.trim()){name.focus();return}
    const graph=type==="copy"?copy(current.graph):type==="sample"?example().graph:{mode:defaultMode,nodes:[newTask("第一个任务")]};
    if(type==="empty")arrange(graph.nodes);
    create({title:name.value.trim(),graph});
   };
   const box=showDialog("新建导图",body,[btn("取消",null,()=>box.close()),btn("创建导图","plus",add,"pm-primary")]);
   name.onkeydown=e=>{if(e.key==="Enter"&&!e.isComposing)add()};name.focus();name.select();
  }
  function newTask(name,after=[]){
   const p=defaultProvider,m=models[p]||config.providers[p]?.model||"";
   return task(name,after,p,m);
  }
  function rename(){
   if(!editable())return;
   const body=el("div","pm-dialog-body"),title=input(current.title,80);body.append(field("导图名称",title));
   function ok(){if(!title.value.trim())return title.focus();remember();current.title=title.value.trim();box.close();changed();render()}
   const box=showDialog("重命名导图",body,[btn("保存",null,ok,"pm-primary")]);
   title.onkeydown=e=>{if(e.key==="Enter"&&!e.isComposing)ok()};title.focus();title.select();
  }
  function download(name,content,type){
   const href=URL.createObjectURL(new Blob([content],{type}));
   const a=el("a");a.href=href;a.download=current.title.replace(/[\\/:*?"<>|]/g,"_")+name;a.click();
   win.setTimeout(()=>URL.revokeObjectURL(href),30000);
  }
  function report(){
   const lines=[current.title,"",new Date().toLocaleString("zh-CN")];
   for(const n of nodes()){
    lines.push("",n.name+"  ·  "+names[statusOf(n)],"前置任务  "+(n.after.map(id=>byId(nodes(),id).name).join("、")||"无"));
    if(n.kind==="task")lines.push(providerName(n)+"  "+n.model,"任务要求  "+n.prompt,"结果",state(n).text||state(n).message||"尚无结果");
   }
   download("-执行报告.txt","\ufeff"+lines.join("\r\n"),"text/plain;charset=utf-8");
  }

  function maps(){
   const body=el("div","pm-dialog-body");
   body.append(row(btn("新建导图","plus",()=>newMap(),"pm-primary"),btn("使用示例","layout",()=>newMap("sample"))));
   if(!config.maps.length)body.append(note("还没有保存导图。修改当前示例或新建自己的项目即可开始。"));
   const list=el("div","pm-list");
   for(const map of config.maps){
    const entry=btn(map.title,map.running?"play":"layout",()=>openMap(map.id),"pm-list-entry");
    entry.append(el("small","",map.id===current.id?"当前导图":map.running?"运行中":new Date(map.updated).toLocaleDateString("zh-CN")));
    if(map.id===current.id)entry.classList.add("is-on");
    list.append(entry);
   }
   body.append(list);showDialog("我的导图",body);
  }
  function log(){
   const body=el("div","pm-dialog-body"),list=el("div","pm-list");
   const events=current.progress?.events||[];
   body.append(note("最近 100 条动态　·　累计 "+(current.progress?.tokens||0).toLocaleString()+" tokens"));
   if(!events.length)body.append(note("运行后可以在这里查看任务记录。"));
   for(const e of events.slice().reverse()){
    const entry=row(el("small","",new Date(e.at).toLocaleString("zh-CN")),el("span","",e.name),el("strong","",names[e.action]||e.action));
    list.append(entry);
   }
   body.append(list);showDialog("执行记录",body,[btn("导出报告","export",report)]);
  }
  function help(){
   const body=el("div","pm-dialog-body");
   for(const [k,name] of [["child","添加子节点"],["parallel","添加并行节点"],["join","建立汇总框"]]){
    const item=row(el("strong","",name),el("kbd","",config.shortcuts[k]));body.append(item);
   }
   body.append(note("单击节点编辑，拖动节点或画布调整位置，滚轮缩放。选中节点且画布有焦点时快捷键才会生效。按 Esc 或 Shift + Tab 离开画布。"),
    note("按住 Shift 或使用「多选」选中两个以上任务，再创建汇总框。汇总框会等待全部前置任务完成，向子节点传递这些结果。只选一个任务时，会自动找出同级并行节点。"),
    note("先填写任务要求、选择服务商。人工任务不需要密钥。逐项确认模式下，打开待确认节点核对或修改结果，再确认并继续。已完成的节点不会重复付费执行。"),
    note("每张导图最多 80 个节点。修改已有任务内容会清除该任务与后续任务的结果，建议先导出报告。"));
   showDialog("画布与快捷键",body);
  }
  function more(){
   const body=el("div","pm-dialog-body pm-menu");
   function choice(s,i,fn,danger=false){body.append(btn(s,i,()=>{box.close();fn()},danger?"pm-danger":""))}
   choice("重命名导图","edit",rename);
   choice("复制当前导图","file",()=>newMap("copy"));
   choice("执行记录","time",log);
   choice("导出报告","export",report);
   choice("画布与快捷键","help",help);
   if(online&&current.id&&!current.running){
    choice("重置全部结果","undo",()=>confirmAction("重置进度","保留导图和附件，清除全部结果与执行记录。","确认重置",()=>command("reset"),true));
    choice("删除导图","trash",()=>confirmAction("删除导图","删除「"+current.title+"」及其所有节点、附件文字与结果，此操作无法撤销。","确认删除",()=>command("delete"),true),true);
   }
   const box=showDialog("导图选项",body);
  }
  function resolveConflict(){
   const body=el("div","pm-dialog-body");
   body.append(note("导图已经在其他页面更新。可将本页改动另存为新导图，或放弃本页改动后重新载入。"));
   const box=showDialog("选择要保留的版本",body,[btn("重新载入","undo",()=>{box.close();openMap(current.id,true)}),
    btn("另存副本","plus",async()=>{
     if(busy)return;
     busy=true;
     try{
      const reply=await request("",{title:current.title.slice(0,76)+" 副本",graph:current.graph});
      if(alive()){box.close();resetView(reply);tell("已保留副本")}
     }catch(err){box.close();tell(err.message,true)}finally{busy=false}
    },"pm-primary")]);
  }
  function providers(manual=true){
   const pairs=Object.entries(config.providers).map(([id,o])=>[id,o.name]);
   if(manual)pairs.push(["manual","人工任务"]);
   return pairs;
  }
  const validModel=value=>/^[A-Za-z0-9][A-Za-z0-9/._:+-]{0,95}$/.test(value)&&!/^sk-/i.test(value);
  function modelSettings(initial=defaultProvider){
   if(!online)return signIn();
   const body=el("div","pm-dialog-body"),which=select(providers(),initial),model=input("",96),secret=input("",512,"password"),
    address=note(""),result=note(""),fields=el("div","pm-config"),copyAll=el("input"),all=el("label","pm-check");
   copyAll.type="checkbox";all.append(copyAll,"同时应用到当前导图的全部 AI 节点");
   const test=btn("测试连接","auto",async()=>{
    if(!valid())return;
    const p=which.value,m=model.value.trim(),k=secret.value.trim();
    if(!k){secret.focus();result.textContent="请先填写密钥。";return}
    test.disabled=true;result.textContent="正在向所选服务商发送测试请求…";
    try{
     const r=await request("test/",{provider:p,model:m,key:k});
     if(box.open&&p===which.value&&m===model.value.trim()&&k===secret.value.trim())result.textContent="已连接 "+config.providers[p].name+"　·　"+r.tokens+" tokens";
    }catch(err){if(box.open&&p===which.value)result.textContent=err.message}
    finally{test.disabled=false}
   });
   function update(){
    const p=which.value,info=config.providers[p];
    result.textContent="";
    fields.hidden=!info;test.hidden=!info;all.hidden=!info||current.running||conflict;
    copyAll.checked=false;
    address.textContent=info?"API 地址　"+info.url:"运行到人工任务时暂停，填写结果后再继续。";
    model.value=models[p]||info?.model||"";secret.value=keys.get(p)||"";
   }
   function valid(){
    if(which.value==="manual")return true;
    if(!validModel(model.value.trim())){result.textContent="请填写有效的模型 ID。";model.focus();return false}
    if(secret.value.trim()&&!/^[!-~]{8,512}$/.test(secret.value.trim())){result.textContent="请检查密钥，不能包含空格。";secret.focus();return false}
    return true;
   }
   function apply(){
    if(!alive()||!valid())return;
    const p=which.value,k=secret.value.trim(),m=model.value.trim();
    if(p!=="manual"){
     if(k)keys.set(p,k);else keys.delete(p);
     models[p]=m;
    }
    defaultProvider=p;
    const allAI=copyAll.checked&&!all.hidden;
    box.close();
    if(allAI&&editable()){
     const targets=nodes().filter(n=>n.kind==="task"&&n.provider!=="manual"&&(n.provider!==p||n.model!==m));
     if(targets.length){
      const updateAll=()=>{remember();for(const n of targets){n.provider=p;n.model=m}changed(targets.map(n=>n.id));render()};
      confirmAction("批量修改模型","将修改 "+targets.length+" 个节点，重置相关节点及后续结果。","应用模型",updateAll);
      return;
     }
    }
    tell("已设置新任务的默认模型。"+(p==="manual"?"":k?"密钥仅在本页内存中使用。":"当前服务商未保留密钥。"));
   }
   secret.placeholder="输入 API Key，留空可清除";secret.spellcheck=false;
   fields.append(field("模型 ID",model),field("API Key",secret),all,
    note("密钥仅在当前页面使用，退出导图或刷新后需重新填写。测试会发出一条简短请求，可能产生费用。"));
   which.onchange=update;model.oninput=secret.oninput=()=>result.textContent="";
   result.setAttribute("role","status");result.classList.add("pm-message");
   body.append(field("新任务的默认服务商",which),address,fields,result);
   const box=showDialog("模型设置",body,[test,btn("应用设置","check",apply,"pm-primary")]);
   box.addEventListener("close",()=>{secret.value=""});update();
  }
  function chooseApproval(){
   const waiting=nodes().filter(n=>["review","manual"].includes(statusOf(n)));
   if(waiting.length){focusNode(waiting[0],true);return true}
   return false;
  }
  function readyTasks(){
   return nodes().filter(n=>n.kind==="task"&&statusOf(n)==="ready");
  }
  function start(n=null,retry=false){
   if(!online)return signIn();
   if(!editable())return;
   if(!n&&nodes().length&&nodes().every(k=>statusOf(k)==="done"))return report();
   if(!n&&!readyTasks().length){
    if(chooseApproval())return;
    const failed=nodes().find(k=>statusOf(k)==="error");
    if(failed){focusNode(failed,true);return}
    return tell(nodes().length?"所有任务均已完成，可导出报告或重置进度。":"请先添加任务。");
   }
   const pending=n?[n]:nodes().filter(k=>k.kind==="task"&&!state(k).status);
   const services=new Map();
   for(const t of pending)if(t.provider!=="manual")services.set(t.provider,1+(services.get(t.provider)||0));
   for(const provider of services.keys())if(!keys.has(provider)){
    return modelSettings(provider);
   }
   const body=el("div","pm-dialog-body");
   body.append(el("strong","",n?n.name:current.title));
   if(retry)body.append(note("重新执行会清除该节点及其下游结果。已发出的请求可能已计费。"));
   if(services.size){
    for(const [id,count] of services){
     const details=config.providers[id];
     body.append(row(el("strong","",details.name),el("span","",count+" 个任务")),note(details.url));
    }
    body.append(note("运行时将把对应任务的名称、要求、附件文字和前置结果发送至上述服务商，可能产生费用。请先核对权限并移除敏感信息。"));
   }else body.append(note("本次仅包含人工任务，无需调用模型。"));
   if(!n)body.append(note("每次最多并行执行 3 项任务。关闭页面后仍会运行，遇到人工任务或待确认结果时，对应分支暂停。"));
   const box=showDialog(n?"执行单个任务":"运行导图",body,[btn("取消",null,()=>box.close()),btn("确认运行","play",async()=>{
    box.close();
    if(!alive()||root.hidden)return;
    if(!current.id)changed();
    const credentials=Object.fromEntries([...services.keys()].map(id=>[id,keys.get(id)]));
    await command(retry?"retry":"start",{keys:credentials,node:n?.id||""});
   },"pm-primary")]);
  }
  async function command(action,data={}){
   if(!alive()||busy||attaching||!online||!current)return false;
   busy=true;clearTimeout(pollTimer);updateControls();
   try{
    if(!await save()||!alive()||!current.id||root.hidden)return false;
    const id=current.id,rev=current.revision;
    let reply;
    try{reply=await request(id+"/",{action,revision:rev,...data})}
    catch(err){
     if(err.status!==409||!["approve","stop"].includes(action))throw err;
     const next=await request(id+"/");
     if(!alive()||id!==current.id)return false;
     // An unrelated parallel result may have arrived between polls.
     if(action==="stop"&&!next.running){current=next;render();return true}
     if(!current.running||!next.running||current.run_id!==next.run_id||
       (action==="approve"&&current.progress.nodes[data.node]?.at!==next.progress.nodes[data.node]?.at)){
      current=next;render();throw err;
     }
     reply=await request(id+"/",{action,revision:next.revision,...data});
    }
    if(!alive()||id!==current.id)return false;
    if(action==="delete"){
     config.maps=config.maps.filter(m=>m.id!==id);
     resetView(example());tell("已删除导图");return true;
    }
    current=reply;updateIndex();
    if(["start","retry","reset","reset_node"].includes(action)){history=[];redo=[]}
    for(const key of drafts.keys()){
     const id=key.split("|")[0],s=reply.progress.nodes?.[id];
     if(!s||!["review","manual"].includes(s.status)||draftId({id},s)!==key)drafts.delete(key);
    }
    if(action==="approve"){unlocked="";tell("已确认结果")}
    if(action==="stop")tell("已停止后续执行，已发出的请求可能仍会计费。");
    if(action==="reset"||action==="reset_node")tell("已重置执行进度");
    if(action==="start"||action==="retry"){whichTab="result";unlocked=""}
    render();
    return true;
   }catch(err){
    if(err.status===409&&!current.running)conflict=true;
    tell(err.message,true);return false;
   }finally{
    busy=false;updateControls();if(alive()&&current.running)poll();
   }
  }
  function poll(ms=900){
   clearTimeout(pollTimer);
   if(!alive()||root.hidden||!current?.running)return;
   pollTimer=setTimeout(async()=>{
    if(busy||polling){poll();return}
    const source=current;
    let delay=900;
    polling=true;
    try{
     const reply=await request(source.id+"/?revision="+source.revision);
     if(!alive()||current!==source||busy||reply.unchanged)return;
     if(reply.running&&reply.run_id!==source.run_id){tell("已同步其他页面的运行进度。")}
     const keep=inspect&&picked()&&["manual","review"].includes(statusOf(picked()))&&
      reply.progress.nodes?.[picked().id]?.at===state(picked()).at&&whichTab==="result";
     current=reply;updateIndex();render(keep);
     if(!reply.running){
      const waiting=nodes().filter(n=>["manual","review"].includes(statusOf(n)));
      const errors=nodes().filter(n=>statusOf(n)==="error");
      if(waiting.length)tell("有 "+waiting.length+" 项结果等待处理，请点击节点查看。");
      else if(errors.length)tell(errors.length+" 项任务失败，请查看节点详情。",true);
      else tell(names[reply.progress.events?.at(-1)?.action]||"本次执行结束");
     }
    }catch(err){tell("进度同步失败，将自动重试。",true);delay=4000}
    finally{polling=false;poll(delay)}
   },ms);
  }

  const edgeMap=new Map(),cardMap=new Map();
  const bounded=(n,min,max)=>Math.max(min,Math.min(max,n));
  function transform(){
   surface.style.transform="translate("+tx+"px,"+ty+"px) scale("+scale+")";
   stage.style.backgroundPosition=tx+"px "+ty+"px";
   stage.style.backgroundSize=(Math.max(.55,scale)*24)+"px "+(Math.max(.55,scale)*24)+"px";
   percent.textContent=Math.round(scale*100)+"%";
  }
  function zoomAt(factor,x=stage.clientWidth/2,y=stage.clientHeight/2){
   autoFit=false;
   const next=bounded(scale*factor,.12,2);
   tx=x-(x-tx)*next/scale;ty=y-(y-ty)*next/scale;scale=next;transform();
  }
  function center(n){
   const x=n.x+W/2,y=n.y+H/2;
   tx=stage.clientWidth/2-x*scale;ty=stage.clientHeight/2-y*scale;
   autoFit=false;transform();
  }
  let fittingAll=false;
  function fit(all=true){
   if(!current||!stage.clientWidth||!stage.clientHeight)return;
   autoFit=true;fittingAll=all;
   if(!nodes().length){tx=ty=0;scale=1;transform();return}
   const xs=nodes().map(n=>n.x),ys=nodes().map(n=>n.y),x=Math.min(...xs),y=Math.min(...ys);
   const w=Math.max(...xs)-x+W,h=Math.max(...ys)-y+H;
   scale=bounded(Math.min((stage.clientWidth-56)/w,(stage.clientHeight-42)/h),all ? .12 : .66,1.08);
   tx=(stage.clientWidth-w*scale)/2-x*scale;
   ty=(stage.clientHeight-h*scale)/2-y*scale;
   if(!all&&w*scale>stage.clientWidth-36){
    tx=24-x*scale;
    const first=nodes().filter(n=>!n.after.length);
    if(first.length)ty=stage.clientHeight/2-(first.reduce((v,n)=>v+n.y,0)/first.length+H/2)*scale;
   }
   transform();
  }
  function bringIntoView(n){
   if(!n||!stage.clientWidth)return;
   const x=tx+n.x*scale,y=ty+n.y*scale;
   if(scale<.53||x<10||x+W*scale>stage.clientWidth-10||y<10||y+H*scale>stage.clientHeight-10){
    scale=Math.max(.75,scale);center(n);
   }
  }
  function connector(a,b){
   const x=a.x+W,y=a.y+H/2,ex=b.x,ey=b.y+H/2;
   if(ex-x<34){
    const h=ey>=y?1:-1,mid=y+h*(H/2+15),r=12;
    return "M"+x+" "+y+"h8 q"+r+" 0 "+r+" "+h*r+" V"+(mid-h*r)+"q0 "+h*r+" -"+r+" "+h*r+
     " H"+(ex-8)+" Q"+(ex-20)+" "+mid+" "+(ex-20)+" "+(mid+(ey>=mid?1:-1)*r)+" V"+ey+" H"+ex;
   }
   const m=(x+ex)/2,h=ey>=y?1:-1,r=Math.min((ex-x)/3,Math.abs(ey-y)/2,13);
   return "M"+x+" "+y+" H"+(m-r)+" Q"+m+" "+y+" "+m+" "+(y+h*r)+" V"+(ey-h*r)+" Q"+m+" "+ey+" "+(m+r)+" "+ey+" H"+ex;
  }
  function position(){
   for(const n of nodes()){
    const card=cardMap.get(n.id);
    card.style.transform="translate("+n.x+"px,"+n.y+"px)";
   }
   for(const [edge,pair] of edgeMap)edge.setAttribute("d",connector(...pair));
  }
  function draw(){
   cards.replaceChildren();wire.replaceChildren();edgeMap.clear();cardMap.clear();
   const chosen=new Set(selected);
   for(const n of nodes()){
    const summary=n.kind==="join",value=statusOf(n),card=el("button","pm-node"+(summary?" pm-join":""));
    card.type="button";card.dataset.node=n.id;card.dataset.state=value;
    card.tabIndex=-1;card.setAttribute("aria-pressed",String(chosen.has(n.id)));
    card.setAttribute("aria-label",n.name+"，"+names[value]);card.title=n.name;
    const line=el("span","pm-node-title"),stamp=el("span","pm-glyph"),hint=el("span","pm-node-hint");
    stamp.append(icon(summary?"join":n.provider==="manual"?"hand":"model"));
    line.append(stamp,el("strong","",n.name));
    const sub=summary?n.after.filter(k=>current.progress.nodes?.[k]?.status==="done").length+" / "+n.after.length+" 已汇总":providerName(n);
    const label=el("span","pm-node-status",names[value]);
    hint.append(el("span","",sub));
    if(n.files?.length){const files=el("span","pm-file-count");files.append(icon("file"),String(n.files.length));hint.append(files)}
    if(value==="done")label.prepend(icon("check"));
    hint.append(label);
    card.append(line,hint);
    if(n.after.length)card.append(el("i","pm-in"));
    if(nodes().some(b=>b.after.includes(n.id)))card.append(el("i","pm-out"));
    card.addEventListener("click",e=>{if(e.detail===0)focusNode(n,true)});
    cards.append(card);cardMap.set(n.id,card);
    for(const id of n.after){
     const from=byId(nodes(),id),edge=doc.createElementNS(wire.namespaceURI,"path");
     if(statusOf(from)==="done")edge.classList.add("pm-done");
     if(value==="running")edge.classList.add("pm-flow");
     if(summary)edge.classList.add("pm-merge");
     if(chosen.has(id)||chosen.has(n.id))edge.classList.add("pm-hot");
     wire.append(edge);edgeMap.set(edge,[from,n]);
    }
   }
   position();
   empty.hidden=!!nodes().length;
   if(!nodes().length)empty.replaceChildren(icon("layout"),el("h3","","从第一个任务开始"),btn("添加任务","plus",()=>add("root"),"pm-primary"));
  }
  function focusNode(n,show=false){
   if(!n)return;
   if(selected.at(-1)!==n.id)unlocked="";
   selected=[n.id];inspect=show;moreSelect=false;
   whichTab=state(n).status?"result":"edit";
   const keepFit=autoFit&&stage.clientWidth>800;
   autoFit=false;render();
   if(keepFit)fit(false);
   bringIntoView(n);
   stage.focus({preventScroll:true});
  }
  function clearSelection(){
   selected=[];inspect=false;moreSelect=false;
   render();stage.focus({preventScroll:true});
  }
  function undo(reverse=false){
   if(!editable())return;
   const src=reverse?redo:history,dest=reverse?history:redo;
   if(!src.length)return;
   dest.push(JSON.stringify(graphPayload()));
   const old=nodes(),next=JSON.parse(src.pop());
   current.graph=next.graph;current.title=next.title;
   const reset=old.filter(n=>{const next=byId(nodes(),n.id);return !next||Object.keys(n).some(k=>!["x","y","review"].includes(k)&&JSON.stringify(n[k])!==JSON.stringify(next[k]))}).map(n=>n.id);
   selected=selected.filter(id=>byId(nodes(),id));if(!selected.length)inspect=false;
   changed(reset);render();
  }
  function freePlace(n,x,y,ignore=[]){
   n.x=bounded(Math.round(x),0,50000);n.y=bounded(Math.round(y),0,50000);
   function crowded(){return nodes().some(k=>!ignore.includes(k)&&Math.abs(k.x-n.x)<W+12&&Math.abs(k.y-n.y)<H+12)}
   for(let i=0;i<80&&crowded();i++){
    if(n.y+DY>50000){n.y=60;n.x=bounded(n.x-DX,0,50000)}
    else n.y+=DY;
   }
  }
  function add(kind){
   if(!editable())return;
   if(nodes().length>=80)return tell("每张导图最多容纳 80 个节点。",true);
   const pivot=picked();
   if(!pivot&&kind!=="root")return tell("请先选择一个节点。");
   let fresh;
   if(kind==="join"){
    const linked=selected.length>1?nodes().filter(n=>selected.includes(n.id)):
     nodes().filter(n=>n.after.length===pivot.after.length&&n.after.every(k=>pivot.after.includes(k))&&n.kind!=="join");
    if(linked.length<2)return tell("请按住 Shift 或使用「多选」选择两个以上的并行节点。");
    const ids=linked.map(n=>n.id);
    if(linked.some(n=>[...descendants(nodes(),[n.id])].some(k=>k!==n.id&&ids.includes(k))))return tell("请选择互不依赖的并行节点。",true);
    const existing=nodes().find(n=>n.kind==="join"&&n.after.length===ids.length&&ids.every(k=>n.after.includes(k)));
    if(existing){focusNode(existing);return tell("这些任务已经有汇总框了。")}
    fresh=join(ids);
    freePlace(fresh,Math.max(...linked.map(k=>k.x))+DX,linked.reduce((v,k)=>v+k.y,0)/linked.length);
   }else{
    const after=kind==="child"?[pivot.id]:kind==="parallel"?[...pivot.after]:[];
    fresh=newTask("任务 "+(nodes().filter(n=>n.kind==="task").length+1),after);
    if(kind==="root")freePlace(fresh,60,60);
    else freePlace(fresh,pivot.x+(kind==="child"?DX:0),pivot.y+(kind==="child"?0:DY));
   }
   remember();nodes().push(fresh);changed();focusNode(fresh,true);
   if(kind==="join")tell("已创建汇总框。添加子节点即可安排汇总后的任务。");
  }
  function removeNodes(){
   if(!editable()||!selected.length)return;
   const remove=new Set(selected);
   for(let i=0;i<nodes().length;i++){
    const size=remove.size;
    for(const n of nodes())if(n.kind==="join"&&n.after.filter(k=>!remove.has(k)).length<2)remove.add(n.id);
    if(size===remove.size)break;
   }
   confirmAction("删除节点","将删除 "+remove.size+" 个节点及相关连线，保留其余任务。失去前置条件的任务将变为独立任务，相关下游结果也会重置。","确认删除",()=>{
    if(!editable())return;
    remember();const affected=[...descendants(nodes(),remove)];
    current.graph.nodes=nodes().filter(n=>!remove.has(n.id));
    for(const n of nodes())n.after=n.after.filter(k=>!remove.has(k));
    changed(affected);clearSelection();
   },true);
  }
  function layout(){
   if(!editable()||!nodes().length)return;
   remember();arrange(nodes());changed();render();fit();
  }
  function combo(e){
   if(e.metaKey||e.isComposing)return "";
   return (e.ctrlKey?"Ctrl+":"")+(e.altKey?"Alt+":"")+(e.shiftKey?"Shift+":"")+(e.key.length===1?e.key.toUpperCase():e.key);
  }
  stage.addEventListener("keydown",e=>{
   if(e.isComposing||modal?.open||!current||e.target!==stage)return;
   const key=combo(e);
   if(key==="Escape"){clearSelection();return}
   if(key==="Shift+Tab")return;
   if(["ArrowLeft","ArrowRight","ArrowUp","ArrowDown"].includes(key)){
    e.preventDefault();const list=nodes(),pos=list.indexOf(picked()),next=key==="ArrowLeft"||key==="ArrowUp"?-1:1;
    focusNode(list[pos<0?0:(pos+next+list.length)%list.length]);return;
   }
   if(!selected.length)return;
   if(key===" "||key==="F2"){e.preventDefault();focusNode(picked(),true);return}
   if(!online||current.running||conflict)return;
   const type=Object.keys(config.shortcuts).find(k=>config.shortcuts[k]===key);
   if(type||["Delete","Ctrl+Z","Ctrl+Y"].includes(key)){
    e.preventDefault();e.stopPropagation();
    if(!e.repeat){
     if(type)add(type);
     else if(key==="Delete")removeNodes();
     else undo(key==="Ctrl+Y");
    }
   }
  });
  stage.addEventListener("wheel",e=>{
   if(!current||modal?.open)return;
   e.preventDefault();
   const r=stage.getBoundingClientRect();
   zoomAt(Math.exp(-bounded(e.deltaY,-160,160)*.0019),e.clientX-r.x,e.clientY-r.y);
  },{passive:false});
  const pointers=new Map();
  let pinch=null;
  function pinchDetails(){
   const [a,b]=pointers.values(),rect=stage.getBoundingClientRect();
   return {x:(a.x+b.x)/2-rect.x,y:(a.y+b.y)/2-rect.y,d:Math.max(1,Math.hypot(a.x-b.x,a.y-b.y))};
  }
  stage.addEventListener("pointerdown",e=>{
   if(!current||e.button!==0||e.target.closest(".pm-empty"))return;
   e.preventDefault();stage.focus({preventScroll:true});
   pointers.set(e.pointerId,{x:e.clientX,y:e.clientY});
   stage.setPointerCapture(e.pointerId);
   if(pointers.size===2){
    if(gesture?.moved&&gesture.move){changed();updateControls()}stage.classList.remove("moving");
    gesture=null;pinch=pinchDetails();return;
   }
   if(pointers.size>1)return;
   const n=byId(nodes(),e.target.closest(".pm-node")?.dataset.node);
   const multi=e.shiftKey||e.ctrlKey||e.metaKey||moreSelect;
   const move=n&&online&&!current.running&&!busy&&!conflict;
   const ids=move&&selected.includes(n.id)?selected:n?[n.id]:[];
   gesture={n,move,ids,multi,x:e.clientX,y:e.clientY,tx,ty,moved:false,
     before:ids.map(id=>{const nd=byId(nodes(),id);return {nd,x:nd.x,y:nd.y}})};
  });
  stage.addEventListener("pointermove",e=>{
   if(!pointers.has(e.pointerId))return;
   pointers.set(e.pointerId,{x:e.clientX,y:e.clientY});
   if(pinch&&pointers.size===2){
    const info=pinchDetails();
    zoomAt(info.d/pinch.d,pinch.x,pinch.y);tx+=info.x-pinch.x;ty+=info.y-pinch.y;transform();pinch=info;return;
   }
   const g=gesture;
   if(!g)return;
   const dx=e.clientX-g.x,dy=e.clientY-g.y;
   if(!g.moved&&Math.hypot(dx,dy)<5)return;
   if(!g.moved){
    autoFit=false;g.moved=true;stage.classList.add("moving");
    if(g.move){remember();clearTimeout(saveTimer)}
   }
   if(g.move){
    for(const k of g.before){
     k.nd.x=bounded(Math.round(k.x+dx/scale),0,50000);
     k.nd.y=bounded(Math.round(k.y+dy/scale),0,50000);
    }
    position();
   }else{tx=g.tx+dx;ty=g.ty+dy;transform()}
  });
  function release(e){
   if(!pointers.delete(e.pointerId))return;
   if(pointers.size<2)pinch=null;
   const g=gesture;gesture=null;stage.classList.remove("moving");
   if(!g)return;
   if(g.moved){if(g.move){changed();updateControls()}return}
   if(e.type!=="pointerup")return;
   if(!g.n){clearSelection();return}
   if(g.multi){
    const id=g.n.id;
    selected=selected.includes(id)?selected.filter(k=>k!==id):[...selected,id];
    inspect=false;render();
   }else focusNode(g.n,true);
  }
  for(const event of ["pointerup","pointercancel","lostpointercapture"])stage.addEventListener(event,release);

  let unlocked="",editingGroup="",lastEdit=0;
  function changeNode(n,key,value,refresh=false){
   if(!online||busy||current.running||conflict||n[key]===value||!nodes().includes(n))return;
   const group=n.id+"-"+key;
   if(editingGroup!==group||Date.now()-lastEdit>1000||refresh)remember();
   editingGroup=group;lastEdit=Date.now();n[key]=value;
   changed(key==="review"?[]:[n.id]);
   if(refresh)render();
   else{draw();updateControls()}
  }
  function dependencies(n,disabled){
   const details=el("details","pm-deps"),label=el("summary","","前置任务 ("+n.after.length+")");
   details.append(label,note(n.kind==="join"?"至少选择两个任务，全部完成后汇总。":"所有选中任务完成后，此节点才可执行。"));
   const excluded=descendants(nodes(),[n.id]);
   for(const prev of nodes()){
    if(excluded.has(prev.id))continue;
    const line=el("label","pm-check"),input=el("input");input.type="checkbox";input.disabled=disabled;
    input.checked=n.after.includes(prev.id);
    input.onchange=()=>{
     if(!input.checked&&n.kind==="join"&&n.after.length===2){
      input.checked=true;tell("汇总框至少需要两个前置节点。",true);return;
     }
     changeNode(n,"after",input.checked?[...n.after,prev.id]:n.after.filter(id=>id!==prev.id));
     label.textContent="前置任务 ("+n.after.length+")";
    };
    line.append(input,el("span","",prev.name));details.append(line);
   }
   return details;
  }
  function attachments(n,disabled){
   const area=el("div","pm-files"),picker=el("input"),list=el("div","pm-file-list");
   picker.type="file";picker.hidden=true;picker.multiple=true;picker.accept=".txt,.md,.csv,.json,.docx,.xlsx,.pptx,.pdf";
   picker.setAttribute("aria-label","选择节点附件");
   const addFile=btn("添加附件","plus",()=>picker.click());
   addFile.disabled=disabled||n.files.length>=5;picker.disabled=addFile.disabled;
   const message=note("附件将提取为文字。每份最多 5 MiB，共 5 份。");message.title=copyLimits;
   const head=row(el("strong","","附件 "+n.files.length+" / 5"),addFile);
   area.append(head,picker,list,message);
   function renderList(){
    list.replaceChildren();
    head.firstChild.textContent="附件 "+n.files.length+" / 5";
    for(const [index,f] of n.files.entries()){
     const item=row(btn(f.name,"file",()=>{
      const body=el("div","pm-dialog-body");body.append(note("已提取 "+f.text.length+" 字符"),el("pre","pm-text",f.text));showDialog(f.name,body);
     },"pm-file-link"));
     if(!disabled)item.append(btn("移除 "+f.name,"close",()=>{
      changeNode(n,"files",n.files.filter((_,i)=>i!==index));renderList();
     },"",true));
     list.append(item);
    }
    addFile.disabled=picker.disabled=disabled||n.files.length>=5;
   }
   picker.onchange=async()=>{
    const files=[...picker.files];picker.value="";
    if(n.files.length+files.length>5)return tell("每个节点最多添加 5 份附件。",true);
    if(files.some(f=>!f.size||f.size>5*1024*1024))return tell(copyLimits,true);
    addFile.disabled=true;attaching++;updateControls();
    try{
     for(const file of files){
      if(!alive()||!nodes().includes(n)||current.running||busy||conflict)break;
      message.textContent="正在提取 "+file.name+"…";const form=new FormData();form.append("file",file);
      const reply=await api.request(BASE+"attachment/",{method:"POST",form});
      if(!alive()||!nodes().includes(n)||current.running||busy||conflict||n.files.length>=5){
       tell("节点状态已更改，请重新添加附件。",true);break;
      }
      const next=[...n.files,reply.file];
      const trial={...current.graph,nodes:nodes().map(t=>t===n?{...n,files:next}:t)};
      if(new Blob([JSON.stringify(trial)]).size>700000){tell("导图内容过大，请精简附件或拆分项目。",true);break}
      changeNode(n,"files",next);renderList();
     }
    }catch(err){tell(err.message,true)}
    finally{
     attaching--;message.textContent=copyLimits;renderList();
     if(alive()){updateControls();if(!attaching&&dirty)save()}
    }
   };
   renderList();return area;
  }
  function editor(n,body,actions){
   const locked=state(n).status&&unlocked!==n.id;
   const disabled=!online||current.running||conflict||!!locked;
   const name=input(n.name,80);
   name.disabled=disabled;
   name.oninput=()=>{if(name.value.trim())changeNode(n,"name",name.value)};
   name.onblur=()=>{if(!name.value.trim())name.value=n.name};
   body.append(field("节点名称",name));
   if(n.kind==="task"){
    const vendor=select(providers(),n.provider),model=input(n.model,96),prompt=input(n.prompt,12000,"textarea"),
     review=select([["inherit","跟随导图"],["review","逐项确认"],["auto","自动通过"]],n.review);
    prompt.rows=5;prompt.placeholder=n.provider==="manual"?"说明需要人工处理的事项":"写下任务要求、输入条件和期望的输出格式…";
    prompt.disabled=vendor.disabled=model.disabled=disabled;
    prompt.oninput=()=>changeNode(n,"prompt",prompt.value);
    vendor.onchange=()=>{
     if(!editable())return;
     const p=vendor.value;
     const m=models[p]||config.providers[p]?.model||"";
     remember();n.provider=p;n.model=m;changed([n.id]);render();
    };
    model.oninput=()=>{
     const m=model.value.trim();model.setAttribute("aria-invalid",String(!validModel(m)));
     if(validModel(m))changeNode(n,"model",m);
    };
    model.onblur=()=>{if(!validModel(model.value.trim())){model.value=n.model;model.removeAttribute("aria-invalid");tell("已保留上次有效的模型 ID。",true)}};
    review.disabled=!online||current.running||conflict;
    review.onchange=()=>changeNode(n,"review",review.value);
    body.append(field("任务要求",prompt),attachments(n,disabled));
    if(n.provider!=="manual"){
     body.append(row(field("服务商",vendor),field("结果处理",review)),field("模型 ID",model));
     if(online)body.append(btn(keys.has(n.provider)?"管理当前密钥":"配置模型密钥","model",()=>modelSettings(n.provider),"pm-key-link"));
    }else body.append(field("执行方式",vendor));
   }
   body.append(dependencies(n,disabled));
   if(!online){actions.append(btn("登录后编辑","edit",signIn,"pm-primary"));return}
   if(current.running){actions.append(note("运行期间只读，停止后可编辑。"));return}
   if(locked){
    actions.append(btn("修改节点","edit",()=>confirmAction("修改节点","修改任务名称、内容、模型或前置条件，会清除当前及下游节点的结果。","允许修改",()=>{unlocked=n.id;renderPanel()})));
   }else if(n.kind==="task"&&statusOf(n)==="ready")actions.append(btn("单独执行","play",()=>start(n)));
   actions.append(btn("删除节点","trash",removeNodes,"pm-danger",true),btn("完成","check",async()=>{
    if(await save()){inspect=false;unlocked="";render();stage.focus({preventScroll:true})}
   },"pm-primary"));
  }
  function result(n,body,actions){
   const s=state(n),status=statusOf(n);
   body.append(row(el("strong","",names[status]),el("small","",s.at?new Date(s.at).toLocaleString("zh-CN"):"")));
   if(n.kind==="join"){
    body.append(note("全部前置任务完成后自动汇总。子任务会收到这些任务的结果，汇总本身不调用模型。"));
    for(const id of n.after){
     const prev=byId(nodes(),id);
     const link=btn(prev.name,statusOf(prev)==="done"?"check":"time",()=>focusNode(prev,true),"pm-list-entry");
     link.append(el("small","",names[statusOf(prev)]));body.append(link);
    }
    if(online&&!current.running)actions.append(btn("添加子节点","child",()=>add("child"),"pm-primary"));
    return;
   }
   if(s.tokens!=null)body.append(note(providerName(n)+" · "+n.model+" · "+s.tokens+" tokens"));
   if(status==="review"||status==="manual"){
    const key=draftId(n,s),text=input(drafts.get(key)??s.text??"",30000,"textarea");
    text.oninput=()=>{if(text.value===(s.text||""))drafts.delete(key);else drafts.set(key,text.value)};
    text.rows=10;text.placeholder="填写本任务的执行结果…";
    if(n.prompt)body.append(note(n.prompt));
    const previous=priorResults(n);
    if(previous)body.append(previous);
    body.append(field(status==="manual"?"人工结果":"核对并按需修改 AI 结果",text),note("确认前的修改暂存于本页，切换导图或刷新后会丢失。"));
    const approve=async(next)=>{
     if(!text.value.trim()){text.focus();tell("请填写结果后确认。",true);return}
     const ok=await command("approve",{node:n.id,text:text.value.trim()});
     if(ok&&next&&alive()){
      if(chooseApproval())return;
      if(!current.running&&readyTasks().length)start();
      else if(!current.running&&nodes().every(k=>statusOf(k)==="done"))tell("全部任务已完成。");
     }
    };
    actions.append(btn("仅确认",null,()=>approve(false)),btn("确认并继续","check",()=>approve(true),"pm-primary"));
   }else{
    if(s.message)body.append(el("p","pm-error",s.message));
    if(s.text){
     body.append(el("pre","pm-text",s.text));
     body.append(btn("复制结果","file",async()=>{try{await win.navigator.clipboard.writeText(s.text);tell("结果已复制")}catch{tell("请选中文字后复制。")}}));
    }
    if(status==="locked"){
     body.append(note("以下任务完成后，该节点即可执行。"));
     for(const id of n.after){
      const prev=byId(nodes(),id);if(statusOf(prev)!=="done")body.append(btn(prev.name,"time",()=>focusNode(prev,true),"pm-list-entry"));
     }
    }
    if(status==="running")body.append(note("正在等候模型返回。可在顶部停止后续执行。"));
    if(!current.running&&online&&status!=="locked"){
     if(s.status)actions.append(btn("重置节点","undo",()=>confirmAction("重置节点","清除当前节点和所有后续结果，保留任务定义与附件。","重置结果",()=>command("reset_node",{node:n.id}),true)));
     actions.append(btn(status==="ready"?"单独执行":"重新执行","play",()=>start(n,!!s.status),"pm-primary"));
    }
   }
  }
  function renderPanel(){
   const n=picked();panel.hidden=!inspect||!n;panel.replaceChildren();
   if(panel.hidden)return;
   const title=el("div","pm-panel-head"),tools=el("div","pm-panel-tabs"),body=el("div","pm-panel-body"),actions=el("div","pm-panel-actions");
   title.append(el("h3","",n.kind==="join"?"汇总框":"任务节点"),btn("收起详情","close",()=>{inspect=false;unlocked="";render();stage.focus({preventScroll:true})},"",true));
   for(const [tab,text] of [["edit","任务设置"],["result",n.kind==="join"?"汇总进度":"执行结果"]]){
    const b=btn(text,null,()=>{whichTab=tab;renderPanel()});
    b.setAttribute("aria-pressed",String(tab===whichTab));tools.append(b);
   }
   if(whichTab==="result"){body.append(el("h4","",n.name));result(n,body,actions)}
   else editor(n,body,actions);
   panel.append(title,tools,body,actions);
   panel.scrollTop=0;
  }
  panel.addEventListener("keydown",e=>{
   if(e.key==="Escape"&&!e.isComposing){e.preventDefault();inspect=false;render();stage.focus({preventScroll:true})}
  });

  const back=link("效率工具","#tools"),pageName=el("span","pm-heading","项目集成管理"),titleButton=btn("我的导图",null,maps,"pm-map-name"),
    mode=select([["review","逐项确认"],["auto","自动执行"]],"review"),historyButton=btn("撤销","undo",()=>undo(),"",true),
    redoButton=btn("重做","redo",()=>undo(true),"",true),addButton=btn("新任务","plus",()=>add("root")),
    selectButton=btn("多选","pin",()=>{moreSelect=!moreSelect;inspect=false;render();stage.focus({preventScroll:true})}),
    settingsButton=btn("模型设置","model",()=>modelSettings()),run=btn("运行","play",()=>start(),"pm-primary"),
    stop=btn("停止","stop",()=>confirmAction("停止运行","停止后不会派发新任务。已发出的模型请求可能仍会计费，迟到的结果会被忽略。","停止运行",()=>command("stop"),true),"pm-danger"),
    buttons={},arrangeButton=btn("自动布局","layout",layout),stateButton=btn("保存导图",null,()=>{
     if(conflict){resolveConflict();return}
     if(!online)return signIn();
     if(!current.id&&!dirty)changed();
     save().then(ok=>{if(ok)tell("导图已保存")});
    },"pm-sync-btn",true);
  back.prepend(icon("back"));back.classList.add("pm-back");
  titleButton.append(icon("down"));stateButton.append(status);
  pageName.title="A-1 · 项目集成管理";
  mode.setAttribute("aria-label","执行方式");
  mode.addEventListener("change",()=>{
   if(!editable())return;
   remember();current.graph.mode=defaultMode=mode.value;changed();updateControls();
  });
  const gap=()=>el("span","pm-divider"),space=()=>el("span","pm-spacer");
  bar.append(back,gap(),pageName,titleButton,stateButton,space(),settingsButton,mode,run,stop,
   btn("导图选项","more",more,"pm-options",true));
  toolbar.append(btn("新建导图","file",()=>newMap()),gap(),addButton);
  for(const [key,text] of [["child","子节点"],["parallel","并行节点"],["join","汇总框"]]){
   buttons[key]=btn(text,key,()=>add(key));toolbar.append(buttons[key]);
  }
  toolbar.append(selectButton,gap(),historyButton,redoButton,arrangeButton,space(),btn("执行记录","time",log),
    btn("画布与快捷键","help",help,"",true));
  zoom.append(btn("缩小","minus",()=>zoomAt(.82),"",true),percent,btn("放大","plus",()=>zoomAt(1.22),"",true),
    btn("适应画布","fit",()=>fit(),"",true));
  percent.title="当前缩放比例";
  const hint=el("span","pm-hint"),waiting=btn("查看待办","check",()=>{if(!chooseApproval())focusNode(nodes().find(n=>statusOf(n)==="error"),true)},"pm-wait");
  foot.append(meter,waiting,hint,space(),zoom);
  function updateControls(){
   if(!current)return;
   const locked=busy||!!attaching||current.running||!online||conflict;
   for(const button of [mode,arrangeButton,addButton])button.disabled=locked;
   for(const key of Object.keys(buttons)){
    const b=buttons[key];b.disabled=locked||!selected.length;
    b.title=b.getAttribute("aria-label")+" · "+config.shortcuts[key];
   }
   selectButton.setAttribute("aria-pressed",String(moreSelect));
   historyButton.disabled=locked||!history.length;redoButton.disabled=locked||!redo.length;
   settingsButton.disabled=!online||busy;
   titleButton.firstElementChild.textContent=current.title;
   titleButton.title=current.title+" · 我的导图";
   titleButton.disabled=!online;
   mode.value=current.graph.mode;
   stop.hidden=!current.running;stop.disabled=busy;
   run.hidden=current.running;run.disabled=busy||!!attaching||conflict||!nodes().length;
   const tasks=nodes().filter(n=>n.kind==="task"),done=tasks.filter(n=>statusOf(n)==="done").length,
    review=tasks.filter(n=>["review","manual"].includes(statusOf(n))).length,
    errors=tasks.filter(n=>statusOf(n)==="error").length;
   const label=!online?api.isOnline()?"登录使用":"示例预览":done&&done===tasks.length?"导出报告":!readyTasks().length&&review?"待确认":done&&done<tasks.length?"继续运行":"运行";
   if(run.title!==label)run.firstElementChild.replaceWith(icon(label==="导出报告"?"export":"play"));
   run.lastElementChild.textContent=label;run.title=label;run.setAttribute("aria-label",label);
   run.disabled=run.disabled||!api.isOnline();
   meter.replaceChildren(el("span","",done+" / "+tasks.length+" 已完成"));
   const track=el("span","pm-track"),progress=el("i");progress.style.width=(tasks.length?100*done/tasks.length:0)+"%";track.append(progress);meter.prepend(track);
   waiting.hidden=!(review+errors);waiting.lastElementChild.textContent=review?review+" 待确认":errors+" 失败";
   hint.textContent=!online?"示例预览":moreSelect||selected.length>1?"已选 "+selected.length+" 项":selected.length?
    config.shortcuts.child+" 子节点　"+config.shortcuts.parallel+" 并行　"+config.shortcuts.join+" 汇总":"拖动画布平移，滚轮缩放　·　点击节点编辑";
   saveState();
  }
  function render(keepPanel=false){
   if(!alive()||!current)return;
   draw();if(!keepPanel)renderPanel();updateControls();
  }
  const observer=new win.ResizeObserver(()=>{
   if(!alive()||!current||!stage.clientWidth)return;
   if(autoFit)fit(fittingAll);
   else if(inspect)bringIntoView(picked());
  });
  observer.observe(stage);
  function leaving(e){
   if(dirty||saving||attaching||drafts.size){e.preventDefault();e.returnValue=""}
  }
  function forgetKeys(){
   keys.clear();
   if(modal?.querySelector("input[type=password]"))modal.close();
  }
  win.addEventListener("pagehide",forgetKeys);
  win.addEventListener("beforeunload",leaving);
  async function load(){
   if(!online){resetView(example());return}
   root.setAttribute("aria-busy","true");
   toolbar.inert=board.inert=foot.inert=true;
   bar.replaceChildren(note("正在加载导图…"));
   try{
    config=await request("");
    if(!alive())return;
    const data=config.maps.length?await request(config.maps[0].id+"/"):example();
    if(!alive())return;
    bar.replaceChildren(back,gap(),pageName,titleButton,stateButton,space(),settingsButton,mode,run,stop,options);
    resetView(data);toolbar.inert=board.inert=foot.inert=false;
   }catch(err){
    if(alive())bar.replaceChildren(back,note(err.message),btn("重新加载","undo",load));
   }finally{root.removeAttribute("aria-busy")}
  }
  const options=bar.lastElementChild;
  load();
  return {
   resume(){
    root.hidden=false;
    if(!current)return;
    if(!online||dirty||saving||busy){render();if(current.running)poll(50);return}
    const source=current;
    request("").then(data=>{
     if(!alive()||current!==source||dirty||busy)return;
     config=data;updateControls();
     if(current.id&&config.maps.find(m=>m.id===current.id)?.revision!==current.revision)openMap(current.id);
     else if(current.running)poll(50);
    }).catch(err=>{tell(err.message,true);if(current?.running)poll()});
    if(inspect)renderPanel();
   },
   hide(){
    if(root.hidden)return;
    keys.clear();root.hidden=true;modal?.close();clearTimeout(pollTimer);
    if(dirty)save();
   },
   dispose(){
    clearTimeout(saveTimer);clearTimeout(pollTimer);clearTimeout(toastTimer);
    observer.disconnect();win.removeEventListener("beforeunload",leaving);win.removeEventListener("pagehide",forgetKeys);
    keys.clear();modal?.close();root.remove();
   }
  };
 }
 function destroy(){
  ++epoch;desk?.dispose();owner=null;desk=null;area=null;
 }
 function open(user){
  const identity=user?user.id:api.isGuest?.()?"guest":null;
  if(desk&&owner===identity){if(area.hidden)desk.resume();return}
  destroy();owner=identity;desk=mount(user,epoch);
 }
 function close(identity){
  if(desk&&identity!==owner)destroy();else desk?.hide();
 }
 return {open,close};
}

// Loaded with the library chunk. Only graph definitions go through autosave.
function createFinProjects(doc,win,api,library){
 "use strict";
 const BASE="/api/projects/", W=204,H=92,DX=270,DY=122, keys=new Map();
 let owner=null,area=null,desk=null,epoch=0;
 const copy=value=>JSON.parse(JSON.stringify(value));
 const symbols={
  align:"M12 2v20M4 5h16v5H4zM7 14h10v5H7z",next:"m10 6 6 6-6 6",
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
  sheet:"M3 4h18v16H3ZM3 9h18M3 14h18M10 9v11",
  export:"M12 3v11m-4-4 4 4 4-4M4 15v5h16v-5",
  templates:"M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z"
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
 const copyLimits=mib=>"Excel、Word、PPT、文字版 PDF、TXT、MD、CSV、JSON。每份最多 "+mib+" MiB，合计 64 MiB。非 Excel 文件最多 5 份，每份 3 万字。";
 const names={ready:"待执行",locked:"等待前置",running:"执行中",review:"待确认",manual:"待填写",done:"已完成",error:"执行失败",
   start:"启动导图",single:"单独执行",finish:"流程完成",wait:"等待处理",stop:"已停止",interrupted:"运行中断，请核对后继续",busy:"执行通道繁忙，请稍后重试",reset:"已重置相关结果"};
 function note(text){return el("p","pm-note",text)}
 function uid(){
  return "n"+Array.from(win.crypto.getRandomValues(new Uint32Array(3)),x=>x.toString(36)).join("");
 }
 function task(name,after=[],provider="deepseek",model="deepseek-flash"){
  return {id:uid(),kind:"task",name,after,x:0,y:0,prompt:"",files:[],provider,model,review:"inherit"};
 }
 const jobNames={combined:"管理费用整套成果",expense:"管理费用分步处理",notes_word:"Notes 转 Word"};
 const usesBooks=n=>["expense","notes_word"].includes(n.provider);
 const service=n=>usesBooks(n)?n.options.ai?"deepseek":"":n.provider==="manual"?"":n.provider;
 const roles={ledger:["序时账",32],paper:["底稿模板",1],process:["公司过程表",32],rules:["主体与分类规则",1]};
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
  const root=el("section","pm-desk");root.id="project-desk";root.setAttribute("aria-label","项目集成管理（内测中）");
  library.before(root);area=root;
  let current=null,config={maps:[],providers:{deepseek:{name:"DeepSeek",model:"deepseek-flash"}},shortcuts:{child:"Tab",parallel:"Enter",join:"Ctrl+R"}},
      selected=[],inspect=false,dirty=false,conflict=false,busy=false,saving=null,saveTimer=0,change=0,pollTimer=0,toastTimer=0,
      history=[],redo=[],scale=1,tx=0,ty=0,gesture=null,modal=null,moreSelect=false,autoFit=true,whichTab="edit",
      defaultProvider="deepseek",models={},parameters={},defaultMode="review",polling=false,attaching=0;
  const board=el("div","pm-board"),stage=el("div","pm-stage"),surface=el("div","pm-world"),wire=doc.createElementNS("http://www.w3.org/2000/svg","svg");
  wire.classList.add("pm-wires");wire.setAttribute("aria-hidden","true");
  const cards=el("div","pm-cards"),panel=el("aside","pm-panel"),bar=el("div","pm-top"),toolbar=el("div","pm-toolbar"),
    foot=el("div","pm-foot"),feedback=el("div","pm-feedback"),status=el("span","pm-sync"),meter=el("div","pm-meter"),
    zoom=el("div","pm-zoom"),percent=el("span","pm-percent"),empty=el("div","pm-empty");
  feedback.hidden=true;feedback.setAttribute("role","status");panel.hidden=true;panel.setAttribute("aria-label","节点详情");
  stage.tabIndex=0;stage.setAttribute("aria-label","任务画布。左键框选，中键平移，右键打开菜单，按 Esc 取消选择，Shift 加 Tab 离开。");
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
  let savedFiles=new Set();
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
    for(const prev of items){
     details.append(el("h4","",prev.name),el("pre","pm-text",state(prev).text));
     for(const f of state(prev).files||[])details.append(fileLink(f));
    }
   });
   return details;
  }
  const nodes=()=>current.graph.nodes, state=n=>current.progress?.nodes?.[n.id]||{}, picked=()=>byId(nodes(),selected.at(-1));
  function statusOf(n){return state(n).status||(n.after.every(id=>current.progress?.nodes?.[id]?.status==="done")?"ready":"locked")}
  const providerName=n=>n.kind==="join"?"汇总框":usesBooks(n)?(n.provider==="expense"?"底稿与核对":"Excel 链接")+(n.options.ai?" · AI":""):n.provider==="manual"?"人工任务":config.providers[n.provider]?.name||n.provider;
  const nodeKeys=new Map();
  const override=n=>nodeKeys.get(n.id)?.provider===service(n)?nodeKeys.get(n.id).value:"";
  const credential=n=>override(n)||keys.get(service(n))||"";
  const bookSources=n=>n.after.map(id=>byId(nodes(),id)).filter(p=>p?.provider==="expense");
  function dropMissing(n,f){
   if(usesBooks(n)||f.role){
    n.files=n.files.filter(v=>v!==f);
    tell("已移除的原件无法通过撤销恢复，请重新上传。");
    return;
   }
   if(n.delivery==="edit:"+f.id)n.delivery="auto";
   delete f.id;tell("已还原附件文字，请重新上传原件。");
  }
  const graphPayload=()=>({title:current.title,graph:copy(current.graph)});
  const request=(path,data)=>api.request(BASE+path,data?{method:"POST",data}:{});
  function remember(){
   const entry=JSON.stringify(graphPayload());
   if(history.at(-1)!==entry){history.push(entry);if(history.length>25)history.shift()}
   redo=[];
  }
  const tabs=el("div","pm-tabs"),strip=el("div","pm-strip"),tabItems=new Map();
  const previous=btn("向左滚动","back",()=>strip.scrollBy({left:-230,behavior:"smooth"}),"",true);
  const following=btn("向右滚动","next",()=>strip.scrollBy({left:230,behavior:"smooth"}),"",true);
  let menu=null,renaming="",dragTab="",ordering=false,activated="",tabTimer=0,indexTimer=0;
  tabs.hidden=true;strip.setAttribute("role","tablist");strip.setAttribute("aria-label","项目导图");
  tabs.append(btn("全部导图列表","log",maps,"",true),btn("新建导图","plus",()=>newMap(),"",true),previous,strip,following);
  foot.after(tabs);
  strip.addEventListener("wheel",e=>{
   if(e.ctrlKey||e.metaKey||strip.scrollWidth<=strip.clientWidth)return;
   e.preventDefault();strip.scrollLeft+=(e.deltaY||e.deltaX)*(e.deltaMode===1?22:1);
  },{passive:false});
  function tabOverflow(){
   if(tabs.hidden)return;
   const extra=previous.hidden?0:previous.offsetWidth+following.offsetWidth;
   const overflow=strip.scrollWidth>strip.clientWidth+extra+1;
   previous.hidden=following.hidden=!overflow;
   previous.disabled=strip.scrollLeft<1;
   following.disabled=strip.scrollLeft+strip.clientWidth>=strip.scrollWidth-1;
  }
  strip.onscroll=tabOverflow;
  function closeMenu(){
   wire.querySelector(".pm-selected")?.classList.remove("pm-selected");
   menu?.remove();menu=null;
   doc.removeEventListener("pointerdown",outside,true);
  }
  function outside(e){if(menu&&!menu.contains(e.target))closeMenu()}
  async function backgroundIndex(){
   clearTimeout(indexTimer);
   if(!alive()||root.hidden||!config.maps.some(m=>m.running&&m.id!==current?.id))return;
   try{
    const reply=await request("");
    if(!alive()||root.hidden)return;
    for(const m of config.maps){
     const fresh=reply.maps.find(item=>item.id===m.id);
     if(fresh&&m.id!==current.id&&m.running)Object.assign(m,fresh);
    }
    renderTabs();
   }catch{indexTimer=setTimeout(backgroundIndex,6000)}
  }
  function renderTabs(){
   tabs.hidden=!online||!config.maps.length;
   if(tabs.hidden){strip.replaceChildren();tabItems.clear();activated="";return}
   const keep=new Set(config.maps.map(m=>m.id));
   for(const [id,item] of tabItems)if(!keep.has(id)){item.remove();tabItems.delete(id)}
   config.maps.forEach((m,i)=>{
    let item=tabItems.get(m.id);
    if(!item){
     item=el("button","pm-tab");item.type="button";item.draggable=true;item.dataset.id=m.id;
     item.setAttribute("role","tab");tabItems.set(m.id,item);
     item.onclick=e=>{
      clearTimeout(tabTimer);
      if(renaming||dragTab||e.detail>1||m.id===current.id)return;
      if(e.detail===0)openMap(m.id);else tabTimer=setTimeout(()=>openMap(m.id),230);
     };
     item.ondblclick=e=>{e.preventDefault();clearTimeout(tabTimer);renameTab(m.id)};
     item.oncontextmenu=e=>{e.preventDefault();clearTimeout(tabTimer);tabMenu(m.id,e.clientX,e.clientY)};
     item.ondragstart=e=>{
      if(renaming||ordering||busy){e.preventDefault();return}
      clearTimeout(tabTimer);dragTab=m.id;e.dataTransfer.effectAllowed="move";
      e.dataTransfer.setData("text/plain",m.title);item.classList.add("dragging");
     };
     item.ondragover=e=>{
      if(!dragTab||dragTab===m.id)return;
      e.preventDefault();e.dataTransfer.dropEffect="move";item.classList.add("pm-drop");
     };
     item.ondragleave=()=>item.classList.remove("pm-drop");
     item.ondrop=e=>{
      if(!dragTab)return;
      e.preventDefault();item.classList.remove("pm-drop");
      if(dragTab!==m.id)orderTabs(dragTab,m.id);
     };
     item.ondragend=()=>{dragTab="";item.classList.remove("dragging");for(const t of tabItems.values())t.classList.remove("pm-drop")};
    }
    if(strip.children[i]!==item)strip.insertBefore(item,strip.children[i]||null);
    if(renaming!==m.id&&item.textContent!==m.title)item.textContent=m.title;
    item.title=m.title+(m.running?" · 运行中":"");
    item.setAttribute("aria-selected",String(m.id===current?.id));
    item.classList.toggle("running",m.running);
   });
   const active=current?.id,shouldScroll=activated!==active;activated=active;
   win.requestAnimationFrame(()=>{
    if(!alive()||tabs.hidden)return;
    tabOverflow();
    if(shouldScroll)tabItems.get(active)?.scrollIntoView({block:"nearest",inline:"nearest"});
   });
   clearTimeout(indexTimer);
   if(config.maps.some(m=>m.running&&m.id!==active))indexTimer=setTimeout(backgroundIndex,2500);
  }
  async function orderTabs(from,to){
   if(ordering)return;
   ordering=true;
   const before=config.maps.map(m=>m.id),ids=before.slice();
   ids.splice(before.indexOf(to),0,...ids.splice(before.indexOf(from),1));
   try{
    const reply=await request("order/",{ids,before});
    if(!alive())return;
    config.maps=reply.maps;activated="";updateIndex();
   }catch(err){
    tell(err.message,true);
    try{config.maps=(await request("")).maps;renderTabs()}catch{}
   }finally{ordering=false}
  }
  function renameTab(id){
   const map=config.maps.find(m=>m.id===id),item=tabItems.get(id);
   if(!map||!item||renaming||map.running||busy){tell("请等待当前操作完成。");return}
   const edit=input(map.title,80);
   edit.setAttribute("aria-label","导图名称");renaming=id;
   item.draggable=false;item.replaceChildren(edit);edit.focus();edit.select();
   async function finish(commit){
    if(renaming!==id)return;
    const value=edit.value.trim();
    renaming="";item.draggable=true;item.replaceChildren(map.title);
    if(!commit||!value||value===map.title)return;
    if(current.id===id){
     if(!editable())return;
     remember();current.title=value;changed();updateIndex();updateControls();await save();
    }else{
     try{
      const data=await request(id+"/",{action:"rename",title:value,revision:map.revision});
      Object.assign(map,{title:data.title,updated:data.updated,revision:data.revision});renderTabs();
     }catch(err){tell(err.message,true)}
    }
   }
   edit.onkeydown=e=>{
    if(!e.isComposing&&["Escape","Enter"].includes(e.key)){e.preventDefault();e.stopPropagation();finish(e.key==="Enter")}
   };
   edit.onblur=()=>finish(true);
   edit.onclick=edit.ondblclick=e=>e.stopPropagation();
  }
  function tabMenu(id,x,y){
   closeMenu();
   const map=config.maps.find(m=>m.id===id);
   if(!map)return;
   menu=el("div","pm-menu pm-tabmenu");menu.setAttribute("role","menu");
   const action=(label,symbol,fn,danger=false)=>{
    const button=btn(label,symbol,()=>{closeMenu();fn()},danger?"pm-danger":"");
    button.disabled=busy||map.running&&symbol!=="file";menu.append(button);
   };
   action("重命名","edit",()=>renameTab(id));
   action("复制导图","file",async()=>{
    try{
     const source=id===current.id?current:await request(id+"/");
     if(alive())newMap("copy",source);
    }catch(err){tell(err.message,true)}
   });
   action("删除导图","trash",()=>confirmAction("删除导图","永久删除「"+map.title+"」及其附件、结果和产出文件？","确认删除",async()=>{
    if(current.id===id)return command("delete");
    try{
     await request(id+"/",{action:"delete",revision:map.revision});
     config.maps=config.maps.filter(m=>m.id!==id);renderTabs();
    }catch(err){tell(err.message,true)}
   },true),true);
   placeMenu(x,y,true);
  }
  function placeMenu(x,y,above=false){
   root.append(menu);
   if(!above)for(const button of menu.querySelectorAll("button"))button.setAttribute("role","menuitem");
   const r=root.getBoundingClientRect();
   menu.style.left=bounded(x-r.left,4,r.width-menu.offsetWidth-4)+"px";
   menu.style.top=bounded(y-r.top-(above?menu.offsetHeight:0),4,r.height-menu.offsetHeight-4)+"px";
   doc.addEventListener("pointerdown",outside,true);menu.querySelector("button:not(:disabled)")?.focus({preventScroll:true});
  }
  function updateIndex(){
   if(current?.id){
    const {id,title,revision,updated,running}=current,summary={id,title,revision,updated,running};
    const existing=config.maps.find(m=>m.id===id);
    if(existing)Object.assign(existing,summary);else config.maps.push(summary);
   }
   renderTabs();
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
     // A completed removal has purged the original. Keep undo useful for text-only reconstruction.
     const known=new Set(reply.graph.nodes.flatMap(n=>(n.files||[]).map(f=>f.id)));
     for(const n of source.graph.nodes)for(const f of n.files||[])if(f.id&&!known.has(f.id)){
      dropMissing(n,f);
     }
     savedFiles=known;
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
   savedFiles=new Set(data.graph.nodes.flatMap(n=>(n.files||[]).map(f=>f.id)));
   nodeKeys.clear();drafts.clear();current=data;dirty=conflict=busy=false;clearTimeout(saveTimer);clearTimeout(pollTimer);change++;
   selected=[];history=[];redo=[];unlocked="";inspect=false;moreSelect=false;whichTab="edit";autoFit=true;
   updateIndex();render();win.requestAnimationFrame(()=>{if(alive())fit(false)});
   if(data.running)poll();
  }
  async function openMap(id,force=false){
   if(!alive()||busy||attaching)return;
   if((!force&&!await save())||!alive()||busy)return;
   busy=true;board.inert=true;
   try{
    const data=await request(id+"/");
    if(alive()){modal?.close();resetView(data)}
   }catch(err){tell(err.message,true)}
   finally{busy=false;board.inert=false;updateControls()}
  }
  async function create(data){
   if(!online)return signIn();
   if(busy||!await save()||!alive()||busy)return;
   busy=true;board.inert=true;
   try{
    const next=await request("",data);
    if(alive()){modal?.close();resetView(next);if(nodes().length&&nodes().length<=3)focusNode(nodes()[0],true);tell("已创建「"+next.title+"」")}
   }catch(err){if(modal)modal.close();tell(err.message,true)}
   finally{busy=false;board.inert=false;updateControls()}
  }
  let tplCache={shared:[],mine_private:[],recycle:[],all_private:null,is_superuser:false,pending_purge_count:0,max_files_mib:100},tplCacheAt=0,tplLoading=null;
  async function loadTemplates(force=false){
   if(!online)return tplCache;
   if(tplLoading)return tplLoading;
   if(!force&&tplCacheAt&&Date.now()-tplCacheAt<15000)return tplCache;
   tplLoading=(async()=>{
    try{
     const data=await request("templates/");
     if(!alive())return tplCache;
     tplCache={
      shared:Array.isArray(data.shared)?data.shared:[],
      mine_private:Array.isArray(data.mine_private)?data.mine_private:[],
      recycle:Array.isArray(data.recycle)?data.recycle:[],
      all_private:Array.isArray(data.all_private)?data.all_private:null,
      is_superuser:!!data.is_superuser,pending_purge_count:data.pending_purge_count||0,max_files_mib:data.max_files_mib||100
     };
     tplCacheAt=Date.now();refreshTemplateBadge();return tplCache;
    }catch(err){tell(err.message,true);return tplCache}
    finally{tplLoading=null}
   })();
   return tplLoading;
  }
  function refreshTemplateBadge(){
   if(!templateButton)return;
   const n=(api.getUser()?.is_superuser||tplCache.is_superuser)?tplCache.pending_purge_count||0:0;
   templateButton.querySelector(".pm-tpl-badge")?.remove();
   templateButton.setAttribute("aria-label",n?"模板管理，"+n+" 项待审彻底删除":"模板管理");
   if(n)templateButton.append(el("span","pm-tpl-badge",n>99?"99+":String(n)));
  }
  function templateGroups(){
   return [
    {label:"空白导图",items:[{value:"empty",label:"空白导图"}]},
    {label:"共享模板",items:tplCache.shared.map(t=>({value:"tpl:"+t.id,label:t.title+"（"+(t.mode==="shared_locked"?"只读共享":"可编辑共享")+"）"}))},
    {label:"我的隐私模板",items:tplCache.mine_private.map(t=>({value:"tpl:"+t.id,label:t.title}))},
   ];
  }
  async function newMap(initial="empty",source=current){
   if(!online)return signIn();
   await loadTemplates(true);
   if(!alive())return;
   if(initial==="sample"){
    const preset=tplCache.shared.find(t=>t.title==="项目协作示例");
    initial=preset?"tpl:"+preset.id:"empty";
   }
   const groups=templateGroups(),byValue=new Map();
   for(const g of groups)for(const item of g.items)byValue.set(item.value,item);
   if(initial!=="copy"&&!byValue.has(initial))initial="empty";
   const allKnown=tplCache.shared.concat(tplCache.mine_private);
   const defaultTitle=v=>{
    if(v==="empty"||v==="copy")return v==="empty"?"新项目":((source?source.title.slice(0,76):"导图")+" 副本");
    return allKnown.find(item=>"tpl:"+item.id===v)?.title.slice(0,80)||"新项目";
   };
   const defaultHint=v=>{
    if(v==="copy")return "复制任务、连线和附件原件，不复制密钥与执行结果。";
    if(v==="empty")return "从一个独立任务开始，按需拆分成并行任务。";
    const t=allKnown.find(item=>"tpl:"+item.id===v);
    return (t&&t.description)?t.description:"基于所选模板新建导图（不复制密钥与执行结果，参考附件按模板设置克隆）。";
   };
   let type=initial,lastTitle=defaultTitle(type);
   const body=el("div","pm-dialog-body"),hint=note(defaultHint(type)),name=input(lastTitle,80);
   body.append(field("导图名称",name),hint);
   if(type!=="copy"){
    const template=el("select","pm-field");template.setAttribute("aria-label","导图模板");
    for(const group of groups){
     const g=el("optgroup");g.label=group.label;
     for(const item of group.items){const opt=el("option","",item.label);opt.value=item.value;g.append(opt)}
     template.append(g);
    }
    template.value=type;
    body.append(field("导图模板",template));
    template.addEventListener("change",()=>{
     type=template.value;
     const nextTitle=defaultTitle(type);
     if(!name.value.trim()||name.value===lastTitle)name.value=nextTitle;
     lastTitle=nextTitle;hint.textContent=defaultHint(type);
    });
   }
   const add=()=>{
    const title=name.value.trim();if(!title){name.focus();return}
    if(type==="copy")return create({title,graph:copy(source.graph)});
    if(type.startsWith("tpl:"))return create({title,template_id:type.slice(4)});
    const graph={mode:defaultMode,nodes:[newTask("第一个任务")]};arrange(graph.nodes);
    create({title,graph});
   };
   const box=showDialog("新建导图",body,[btn("取消",null,()=>box.close()),btn("创建导图","plus",add,"pm-primary")]);
   name.onkeydown=e=>{if(e.key==="Enter"&&!e.isComposing)add()};name.focus();name.select();
  }
  async function ensureCurrentSaved(){
   if(!online){signIn();return false}
   if(busy||attaching){tell("请等待当前操作完成后再保存为模板。");return false}
   if(!await save()||!alive())return false;
   if(current.id&&!current.running){
    try{const fresh=await request(current.id+"/");if(alive()&&current&&fresh.id===current.id)current=fresh}catch{}
   }
   return !!current;
  }
  function modeSelect(value,disabled=false){
   const s=select([["shared_edit","可编辑共享导图模板"],["shared_locked","不可编辑共享导图模板"],["private","隐私导图模板"]],value);
   s.disabled=disabled;return s;
  }
  function checkboxField(labelText,checked){
   const label=el("label","pm-check"),box=el("input");box.type="checkbox";box.checked=checked;
   label.append(box,el("span","",labelText));return {label,box};
  }
  function returnToTemplatesOnClose(box,tab,doneFlag){
   box.addEventListener("close",()=>{
    win.setTimeout(()=>{if(!doneFlag.value&&alive()&&!modal&&!root.hidden)openTemplates(tab)},0);
   });
  }
  async function saveTemplateDialog(fromTemplates=false,presetTargetId="",tab="shared"){
   if(!await ensureCurrentSaved())return;
   await loadTemplates(true);
   if(!alive())return;
   const editableList=[...tplCache.shared,...tplCache.mine_private];
   for(const extra of tplCache.all_private||[])if(!editableList.some(t=>t.id===extra.id))editableList.push(extra);
   const canOverwrite=editableList.filter(t=>t.can_edit);
   const body=el("div","pm-dialog-body"),kindSelect=select([["new","另存为新模板"],["overwrite","覆盖更新已有模板"]],presetTargetId?"overwrite":"new");
   body.append(field("保存方式",kindSelect));
   const targetWrap=el("div"),targetSelect=el("select","pm-field");targetSelect.setAttribute("aria-label","覆盖目标模板");
   for(const t of canOverwrite){const o=el("option","",t.title+"（"+t.mode_label+"）");o.value=t.id;targetSelect.append(o)}
   if(!canOverwrite.length){const o=el("option","","（暂无可编辑的模板）");o.value="";targetSelect.append(o)}
   targetSelect.value=presetTargetId||canOverwrite[0]?.id||"";
   targetWrap.append(field("目标模板",targetSelect));body.append(targetWrap);
   const name=input(current.title.slice(0,80),80),desc=input("",240,"textarea");desc.rows=2;
   const modeSel=modeSelect("shared_edit"),modeHint=note("可编辑共享：全员可见可改；不可编辑共享：全员可见可用，仅创建者与超管可改；隐私：仅创建者与超管可见。模式后续仅创建者或超管可切换。");
   const refs=current.graph.nodes.flatMap(n=>(n.files||[]).filter(f=>f.id)),totalBytes=refs.reduce((s,f)=>s+(f.size||0),0);
   const inc=checkboxField("一并保存节点输入的参考附件（如底稿模板文件）到模板中",false);
   inc.box.disabled=!refs.length;
   const fileHint=note(refs.length?
    "当前导图含 "+refs.length+" 份节点原件（共 "+(totalBytes/1048576).toFixed(2)+" MiB）；单模板参考附件上限 "+(tplCache.max_files_mib||100)+" MiB。附件独立复制到模板存储区，不包含密钥与执行结果。":
    "当前导图暂无已上传原件附件，模板仅保存节点结构与任务要求。");
   body.append(field("模板名称",name),field("模板简介（选填）",desc),field("模板模式",modeSel),modeHint,inc.label,fileHint);
   const applyTarget=t=>{
    if(!t)return;
    name.value=t.title;desc.value=t.description||"";modeSel.value=t.mode;modeSel.disabled=!t.can_edit_mode;
   };
   const syncKind=()=>{
    const ow=kindSelect.value==="overwrite";targetWrap.hidden=!ow;
    if(ow)applyTarget(canOverwrite.find(item=>item.id===targetSelect.value));
    else{name.value=current.title.slice(0,80);desc.value="";modeSel.value="shared_edit";modeSel.disabled=false}
   };
   kindSelect.addEventListener("change",syncKind);
   targetSelect.addEventListener("change",()=>applyTarget(canOverwrite.find(item=>item.id===targetSelect.value)));
   syncKind();
   if(presetTargetId){kindSelect.value="overwrite";targetSelect.value=presetTargetId;syncKind()}
   const doneFlag={value:false};let busySave=false;
   const submit=async()=>{
    if(busySave)return;
    const title=name.value.trim();if(!title){name.focus();return}
    const overwrite=kindSelect.value==="overwrite",targetId=overwrite?targetSelect.value:"";
    if(overwrite&&!targetId)return tell("请选择要覆盖更新的模板。",true);
    busySave=true;
    try{
     const payload={title,description:desc.value.trim(),mode:modeSel.value,include_files:inc.box.checked,source_map_id:current.id||undefined};
     const reply=overwrite?
      await request("templates/"+targetId+"/",{...payload,action:"save",graph:copy(current.graph)}):
      await request("templates/",{...payload,graph:copy(current.graph)});
     if(!alive())return;
     doneFlag.value=true;box.close();tplCacheAt=0;await loadTemplates(true);tell(overwrite?"已更新模板「"+reply.item.title+"」":"已保存模板「"+reply.item.title+"」");
     if(fromTemplates)openTemplates(tab);
    }catch(err){busySave=false;tell(err.message,true)}
   };
   const box=showDialog(presetTargetId?"覆盖更新模板":"另存为模板",body,[btn("取消",null,()=>box.close()),btn("保存模板","check",submit,"pm-primary")]);
   box.classList.add("pm-tpl-dialog");
   if(fromTemplates)returnToTemplatesOnClose(box,tab,doneFlag);
  }
  function editTemplateMetaDialog(t,tab){
   const body=el("div","pm-dialog-body"),name=input(t.title,80),desc=input(t.description||"",240,"textarea");desc.rows=2;
   const modeSel=modeSelect(t.mode,!t.can_edit_mode);
   body.append(field("模板名称",name),field("模板简介（选填）",desc),field("模板模式",modeSel),
    note(t.can_edit_mode?"模式可随时在三种模式间调整。":"仅模板创建者或超级管理员可更改模板模式。"));
   const doneFlag={value:false};let savingTpl=false;
   const submit=async()=>{
    if(savingTpl)return;
    const title=name.value.trim();if(!title){name.focus();return}
    savingTpl=true;
    try{
     const payload={action:"save",title,description:desc.value.trim()};
     if(t.can_edit_mode)payload.mode=modeSel.value;
     await request("templates/"+t.id+"/",payload);
     doneFlag.value=true;box.close();tplCacheAt=0;await loadTemplates(true);tell("模板信息已保存");openTemplates(tab);
    }catch(err){savingTpl=false;tell(err.message,true)}
   };
   const box=showDialog("编辑模板信息",body,[btn("取消",null,()=>box.close()),btn("保存","check",submit,"pm-primary")]);
   box.classList.add("pm-tpl-dialog");returnToTemplatesOnClose(box,tab,doneFlag);
  }
  function openTemplates(initialTab="shared"){
   if(!online)return signIn();
   const body=el("div","pm-dialog-body"),tabs=el("div","pm-tpl-tabs"),listWrap=el("div","pm-tpl-body");
   tabs.setAttribute("role","tablist");body.append(tabs,listWrap);
   let currentTab=initialTab;
   const isSuper=()=>!!(api.getUser()?.is_superuser||tplCache.is_superuser);
   function tabDefs(){
    const defs=[["shared","共享模板"],["mine","我的隐私"]];
    if(isSuper())defs.push(["all_private","全部隐私模板"]);
    defs.push(["recycle","回收站"]);
    return defs;
   }
   function renderTabs(){
    tabs.replaceChildren();
    for(const [key,label] of tabDefs()){
     const b=btn(label,null,()=>{currentTab=key;render()},"pm-tpl-tab"+(currentTab===key?" is-on":""));
     b.setAttribute("role","tab");b.setAttribute("aria-selected",String(currentTab===key));
     if(key==="recycle"&&isSuper()&&tplCache.pending_purge_count>0)b.append(el("span","pm-tpl-badge",String(tplCache.pending_purge_count)));
     tabs.append(b);
    }
   }
   async function refresh(){
    tplCacheAt=0;await loadTemplates(true);
    if(alive()&&listWrap.isConnected)render();
   }
   async function doAction(t,action,extra={},confirmMsg=""){
    if(confirmMsg&&!win.confirm(confirmMsg))return;
    try{
     await request("templates/"+t.id+"/",{action,...extra});
     await refresh();
     if(!listWrap.isConnected&&alive())openTemplates(currentTab);
    }catch(err){tell(err.message,true)}
   }
   function promptPurgeRequest(t){
    const b=el("div","pm-dialog-body"),reason=input("",200,"textarea");reason.rows=2;
    b.append(note("提交后模板继续保留在回收站（不会自动清理），由超级管理员决定是否彻底删除。"),field("申请原因（选填）",reason));
    const doneFlag={value:false};
    const child=showDialog("申请彻底删除模板",b,[btn("取消",null,()=>child.close()),btn("提交申请","check",async()=>{
     try{
      await request("templates/"+t.id+"/",{action:"purge_request",reason:reason.value.trim()});
      doneFlag.value=true;child.close();tplCacheAt=0;await loadTemplates(true);tell("已提交彻底删除申请");openTemplates("recycle");
     }catch(err){tell(err.message,true)}
    },"pm-primary")]);
    child.classList.add("pm-tpl-dialog");returnToTemplatesOnClose(child,"recycle",doneFlag);
   }
   function renderCard(t){
    const card=el("div","pm-tpl-card"),main=el("div","pm-tpl-main"),line=el("div","pm-tpl-titleline"),actions=el("div","pm-tpl-actions");
    line.append(el("strong","pm-tpl-title",t.title),el("span","pm-tpl-pill pm-mode-"+t.mode,t.mode_label));
    if(t.builtin)line.append(el("span","pm-tpl-pill pm-builtin","初始模板"));
    if(t.attachment_count>0)line.append(el("span","pm-tpl-pill pm-files","含 "+t.attachment_count+" 份参考附件"));
    main.append(line,el("p","pm-tpl-desc",t.description||"暂无简介"));
    const meta=text=>{if(text)main.append(el("small","pm-tpl-meta",text))};
    const ownerLabel=t.owner||"系统初始",editorLabel=t.updated_by&&t.updated_by!==ownerLabel?t.updated_by:ownerLabel;
    if(currentTab==="recycle"){
     meta("创建人："+ownerLabel+" · 移入时间："+(t.trashed_at?new Date(t.trashed_at).toLocaleString("zh-CN"):"—")+" · 删除人："+(t.trashed_by||"—"));
     if(t.purge_requested){
      line.append(el("span","pm-tpl-pill pm-warn","待超管审批彻底删除"));
      meta("申请人："+(t.purge_requested_by||"—")+(t.purge_reason?" · 原因："+t.purge_reason:""));
     }else meta("回收站模板不会自动过期清理。");
     if(t.can_restore)actions.append(btn(t.purge_requested&&isSuper()?"驳回并恢复":"恢复",null,()=>doAction(t,"restore"),"pm-primary"));
     else if(t.purge_requested){const wait=btn("等待超管审批",null,()=>{});wait.disabled=true;actions.append(wait)}
     if(t.can_purge_request)actions.append(btn("申请彻底删除",null,()=>promptPurgeRequest(t)));
     if(isSuper()){
      if(t.purge_requested)actions.append(btn("仅驳回申请",null,()=>doAction(t,"dismiss_purge")));
      actions.append(btn(t.purge_requested?"同意彻底删除":"彻底删除","trash",()=>doAction(t,"purge",{},"确认彻底删除模板「"+t.title+"」？此操作不可恢复，模板参考附件副本将一并清除。"),"pm-danger"));
     }
    }else{
     meta("创建人："+ownerLabel+" · 最后修改："+editorLabel+(t.updated?" · "+new Date(t.updated).toLocaleString("zh-CN"):""));
     actions.append(btn("使用模板","plus",()=>{newMap("tpl:"+t.id)},"pm-primary"));
     if(t.can_edit){
      actions.append(btn("编辑信息","edit",()=>editTemplateMetaDialog(t,currentTab)));
      actions.append(btn("覆盖更新",null,()=>saveTemplateDialog(true,t.id,currentTab)));
     }
     if(t.can_trash)actions.append(btn("移入回收站","trash",()=>doAction(t,"trash",{},"将模板「"+t.title+"」移入回收站？移入后不会自动清理，可在回收站中恢复或申请彻底删除。"),"pm-danger"));
    }
    card.append(main,actions);return card;
   }
   function render(){
    renderTabs();listWrap.replaceChildren();
    const holder=el("div","pm-tpl-list");listWrap.append(holder);
    if(currentTab==="shared")holder.append(note("获项目导图授权的用户共享此模板库；「空白导图」为固定内置项，可在「新建导图」中选择。"));
    else if(currentTab==="mine")holder.append(note("仅创建者与超级管理员可见并编辑的隐私模板。"));
    else if(currentTab==="all_private")holder.append(note("超级管理员专属视图：查看全站所有授权用户的隐私模板（含创建人标注）。"));
    else holder.append(note("模板移入回收站后不自动过期；普通模板可恢复或提交彻底删除申请，所有彻底删除均须超级管理员同意。"));
    let items=[];
    if(currentTab==="shared")items=tplCache.shared;
    else if(currentTab==="mine")items=tplCache.mine_private;
    else if(currentTab==="all_private")items=tplCache.all_private||[];
    else items=tplCache.recycle;
    if(!items.length)holder.append(el("p","pm-note","暂无模板记录。"));
    for(const t of items)holder.append(renderCard(t));
   }
   render();
   const box=showDialog("模板管理",body,[btn("另存当前导图为模板","plus",()=>{box.close();saveTemplateDialog(true,"",currentTab)},"pm-primary"),btn("关闭",null,()=>box.close())]);
   box.classList.add("pm-tpl-dialog","pm-tpl-manager");
   loadTemplates(true).then(()=>{if(alive()&&box.open)render()});
  }
  function bookTask(type,after=[]){
   const names={combined:"管理费用报告",paper:"分类并填入底稿",expense:"回写各公司 Notes",notes_word:"Notes 转 Word"};
   const prompts={
    paper:"按序时账本期全年及比较期数据，分公司归类并填写管理费用底稿。本步只生成底稿，列出分类依据和待复核项，保留负数借方，排除损益结转。",
    expense:after.length?"用前置底稿已确认的管理费用分类，回写各公司过程表 Notes，逐年核对并列示差异。":"按序时账本期全年及比较期数据分公司填入管理费用底稿，回写各公司过程表 Notes，核对差异并保留分类依据。",
    notes_word:after.length?"根据前置任务中各公司的 Notes，按相同年度生成管理费用附注 Word 报告。每家公司一份，金额保留 Excel 链接。":"从各过程表的 Notes 中找到管理费用披露汇总区，按本期及上年数据生成 Word 报告，金额保留 Excel 链接。",
    combined:"按序时账本期全年及比较期数据分公司填写管理费用底稿，保留负数借方，排除损益结转。回写各公司过程表 Notes，列出分类依据、差异和待复核项。为每家公司生成金额链接到 Excel 的 Word 附注报告，一起打包。"
   };
   const n=newTask(names[type],after);
   if(n.provider==="manual")Object.assign(n,{provider:"deepseek",model:config.providers.deepseek.model},parameters.deepseek);
   n.prompt=prompts[type];return n;
  }
  function bookGraph(type){
   const first=bookTask(type==="expense"?"paper":type),steps=[first];
   if(type==="expense"){
    const next=bookTask("expense",[first.id]);
    steps.push(next,bookTask("notes_word",[next.id]));
   }
   arrange(steps);return {mode:defaultMode,nodes:steps};
  }
  function newTask(name,after=[]){
   const p=defaultProvider,m=models[p]||config.providers[p]?.model||"";
   return Object.assign(task(name,after,p,m),parameters[p]);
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
   body.append(row(btn("新建导图","plus",()=>newMap(),"pm-primary"),btn("使用示例","layout",()=>newMap("sample")),btn("模板管理","templates",()=>openTemplates("shared"))));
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
   for(const [k,name] of Object.entries(config.labels||{child:"添加子节点",parallel:"添加并行节点",join:"创建汇总框"})){
    body.append(row(el("strong","",name),el("kbd","",shortcutLabel(k))));
   }
   body.append(note("单击节点编辑，左键拖空白处框选，Shift 框选可切换选中状态。按住中键拖动平移，右键单击空白处或节点打开菜单。触屏单指移动、双指缩放。"),
    note("节点右侧加号新建下游，左侧插入前置，上下创建并行。汇总框左侧添加输入，上下添加下游。按 Alt 和方向键聚焦加号，按回车确认。"),
    note("从左侧加号拖入前置，其余方向拖出下游。拖到空白处新建，Esc 取消。单击或右键单击连线可选择断开。"),
    note("滚轮上下滚动，Shift + 滚轮左右滚动，Ctrl / ⌘ + 滚轮围绕光标缩放。开启吸附对齐后，按住 Alt 拖动可临时关闭。"),
    note("Esc 取消选择，Shift + Tab 离开画布。在输入框或弹窗中暂停导图快捷键。双击底部标签改名，右键管理，拖动调整顺序。"),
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
   choice("另存为模板","templates",()=>saveTemplateDialog(false));
   choice("执行记录","time",log);
   choice("导出报告","export",report);
   if(nodes().some(k=>state(k).files?.length))choice("打包下载全部产出文件 (.zip)","export",()=>downloadFile(BASE+current.id+"/bundle/",current.title+"-产出.zip"));
   choice("画布与快捷键","help",help);
   if(online&&current.id&&!current.running){
    choice("重置全部结果","undo",()=>confirmAction("重置进度","保留导图和附件，清除全部结果与执行记录。","确认重置",()=>command("reset"),true));
    choice("删除导图","trash",()=>confirmAction("删除导图","删除「"+current.title+"」及其所有节点、附件和产出文件，此操作无法撤销。","确认删除",()=>command("delete"),true),true);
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
  const validModel=value=>/^[A-Za-z0-9][A-Za-z0-9/._:+-]{0,95}$/.test(value)&&!/^(sk-|aiza|bearer|ghp_)/i.test(value);
  const liveModels=new Map();
  function capabilities(provider,id){
   const table=config.providers[provider]?.levels||{},known=Object.hasOwn(table,id);
   return {known,levels:(known?table[id]:table["*"])||[]};
  }
  const levelNames={default:"跟随模型默认",off:"关闭",low:"低",medium:"中",high:"高",max:"最大"};
  function levelLabel(levels,k){
   return levels.length===2&&levels[0]==="off"&&k==="high"?"开启":levelNames[k];
  }
  function settingsLabel(n){
   const level=levelLabel(capabilities(n.provider,n.model).levels,n.thinking||"default");
   return n.model+" · 思考"+(n.thinking&&n.thinking!=="default"?" "+level:"跟随默认")+" · "+(n.max_tokens?"上限 "+n.max_tokens+" tokens":n.provider==="anthropic"?"上限 16,384 tokens":"输出跟随模型默认");
  }
  function modelPicker(model,vendor,getKey,initial={},commit=null){
   const group=el("div","pm-model-picker"),label=el("label","","模型 ID"),docs=el("a","","官方模型文档 ↗"),
    wrap=el("div","pm-combo"),list=el("div","pm-suggestions"),message=note(""),
    refresh=btn("刷新模型列表","redo",()=>fetchModels(true),"",true),
    expand=btn("展开模型列表","down",()=>{if(list.hidden){model.focus();show("")}else hide()},"pm-expand",true);
   const spec=note(""),strength=select([],""),caps=[0,4096,8192,16384,32768],
    limit=select([...caps.map(k=>[String(k),k?k/1024+"K":"跟随模型默认"]),["custom","自定义"]],"0"),
    count=input("",5),custom=field("自定义输出上限（1–65,536 tokens）",count);
   let seq=0,timer=0,active=-1,items=[],filter="",fetchedHere=null;
   model.id=uid();label.htmlFor=model.id;model.setAttribute("role","combobox");
   model.setAttribute("aria-autocomplete","list");model.setAttribute("aria-expanded","false");
   model.placeholder="搜索或输入模型 ID";model.spellcheck=false;
   list.id=uid();list.setAttribute("role","listbox");list.setAttribute("aria-label","模型列表");
   list.hidden=true;model.setAttribute("aria-controls",list.id);
   docs.target="_blank";docs.rel="noopener noreferrer";
   message.setAttribute("role","status");count.inputMode="numeric";count.placeholder="例如 65536";
   strength.classList.add("pm-strength");limit.classList.add("pm-limit");
   count.disabled=limit.disabled=expand.disabled=model.disabled;
   wrap.append(model,expand,list);
   const parameters=el("div","pm-parameters");
   parameters.append(row(field("思考强度",strength),field("输出上限",limit)),custom,spec);
   group.append(row(label,docs),row(wrap,refresh),message);
   if(!commit)group.append(parameters);
   function hide(){
    list.hidden=true;model.setAttribute("aria-expanded","false");model.removeAttribute("aria-activedescendant");active=-1;
   }
   function choose(id){
    model.focus({preventScroll:true});model.value=id;
    model.dispatchEvent(new Event("input",{bubbles:true}));hide();
    if(commit)change();
   }
   function show(query){
    if(model.disabled)return;
    filter=query.toLowerCase();active=-1;items=[];list.replaceChildren();
    model.removeAttribute("aria-activedescendant");
    const p=vendor.value,options=config.presets?.[p]||[],fetched=fetchedHere||(getKey()===keys.get(p)&&liveModels.get(p))||[];
    for(const [title,ids] of [["当前密钥可用",fetched],["常用预设",options.filter(id=>!fetched.includes(id))]]){
     const matches=ids.filter(id=>id.toLowerCase().includes(filter));
     if(!matches.length)continue;
     list.append(el("strong","",title));
     for(const id of matches){
      const item=el("div","pm-option",id);item.setAttribute("role","option");item.id=list.id+"-"+items.length;
      item.setAttribute("aria-selected",String(id===model.value));
      item.onmousedown=e=>e.preventDefault();item.onclick=()=>choose(id);
      list.append(item);items.push(item);
     }
    }
    if(!items.length)list.append(note("无匹配项，可直接使用自定义模型 ID。"));
    list.hidden=false;model.setAttribute("aria-expanded","true");list.scrollTop=0;
   }
   model.addEventListener("focus",()=>show(""));
   model.addEventListener("click",()=>{if(list.hidden)show("")});
   expand.onmousedown=e=>e.preventDefault();
   model.addEventListener("blur",hide);
   list.onmousedown=e=>e.preventDefault();
   model.addEventListener("keydown",e=>{
    if(e.isComposing)return;
    if(["ArrowUp","ArrowDown"].includes(e.key)){
     e.preventDefault();if(list.hidden)show("");if(!items.length)return;
     if(active>=0)items[active].classList.remove("active");
     active=(active+(e.key==="ArrowDown"?1:active<0?0:-1)+items.length)%items.length;
     const item=items[active];item.classList.add("active");item.scrollIntoView({block:"nearest"});
     model.setAttribute("aria-activedescendant",item.id);
    }else if(!list.hidden&&["Escape","Enter"].includes(e.key)){
     e.preventDefault();e.stopPropagation();
     if(e.key==="Enter"&&active>=0)choose(items[active].textContent);
     else{
      if(commit&&e.key==="Escape"){model.value=initial.model;model.removeAttribute("aria-invalid");reset(initial)}
      if(commit&&e.key==="Enter")change();
      hide();
     }
    }
   });
   function levels(value){
    const info=config.providers[vendor.value],{known,levels}=capabilities(vendor.value,model.value.trim());
    docs.hidden=!info?.docs;if(info?.docs)docs.href=info.docs;
    strength.replaceChildren();
    for(const k of ["default",...levels]){
     const item=el("option","",levelLabel(levels,k));
     item.value=k;strength.append(item);
    }
    strength.value=levels.includes(value)?value:"default";
    strength.disabled=model.disabled||!levels.length;
    spec.textContent=!known?"自定义 ID 显示服务商常用档位，实际支持情况请查官方文档。":
      !levels.length?"此模型不支持调节思考强度。":!levels.includes("off")?"此模型不支持关闭思考。":"";
    if(value&&value!==strength.value)spec.textContent="原档位不适用，已跟随模型默认。"+spec.textContent;
   }
   function value(){
    return {thinking:strength.value,max_tokens:limit.value==="custom"?Number(count.value):Number(limit.value)};
   }
   function valid(){
    const ok=custom.hidden||(/^\d{1,5}$/.test(count.value)&&Number(count.value)>0&&Number(count.value)<=65536);
    count.setAttribute("aria-invalid",String(!ok));
    count.setCustomValidity(ok?"":"请输入 1 至 65536 的整数。");
    return ok;
   }
   function change(){
    if(valid()&&validModel(model.value.trim())&&model.value.trim()!==getKey())commit?.({model:model.value.trim(),...value()});
   }
   function reset(data={}){
    hide();model.removeAttribute("aria-invalid");levels(data.thinking||"default");
    limit.options[0].textContent=vendor.value==="anthropic"?"默认（16K）":"跟随模型默认";
    const max=data.max_tokens||0;
    limit.value=caps.includes(max)?String(max):"custom";
    custom.hidden=limit.value!=="custom";count.value=String(max||16384);valid();
   }
   strength.onchange=change;
   limit.onchange=()=>{
    custom.hidden=limit.value!=="custom";
    if(!custom.hidden){count.focus();count.select()}
    change();
   };
   count.oninput=change;
   count.onblur=()=>{
    if(commit&&!valid()){
     tell("输出上限应为 1 至 65536 的整数，已保留上次有效值。",true);reset(initial);
    }
   };
   model.addEventListener("input",()=>{
    const id=model.value.trim();model.setAttribute("aria-invalid",String(!validModel(id)));
    levels(strength.value);show(id);
   });
   if(commit){
    model.addEventListener("change",change);
    model.addEventListener("blur",()=>{
     if(!validModel(model.value.trim())||model.value.trim()===getKey()){model.value=initial.model;model.removeAttribute("aria-invalid");reset(initial);tell("已保留上次有效的模型 ID。",true)}
     else change();
    });
   }
   function fill(){
    refresh.disabled=model.disabled;
    if(!list.hidden)show(filter);
   }
   async function fetchModels(manual=false){
    clearTimeout(timer);
    const p=vendor.value,k=getKey(),version=++seq;
    if(!k||!config.providers[p]||commit&&!model.isConnected){
     if(manual)message.textContent="请先填写 API Key。";
     return;
    }
    refresh.disabled=true;message.textContent="正在获取可用模型…";
    try{
     const reply=await request("models/",{provider:p,key:k});
     if(!alive()||version!==seq||p!==vendor.value||k!==getKey()||root.hidden)return;
     fetchedHere=reply.models;
     if(keys.get(p)===k)liveModels.set(p,reply.models);
     fill();message.textContent="已获取 "+reply.models.length+" 个对话模型";
    }catch(err){
     if(version===seq)message.textContent=err.message+" 可继续使用预设或自定义 ID。";
    }finally{if(version===seq)refresh.disabled=model.disabled}
   }
   function update(changed=false){
    seq++;clearTimeout(timer);message.textContent="";
    fetchedHere=null;
    fill();
    if(changed&&/^[!-~]{8,512}$/.test(getKey()))timer=setTimeout(()=>fetchModels(),650);
   }
   reset(initial);update();
   return {group,parameters,update,fetchModels,reset,value,available:()=>fetchedHere,valid:()=>valid()||count.reportValidity(),stop(){seq++;clearTimeout(timer)}};
  }
  function modelSettings(initial=defaultProvider){
   if(!online)return signIn();
   const body=el("div","pm-dialog-body"),which=select(providers(),initial),model=input("",96),secret=input("",512,"password"),
    address=note(""),result=note(""),fields=el("div","pm-config"),copyAll=el("input"),all=el("label","pm-check");
   const picker=modelPicker(model,which,()=>secret.value.trim());
   copyAll.type="checkbox";all.append(copyAll,"同时应用到当前导图的全部 AI 节点");
   const test=btn("测试连接","auto",async()=>{
    if(!valid())return;
    const p=which.value,m=model.value.trim(),k=secret.value.trim();
    if(!k){secret.focus();result.textContent="请先填写密钥。";return}
    test.disabled=true;result.textContent="正在向所选服务商发送测试请求…";
    try{
     const r=await request("test/",{provider:p,model:m,key:k,...picker.value()});
     if(box.open&&p===which.value&&k===secret.value.trim())picker.fetchModels();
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
    model.value=models[p]||info?.model||"";secret.value=keys.get(p)||"";picker.reset(parameters[p]);picker.update();
   }
   function valid(){
    if(which.value==="manual")return true;
    if(!picker.valid())return false;
    if(!validModel(model.value.trim())||model.value.trim()===secret.value.trim()){result.textContent="请填写有效的模型 ID。";model.focus();return false}
    if(secret.value.trim()&&!/^[!-~]{8,512}$/.test(secret.value.trim())){result.textContent="请检查密钥，不能包含空格。";secret.focus();return false}
    return true;
   }
   function apply(){
    if(!alive()||!valid())return;
    const p=which.value,k=secret.value.trim(),m=model.value.trim();
    if(p!=="manual"){
     if(keys.get(p)!==k)liveModels.delete(p);
     if(k){
      keys.set(p,k);if(picker.available())liveModels.set(p,picker.available());
     }else keys.delete(p);
     if(k&&!liveModels.has(p))request("models/",{provider:p,key:k}).then(reply=>{
      if(alive()&&keys.get(p)===k){liveModels.set(p,reply.models);if(inspect&&whichTab==="edit"&&!panel.contains(doc.activeElement))renderPanel()}
     }).catch(()=>{});
     models[p]=m;parameters[p]=picker.value();
    }
    defaultProvider=p;
    const allAI=copyAll.checked&&!all.hidden;
    box.close();
    if(allAI&&editable()){
     const targets=nodes().filter(n=>n.kind==="task"&&!usesBooks(n)&&n.provider!=="manual"&&(
      n.provider!==p||n.model!==m||(n.thinking||"default")!==parameters[p].thinking||
      (n.max_tokens||0)!==parameters[p].max_tokens));
     if(targets.length){
      const updateAll=()=>{remember();for(const n of targets){if(n.provider!==p)nodeKeys.delete(n.id);Object.assign(n,{provider:p,model:m},parameters[p])}changed(targets.map(n=>n.id));render()};
      confirmAction("批量修改模型","将修改 "+targets.length+" 个节点，重置相关节点及后续结果。","应用模型",updateAll);
      return;
     }
    }
    tell("已设置新任务的默认模型。"+(p==="manual"?"":k?"密钥仅在本页内存中使用。":"当前服务商未保留密钥。"));
   }
   secret.placeholder="输入 API Key，留空可清除";secret.spellcheck=false;
   fields.append(picker.group,field("API Key",secret),all,
    note("密钥仅在当前页面使用，退出导图或刷新后需重新填写。填入后自动查询可用模型。测试连接使用较低思考档位或关闭思考，可能产生费用。"));
   which.onchange=update;model.oninput=()=>result.textContent="";
   secret.oninput=()=>{result.textContent="";picker.update(true)};
   result.setAttribute("role","status");result.classList.add("pm-message");
   body.append(field("新任务的默认服务商",which),address,fields,result);
   const box=showDialog("模型设置",body,[test,btn("应用设置","check",apply,"pm-primary")]);
   box.addEventListener("close",()=>{picker.stop();secret.value=""});update();
  }
  function chooseApproval(){
   const waiting=nodes().filter(n=>["review","manual"].includes(statusOf(n)));
   if(waiting.length){focusNode(waiting[0],true);return true}
   return false;
  }
  function readyTasks(){
   return nodes().filter(n=>n.kind==="task"&&statusOf(n)==="ready");
  }
  function hasBooks(){
   return nodes().some(n=>state(n).audit&&state(n).files?.length);
  }
  function start(n=null,retry=false){
   if(!online)return signIn();
   if(!editable())return;
   if(!n&&nodes().length&&nodes().every(k=>statusOf(k)==="done"))return hasBooks()?downloadFile(BASE+current.id+"/bundle/",current.title+"-成果.zip"):report();
   if(!n&&!readyTasks().length){
    if(chooseApproval())return;
    const failed=nodes().find(k=>statusOf(k)==="error");
    if(failed){focusNode(failed,true);return}
    return tell(nodes().length?"所有任务均已完成，可导出报告或重置进度。":"请先添加任务。");
   }
   const pending=n?[n]:nodes().filter(k=>k.kind==="task"&&!state(k).status);
   const services=new Map();
   const books=pending.filter(usesBooks);
   for(const t of books){
    const error=bookError(t);
    if(error){focusNode(t,true);tell("「"+t.name+"」"+error,true);return}
   }
   for(const t of pending){
    const id=service(t);
    if(id)services.set(id,1+(services.get(id)||0));
   }
   for(const t of pending)if(service(t)&&!/^[!-~]{8,512}$/.test(credential(t))){
    if(usesBooks(t))return modelSettings(service(t));
    focusNode(t,true);whichTab="edit";renderPanel();panel.querySelector("input[type=password]")?.focus();
    tell("请为「"+t.name+"」填写有效的 API Key。",true);return;
   }
   const body=el("div","pm-dialog-body");
   body.append(el("strong","",n?n.name:current.title));
   if(retry)body.append(note("重新执行会清除该节点及其下游结果。已发出的请求可能已计费。"));
   for(const t of books){
    const o=t.options,p=bookSources(t)[0],word=t.provider==="notes_word";
    const desc=word?(p?.options.year??o.year)+" 年 · "+o.subject+" · "+(o.area||"自动定位披露区")+" · "+
     (p?"取自「"+p.name+"」":t.files.length+" 份过程表")+(o.folder?" · 解压到 "+o.folder:" · 同目录链接"):
     o.year+" 年 1 至 "+o.month+" 月及上年 · "+t.files.filter(f=>f.role==="ledger").length+" 份序时账 · "+
     t.files.filter(f=>f.role==="process").length+" 份过程表";
    body.append(note(t.name+" · "+desc));
   }
   if(books.length)body.append(note("处理副本，保留原件。发现差异、资料缺失或需复核的建议时，将暂停相应分支。"));
   if(services.size){
    for(const [id,count] of services){
     const details=config.providers[id];
     body.append(row(el("strong","",details.name),el("span","",count+" 个任务")),note(details.url));
     const groups=new Map();
     for(const task of pending.filter(t=>service(t)===id)){
      const text=(usesBooks(task)?"deepseek-flash · 关闭思考 · 输出跟随模型默认":settingsLabel(task))+(override(task)?" · 节点密钥":"");groups.set(text,(groups.get(text)||0)+1);
     }
     for(const [text,num] of groups)body.append(note(text+(num>1?" × "+num:"")));
    }
    if(books.some(t=>t.options.ai))body.append(note("审计任务按需向 DeepSeek 发送未匹配的科目、摘要样本、候选分类，或 Notes 标题和候选区域。请求可能计费，请确认数据使用权限。"));
    if(pending.some(t=>!usesBooks(t)&&service(t)))body.append(note("运行时会把任务要求、所需附件内容和前置结果发送给所选服务商。表格任务可能包含公司名称、摘要、金额和披露分类。复杂任务会分批调用，格式有误时自动重试一次，可能产生额外费用。请确认有权使用这些资料。"));
   }else body.append(note(books.length?"本次在网站服务器处理文件，不调用模型。":"本次仅包含人工任务，无需调用模型。"));
   if(!n)body.append(note("每次最多并行执行 3 项任务。关闭页面后仍会运行，遇到人工任务或待确认结果时，对应分支暂停。"));
   const box=showDialog(n?"执行单个任务":"运行导图",body,[btn("取消",null,()=>box.close()),btn("确认运行","play",async()=>{
    box.close();
    if(!alive()||root.hidden)return;
    if(!current.id)changed();
    const credentials=Object.fromEntries(pending.filter(t=>service(t)&&!override(t)).map(t=>[service(t),credential(t)]));
    const node_keys=Object.fromEntries(pending.filter(t=>service(t)&&override(t)).map(t=>[t.id,credential(t)]));
    await command(retry?"retry":"start",{keys:credentials,node_keys,node:n?.id||""});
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
     resetView(example());
     if(config.maps.length)await openMap(config.maps[0].id);
     tell("已删除导图");return true;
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
    card.parentElement.style.transform="translate("+n.x+"px,"+n.y+"px)";
   }
   for(const [edge,pair] of edgeMap){
    const path=connector(...pair);edge.setAttribute("d",path);
    edge.nextElementSibling?.setAttribute("d",path);
   }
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
    stamp.append(icon(summary?"join":usesBooks(n)?n.provider==="expense"?"sheet":"file":n.provider==="manual"?"hand":"model"));
    line.append(stamp,el("strong","",n.name));
    const sub=summary?n.after.filter(k=>current.progress.nodes?.[k]?.status==="done").length+" / "+n.after.length+" 已汇总":providerName(n);
    const label=el("span","pm-node-status",names[value]);
    const vendorLabel=el("span","",sub);
    if(n.model)vendorLabel.title=settingsLabel(n);
    hint.append(vendorLabel);
    if(n.files?.length){const files=el("span","pm-file-count");files.append(icon("file"),String(n.files.length));hint.append(files)}
    if(value==="done")label.prepend(icon("check"));
    hint.append(label);
    card.append(line,hint);
    if(n.after.length)card.append(el("i","pm-in"));
    if(nodes().some(b=>b.after.includes(n.id)))card.append(el("i","pm-out"));
    card.addEventListener("click",e=>{if(e.detail===0)focusNode(n,true)});
    const anchor=el("div","pm-anchor");anchor.dataset.node=n.id;anchor.append(card);
    if(online)for(const [side,title] of Object.entries({
     left:summary?"新增汇总输入":n.after.length?"插入前置任务":"新建前置任务",right:"新建下游任务",
     top:summary?"向上新建下游任务":"向上新建并行任务",bottom:summary?"向下新建下游任务":"向下新建并行任务"
    })){
     const plus=btn(title,"plus",e=>{if(e.detail===0)extend(n,side)},"pm-plus",true);
     plus.classList.remove("pm-btn");
     plus.dataset.side=side;plus.title=title+" · 拖动"+(side==="left"?"接入前置":"连接下游");
     anchor.append(plus);
    }
    cards.append(anchor);cardMap.set(n.id,card);
    for(const id of n.after){
     const from=byId(nodes(),id),edge=doc.createElementNS(wire.namespaceURI,"path");
     if(statusOf(from)==="done")edge.classList.add("pm-done");
     if(value==="running")edge.classList.add("pm-flow");
     if(summary)edge.classList.add("pm-merge");
     if(chosen.has(id)||chosen.has(n.id))edge.classList.add("pm-hot");
     const group=doc.createElementNS(wire.namespaceURI,"g");
     group.append(edge);edgeMap.set(edge,[from,n]);
     if(online){
      const hit=doc.createElementNS(wire.namespaceURI,"path");
      hit.classList.add("pm-hit");group.append(hit);
      const tip=doc.createElementNS(wire.namespaceURI,"title");
      tip.textContent=from.name+" → "+n.name;hit.append(tip);
     }
     wire.append(group);
    }
   }
   position();
   if(gesture?.preview)wire.append(gesture.preview);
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
   for(const n of nodes())for(const f of n.files||[])if(f.id&&!savedFiles.has(f.id)){
    dropMissing(n,f);
   }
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
  function guardResults(n,apply,cancel=()=>{}){
   const affected=descendants(nodes(),[n.id]);
   if(!nodes().some(k=>affected.has(k.id)&&["review","manual","done"].includes(state(k).status)))return apply();
   let accepted=false;
   confirmAction("更改前置任务","会清除「"+n.name+"」及后续节点的执行结果和产出文件。撤销只能还原导图结构。","确认更改",()=>{
    accepted=true;if(editable()&&nodes().includes(n))apply();
   },true);
   modal.addEventListener("close",()=>{if(!accepted)cancel()},{once:true});
  }
  function linkProblem(from,to){
   if(from===to)return "不能连接节点自身。";
   if(to.after.includes(from.id))return "这条连线已存在。";
   if(descendants(nodes(),[to.id]).has(from.id))return "这条连线会形成循环依赖。";
   return "";
  }
  function editLink(from,to,remove=false){
   if(!editable()||!nodes().includes(from)||!nodes().includes(to))return;
   if(remove){
    if(!to.after.includes(from.id))return;
    if(to.kind==="join"&&to.after.length<=2)return tell("汇总框至少需要两个前置节点。",true);
   }else{
    const reason=linkProblem(from,to);if(reason)return tell(reason,true);
   }
   guardResults(to,()=>{
    remember();to.after=remove?to.after.filter(id=>id!==from.id):[...to.after,from.id];
    changed([to.id]);focusNode(to);tell(remove?"已断开连线。":"已建立前置关系。");
   });
  }
  function edgeMenu(x,y){
   if(!editable())return;
   const hits=doc.elementsFromPoint(x,y).filter(el=>el.classList.contains("pm-hit")&&wire.contains(el));
   const links=hits.map(path=>edgeMap.get(path.previousElementSibling));
   if(!links.length)return;
   closeMenu();
   menu=el("div","pm-menu pm-tabmenu pm-context");
   menu.setAttribute("role","menu");menu.setAttribute("aria-label","连线菜单");
   const title=([from,to])=>from.name+" → "+to.name;
   const highlight=i=>{
    wire.querySelector(".pm-selected")?.classList.remove("pm-selected");
    hits[i].parentElement.classList.add("pm-selected");
   };
   const picker=links.length===1?el("span","pm-edge-label",title(links[0])):
    select(links.map((pair,i)=>[String(i),title(pair)]),"0");
   if(links.length>1){
    picker.setAttribute("aria-label","选择重叠连线");
    picker.onchange=()=>highlight(Number(picker.value));
    menu.append(el("span","pm-edge-label","此处有 "+links.length+" 条连线，请核对起点和终点"));
   }
   highlight(0);
   const unlink=btn("断开连线","close",()=>{
    const [from,to]=links[Number(picker.value||0)];
    closeMenu();stage.focus({preventScroll:true});editLink(from,to,true);
   },"pm-danger");
   menu.append(picker,unlink);placeMenu(x,y);
   if(links.length>1)picker.focus({preventScroll:true});
  }
  // Compute room before mutating the map. A left insertion may need a new column.
  function placement(n,side,point,insert){
   const vertical=side==="top"||side==="bottom",sign=side==="left"||side==="top"?-1:1;
   let x=point?.x??(n.x+(vertical?0:sign*DX)),y=point?.y??(n.y+(vertical?sign*DY:0));
   const shift=insert&&n.after.some(id=>byId(nodes(),id).x>x-W-12);
   if(shift)x=n.x;
   const positions=nodes().map(k=>({k,x:k.x+(shift&&k.x>=n.x?DX:0),y:k.y}));
   function spot(x,y){
    x=Math.round(x);y=Math.round(y);
    if(positions.some(k=>Math.abs(k.x-x)<W+12&&Math.abs(k.y-y)<H+12))return;
    const ax=Math.max(0,-x+12),ay=Math.max(0,-y+12);
    if(x+ax>50000||y+ay>50000||positions.some(k=>k.x+ax>50000||k.y+ay>50000))return;
    return fresh=>{
     if(ax||ay){autoFit=false;tx-=ax*scale;ty-=ay*scale;transform()}
     for(const pos of positions){pos.k.x=pos.x+ax;pos.k.y=pos.y+ay}
     fresh.x=x+ax;fresh.y=y+ay;
    };
   }
   for(let i=0;i<=80;i++){
    const offset=i?Math.ceil(i/2)*(i%2?1:-1):0;
    const put=vertical&&!point?spot(x,y+sign*i*DY):spot(x,y+offset*DY);
    if(put)return put;
   }
  }
  function extend(n,side,point=null){
   if(!editable()||!nodes().includes(n)||selected.length>1||moreSelect)return;
   if(nodes().length>=80)return tell("每张导图最多容纳 80 个节点。",true);
   const upstream=side==="left",insert=upstream&&!point&&n.kind==="task",
    parallel=!point&&n.kind==="task"&&["top","bottom"].includes(side);
   const put=placement(n,side,point,insert);
   if(!put)return tell("该方向没有足够空间，请先移动节点或自动布局。",true);
   const create=()=>{
    const after=insert||parallel?[...n.after]:upstream?[]:[n.id];
    const fresh=newTask("任务 "+(nodes().filter(k=>k.kind==="task").length+1),after);
    remember();put(fresh);nodes().push(fresh);
    if(upstream)n.after=insert?[fresh.id]:[...n.after,fresh.id];
    changed(upstream?[n.id]:[]);focusNode(fresh,true);
   };
   if(upstream)guardResults(n,create);else create();
  }
  function wirePoint(g,e){
   const r=stage.getBoundingClientRect(),x=(e.clientX-r.left-tx)/scale,y=(e.clientY-r.top-ty)/scale;
   const hit=doc.elementFromPoint(e.clientX,e.clientY);
   const target=byId(nodes(),hit?.closest(".pm-anchor")?.dataset.node);
   const [from,to]=g.side==="left"?[target,g.n]:[g.n,target];
   return {x,y,target,from,to,inside:stage.contains(hit)&&!hit.closest(".pm-empty")};
  }
  function previewLink(g,e){
   if(!g.preview){
    g.preview=doc.createElementNS(wire.namespaceURI,"path");g.preview.classList.add("pm-preview");wire.append(g.preview);
   }
   const {x,y,target,from,to,inside}=wirePoint(g,e),n=g.n;
   const sx=n.x+(g.side==="left"?0:g.side==="right"?W:W/2),sy=n.y+(g.side==="top"?0:g.side==="bottom"?H:H/2);
   const valid=inside&&target&&!linkProblem(from,to);
   g.preview.setAttribute("d",valid?connector(from,to):"M"+sx+" "+sy+" L"+x+" "+y);
   g.preview.classList.toggle("invalid",!!target&&!valid);
   for(const [id,card] of cardMap)card.classList.toggle("pm-target",!!valid&&target.id===id);
  }
  function add(kind,point){
   if(!editable())return;
   if(nodes().length>=80)return tell("每张导图最多容纳 80 个节点。",true);
   const pivot=picked();
   if(!pivot&&kind!=="root"&&!jobNames[kind])return tell("请先选择一个节点。");
   let fresh;
   if(jobNames[kind]){
    const connect=kind==="notes_word"&&pivot?.kind==="task";
    fresh=bookTask(kind,connect?[pivot.id]:[]);
    freePlace(fresh,connect?pivot.x+DX:60,connect?pivot.y:60);
   }else if(kind==="join"){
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
    if(kind==="root")freePlace(fresh,point?.x??60,point?.y??60);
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
   const affected=[...descendants(nodes(),remove)];
   const protectedResult=affected.some(id=>{
    const item=current.progress.nodes?.[id];return item&&(item.status==="done"||item.text||item.files?.length);
   });
   function apply(){
    if(!editable())return;
    remember();
    for(const id of remove)nodeKeys.delete(id);
    current.graph.nodes=nodes().filter(n=>!remove.has(n.id));
    for(const n of nodes())n.after=n.after.filter(k=>!remove.has(k));
    changed(affected);clearSelection();
    if(!protectedResult)tell("已删除 "+remove.size+" 项，可按 "+shortcutLabel("undo")+" 撤销。");
   }
   if(protectedResult)confirmAction("删除节点","将删除 "+remove.size+" 个节点和相关连线，清除受影响的下游结果与产出文件。撤销只能还原导图结构。","确认删除",apply,true);
   else apply();
  }
  function layout(){
   if(!editable()||!nodes().length)return;
   remember();arrange(nodes());changed();render();fit();
  }
  function shortcutLabel(name){
   const pair=config.shortcuts[name]||({undo:["Ctrl+Z"],redo:["Ctrl+Y","Ctrl+Shift+Z"]})[name];
   return (Array.isArray(pair)?pair.filter(Boolean):[pair]).join(" / ");
  }
  function combo(e){
   const key=e.key==="+"?"=":e.key.length===1?e.key.toUpperCase():e.key;
   return (e.ctrlKey||e.metaKey?"Ctrl+":"")+(e.altKey?"Alt+":"")+(e.shiftKey&&e.key!=="+"?"Shift+":"")+key;
  }
  let magnetic=true;
  try{magnetic=win.localStorage.getItem("finaxis.pm.snap")!=="off"}catch{}
  function keydown(e){
   if(!alive()||!current||root.hidden||!root.getClientRects().length||e.isComposing||e.defaultPrevented||
      doc.querySelector("dialog[open]")||e.target.closest?.("textarea,input,select,[contenteditable]:not([contenteditable=false]),[role=textbox]"))return;
   if(menu){
    if(e.key==="Escape"){e.preventDefault();closeMenu();stage.focus({preventScroll:true})}
    else if(e.key==="Tab")closeMenu();
    else if(["ArrowDown","ArrowUp","Home","End"].includes(e.key)){
     const list=[...menu.querySelectorAll("button:not(:disabled)")],i=list.indexOf(doc.activeElement);
     e.preventDefault();
     list[e.key==="Home"?0:e.key==="End"?list.length-1:(i+(e.key==="ArrowUp"?-1:1)+list.length)%list.length]?.focus();
    }
    return;
   }
   const key=combo(e);
   if(key==="Shift+Tab")return;
   if(key==="Escape"&&gesture?.side){e.preventDefault();finishGesture(false);return}
   if(e.target.closest?.(".pm-plus")&&["Tab","Enter"," "].includes(e.key))return;
   if(key==="Escape"){if(selected.length||inspect){e.preventDefault();clearSelection()}return}
   if(gesture||pinch)return;
   if(e.target===stage&&e.altKey&&e.key.startsWith("Arrow")&&selected.length===1&&online&&!current.running&&!conflict){
    e.preventDefault();
    const side={ArrowLeft:"left",ArrowRight:"right",ArrowUp:"top",ArrowDown:"bottom"}[e.key];
    cardMap.get(selected[0])?.parentElement.querySelector('[data-side="'+side+'"]')?.focus({preventScroll:true});return;
   }
   if(e.target===stage&&["ArrowLeft","ArrowRight","ArrowUp","ArrowDown"].includes(key)){
    e.preventDefault();const list=nodes(),pos=list.indexOf(picked()),next=key==="ArrowLeft"||key==="ArrowUp"?-1:1;
    focusNode(list[pos<0?0:(pos+next+list.length)%list.length]);return;
   }
   if(!online||attaching)return;
   const action=Object.keys(config.shortcuts).find(k=>config.shortcuts[k].includes(key));
   if(!action)return;
   if(key==="Tab"&&(!selected.length||current.running||busy||conflict||attaching))return;
   if(key==="Enter"&&e.target.closest?.("button,a"))return;
   if(!selected.length&&["child","parallel","join","delete","edit"].includes(action))return;
   e.preventDefault();e.stopPropagation();
   if(e.repeat&&!["in","out"].includes(action))return;
   if(action==="fit")fit();
   else if(action==="in"||action==="out")zoomAt(action==="in"?1.22:1/1.22);
   else if(action==="edit")focusNode(picked(),true);
   else if(action==="all"){selected=nodes().map(n=>n.id);inspect=false;render();stage.focus({preventScroll:true})}
   else if(!busy&&!current.running&&!conflict){
    if(action==="delete")removeNodes();
    else if(action==="undo"||action==="redo")undo(action==="redo");
    else add(action);
   }
  }
  doc.addEventListener("keydown",keydown,true);
  win.addEventListener("blur",closeMenu);
  stage.addEventListener("wheel",e=>{
   if(!current||modal?.open)return;
   e.preventDefault();if(gesture)return;
   const r=stage.getBoundingClientRect(),unit=e.deltaMode===1?18:e.deltaMode===2?r.height:1;
   if(e.ctrlKey||e.metaKey){
    zoomAt(Math.exp(-bounded(e.deltaY*unit,-160,160)*.0019),e.clientX-r.x,e.clientY-r.y);
   }else{
    autoFit=false;
    tx-=(e.shiftKey?(e.deltaY||e.deltaX):e.deltaX)*unit;
    if(!e.shiftKey)ty-=e.deltaY*unit;
    transform();
   }
  },{passive:false});
  const guides=el("div","pm-guides"),selection=el("div","pm-marquee");
  selection.hidden=true;stage.append(guides,selection);
  function guide(vertical,p,start,end,measure=false){
   const line=el("div","pm-guide"+(vertical?" vertical":"")+(measure?" measure":""));
   line.style[vertical?"left":"top"]=((vertical?tx:ty)+p*scale)+"px";
   line.style[vertical?"top":"left"]=((vertical?ty:tx)+start*scale)+"px";
   line.style[vertical?"height":"width"]=((end-start)*scale)+"px";
   if(measure)line.append(el("span","",Math.round(end-start)+" px"));
   guides.append(line);
  }
  // Solve each axis once for the selection bounds. The tolerance remains six screen pixels.
  function snapAxis(vertical,box,others){
   const axis=vertical?"y":"x",cross=vertical?"x":"y",size=vertical?H:W,breadth=vertical?W:H;
   const a=box[axis],length=vertical?box.h:box.w,b=box[cross],extent=vertical?box.w:box.h;
   const normal=vertical?DY-H:DX-W,threshold=6/scale;
   let best=null;
   function offer(target,rank,show){
    const delta=target-a,dist=Math.abs(delta);
    if(dist>threshold||target<0||target+length-size>50000)return;
    if(!best||dist<best.dist-.01||Math.abs(dist-best.dist)<.01&&rank>best.rank)best={delta,dist,rank,show};
   }
   function intervals(target,rank,gaps){
    offer(target,rank,()=>{for(const [start,end] of gaps)guide(vertical,b+extent/2,start,end,true)});
   }
   const peers=[];
   for(const n of others){
    const p=n[axis],q=n[cross];
    for(const [origin,edge] of [[0,0],[length/2,size/2],[length,size],[length,0],[0,size]]){
     const pos=p+edge;
     offer(pos-origin,1,()=>guide(!vertical,pos,Math.min(b,q)-12/scale,Math.max(b+extent,q+breadth)+12/scale));
    }
    if(q+breadth<=b||q>=b+extent)continue;
    peers.push(n);
    intervals(p+size+normal,2,[[p+size,p+size+normal]]);
    intervals(p-normal-length,2,[[p-normal,p]]);
   }
   peers.sort((x,y)=>x[axis]-y[axis]);
   for(let i=1;i<peers.length;i++){
    const left=peers[i-1],right=peers[i];
    if(Math.abs(left[cross]-right[cross])>=breadth)continue;
    const p=left[axis],q=right[axis],gap=q-p-size;
    if(gap<=0)continue;
    const middle=p+size+(gap-length)/2;
    if(gap>length)intervals(middle,3,[[p+size,middle],[middle+length,q]]);
    intervals(q+size+gap,3,[[p+size,q],[q+size,q+size+gap]]);
    intervals(p-gap-length,3,[[p-gap,p],[p+size,q]]);
   }
   if(best){best.show();return best.delta}
   return 0;
  }
  function moveNodes(g,dx,dy,free){
   guides.replaceChildren();
   const {x,y,w,h}=g.bounds;
   const box={x:bounded(x+dx/scale,0,50000-w+W),y:bounded(y+dy/scale,0,50000-h+H),w,h};
   if(magnetic&&!free){
    const other=nodes().filter(n=>!g.ids.includes(n.id));
    box.x+=snapAxis(false,box,other);box.y+=snapAxis(true,box,other);
   }
   for(const k of g.before){
    k.nd.x=k.x+Math.round(box.x-x);k.nd.y=k.y+Math.round(box.y-y);
   }
   position();
  }
  function marquee(g,e){
   const r=stage.getBoundingClientRect(),left=Math.min(g.x,e.clientX)-r.left,top=Math.min(g.y,e.clientY)-r.top,
    width=Math.abs(e.clientX-g.x),height=Math.abs(e.clientY-g.y);
   selection.hidden=false;
   Object.assign(selection.style,{left:left+"px",top:top+"px",width:width+"px",height:height+"px"});
   const chosen=new Set(g.multi?g.original:[]);
   for(const n of nodes()){
    const x=tx+n.x*scale,y=ty+n.y*scale;
    if(x>left+width||x+W*scale<left||y>top+height||y+H*scale<top)continue;
    if(chosen.has(n.id))chosen.delete(n.id);else chosen.add(n.id);
   }
   selected=[...chosen];
   stage.classList.remove("pm-ports");
   for(const [key,card] of cardMap)card.setAttribute("aria-pressed",String(chosen.has(key)));
   hint.textContent="已选 "+selected.length+" 项";
  }
  const pointers=new Map();
  let pinch=null;
  function pinchDetails(){
   const [a,b]=pointers.values(),rect=stage.getBoundingClientRect();
   return {x:(a.x+b.x)/2-rect.x,y:(a.y+b.y)/2-rect.y,d:Math.max(1,Math.hypot(a.x-b.x,a.y-b.y))};
  }
  // Edge reserves right-button drags for browser gestures. Never capture that pointer.
  let rightStart=null;
  stage.oncontextmenu=e=>{
   e.preventDefault();
   const drag=rightStart;rightStart=null;
   if(!current||busy||attaching||gesture||pinch||e.pointerType==="touch"||
      (drag&&e.button===2&&Math.hypot(e.clientX-drag.x,e.clientY-drag.y)>5))return;
   closeMenu();
   const r=stage.getBoundingClientRect(),x=e.clientX||r.left+20,y=e.clientY||r.top+20;
   const hit=e.target.closest(".pm-hit");if(hit)return edgeMenu(x,y);
   const point={x:(x-r.left-tx)/scale-W/2,y:(y-r.top-ty)/scale-H/2};
   const n=byId(nodes(),e.target.closest(".pm-anchor")?.dataset.node);
   if(n&&!selected.includes(n.id)){
    selected=[n.id];inspect=false;unlocked="";moreSelect=false;render();
   }
   const locked=!online||current.running||conflict;
   menu=el("div","pm-menu pm-tabmenu pm-context");
   menu.setAttribute("role","menu");menu.setAttribute("aria-label",n?"节点菜单":"画布菜单");
   const item=(label,symbol,run,disabled=false)=>{
    const b=btn(label,symbol,()=>{closeMenu();stage.focus({preventScroll:true});run()},symbol==="trash"?"pm-danger":"");
    b.disabled=disabled;menu.append(b);
   };
   if(n){
    item("查看节点详情","edit",()=>focusNode(n,true));
    if(online){
     if(selected.length===1){
      item("添加子节点","child",()=>add("child"),locked);
      item("添加并行节点","parallel",()=>add("parallel"),locked);
     }
     item("创建汇总框","join",()=>add("join"),locked);
     item(selected.length>1?"删除选中的 "+selected.length+" 个节点":"删除节点","trash",removeNodes,locked);
    }
   }else{
    if(online){
     item("在此新建任务","plus",()=>add("root",point),locked);
     item("全选节点","pin",()=>{selected=nodes().map(k=>k.id);inspect=false;render()},!nodes().length);
     item("自动布局","layout",layout,locked||!nodes().length);
     item(magnetic?"关闭吸附对齐":"开启吸附对齐","align",()=>magnet.click());
     item("模型设置","model",()=>modelSettings());
    }
    item("适应画布","fit",()=>fit());
    item("画布与快捷键","help",help);
   }
   placeMenu(x,y);
  };
  stage.addEventListener("wheel",closeMenu,{passive:true});
  stage.addEventListener("pointerdown",e=>{
   rightStart=e.button===2?{x:e.clientX,y:e.clientY}:null;
   if(!current||busy||attaching||![0,1].includes(e.button)||e.target.closest(".pm-empty button")&&e.button===0)return;
   e.preventDefault();stage.focus({preventScroll:true});
   pointers.set(e.pointerId,{x:e.clientX,y:e.clientY});
   stage.setPointerCapture(e.pointerId);
   if(pointers.size===2){
    finishGesture(false);pinch=pinchDetails();return;
   }
   if(pointers.size>1)return;
   const n=byId(nodes(),e.target.closest(".pm-anchor")?.dataset.node);
   const multi=e.shiftKey||e.ctrlKey||e.metaKey||moreSelect,pan=e.button===1,touch=e.pointerType==="touch";
   if(!pan&&e.target.closest(".pm-plus")&&n){
    gesture={n,side:e.target.closest(".pm-plus").dataset.side,x:e.clientX,y:e.clientY,moved:false};return;
   }
   const hit=!pan&&e.target.closest(".pm-hit");
   if(hit){gesture={hit,x:e.clientX,y:e.clientY,moved:false};return}
   const move=!pan&&n&&online&&!current.running&&!busy&&!attaching&&!conflict;
   const ids=move&&selected.includes(n.id)?selected:n?[n.id]:[];
   const before=ids.map(id=>{const nd=byId(nodes(),id);return {nd,x:nd.x,y:nd.y}});
   const xs=before.map(n=>n.x),ys=before.map(n=>n.y);
   gesture={n,move,ids,multi,pan,touch,box:!n&&!pan&&!touch,original:selected.slice(),x:e.clientX,y:e.clientY,tx,ty,moved:false,before,
    bounds:move?{x:Math.min(...xs),y:Math.min(...ys),w:Math.max(...xs)-Math.min(...xs)+W,h:Math.max(...ys)-Math.min(...ys)+H}:null};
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
   if(!g.moved&&Math.hypot(dx,dy)<4)return;
   if(!g.moved){
    autoFit=false;g.moved=true;stage.classList.add(g.box?"selecting":"moving");
    if(g.move){
     remember();clearTimeout(saveTimer);selected=g.ids;
     for(const [key,card] of cardMap)card.setAttribute("aria-pressed",String(selected.includes(key)));
    }
   }
   if(g.side)previewLink(g,e);
   else if(g.move)moveNodes(g,dx,dy,e.altKey);
   else if(g.box)marquee(g,e);
   else if(g.pan||g.touch){tx=g.tx+dx;ty=g.ty+dy;transform()}
  });
  function finishGesture(click,event){
   const g=gesture;gesture=null;stage.classList.remove("moving","selecting");
   guides.replaceChildren();selection.hidden=true;
   if(!g)return;
   if(g.hit){
    if(click&&!g.moved)edgeMenu(g.x,g.y);
    return;
   }
   if(g.side){
    g.preview?.remove();
    for(const card of cardMap.values())card.classList.remove("pm-target");
    if(!click)return;
    if(!g.moved)return extend(g.n,g.side);
    const {x,y,target,from,to,inside}=wirePoint(g,event);
    if(!inside)return;
    if(target)return editLink(from,to);
    return extend(g.n,g.side,{x:x-W/2,y:y-H/2});
   }
   if(g.moved){
    if(g.move){changed();if(!g.original.includes(g.n.id))inspect=false;render()}
    else if(g.box){inspect=false;render()}
    return;
   }
   if(!click||g.pan)return;
   if(!g.n){clearSelection();return}
   if(g.multi){
    const id=g.n.id;
    selected=selected.includes(id)?selected.filter(k=>k!==id):[...selected,id];
    inspect=false;render();
   }else focusNode(g.n,true);
  }
  function release(e){
   if(!pointers.delete(e.pointerId))return;
   if(pointers.size<2)pinch=null;
   finishGesture(e.type==="pointerup",e);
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
     guardResults(n,()=>{
      changeNode(n,"after",input.checked?[...n.after,prev.id]:n.after.filter(id=>id!==prev.id));
      label.textContent="前置任务 ("+n.after.length+")";
      if(n.provider==="notes_word")renderPanel();
     },()=>{input.checked=n.after.includes(prev.id)});
    };
    line.append(input,el("span","",prev.name));details.append(line);
   }
   return details;
  }
  const formats=["xlsx","docx","pptx","pdf","csv","md","txt","json"];
  function deliveryField(n,disabled){
   const choices=[["auto","自动（按提示词要求）"],["text","仅文字"],
    ...formats.map(f=>[f,"生成 "+f.toUpperCase()+" 文件"]),...n.files.filter(f=>f.id).map(f=>["edit:"+f.id,"修改 · "+f.name])];
   const picker=select(choices,n.delivery||"auto");
   picker.disabled=disabled;picker.onchange=()=>changeNode(n,"delivery",picker.value);
   return field("输出交付",picker);
  }
  function downloadFile(href,name){
   const a=el("a");a.href=href;a.download=name;a.rel="noopener";a.click();
  }
  function fileUrl(f){return BASE+current.id+"/files/"+f.id+"/"}
  function formattedText(kind,text){
   if(kind==="json")try{text=JSON.stringify(JSON.parse(text),null,2)}catch{}
   if(kind!=="md"&&kind!=="docx")return el("pre","pm-text",text);
   const article=el("article","pm-article");
   for(const value of text.split(/\r?\n/).slice(0,3000)){
    const heading=kind==="md"&&value.match(/^(#{1,4})\s+/);
    const line=el(heading?"h"+(heading[1].length+1):"p");
    const source=heading?value.slice(heading[0].length):value;
    if(kind==="md"){
     for(const [i,part] of source.split(/\*\*([^*\n]+)\*\*/g).entries())line.append(i%2?el("strong","",part):part);
    }else line.textContent=value;
    article.append(line);
   }
   return article;
  }
  async function previewFile(f){
   const body=el("div","pm-dialog-body pm-view"),kind=f.name.split(".").pop().toLowerCase();
   const url=fileUrl(f),download=btn("下载文件","export",()=>downloadFile(url,f.name),"pm-primary");
   const box=showDialog(f.name,body,f.id?[download]:[]);box.classList.add("pm-viewer");
   if(!f.id){body.append(note("旧版附件只保存了文字。如需修改原文件，请重新上传。"),el("pre","pm-text",f.text));return}
   if(kind==="pdf"){
    const frame=el("iframe","pm-pdf");frame.title=f.name;frame.src=url+"?preview=1";
    body.append(frame,note("若浏览器未显示 PDF，请下载后打开。"));return;
   }
   body.append(note("正在读取文件…"));
   try{
    const data=await api.request(url+"?preview=1");
    if(!box.open)return;
    body.replaceChildren();
    if(kind==="xlsx"||kind==="csv"){
     const sheets=el("div","pm-sheetbar"),view=el("div","pm-table-wrap");
     function display(page,index){
      const table=el("table","pm-table");
      for(const [r,values] of page.rows.entries()){
       const tr=el("tr");tr.append(el("th","",page.numbers?.[r]??r+1));
       for(const cell of values)tr.append(el("td","",cell));
       table.append(tr);
      }
      view.replaceChildren(table);view.scrollTop=view.scrollLeft=0;
      [...sheets.children].forEach((button,i)=>button.setAttribute("aria-pressed",String(i===index)));
     }
     for(const [i,sheet] of data.pages.entries())sheets.append(btn(sheet.name,null,()=>display(sheet,i)));
     if(data.pages.length)display(data.pages[0],0);
     body.append(sheets,view,note(data.limited?"仅预览部分可见行和前 32 列，行号与原表相同。核对公式与完整内容请下载文件。":"每张表预览前 500 行、100 列可读内容。完整格式和公式请下载查看。"));
    }else if(kind==="pptx"){
     for(const [i,text] of data.pages.entries()){
      const slide=el("section","pm-slide"),[title,...lines]=text.split("\n");
      slide.append(el("small","","第 "+(i+1)+" 页"),el("h3","",title),el("p","",lines.join("\n")));body.append(slide);
     }
    }else body.append(formattedText(kind,data.text));
   }catch(err){if(box.open)body.replaceChildren(note(err.message))}
  }
  function fileLink(f){
   const line=row(btn(f.name,"file",()=>previewFile(f),"pm-file-link"));line.title=f.name+" · 点击预览";
   if(f.id)line.append(btn("下载 "+f.name,"export",()=>downloadFile(fileUrl(f),f.name),"",true));
   return line;
  }
  async function uploadFiles(n,files,output,replace){
   if(!files.length||busy||attaching)return;
   const count=output?state(n).files?.length||0:n.files.length,limit=output?10:(config.attachment_mib??5);
   if(!output){
    const all=[...n.files,...files];
    if(all.some(f=>f.name.startsWith("~$")))return tell("请排除临时文件。",true);
    if(all.length>66||all.filter(f=>!/\.xlsx$/i.test(f.name)).length>5)return tell("每个节点最多 66 份附件，其中非 Excel 文件最多 5 份。",true);
    if(all.reduce((sum,f)=>sum+f.size,0)>64*1024*1024)return tell("每个节点的附件合计最多 64 MiB。",true);
   }else if(!replace&&count+files.length>5)return tell("每个节点最多上传 5 份产出文件。",true);
   if(files.some(f=>!f.size||f.size>limit*1024*1024))return tell("请选择非空文件，每份最多 "+limit+" MiB。",true);
   const id=n.id,scroll=panel.querySelector(".pm-panel-body")?.scrollTop||0;
   if(!current.id&&!dirty)changed();
   busy=true;updateControls();clearTimeout(pollTimer);
   try{
    if(!await save()||!alive()||!nodes().includes(n))return;
    attaching++;board.inert=true;updateControls();
    for(const group of output?files.map(f=>[f]):[files]){
     if(!alive()||root.hidden)break;
     const form=new FormData();
     for(const file of group)form.append("file",file);
     if(!output)form.append("intake","auto");
     for(const [k,v] of Object.entries({project:current.id,node:id,revision:current.revision,output:output?"1":"0",replace}))form.append(k,v);
     const reply=await api.request(BASE+"attachment/",{method:"POST",form});
     if(!alive())return;
     current=reply;updateIndex();
     if(!output){history=[];redo=[];savedFiles=new Set(nodes().flatMap(k=>(k.files||[]).map(f=>f.id)))}
    }
   }catch(err){
    if(err.status===409&&!current.running)conflict=true;
    tell(err.message,true);
   }finally{
    attaching=0;busy=false;board.inert=false;
    if(alive()){
     render();if(current.running)poll(100);
     const body=panel.querySelector(".pm-panel-body");if(body&&!output)body.scrollTop=scroll;
    }
   }
  }
  function filePicker(n,output,replace=""){
   const picker=el("input");picker.type="file";picker.hidden=true;picker.multiple=!replace;
   picker.accept=formats.map(k=>"."+k).join(",");
   picker.setAttribute("aria-label",replace?"选择替换文件":output?"选择产出文件":"选择节点附件");
   picker.onchange=()=>{const files=[...picker.files];picker.value="";uploadFiles(n,files,output,replace)};
   return picker;
  }
  function attachments(n,disabled){
   const area=el("div","pm-files"),picker=filePicker(n,false),list=el("div","pm-file-list");
   const addFile=btn("添加附件","plus",()=>picker.click());
   addFile.disabled=picker.disabled=disabled||n.files.length>=66;
   area.classList.add("pm-intake");
   const head=row(el("strong","","附件"+(n.files.length?" · "+n.files.length:"")),addFile);
   const help=el("details","pm-file-help");
   help.append(el("summary","","支持的格式和大小"),note(copyLimits(config.attachment_mib??5)));
   area.append(head,picker,list,help);
   if(!disabled){
    for(const kind of ["dragenter","dragover"])area.addEventListener(kind,e=>{
     if(!e.dataTransfer?.types.includes("Files"))return;
     e.preventDefault();area.classList.add("pm-dragover");e.dataTransfer.dropEffect="copy";
    });
    area.addEventListener("dragleave",e=>{if(!area.contains(e.relatedTarget))area.classList.remove("pm-dragover")});
    area.addEventListener("drop",e=>{
     e.preventDefault();e.stopPropagation();area.classList.remove("pm-dragover");
     if(editable()&&e.dataTransfer?.files.length)uploadFiles(n,[...e.dataTransfer.files],false,"");
    });
    addFile.title="支持多选，也可将文件拖到附件区";
    if(!n.files.length)head.firstChild.append(el("small","","可多选或拖入"));
   }
   for(const [index,f] of n.files.entries()){
    const item=fileLink(f);
    if(f.role&&roles[f.role]&&f.role!=="rules")item.append(el("small","pm-file-kind",roles[f.role][0]));
    if(!disabled)item.append(btn("移除 "+f.name,"close",()=>{
     if(!editable())return;
     remember();n.files.splice(index,1);
     if(n.delivery==="edit:"+f.id)n.delivery="auto";
     changed([n.id]);render();
    },"",true));
    list.append(item);
   }
   if(n.files.some(f=>!f.id))area.append(note("旧版附件仅有文字，修改原件需重新上传。"));
   return area;
  }
  function bookError(n){
   if(n.provider==="expense"){
    for(const role of ["ledger","paper","process"])if(!n.files.some(f=>f.role===role))return "请先上传"+roles[role][0]+"。";
   }else{
    const count=bookSources(n).length;
    if(count>1||count&&n.files.length)return "请保留一个管理费用前置任务或一组手动上传的过程表，不能混用。";
    if(!count&&!n.files.length)return "请上传过程表，或将此任务连到管理费用任务后。";
   }
   return "";
  }
  function legacyPrompt(n){
   const o=n.options;
   if(n.provider==="expense")return "按 "+o.year+" 年 1 至 "+o.month+" 月及上年数据分类填入管理费用底稿，回写各公司 Notes 并核对差异。";
   const year=bookSources(n)[0]?.options.year??o.year;
   return "按 "+year+" 年及上年数据，从 Notes 的"+o.subject+"汇总区"+(o.area?" "+o.area:"")+"生成链接 Excel 的 Word 报告。"+(o.folder?"解压目录为「"+o.folder+"」":"");
  }
  function convertLegacy(n){
   if(!editable())return;
   const affected=[n,...nodes().filter(t=>t.provider==="notes_word"&&t.after.includes(n.id))];
   const info="转换后可修改提示词和模型，原件及连线保留。执行时相关资料将发送给所选服务商，可能产生费用。将重置这 "+affected.length+" 个旧任务和下游结果。";
   confirmAction("使用统一任务设置",info,"转换任务",()=>{
    if(!editable())return;
    remember();
    const prompts=affected.map(legacyPrompt);
    for(const [i,t] of affected.entries()){
     const p=t.options.ai?"deepseek":defaultProvider==="manual"?"deepseek":defaultProvider;
     Object.assign(t,{provider:p,model:t.options.ai?"deepseek-flash":models[p]||config.providers[p].model,prompt:prompts[i]},parameters[p]);
     delete t.options;
    }
    unlocked="";changed(affected.map(t=>t.id));render();
   });
  }
  function bookResult(n,s,body){
   const audit=s.audit,word=n.provider==="notes_word"||audit.stage==="word";
   if(audit.groups){
    const focus=el("details","pm-deps pm-book-checks"),rows=el("div","pm-book-rows");
    focus.append(el("summary","","分类依据 "+audit.groups+" 项 · 重点复核 "+audit.review+" 项"));
    for(const item of audit.focus||[]){
     const line=el("div","pm-book-row");
     line.append(el("strong","",item.account+" → "+item.category),el("span","",item.count+" 笔"),note(item.company+" · "+item.why));rows.append(line);
    }
    focus.append(rows,note("完整依据见底稿「AI 分类建议」。如有企业特殊口径，可在任务要求中补充后重新执行。"));
    body.append(focus);
   }
   const list=el("div","pm-book-rows"),details=el("details","pm-deps pm-book-checks");
   details.open=audit.rows.length<=8;
   details.append(el("summary","",word?"链接来源 · "+audit.rows.length+" 份":"逐公司核对 · "+audit.companies+" 家"));
   for(const data of audit.rows){
    const item=el("div","pm-book-row");
    if(word){
     item.append(el("strong","",data.file),note("Notes!"+data.range+" · "+data.year+" / "+(data.year-1)+" 年 · "+data.fields+" 个链接域"));
    }else{
     const name=el("strong","",data.company+" · "+data.year);
     const check=v=>v==null?"待核对":v;
     item.append(name,el("span",data.status!=="相符"?"pm-error":"",""+data.status),
      note("审定金额 "+(data.amount??"待补")+" · 明细 Check "+check(data.detail)+" · 汇总 Check "+check(data.sum)));
    }
    list.append(item);
   }
   details.append(list);body.append(details);
   if(audit.links?.length)bookResult(n,{audit:{stage:"word",rows:audit.links}},body);
  }
  function bookDownload(n,body){
   const audit=state(n).audit,word=n.provider==="notes_word"||audit.stage==="word",area=el("div","pm-book-help");
   const folder=audit.folder||n.options?.folder;
   const title=word?"下载 Word 与 Excel":audit.stage==="combined"?"下载完整成果包":audit.stage==="paper"?"下载底稿及核对说明":"下载底稿与过程表";
   area.append(btn(title,"export",()=>downloadFile(BASE+current.id+"/bundle/?node="+n.id,n.name+".zip"),"pm-primary"));
   if(word||audit.links?.length)area.append(note((folder?"请解压至 "+folder+"。":"请将压缩包完整解压到一个新文件夹。")+"保留 Excel 原文件名，用桌面版 WPS 或 Word 打开报告，确认来源可信后更新链接。"));
   else area.append(note("请解压到新文件夹，避免覆盖原过程表。核对主体、年度和差异后再使用。"));
   body.append(area);
  }
  function outputs(n,s,body,editable){
   if(s.audit||usesBooks(n))editable=false;
   if(!editable&&!s.files?.length)return;
   const area=el("div","pm-files"),list=el("div","pm-file-list"),files=s.files||[];
   const head=row(el("strong","","产出文件 "+files.length+(s.audit?"":" / 5")));
   area.append(head,list);
   if(editable){
    const picker=filePicker(n,true),upload=btn("上传产出文件","plus",()=>picker.click());
    upload.disabled=files.length>=5;head.append(upload,picker);area.append(note("每份最多 10 MiB，可在确认前替换。"));
   }
   for(const f of files){
    const item=fileLink(f);
    if(editable){
     const picker=filePicker(n,true,f.id);
     item.append(btn("替换 "+f.name,"undo",()=>picker.click(),"",true),picker,
      btn("移除 "+f.name,"close",()=>confirmAction("移除产出文件","将移除「"+f.name+"」。","确认移除",()=>command("remove_output",{node:n.id,file:f.id}),true),"",true));
    }
    list.append(item);
   }
   body.append(area);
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
    const legacy=usesBooks(n),frozen=disabled||legacy;
    const provider=legacy?(service(n)||"manual"):n.provider,modelId=legacy?(service(n)?"deepseek-flash":""):n.model;
    const vendor=select(providers(),provider),model=input(modelId,96),prompt=input(legacy?legacyPrompt(n):n.prompt,12000,"textarea"),
     review=select([["inherit","跟随导图"],["review","逐项确认"],["auto","自动通过"]],n.review);
    vendor.setAttribute("aria-label",provider==="manual"?"执行方式":"服务商");
    prompt.rows=4;prompt.placeholder=provider==="manual"?"说明需要人工处理的事项":"描述要完成的工作、处理范围和希望收到的文件…";
    prompt.disabled=vendor.disabled=model.disabled=frozen;
    prompt.oninput=()=>changeNode(n,"prompt",prompt.value);
    vendor.onchange=()=>{
     if(!editable()||legacy)return;
     const p=vendor.value,m=models[p]||config.providers[p]?.model||"";
     remember();nodeKeys.delete(n.id);n.provider=p;n.model=m;
     if(p==="manual"){delete n.thinking;delete n.max_tokens}
     else if(!capabilities(p,m).levels.includes(n.thinking))n.thinking="default";
     changed([n.id]);render();
    };
    review.disabled=!online||current.running||conflict;
    review.onchange=()=>changeNode(n,"review",review.value);
    if(legacy){
     const info=el("div","pm-book-help");
     info.append(note("已保留旧任务的处理方式及附件。转换后可编辑提示词、选择模型，按资料自动分类。"));
     if(online&&!current.running&&!conflict)info.append(btn("使用统一任务设置","edit",()=>convertLegacy(n),"pm-key-link"));
     if(!service(n))vendor.selectedOptions[0].textContent="旧版 · 仅服务器处理";
     body.append(info);
    }
    body.append(attachments(n,frozen),field("任务要求",prompt));
    const advanced=el("details","pm-deps pm-advanced"),options=el("div","pm-config");
    advanced.append(el("summary","","更多设置"),options);
    if(provider!=="manual"){
     const secret=input(override(n),512,"password"),description=note(""),ai=el("div","pm-node-ai");
     const picker=modelPicker(model,vendor,()=>credential(n),legacy?{model:modelId,thinking:"off"}:n,data=>{
      if(frozen||!nodes().includes(n)||!editable())return;
      if(data.model===n.model&&data.thinking===(n.thinking||"default")&&data.max_tokens===(n.max_tokens||0))return;
      remember();Object.assign(n,data);changed([n.id]);draw();updateControls();
     });
     secret.disabled=!online||current.running||conflict;
     secret.spellcheck=false;secret.autocapitalize="none";secret.id=uid();
     secret.placeholder=keys.has(provider)?"留空沿用服务商密钥":"输入 "+config.providers[provider].name+" API Key";
     const keyLabel=el("label","","API Key");keyLabel.htmlFor=secret.id;
     const keyHead=row(keyLabel);description.id=uid();secret.setAttribute("aria-describedby",description.id);
     if(online)keyHead.append(btn("模型设置",null,()=>modelSettings(provider),"pm-inline-link"));
     function hint(){
      const invalid=!!override(n)&&!/^[!-~]{8,512}$/.test(override(n));
      secret.setAttribute("aria-invalid",String(invalid));
      description.textContent=invalid?"请检查密钥格式，不能包含空格。":override(n)?"密钥仅用于此节点，切换导图或刷新后清除。":
       keys.has(provider)?"沿用页面中的服务商密钥，可在此单独指定。":"仅本页使用，不写入导图。可在模型设置中统一填写。";
     }
     secret.oninput=()=>{
      const key=secret.value.trim();
      if(key)nodeKeys.set(n.id,{provider,value:key});else nodeKeys.delete(n.id);
      hint();picker.update(!!key);
     };
     hint();
     ai.append(field("服务商",vendor),picker.group,keyHead,secret,description);body.append(ai);
     options.append(picker.parameters);
     if(!legacy)options.append(deliveryField(n,disabled));
    }else body.append(field("执行方式",vendor));
    options.append(field("结果处理",review));body.append(advanced);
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
   if(n.model)body.append(note(providerName(n)+" · "+settingsLabel(n)));
   if(s.tokens!=null&&(!usesBooks(n)||s.tokens>0))body.append(note("本次用量 "+s.tokens+" tokens"));
   if(s.audit&&s.files?.length)bookDownload(n,body);
   if(s.reasoning){
    const detail=el("details","pm-deps pm-thinking");
    detail.append(el("summary","","思考过程"),note("来自模型返回，不会传给后续节点。"),el("pre","pm-text",s.reasoning));
    body.append(detail);
   }
   if(s.warning){
    body.append(el("p","pm-error",s.warning));
    if(!current.running&&!usesBooks(n)&&(!s.audit||s.audit.incomplete))body.append(btn("重试生成文件","redo",()=>start(n,true)));
   }
   if(s.audit)bookResult(n,s,body);
   outputs(n,s,body,status==="review"||status==="manual");
   if(status==="review"||status==="manual"){
    const key=draftId(n,s),text=input(drafts.get(key)??s.text??"",262144,"textarea");
    text.oninput=()=>{if(text.value===(s.text||""))drafts.delete(key);else drafts.set(key,text.value)};
    text.rows=10;text.placeholder="填写本任务的执行结果…";
    if(n.prompt)body.append(note(n.prompt));
    const previous=priorResults(n);
    if(previous)body.append(previous);
    if(s.audit){
     text.rows=5;body.append(field("核对说明",text),note("修改说明不会改动生成文件。若需纠正金额或区域，请调整输入后重跑。"));
    }else body.append(field(status==="manual"?"人工结果":"核对并按需修改 AI 结果",text),note("确认前的修改暂存于本页，切换导图或刷新后会丢失。"));
    const approve=async(next)=>{
     if(!text.value.trim()&&s.files?.length)text.value="已提交 "+s.files.map(f=>f.name).join("、");
     if(!text.value.trim()){text.focus();tell("请填写结果或上传文件后确认。",true);return}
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
    if(status==="running")body.append(note(n.files.some(f=>f.role)?"正在读取表格并执行任务，分批处理可能需要几分钟。":"正在等候模型返回。可在顶部停止后续执行。"));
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

  const back=link("效率工具","#tools"),pageName=el("span","pm-heading","项目集成管理（内测中）"),titleButton=btn("我的导图",null,maps,"pm-map-name"),
    mode=select([["review","逐项确认"],["auto","自动执行"]],"review"),historyButton=btn("撤销","undo",()=>undo(),"",true),
    redoButton=btn("重做","redo",()=>undo(true),"",true),addButton=btn("新任务","plus",()=>add("root")),
    templateButton=btn("模板管理","templates",()=>openTemplates("shared"),"pm-template-button"),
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
  pageName.title="A-1 · 项目集成管理（内测中）";
  mode.setAttribute("aria-label","执行方式");
  mode.addEventListener("change",()=>{
   if(!editable())return;
   remember();current.graph.mode=defaultMode=mode.value;changed();updateControls();
  });
  const gap=()=>el("span","pm-divider"),space=()=>el("span","pm-spacer");
  bar.append(back,gap(),pageName,titleButton,stateButton,space(),settingsButton,mode,run,stop,
   btn("导图选项","more",more,"pm-options",true));
  toolbar.append(btn("新建导图","file",()=>newMap()),templateButton,gap(),addButton);
  for(const [key,text] of [["child","子节点"],["parallel","并行节点"],["join","汇总框"]]){
   buttons[key]=btn(text,key,()=>add(key));toolbar.append(buttons[key]);
  }
  const magnet=btn("吸附对齐","align",()=>{
   magnetic=!magnetic;magnet.setAttribute("aria-pressed",String(magnetic));
   try{win.localStorage.setItem("finaxis.pm.snap",magnetic?"on":"off")}catch{}
  });
  magnet.title="吸附对齐 · 按住 Alt 自由拖动";magnet.setAttribute("aria-pressed",String(magnetic));
  toolbar.append(selectButton,gap(),historyButton,redoButton,arrangeButton,magnet,space(),btn("执行记录","time",log),
    btn("画布与快捷键","help",help,"",true));
  zoom.append(btn("缩小","minus",()=>zoomAt(.82),"",true),percent,btn("放大","plus",()=>zoomAt(1.22),"",true),
    btn("适应画布","fit",()=>fit(),"",true));
  percent.title="当前缩放比例";
  const hint=el("span","pm-hint"),waiting=btn("查看待办","check",()=>{if(!chooseApproval())focusNode(nodes().find(n=>statusOf(n)==="error"),true)},"pm-wait");
  foot.append(meter,waiting,hint,space(),zoom);
  function updateControls(){
   if(!current)return;
   const locked=busy||!!attaching||current.running||!online||conflict;
   stage.classList.toggle("pm-editable",!locked);
   stage.classList.toggle("pm-ports",!locked&&selected.length<2&&!moreSelect);
   for(const button of [mode,arrangeButton,addButton])button.disabled=locked;
   templateButton.disabled=!online||busy;
   for(const key of Object.keys(buttons)){
    const b=buttons[key];b.disabled=locked||!selected.length;
    b.title=b.getAttribute("aria-label")+" · "+shortcutLabel(key);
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
   historyButton.title="撤销 · "+shortcutLabel("undo");redoButton.title="重做 · "+shortcutLabel("redo");
   const tasks=nodes().filter(n=>n.kind==="task"),done=tasks.filter(n=>statusOf(n)==="done").length,
    review=tasks.filter(n=>["review","manual"].includes(statusOf(n))).length,
    errors=tasks.filter(n=>statusOf(n)==="error").length;
   const label=!online?api.isOnline()?"登录使用":"示例预览":done&&done===tasks.length?(hasBooks()?"下载成果":"导出报告"):!readyTasks().length&&review?"待确认":done&&done<tasks.length?"继续运行":"运行";
   if(run.title!==label)run.firstElementChild.replaceWith(icon(["导出报告","下载成果"].includes(label)?"export":"play"));
   run.lastElementChild.textContent=label;run.title=label;run.setAttribute("aria-label",label);
   run.disabled=run.disabled||!api.isOnline();
   meter.replaceChildren(el("span","",done+" / "+tasks.length+" 已完成"));
   const track=el("span","pm-track"),progress=el("i");progress.style.width=(tasks.length?100*done/tasks.length:0)+"%";track.append(progress);meter.prepend(track);
   waiting.hidden=!(review+errors);waiting.lastElementChild.textContent=review?review+" 待确认":errors+" 失败";
   hint.textContent=!online?"示例预览":moreSelect||selected.length>1?"已选 "+selected.length+" 项":selected.length?
    shortcutLabel("child")+" 子节点　"+shortcutLabel("parallel")+" 并行　"+shortcutLabel("join")+" 汇总":"左键框选　中键平移　右键菜单　滚轮滚动　Shift 横移　Ctrl / ⌘ 缩放";
   saveState();
  }
  function render(keepPanel=false){
   if(!alive()||!current)return;
   draw();if(!keepPanel)renderPanel();updateControls();
  }
  const observer=new win.ResizeObserver(()=>{
   if(!alive()||!current||!stage.clientWidth)return;
   if(autoFit)fit(fittingAll);
   else if(inspect&&!gesture)bringIntoView(picked());
  });
  observer.observe(stage);
  const stripObserver=new win.ResizeObserver(tabOverflow);
  stripObserver.observe(strip);
  function leaving(e){
   if(dirty||saving||attaching||drafts.size){e.preventDefault();e.returnValue=""}
  }
  function forgetKeys(){
   keys.clear();liveModels.clear();nodeKeys.clear();
   for(const secret of panel.querySelectorAll("input[type=password]"))secret.value="";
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
  if(online)loadTemplates(true);
  load();
  return {
   resume(){
    root.hidden=false;
    if(!current)return;
    if(!online||dirty||saving||busy){render();if(current.running)poll(50);return}
    const source=current;
    request("").then(data=>{
     if(!alive()||current!==source||dirty||busy)return;
     config=data;renderTabs();updateControls();if(inspect)renderPanel();
     if(current.id&&config.maps.find(m=>m.id===current.id)?.revision!==current.revision)openMap(current.id);
     else if(current.running)poll(50);
    }).catch(err=>{tell(err.message,true);if(current?.running)poll()});
    if(inspect)renderPanel();
   },
   hide(){
    if(root.hidden)return;
    closeMenu();clearTimeout(tabTimer);clearTimeout(indexTimer);forgetKeys();root.hidden=true;modal?.close();clearTimeout(pollTimer);
    if(dirty)save();
   },
   dispose(){
    clearTimeout(saveTimer);clearTimeout(pollTimer);clearTimeout(toastTimer);
    doc.removeEventListener("keydown",keydown,true);
    win.removeEventListener("blur",closeMenu);
    clearTimeout(tabTimer);clearTimeout(indexTimer);stripObserver.disconnect();closeMenu();observer.disconnect();win.removeEventListener("beforeunload",leaving);win.removeEventListener("pagehide",forgetKeys);
    forgetKeys();modal?.close();root.remove();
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

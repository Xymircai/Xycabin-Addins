// Exercise rule-folder upload/delete recovery with production controllers and isolated DOM/API doubles.
"use strict";
const fs=require("fs"),path=require("path"),vm=require("vm"),assert=require("assert");
let checks=0;
function check(value,message){assert(value,message);checks++}
class Element{
 constructor(tag,doc,id){
  this.tagName=String(tag||"div").toUpperCase();this.ownerDocument=doc;this.id=id||"";this.children=[];this.parentNode=null;
  this.events={};this.dataset={};this.attrs={};this._text="";this.value="";this.hidden=false;this.disabled=false;this.open=false;
  this.isConnected=true;this.files=[];this.offsetWidth=100;this.offsetHeight=30;this.namespaceURI="";this.style={setProperty(){}};
  this.classes=new Set();this.classList={
   add:(...names)=>names.forEach(name=>this.classes.add(name)),remove:(...names)=>names.forEach(name=>this.classes.delete(name)),
   contains:name=>this.classes.has(name),toggle:(name,force)=>{const on=force===undefined?!this.classes.has(name):force;if(on)this.classes.add(name);else this.classes.delete(name);return on}
  };
 }
 set className(value){this.classes=new Set(String(value).split(/\s+/).filter(Boolean))}get className(){return Array.from(this.classes).join(" ")}
 set textContent(value){this._text=String(value??"");this.children.forEach(child=>child.isConnected=false);this.children=[]}
 get textContent(){return this._text+this.children.map(child=>child.textContent).join("")}
 append(...items){items.forEach(item=>{const child=item instanceof Element?item:new Element("#text",this.ownerDocument);if(!(item instanceof Element))child._text=String(item);child.parentNode=this;child.isConnected=true;this.children.push(child)})}
 appendChild(item){this.append(item);return item}prepend(...items){const old=this.children;this.children=[];this.append(...items);this.append(...old)}
 replaceChildren(...items){this.children.forEach(child=>child.isConnected=false);this.children=[];this.append(...items)}
 get firstChild(){return this.children[0]||null}
 after(...items){if(!this.parentNode)return;const nodes=this.parentNode.children;nodes.splice(nodes.indexOf(this)+1,0,...items);items.forEach(item=>item.parentNode=this.parentNode)}
 before(...items){if(!this.parentNode)return;const siblings=this.parentNode.children,index=siblings.indexOf(this);this.parentNode.children=siblings.slice(0,index).concat(items,siblings.slice(index));items.forEach(item=>item.parentNode=this.parentNode)}
 remove(){if(this.parentNode)this.parentNode.children=this.parentNode.children.filter(child=>child!==this);this.isConnected=false}
 setAttribute(name,value){this.attrs[name]=String(value);if(name==="id")this.id=String(value);if(name.startsWith("data-"))this.dataset[name.slice(5).replace(/-([a-z])/g,(_,c)=>c.toUpperCase())]=String(value)}
 getAttribute(name){return this.attrs[name]??null}removeAttribute(name){delete this.attrs[name]}
 toggleAttribute(name,force){const on=force===undefined?!this.hasAttribute(name):force;if(on)this.setAttribute(name,"");else this.removeAttribute(name);return on}
 hasAttribute(name){return name in this.attrs}
 addEventListener(name,handler){(this.events[name]||(this.events[name]=[])).push(handler)}
 removeEventListener(name,handler){this.events[name]=(this.events[name]||[]).filter(item=>item!==handler)}
 async emit(name,event={}){
  event.target=event.target||this;event.currentTarget=this;event.preventDefault=event.preventDefault||function(){this.defaultPrevented=true};
  event.stopPropagation=event.stopPropagation||function(){};event.stopImmediatePropagation=event.stopImmediatePropagation||function(){};
  for(const handler of (this.events[name]||[]).slice())await handler.call(this,event);
 }
 click(){return this.emit("click",{button:0})}focus(){this.ownerDocument.activeElement=this}select(){}reportValidity(){return true}
 scrollIntoView(){}setPointerCapture(){}setCustomValidity(value){this.validationMessage=value}
 showModal(){this.open=true}close(){if(!this.open)return;this.open=false;this.emit("close")}
 add(item){this.append(item)}get options(){return this.children.filter(child=>child.tagName==="OPTION")}
 contains(target){for(let node=target;node;node=node.parentNode)if(node===this)return true;return false}
 matches(selector){
  return selector.split(",").some(part=>{
   part=part.trim();if(!part)return false;
   if(part.startsWith("#"))return this.id===part.slice(1);
   if(part.startsWith("."))return this.classes.has(part.slice(1));
   if(part==="[data-learning-drop-target]")return "learningDropTarget" in this.dataset;
   let match=part.match(/^\[([^\]=]+)(?:=["']?([^\]"']*)["']?)?\]$/);if(match)return this.hasAttribute(match[1])&&(match[2]===undefined||this.getAttribute(match[1])===match[2]);
   match=part.match(/^([a-z]+):not\(\[readonly\]\)$/i);if(match)return this.tagName===match[1].toUpperCase()&&!this.hasAttribute("readonly");
   return this.tagName===part.toUpperCase();
  });
 }
 closest(selector){for(let node=this;node;node=node.parentNode)if(node.matches&&node.matches(selector))return node;return null}
 querySelectorAll(selector){const found=[];function visit(node){for(const child of node.children){if(child.matches(selector))found.push(child);visit(child)}}visit(this);return found}
 querySelector(selector){return this.querySelectorAll(selector)[0]||null}
 getBoundingClientRect(){return {left:0,right:500,top:0,bottom:500,width:500,height:500}}
}
class Document extends Element{
 constructor(){super("document",null);this.ownerDocument=this;this.documentElement=new Element("html",this);this.body=new Element("body",this);this.nodes=new Map();this.all=[this.documentElement,this.body]}
 querySelectorAll(selector){return this.body.querySelectorAll(selector)}
 createElement(tag){const node=new Element(tag,this);this.all.push(node);return node}
 createElementNS(namespace,tag){const node=this.createElement(tag);node.namespaceURI=namespace;return node}
 getElementById(id){
  if(this.nodes.has(id))return this.nodes.get(id);
  let tag="div";if(/(?:^|-)(?:form)$/.test(id))tag="form";else if(/(?:^|-)(?:files|search|name|new-index)$/.test(id))tag="input";
  const node=this.createElement(tag);node.id=id;this.nodes.set(id,node);this.body.append(node);return node;
 }
}
const doc=new Document(),windowEvents={};
let confirmCalls=0;
const win={AbortController,URLSearchParams,FormData:class{constructor(){this.values=[]}append(...args){this.values.push(args)}},performance:{now:()=>Date.now()},
 innerWidth:1280,innerHeight:800,scrollY:0,scrollBy(){},getSelection:()=>({removeAllRanges(){}}),
 setTimeout,clearTimeout,requestAnimationFrame:fn=>setTimeout(fn,0),cancelAnimationFrame:clearTimeout,confirm:()=>{confirmCalls++;return true},
 addEventListener(name,handler){windowEvents[name]=handler}};
const T=new Proxy({nav_learning:"启学指南",learning_new_folder:"新建文件夹",learning_upload:"上传",learning_preview:"预览",learning_download:"下载",
 learning_rename:"重命名",learning_delete:"删除",learning_save:"保存",learning_uploaded:"已上传 {count} 个文件"},
 {get:(target,key)=>target[key]??String(key)});
const activeRule={name:"发票规则",status:"direct",level:1,separator:"—",allowed_extensions:["pdf"],format_summary:"姓名",example:"张三.pdf",
 fields:[{key:"f1",label:"姓名",required:true,field_type:"text",placeholder:""}]};
function file(id,name){return {id,kind:"file",name,filename:name,updated_at:"2026-12-23T00:56:01+08:00",file_type:"pdf",size:12,
 owner:"tester",can_manage:true,review_status:"approved",rule_status:"inherited",rule_name:"发票规则",parent:"folder-1"}}
let items=[file("file-1","张三.pdf"),{...file("folder-2","子目录"),kind:"folder",file_type:""}],failList=false,serial=1,invoicePolicy=null,groupPage;
const calls=[];
const api={getUser:()=>({id:1,is_admin:true,is_superuser:true}),isOnline:()=>true,async refreshSession(){},async request(url,options={}){
 calls.push({url,options});
 if(url.startsWith("/api/learning/?")||url.startsWith("/api/catalog/tools/?")){
  if(failList)throw Object.assign(new Error("模拟刷新失败"),{status:500});
  if(groupPage)return {...groupPage,trail:[],page:1,available_rules:[]};
  return {items:JSON.parse(JSON.stringify(items)),active_rule:activeRule,invoice_policy:invoicePolicy,available_rules:[],trail:[{id:"folder-1",name:"规则目录"}],groups:[],page:1,pages:1};
 }
 if(url==="/api/learning/"&&options.method==="POST"){
  const form=options.form,values=Object.fromEntries(form.values.map(entry=>[entry[0],entry[1]]));
  if(options.progress)options.progress(1);
  const ruleValues=JSON.parse(values.rule_values||"{}"),name=(ruleValues.f1||"新文件")+".pdf",item=file("file-"+(++serial),name);items.push(item);return {item};
 }
 if(url.startsWith("/downloads/library/"))return {lock:null,external:[],archive:null};
 if(url==="/api/learning/batch-delete/"&&options.method==="POST"){
  const ids=new Set(options.data.items||[]);
  items=items.filter(item=>!ids.has(item.id));
  return {items:Array.from(ids,id=>({id,ok:true,message:""}))};
 }
 let match=url.match(/^\/api\/learning\/([^/]+)\/$/);
 if(match&&options.method==="DELETE"){items=items.filter(item=>item.id!==match[1]);return {}}
 if(match&&options.method==="PATCH"){
  const item=items.find(item=>item.id===match[1]);if(options.data.rule_values)item.name=options.data.rule_values.f1+".pdf";return {item};
 }
 match=url.match(/^\/api\/(?:learning|catalog\/tools)\/([^/]+)\/move\/$/);if(match&&options.method==="POST")return {};
 throw new Error("Unexpected API request "+url);
}};
const context=vm.createContext({console,Map,Set,Promise,Math,Number,Date,JSON,Object,Array,String,RegExp,Intl,URLSearchParams});
for(const name of ["site_api.js","site_shared.js","site_learning.js","site_invoices.js","site_uploads.js","site_batch.js"]){
 const source=fs.readFileSync(path.resolve(__dirname,"..",name),"utf8");vm.runInContext(source,context,{filename:name});
}
const transfers=context.createCabinTransfers(doc,win),motion={enter(){},cancel(){}};
const learning=context.createCabinLearning(doc,win,api,()=>{},motion,T,()=>null,()=>{},transfers,
 {authorize:(kind,id,name,source,action)=>action()});
function el(id){return doc.getElementById(id)}
function button(text){const matches=doc.all.filter(node=>node.isConnected&&node.tagName==="BUTTON"&&node._text===text);return matches.at(-1)}
async function flush(){for(let i=0;i<12;i++)await new Promise(resolve=>setImmediate(resolve))}
async function menuAction(label,row=el("learning-list").querySelectorAll("[data-cabin-row]").at(-1),context=false){
 if(context)await row.emit("contextmenu",{clientX:1260,clientY:790});
 else await row.querySelector(".cabin-row-more").click();
 const menu=doc.querySelector(".cabin-row-menu");
 check(menu&&menu.getAttribute("role")==="menu","Shared file menu opens");
 const choice=menu.querySelectorAll("button").find(item=>item._text===label);
 check(choice,"Menu provides "+label);
 await choice.click();
 check(!doc.querySelector(".cabin-row-menu"),"Action dismisses the menu");
}
async function renameWorks(){
 const row=el("learning-list").querySelector("[data-cabin-row]");
 check(!row.querySelector(".learning-row-actions").textContent.includes(T.learning_rename),"Rename is no longer pinned");
 await menuAction(T.learning_rename,row,true);
 check(el("learning-edit").open,"Rename opens after the previous operation");
 el("learning-edit").close();await flush();
 await doc.emit("keydown",{key:"F2",target:el("learning-search")});
 check(!el("learning-edit").open,"F2 does not interrupt editing a search field");
 await doc.emit("keydown",{key:"F2",target:row});
 check(el("learning-edit").open,"F2 reuses the active row editor");
 el("learning-edit").close();await flush();
 await doc.emit("keydown",{key:"F2",target:row,repeat:true});
 await doc.emit("keydown",{key:"F2",target:row,ctrlKey:true});
 check(!el("learning-edit").open,"Do not consume repeats or unrelated shortcuts");
 await doc.emit("keydown",{key:"Unidentified",code:"F2",shiftKey:true,target:row});
 check(el("learning-edit").open,"Shift+F2 works when an extension owns bare F2");
 el("learning-edit").close();await flush();
}
async function moveWorks(){await menuAction("移动");check(!el("learning-transfer").hidden,"Move opens the destination bar");await el("learning-transfer-cancel").click()}
async function downloadWorks(){const control=button("下载文件夹");check(control,"Folder download remains rendered");const before=calls.length;await control.click();await flush();check(calls.slice(before).some(call=>call.url.includes("/downloads/library/learning/archive")),"Folder download still starts inspection")}
async function upload(){
 await el("learning-workspace").emit("drop",{dataTransfer:{types:["Files"],items:[],files:[{name:"scan.pdf",size:12}]}});
 check(el("learning-upload-dialog").open,"Rule upload opens its review dialog");
 const input=el("learning-upload-fields").querySelector("input");input.value="李四";await input.emit("input");
 await el("learning-upload-form").emit("submit");await flush();
 // Upload completion requests a refresh on the next animation frame.
 await new Promise(resolve=>win.requestAnimationFrame(resolve));await flush();
 check(!el("learning-upload").disabled,"Upload control recovers after rule-folder upload");
}
async function remove(){
 await menuAction(T.learning_delete);check(el("learning-edit").open,"Delete opens its confirmation");
 await el("learning-edit-form").emit("submit");await flush();
}
async function batchRemove(){
 const boxes=el("learning-list").querySelectorAll(".batch-row-checkbox");
 check(boxes.length>=2,"Batch delete has selectable rows");
 boxes[0].checked=true;await boxes[0].emit("change");
 await button("批量删除").click();
 check(el("learning-edit").open&&confirmCalls===0,"Batch delete uses non-blocking dialog instead of window.confirm");
 await el("learning-edit-form").emit("submit");await flush();
 check(!el("learning-edit").open,"Batch delete dialog closes after completion");
}
(async()=>{
 learning.sync({id:1,is_admin:true},true,null,"folder-1","规则目录","#learning");await flush();
 check(!el("learning-upload").disabled,"Rule directory initially accepts uploads");
 const [fileRow,folderRow]=el("learning-list").querySelectorAll("[data-cabin-row]");
 const folderLink=folderRow.querySelector(".learning-title-link");
 let opens=0;
 folderLink.addEventListener("click",()=>opens++);
 for(const target of [folderLink,folderRow.querySelector("input"),folderRow.querySelector(".cabin-row-more"),folderRow.querySelector(".learning-index-button")]){
  await folderRow.emit("dblclick",{button:0,target});
 }
 await folderRow.emit("dblclick",{button:0,ctrlKey:true});
 await fileRow.emit("dblclick",{button:0});
 check(!opens&&!fileRow.events.dblclick,"Controls, modified clicks and files never enter a folder");
 await folderRow.emit("dblclick",{button:0,target:folderRow.querySelector(".learning-table-name")});
 check(opens===1,"Folder row double-click uses the same link exactly once");
 check(!button("批量上传发票"),"Deprecated batch invoice upload button is removed");
 check(button("批量导出").hidden&&button("发票规则").hidden&&button("我的发票").hidden,"Invoice buttons stay hidden when folder has no invoice policy");
 await upload();await renameWorks();await moveWorks();await downloadWorks();
 await remove();await renameWorks();await moveWorks();await downloadWorks();
 await upload();await batchRemove();await renameWorks();await moveWorks();await downloadWorks();
 failList=true;await button("名称").click();await flush();
 check(!el("learning-new").disabled,"Refresh failure must leave the last good folder usable");
 const retry=button("重新加载");check(retry,"A failed rule-directory refresh exposes retry");
 failList=false;await retry.click();await flush();await renameWorks();await moveWorks();await downloadWorks();
 invoicePolicy={verify:true,cloud:false,material:"only",mapping:{f1:"common"},labels:{number:"发票号码"},template:"{公共字段}",has_rule:true};
 windowEvents["cabin-invoice-policy"]();await new Promise(resolve=>setTimeout(resolve,25));await flush();
 check(!button("批量导出").hidden&&!button("发票规则").hidden&&!button("我的发票").hidden,"Invoice buttons appear when folder has an active invoice policy");
 const invBtn=button("上传发票"),attBtn=button("上传附件");
 check(el("learning-upload").hidden&&invBtn&&!invBtn.hidden&&attBtn&&!attBtn.hidden,"Upload button splits into 上传发票 and 上传附件 in invoice folder");
 await invBtn.click();
 const invModal=doc.all.filter(node=>node.isConnected&&node.tagName==="DIALOG"&&node.classes.has("iv-modal")).at(-1);
 check(invModal&&invModal.open,"Clicking 上传发票 opens invoice upload modal");
 check(invModal.querySelector('[data-upload-method="ocr"]')&&invModal.querySelector('[data-upload-method="manual"]'),"Invoice modal offers OCR and manual options");
 invModal.close();
 await attBtn.click();
 const attModal=doc.all.filter(node=>node.isConnected&&node.tagName==="DIALOG"&&node.classes.has("iv-modal")).at(-1);
 check(attModal&&attModal.open,"Clicking 上传附件 opens attachment upload modal");
 check(attModal.querySelector('[data-att-method="ocr"]')&&attModal.querySelector('[data-att-method="manual"]'),"Attachment modal offers OCR and manual options");
 check(attModal.querySelector('[data-att-keywords="1"]')&&attModal.querySelector('[data-att-tag="1"]'),"Attachment modal offers custom keyword and suffix tag controls");
 attModal.close();
 await el("learning-workspace").emit("drop",{dataTransfer:{types:["Files"],items:[],files:[{name:"note.docx",size:24}]}});
 const dropModal=doc.all.filter(node=>node.isConnected&&node.tagName==="DIALOG"&&node.classes.has("iv-modal")).at(-1);
 check(dropModal&&dropModal.open,"Dropping file in invoice folder opens quick upload type chooser");
 check(dropModal.querySelector('[data-drop-choice="attachment"]').classes.has("is-active"),"Non-invoice drop highlights attachment option");
 dropModal.close();
 checkAttachmentRendering();
 await checkGrouping();
 await checkTitleDrag();
 console.log("LearningProbe: "+checks+" PASS, 0 FAIL (rule-folder, grouping and title drag controllers; isolated DOM/API)");
})().catch(error=>{console.error(error);process.exitCode=1});

function checkAttachmentRendering(){
 const content=doc.createElement("div"),md="# 安装\n\n1. 打开\n2. 检查\n\n|列|值|\n|---|---|\n|工具|1|\n[帮助](https://example.com) [不安全](javascript:alert(1)) <img src=x onerror=alert(1)>";
 context.cabinAttachmentText(doc,content,md,true,"readme.md");
 check(content.querySelector("h1").textContent==="安装"&&content.querySelectorAll("li").length===2,"Markdown headings and lists");
 check(content.querySelectorAll("td").length===2&&content.querySelectorAll("a").length===1&&!content.querySelector("img"),"Table rendering accepts only safe links and keeps raw HTML inert");
 context.cabinAttachmentText(doc,content,"const x = '<img>';\n",false,"test.js");
 check(!!content.querySelector(".fa-keyword")&&!content.querySelector("img"),"Code highlight keeps untrusted markup literal");
}

async function checkGrouping(){
 const group=id=>el("learning-group-"+id),list=el("learning-list"),
       controls=cls=>group("fields").querySelectorAll(".learning-group-"+cls),
       field=key=>controls("choice").find(node=>node.dataset.field===key),
       chips=()=>group("value").querySelectorAll(".learning-group-chip"),
       params=()=>new URLSearchParams(calls.at(-1).url.split("?")[1]),
       click=async node=>{await node.click();await flush()};
 group("panel").hidden=true;
 await click(group("toggle"));
 check(!group("panel").hidden&&controls("choice").length===6,"Six inline grouping fields");
 const pdf={...file("g1","发票.pdf"),group_path:["PDF"]},txt={...file("g2","清单.txt"),group_path:["TXT"]};
 pdf.attachments=[{name:"教程.md",size:64,updated_at:pdf.updated_at,preview:"markdown"}];pdf.can_manage_attachments=true;
 groupPage={items:[pdf,txt],groups:[{group_key:"PDF",count:31},{group_key:"TXT",count:1}],pages:2};
 await click(field("type"));
 check(group("toggle").textContent==="分组预览 · 1"&&chips()[0].textContent==="全部32","Header count and server-wide total");
 pdf.group_path.push("tester");txt.group_path.push("tester");
 groupPage.group_counts=[{path:pdf.group_path,count:31},{path:txt.group_path,count:1}];
 await click(field("owner"));
 check(params().getAll("group").join()==="type,owner"&&controls("rank")[1].textContent==="②","Ordered grouping query and numbered chips");
 const headings=list.querySelectorAll(".learning-group-caption"),box=list.querySelector(".batch-row-checkbox");
 const subrow=list.querySelector(".fa-subrow");
 check(subrow.hidden&&subrow.children.length===8&&!subrow.querySelector(".batch-row-checkbox"),"Attachment rows align and are not separate bulk selections");
 await click(list.querySelector(".fa-toggle"));
 check(!subrow.hidden&&subrow.textContent.includes("教程.md"),"Toggle shows attachment below file");
 await menuAction("打包下载（含 1 份附件）",box.closest("tr"));
 check(params().get("item")==="g1"&&params().get("include_attachments")==="1","Single attachment archive goes through inspection");
 check(headings.length===4&&headings[1].textContent.includes("31 条")&&headings[1].parentNode.colSpan===8,"Nested totals and column alignment");
 box.checked=true;await box.emit("change");await list.emit("change",{target:box});
 await click(headings[1]);await click(headings[0]);
 check(subrow.hidden,"Folding a group hides expanded attachment rows");
 check(headings[1].closest("tr").hidden&&headings[0].textContent.includes("已选 1"),"Folded rows keep the selection visible in the parent banner");
 await click(headings[0]);
 check(!headings[1].closest("tr").hidden&&box.closest("tr").hidden,"Child fold state survives parent toggling");
 await click(group("collapse"));await click(group("expand"));
 check(!subrow.hidden,"Expanding a group restores attachments");
 check(!box.closest("tr").hidden&&box.checked&&list.querySelector(".batch-row-checkbox")===box,"Expand all preserves original selectable and draggable rows");
 groupPage.items=[txt];
 await click(chips()[2]);
 check(params().get("group_value")==="TXT"&&list.querySelectorAll(".batch-row-checkbox").length===1,"Cross-page chip uses group_value");
 await click(group("toggle"));
 check(group("panel").hidden&&!group("filter").hidden&&chips()[2].getAttribute("aria-pressed")==="true","Panel collapse retains active filter");
 await click(group("toggle"));await click(chips()[0]);
 check(!params().has("group_value"),"All groups removes the filter");
 await click(controls("order")[0]);
 check(params().getAll("group_order").join()==="desc,asc","Direction toggle");
 groupPage={items:[],groups:[],pages:1};
 await click(controls("shift")[1]);
 check(params().getAll("group").join()==="owner,type"&&params().getAll("group_order").join()==="asc,desc","Direction follows a reordered field");
 await click(group("clear"));
 check(!params().has("group")&&group("filter").hidden&&group("toggle").textContent==="分组预览","Clear removes all grouping");
 groupPage={items:[{...pdf,group_path:[""]}],groups:[{group_key:"",count:1}],pages:1};
 await click(field("index"));await click(chips()[1]);
 check(params().has("group_value")&&params().get("group_value")==="","Empty index key remains distinct from the all-groups filter");
}

async function checkTitleDrag(){
 const source={...file("source","底稿教学"),kind:"folder"},target={...file("dest","目标目录"),kind:"folder"},
       resource={...file("file","EasLoginHelper.exe"),resource:"eas-login-helper"};
 groupPage={items:[source,resource,{...resource,id:"locked",can_manage:false},target],groups:[],pages:1};
 learning.sync({id:1,is_admin:true},true,"tools","","效率工具","#tools");await api.libraryReady;
 const rows=()=>el("learning-list").querySelectorAll("[data-cabin-row]"),title=row=>row.querySelector(".learning-title-link"),
       moves=()=>calls.filter(c=>c.url.endsWith("/move/")),feedback=el("learning-drag-feedback");
 async function gesture(start,{dx=10,esc=false,dest=title(rows()[3]),...flags}={}){
  doc.elementFromPoint=()=>dest;
  const down={target:start,button:0,pointerType:"mouse",pointerId:9,clientX:40,clientY:600,...flags};
  await doc.emit("pointerdown",down);await start.closest("tr").emit("pointerdown",down);
  const end={...down,clientX:40+dx,buttons:1};
  await doc.emit("pointermove",end);
  const dragging=!feedback.hidden;
  if(esc)await doc.emit("keydown",{key:"Escape",target:start});
  await doc.emit("pointerup",{...end,buttons:0});
  if(esc){
   const keyboard={target:start,detail:0};
   await doc.emit("click",keyboard);
   check(!keyboard.defaultPrevented,"Cancelling a drag must not swallow keyboard activation");
  }
  const click={target:start,pointerId:9,detail:1};
  await doc.emit("click",click);await flush();
  check(feedback.hidden&&!doc.documentElement.classes.has("learning-drag-active"),"Drag state cleared on release");
  check(!!click.defaultPrevented===dragging,"Only drags suppress the pointer click, including after Escape");
  return dragging;
 }
 const [folderRow,fileRow,locked]=rows(),folderLink=title(folderRow),fileLink=title(fileRow);
 check(folderLink.dataset.route==="#tools/source"&&fileLink.dataset.route==="#guide/eas-login-helper/overview","Folder and file titles keep distinct routes");
 for(const flags of [{dx:5},{ctrlKey:true},{metaKey:true},{shiftKey:true},{altKey:true},{button:1},{button:2},{pointerType:"touch"}]){
  check(!await gesture(fileLink,flags),"Short, modified, touch and non-primary presses are not drags");
 }
 const otherLink=doc.createElement("a");fileRow.querySelector(".learning-row-actions").append(otherLink);
 for(const control of [otherLink,title(locked),folderRow.querySelector("input"),folderRow.querySelector(".cabin-row-more"),folderRow.querySelector(".learning-index-button")]){
  check(!await gesture(control),"Read-only titles and row controls cannot initiate moves");
 }
 for(const row of [folderRow,fileRow])row.querySelector(".batch-row-checkbox").checked=true;
 check(await gesture(fileLink,{esc:true}),"Escape cancels a title drag");
 check(await gesture(folderLink,{dest:folderLink}),"A folder cannot move into itself");
 check(!moves().length&&[folderRow,fileRow].every(row=>row.querySelector(".batch-row-checkbox").checked),"Cancelled moves retain selections");
 for(const [index,id] of [[0,"source"],[1,"file"]]){
  check(await gesture(title(rows()[index]),{dx:6}),"Titles can start a drag at the row threshold");
  const last=moves().at(-1);
  check(moves().length===index+1&&last.url==="/api/catalog/tools/"+id+"/move/"&&last.options.method==="POST"&&
   last.options.data.parent==="dest","Only the dragged row moves to the target folder");
 }
}

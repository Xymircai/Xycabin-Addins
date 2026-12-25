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
 createElement(tag){const node=new Element(tag,this);this.all.push(node);return node}
 createElementNS(namespace,tag){const node=this.createElement(tag);node.namespaceURI=namespace;return node}
 getElementById(id){
  if(this.nodes.has(id))return this.nodes.get(id);
  let tag="div";if(/(?:^|-)(?:form)$/.test(id))tag="form";else if(/(?:^|-)(?:files|search|name|new-index)$/.test(id))tag="input";
  const node=this.createElement(tag);node.id=id;this.nodes.set(id,node);this.body.append(node);return node;
 }
}
const doc=new Document(),windowEvents={};
const win={AbortController,URLSearchParams,FormData:class{constructor(){this.values=[]}append(...args){this.values.push(args)}},performance:{now:()=>Date.now()},
 innerWidth:1280,innerHeight:800,scrollY:0,scrollBy(){},getSelection:()=>({removeAllRanges(){}}),
 setTimeout,clearTimeout,requestAnimationFrame:fn=>setTimeout(fn,0),cancelAnimationFrame:clearTimeout,confirm:()=>true,
 addEventListener(name,handler){windowEvents[name]=handler}};
const T=new Proxy({nav_learning:"启学指南",learning_new_folder:"新建文件夹",learning_upload:"上传",learning_preview:"预览",learning_download:"下载",
 learning_rename:"重命名",learning_delete:"删除",learning_save:"保存",learning_uploaded:"已上传 {count} 个文件"},
 {get:(target,key)=>target[key]??String(key)});
const activeRule={name:"发票规则",status:"direct",level:1,separator:"—",allowed_extensions:["pdf"],format_summary:"姓名",example:"张三.pdf",
 fields:[{key:"f1",label:"姓名",required:true,field_type:"text",placeholder:""}]};
function file(id,name){return {id,kind:"file",name,filename:name,updated_at:"2026-12-23T00:56:01+08:00",file_type:"pdf",size:12,
 owner:"tester",can_manage:true,review_status:"approved",rule_status:"inherited",rule_name:"发票规则",parent:"folder-1"}}
let items=[file("file-1","张三.pdf"),{...file("folder-2","子目录"),kind:"folder",file_type:""}],failList=false,serial=1;
const calls=[];
const api={getUser:()=>({id:1,is_admin:true,is_superuser:true}),isOnline:()=>true,async refreshSession(){},async request(url,options={}){
 calls.push({url,options});
 if(url.startsWith("/api/learning/?")){
  if(failList)throw Object.assign(new Error("模拟刷新失败"),{status:500});
  return {items:JSON.parse(JSON.stringify(items)),active_rule:activeRule,available_rules:[],trail:[{id:"folder-1",name:"规则目录"}],groups:[],resource_groups:[],page:1,pages:1};
 }
 if(url==="/api/learning/"&&options.method==="POST"){
  const form=options.form,values=Object.fromEntries(form.values.map(entry=>[entry[0],entry[1]]));
  if(options.progress)options.progress(1);
  const ruleValues=JSON.parse(values.rule_values||"{}"),name=(ruleValues.f1||"新文件")+".pdf",item=file("file-"+(++serial),name);items.push(item);return {item};
 }
 if(url.startsWith("/downloads/library/"))return {lock:null,external:[],archive:null};
 let match=url.match(/^\/api\/learning\/([^/]+)\/$/);
 if(match&&options.method==="DELETE"){items=items.filter(item=>item.id!==match[1]);return {}}
 if(match&&options.method==="PATCH"){
  const item=items.find(item=>item.id===match[1]);if(options.data.rule_values)item.name=options.data.rule_values.f1+".pdf";return {item};
 }
 match=url.match(/^\/api\/learning\/([^/]+)\/move\/$/);if(match&&options.method==="POST")return {};
 throw new Error("Unexpected API request "+url);
}};
const context=vm.createContext({console,Map,Set,Promise,Math,Number,Date,JSON,Object,Array,String,RegExp,Intl,URLSearchParams});
for(const name of ["site_learning.js","site_uploads.js","site_batch.js"]){
 const source=fs.readFileSync(path.resolve(__dirname,"..",name),"utf8");vm.runInContext(source,context,{filename:name});
}
const transfers=context.createCabinTransfers(doc,win),motion={enter(){},cancel(){}};
const learning=context.createCabinLearning(doc,win,api,()=>{},motion,T,()=>null,()=>{},transfers,
 {authorize:(kind,id,name,source,action)=>action()});
function el(id){return doc.getElementById(id)}
function button(text){const matches=doc.all.filter(node=>node.isConnected&&node.tagName==="BUTTON"&&node._text===text);return matches.at(-1)}
async function flush(){for(let i=0;i<12;i++)await new Promise(resolve=>setImmediate(resolve))}
async function renameWorks(){const control=button(T.learning_rename);check(control,"Rename action remains rendered");await control.click();check(el("learning-edit").open,"Rename opens after the previous operation");el("learning-edit").close();await flush()}
async function moveWorks(){const control=button("移动");check(control,"Move action remains rendered");await control.click();check(!el("learning-transfer").hidden,"Move opens the destination bar");await el("learning-transfer-cancel").click()}
async function downloadWorks(){const control=button("下载文件夹");check(control,"Folder download remains rendered");const before=calls.length;await control.click();await flush();check(calls.slice(before).some(call=>call.url.includes("/downloads/library/learning/archive")),"Folder download still starts inspection")}
async function upload(){
 await el("learning-workspace").emit("drop",{dataTransfer:{types:["Files"],items:[],files:[{name:"scan.pdf",size:12}]}});
 check(el("learning-upload-dialog").open,"Rule upload opens its review dialog");
 const input=el("learning-upload-fields").querySelector("input");input.value="李四";await input.emit("input");
 await el("learning-upload-form").emit("submit");await flush();
 check(!el("learning-upload").disabled,"Upload control recovers after rule-folder upload");
}
async function remove(){
 await button(T.learning_delete).click();check(el("learning-edit").open,"Delete opens its confirmation");
 await el("learning-edit-form").emit("submit");await flush();
}
(async()=>{
 learning.sync({id:1,is_admin:true},true,null,"folder-1","规则目录","#learning");await flush();
 check(!el("learning-upload").disabled,"Rule directory initially accepts uploads");
 await upload();await renameWorks();await moveWorks();await downloadWorks();
 await remove();await renameWorks();await moveWorks();await downloadWorks();
 failList=true;await button("名称").click();await flush();
 check(!el("learning-new").disabled,"Refresh failure must leave the last good folder usable");
 const retry=button("重新加载");check(retry,"A failed rule-directory refresh exposes retry");
 failList=false;await retry.click();await flush();await renameWorks();await moveWorks();await downloadWorks();
 console.log("LearningProbe: "+checks+" PASS, 0 FAIL (rule-folder production controller; isolated DOM/API)");
})().catch(error=>{console.error(error);process.exitCode=1});

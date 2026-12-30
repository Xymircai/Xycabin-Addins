function createCabinDownloads(D, doc, win, selected, notify, allowDownload, access, badge) {
 "use strict";
 var T=D.text, packages=JSON.parse(doc.getElementById("installer-assets").textContent).packages;
 var dialog=doc.getElementById("download-options"), title=doc.getElementById("download-resource-name");
 var main=doc.getElementById("download-main"), opener;
 var direct=doc.getElementById("download-direct"), baidu=doc.getElementById("download-baidu");
 function close(){if(dialog.open)dialog.close()}
 function safeURL(value){
  if(/^\/downloads\/(resources\/[a-z0-9_-]+|welcome\/\d+)(\/baidu|\/versions\/[a-f0-9]{32})?$/.test(value))return value;
  try{
   var url=new win.URL(value);
   return url.protocol==="https:"&&!url.username&&!url.password&&!/[\s\x00-\x1f]/.test(value)?url.href:null;
  }catch(error){return null}
 }
 function follow(value){
  var link=doc.createElement("a");
  link.href=value;
  if(value.startsWith("https:")||value.endsWith("/baidu")){
   link.target="_blank";link.rel="noopener noreferrer";
  }
  doc.body.appendChild(link);link.click();link.remove();
 }
 function extract(pack){
  var url;
  try{
   if(!Number.isSafeInteger(pack.bytes)||pack.bytes<=0||!/^\w+_Setup\.exe$/.test(pack.filename)||!/^[a-f0-9]{64}$/.test(pack.sha256))throw new Error("Invalid installer");
   var blocks=[], total=0, chunk=87380;
   for(var i=0;i<pack.base64.length;i+=chunk){
    var decoded=win.atob(pack.base64.slice(i,i+chunk)), part=Uint8Array.from(decoded,function(c){return c.charCodeAt(0)});
    total+=part.length;blocks.push(part);
   }
   if(total!==pack.bytes)throw new Error("Invalid installer length");
   url=win.URL.createObjectURL(new win.Blob(blocks,{type:"application/octet-stream"}));
   var link=doc.createElement("a");link.href=url;link.download=pack.filename;
   doc.body.appendChild(link);link.click();link.remove();
   win.setTimeout(function(){win.URL.revokeObjectURL(url)},60000);
   notify(T.download_requested);
  }catch(error){
   if(url)win.URL.revokeObjectURL(url);
   notify(T.download_failure);
  }
 }
 function part(tag,cls,text){
  const el=doc.createElement(tag);el.className=cls;
  if(text)el.textContent=text;
  return el;
 }
 function bytes(value){
  if(!value)return "";
  const unit=value>=1048576?2:value>=1024?1:0;
  return (value/1024**unit).toLocaleString("zh-CN",{maximumFractionDigits:2})+" "+["B","KiB","MiB"][unit];
 }
 function render(resource,host,modal=false,overrides){
  const channels=Object.assign({},D.downloads[resource.id],overrides);
  const versions=resource.download_versions||[],pack=!channels.default&&resource.download_url!==null&&packages[resource.id];
  const version=resource.download_version||resource.version;
  const name=resource.name+(version&&version!=="待补充"?" · "+version:"");
  const primary=modal?direct:part("button","button btn primary",T.download_direct);
  const cloud=modal?baidu:part("button","button btn",T.download_baidu_choice);
  const mainStatus=modal?doc.getElementById("download-direct-status"):part("small","",T.download_missing);
  const cloudStatus=modal?doc.getElementById("download-baidu-status"):part("small","",T.download_missing);
  function bind(control,target,local){
   const url=safeURL(target);
   control.type="button";control.disabled=!(url||local);
   control.onclick=function(){
    const source=modal?opener:control;
    if(modal)close();
    if(allowDownload&&!allowDownload(source))return;
    if(url){if(!access?.open(url,resource.name,source))follow(url)}
    else if(local)extract(local);
   };
  }
  bind(primary,overrides?.default||versions[0]?.url||channels.default,pack);
  bind(cloud,channels.baidu);
  mainStatus.hidden=!primary.disabled;cloudStatus.hidden=!cloud.disabled;
  if(modal)title.textContent=name;
  if(!host)return;
  host.replaceChildren();
  const heading=part("div","dl-name");
  if(badge&&resource.category)heading.append(badge(resource));
  if(modal){
   if(title.previousElementSibling?.classList.contains("resource-icon"))title.previousElementSibling.remove();
   if(heading.firstChild)title.before(heading.firstChild);
  }else{
   heading.append(part("strong","",name));host.append(heading);
  }
  function row(v,button,latest){
   const box=part("section","dl-release"+(latest?" dl-latest":"")),copy=part("div","dl-copy");
   const label=part("div","dl-label");
   if(latest)label.append(part("span","dl-mark",v.version?"最新版本 · 推荐":"直接下载"));
   if(v.version)label.append(part("strong","num",/^[0-9]/.test(v.version)?"v"+v.version:v.version));
   copy.append(label);
   const date=v.published_at?String(v.published_at).slice(0,16).replace("T"," "):"";
   const meta=[date,bytes(v.size),v.filename].filter(Boolean).join("  ·  ");
   if(meta)copy.append(part("div","dl-meta",meta));
   if(v.notes){
    const notes=part("p","dl-notes",v.notes);notes.title=v.notes;copy.append(notes);
   }
   if(latest)copy.append(mainStatus);
   if(v.version)button.setAttribute("aria-label",T.download_direct+" "+v.version);
   else button.removeAttribute("aria-label");
   box.append(copy,button);host.append(box);
  }
  const fallback=resource.versions?.find(v=>v.version===version);
  row(versions[0]||{version:version!=="待补充"?version:"",size:pack?.bytes||resource.size,
   filename:pack?.filename||resource.filename,notes:fallback?.summary||T.download_direct_description,
   published_at:fallback?.published_at||fallback?.published_on},primary,true);
  if(versions.length>1){
   host.append(part("h3","dl-history","历史版本回退"));
   for(const v of versions.slice(1,3)){
    const button=part("button","button btn",T.download_direct);bind(button,v.url);row(v,button,false);
   }
  }
  const backup=part("section","dl-cloud"),info=part("div","dl-copy");
  info.append(part("strong","","百度网盘备用通道"),part("div","dl-meta",T.download_baidu_description),cloudStatus);
  backup.append(info,cloud);host.append(backup);
 }
 function open(resource, source, overrides){
  if(allowDownload&&!allowDownload(source))return;
  opener=source;
  render(resource,dialog.querySelector?.(".download-methods"),true,overrides);
  if(!dialog.open)dialog.showModal();
  (direct.disabled?(baidu.disabled?doc.getElementById("download-options-close"):baidu):direct).focus({preventScroll:true});
 }
 main.addEventListener("click",function(){open(selected(),main)});
 doc.getElementById("download-options-close").addEventListener("click",close);
 dialog.addEventListener("click",function(event){if(event.target===dialog)close()});
 dialog.addEventListener("close",function(){if(opener&&opener.isConnected)opener.focus({preventScroll:true});opener=null});
 return {open:open,close:close,render:render};
}


function createCabinDownloadAccess(doc,win,api,notify){
 "use strict";
 var dialog=doc.getElementById("download-password-dialog"),
     error=doc.getElementById("download-password-error"),
     field=doc.getElementById("download-password-value"),
     submit=doc.getElementById("download-password-submit"),
     pending=null, sequence=0;
 function authorize(kind,identity,name,source,continueAction){
  if(!api.isOnline()){continueAction();return}
  if(win.cabinRequireLogin&&!api.getUser()){
   win.cabinRequireLogin(source,()=>authorize(kind,identity,name,source,continueAction));return;
  }
  var ticket=++sequence, route="/api/download-access/"+kind+"/"+identity+"/";
  api.request(route).then(function(result){
   if(ticket!==sequence)return;
   if(!result.locked){continueAction();return}
   pending={route:route,source:source,continueAction:continueAction};
   doc.getElementById("download-password-name").textContent=name;
   field.value="";error.hidden=true;
   if(!dialog.open)dialog.showModal();
   field.focus();
  }).catch(function(failure){if(ticket===sequence)notify(failure.message)});
 }
 function routeFor(value){
  var url;
  try{url=new win.URL(value,win.location.href)}catch(error){return null}
  if(url.origin!==win.location.origin)return null;
  var path=url.pathname, shared=path.match(/^[/]downloads[/]shared-review[/](learning|tutorial)[/]([A-Za-z0-9_-]+)$/);
  if(shared)return ["shared-"+shared[1],shared[2]];
  var item=path.match(/^[/]downloads[/](resources|addins|welcome|learning|review)[/]([A-Za-z0-9_-]+)(?:[/](?:default|baidu|quark|versions[/][a-f0-9]{32}))?$/);
  return item?[item[1]==="resources"||item[1]==="addins"?"resource":item[1],item[2]]:null;
 }
 function open(value,name,source){
  var route=routeFor(value);
  if(!route||!api.isOnline())return false;
  authorize(route[0],route[1],name,source,function(){win.location.assign(value)});
  return true;
 }
 doc.addEventListener("click",function(event){
  var link=event.target.closest?.("a[href]");
  if(!link||event.defaultPrevented||event.button!==0)return;
  if(open(link.href,link.download||link.dataset.downloadName||link.textContent.trim(),link))event.preventDefault();
 });
 doc.getElementById("download-password-cancel").addEventListener("click",function(){dialog.close()});
 dialog.addEventListener("close",function(){
  if(pending){pending.source?.focus({preventScroll:true});pending=null}
  field.value="";error.hidden=true;
 });
 doc.getElementById("download-password-form").addEventListener("submit",async function(event){
  event.preventDefault();
  if(submit.disabled||!pending)return;
  var attempt=pending;
  submit.disabled=true;error.hidden=true;
  try{
   await api.request(attempt.route,{method:"POST",data:{password:field.value}});
   if(dialog.open&&pending===attempt){
    dialog.close();
    attempt.continueAction();
   }
  }catch(failure){
   if(dialog.open&&pending===attempt){
    error.textContent=failure.message;error.hidden=false;field.select();
   }
  }finally{submit.disabled=false}
 });
 return {authorize:authorize,open:open};
}

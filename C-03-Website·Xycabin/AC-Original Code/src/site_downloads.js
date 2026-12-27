function createCabinDownloads(D, doc, win, selected, notify, allowDownload, access) {
 "use strict";
 var T=D.text, packages=JSON.parse(doc.getElementById("installer-assets").textContent).packages;
 var dialog=doc.getElementById("download-options"), title=doc.getElementById("download-resource-name");
 var main=doc.getElementById("download-main"), opener;
 var direct=doc.getElementById("download-direct"), baidu=doc.getElementById("download-baidu");
 function close(){if(dialog.open)dialog.close()}
 function safeURL(value){
  if(/^\/downloads\/(resources\/[a-z0-9_-]+|welcome\/\d+)(\/baidu)?$/.test(value))return value;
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
 function setOption(control, available, handler){
  control.disabled=!available;
  control.onclick=function(){
   var source=opener;
   close();
   if(!allowDownload||allowDownload(source))handler(source);
  };
 }
 function open(resource, source, overrides){
  if(allowDownload&&!allowDownload(source))return;
  var channels=Object.assign({},D.downloads[resource.id],overrides);
  var directURL=safeURL(channels.default), baiduURL=safeURL(channels.baidu);
  var pack=!directURL&&resource.download_url!==null&&packages[resource.id];
  var version=resource.download_version||resource.version;
  title.textContent=resource.name+(version&&version!=="待补充"?" · "+version:"");
  opener=source;
  setOption(direct,directURL||pack,function(source){if(directURL){if(!access?.open(directURL,resource.name,source))follow(directURL)}else extract(pack)});
  setOption(baidu,baiduURL,function(source){if(!access?.open(baiduURL,resource.name,source))follow(baiduURL)});
  doc.getElementById("download-direct-status").hidden=!!(directURL||pack);
  doc.getElementById("download-baidu-status").hidden=!!baiduURL;
  if(!dialog.open)dialog.showModal();
  (direct.disabled?(baidu.disabled?doc.getElementById("download-options-close"):baidu):direct).focus({preventScroll:true});
 }
 main.addEventListener("click",function(){open(selected(),main)});
 doc.getElementById("download-options-close").addEventListener("click",close);
 dialog.addEventListener("click",function(event){if(event.target===dialog)close()});
 dialog.addEventListener("close",function(){if(opener&&opener.isConnected)opener.focus({preventScroll:true});opener=null});
 return {open:open,close:close};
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
  var item=path.match(/^[/]downloads[/](resources|addins|welcome|learning|review)[/]([A-Za-z0-9_-]+)(?:[/](?:default|baidu|quark))?$/);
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

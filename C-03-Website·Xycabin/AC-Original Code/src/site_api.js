// All online requests stay on the website's origin. Offline documentation has no API calls.
function createCabinAPI(win) {
 "use strict";
 var csrf="",online=false,current=null;
 var embedded=win.document?.getElementById("site-bootstrap");
 function upload(path,method,headers,form,progress,signal,activity){
  return new Promise(function(resolve,reject){
   var xhr=new win.XMLHttpRequest(),settled=false;
   function interruption(){var error=new Error("上传已中断");error.name="AbortError";return error}
   function abort(){
    var error=interruption();
    try{xhr.abort()}catch(e){}
    finish(reject,error);
   }
   function finish(callback,value){
    if(settled)return;settled=true;
    if(signal)signal.removeEventListener("abort",abort);
    callback(value);
   }
   try{
    xhr.open(method,path);
    Object.entries(headers).forEach(function(header){xhr.setRequestHeader(header[0],header[1])});
    xhr.upload.addEventListener("progress",function(event){
     if(event.lengthComputable)progress(event.loaded/event.total);
     activity();
    });
    xhr.upload.addEventListener("load",function(){progress(1);activity()});
    xhr.addEventListener("load",function(){finish(resolve,{
     status:xhr.status,ok:xhr.status>=200&&xhr.status<300,json:function(){return JSON.parse(xhr.responseText)}
    })});
    xhr.addEventListener("error",function(){finish(reject,new Error("上传连接中断，请重试"))});
    xhr.addEventListener("abort",function(){finish(reject,interruption())});
    if(signal){if(signal.aborted){abort();return}signal.addEventListener("abort",abort,{once:true})}
    xhr.send(form);
   }catch(error){finish(reject,error)}
  });
 }
 async function request(path,options){
  options=options||{};
  var recording=options.recording===true,method=options.method||"GET";
  var pathPattern=recording?/^\/media\/(?:site-assets\/[a-f0-9]{64}|site-music\/[a-f0-9]{32})$/:/^\/api\/[a-zA-Z0-9_/-]+(?:\?[^\s#\\]*)?$/;
  var readVersionManifest=!recording&&method==="GET"&&path==="/update/manifest.json";
  const readAttachment=!recording&&method==="GET"&&options.attachmentText===true&&
   /^\/media\/file-attachments\/(?:resource|learning)\/[\w-]+\/[a-f0-9-]+$/.test(path);
  var inspectArchive=!recording&&method==="GET"&&/^\/downloads\/library\/[a-zA-Z0-9_-]+\/archive\?[^\s#\\]+$/.test(path)
    &&new win.URLSearchParams(path.slice(path.indexOf("?")+1)).get("inspect")==="1";
  const deleteBackup=method==="DELETE"&&/^\/api\/admin\/config-backups\/manual\/manual-\d{8}-\d{6}-[a-f0-9]{8}\.json\/$/.test(path);
  if(!readVersionManifest&&!readAttachment&&!inspectArchive&&!deleteBackup&&!pathPattern.test(path))throw new Error("接口路径无效");
  var sendsEmail=['/api/auth/activate/','/api/auth/email-code/','/api/auth/reset-email-code/'].includes(path)||/^\/api\/admin\/users\/\d+\/registration\/$/.test(path);
  var controller=new win.AbortController(),headers={"Accept":recording?"audio/*,*/*;q=0.8":"application/json","X-CSRFToken":csrf},
      timeout=path==='/api/admin/accounts/excel/'?600000:recording?120000:options.form?115000:path.startsWith('/api/admin/release-downloads/')&&method==='POST'?115000:
        sendsEmail||path==="/api/admin/operations/disk/"?30000:10000,
      timer=null;
  if(["/api/auth/profile/email-code/","/api/auth/login/","/api/auth/device/"].includes(path))timeout=30000;
  if(path==="/api/projects/models/")timeout=120000;
  if(path==="/api/projects/test/")timeout=320000;
  if(path.startsWith("/api/invoices/"))timeout=options.form?115000:60000;
  if(readAttachment)headers.Accept="text/plain";
  if(path==="/api/admin/server-files/")timeout=150000;
  const cancelRequest=()=>controller.abort();
  if(options.signal?.aborted)cancelRequest();
  else options.signal?.addEventListener("abort",cancelRequest,{once:true});
  function activity(){
   if(timer!==null)win.clearTimeout(timer);
   timer=win.setTimeout(function(){controller.abort()},timeout);
  }
  activity();
  if(!options.form&&!recording)headers["Content-Type"]="application/json";
  if(recording&&options.range)headers["Range"]=options.range;
  var keepAbort=false;
  try{
   var response=options.form&&options.progress?
    await upload(path,method,headers,options.form,options.progress,controller.signal,activity):
    await win.fetch(path,{method:method,credentials:"same-origin",signal:controller.signal,headers:headers,body:options.form||(options.data===undefined?undefined:JSON.stringify(options.data))});
   if(response.status===413)throw new Error("上传文件超过服务器允许的大小");
   if(readAttachment&&response.ok){
    if(!/^text\/plain\b/i.test(response.headers.get("Content-Type")||"")||Number(response.headers.get("Content-Length"))>2*1024*1024)
     throw new Error("该文件暂不支持文本预览，请下载后查看。");
    return await response.text();
   }
   if(path==="/api/admin/server-files/"&&options.binary&&response.ok)return await response.blob();
   if(path==="/api/invoices/report_export/"&&method==="POST"&&response.ok){
    if(!response.headers.get("Content-Type")?.includes("spreadsheetml.sheet"))throw new Error("导出响应异常，请刷新后重试");
    return response.blob();
   }
   if(recording&&response.ok){
    if(options.stream){keepAbort=true;return response}
    return await response.arrayBuffer();
   }
   var data;try{data=await response.json()}catch(e){throw new Error("账号服务暂不可用，请稍后重试")}
   if(data.csrf_token)csrf=data.csrf_token;
   if(response.status===403&&current&&!path.startsWith("/api/auth/session/"))win.dispatchEvent(new win.Event("cabin-auth-stale"));
   if(response.ok&&!data.device_required&&(path!=="/api/auth/device/"||data.user)&&method!=="GET"&&/^\/api\/(?:auth\/(?:login|logout|reset-password|activate|device)|admin\/(?:users|accounts))\//.test(path)){
    try{
     const channel=new win.BroadcastChannel("cabin-auth-change");
     channel.postMessage("refresh");channel.close();
    }catch(error){/* Optional cross-tab hint. */}
   }
   if(!response.ok){if(response.status===401&&current){current=null;win.dispatchEvent(new win.Event("cabin-session"))}
    var error=new Error(data.message||"操作失败");error.errors=data.errors||{};error.remaining=data.remaining;error.status=response.status;error.retryAfter=Number(data.retry_after)||0;throw error}
   if(method!=='GET'&&/^\/api\/(admin\/(uploads|shared-uploads)|invoices\/(review|approve|batch|submit))/.test(path))win.dispatchEvent(new win.Event('cabin-review-changed'));
   return data;
  }catch(e){if(e.name==="AbortError")throw new Error("请求超时，请重试");throw e}finally{if(!keepAbort)options.signal?.removeEventListener("abort",cancelRequest);if(timer!==null)win.clearTimeout(timer)}
 }
 async function bootstrap(){
  if(!/^https?:$/.test(win.location.protocol))return null;
  try{
   var data=embedded?JSON.parse(embedded.textContent):await request("/api/bootstrap/");
   embedded=null;
   if(!data.public||!data.csrf_token)return null;
   csrf=data.csrf_token;online=true;current=data.user;return data;
  }catch(e){return null}
 }
 async function refreshSession(){var data=await request("/api/auth/session/");current=data.user;win.dispatchEvent(new win.Event("cabin-session"));return data}
 function readRecording(path){return request(path,{recording:true})}
 function streamRecording(path,options){return request(path,Object.assign({recording:true,stream:true},options||{}))}
 return {request:request,bootstrap:bootstrap,refreshSession:refreshSession,readRecording:readRecording,streamRecording:streamRecording,isOnline:function(){return online},getUser:function(){return current},setUser:function(user){current=user}};
}

// Local navigation has no native status-bar URL. External links and downloads remain anchors.
function cabinLink(link,href){
 if(typeof href==='string'&&href.startsWith('#')){
  link.removeAttribute('href');
  link.dataset.route=href;
  link.tabIndex=0;
  link.setAttribute('role','link');
 }else{
  delete link.dataset.route;
  link.href=href;
 }
 return link;
}

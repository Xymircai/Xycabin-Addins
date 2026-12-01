// All online requests stay on the website's origin. Offline documentation has no API calls.
function createCabinAPI(win) {
 "use strict";
 var csrf="",online=false,current=null;
 async function request(path,options){
  if(!/^\/api\/[a-zA-Z0-9_/-]+(?:\?[^\s#\\]*)?$/.test(path))throw new Error("接口路径无效");
  options=options||{};
  var sendsEmail=['/api/auth/email-code/','/api/auth/reset-email-code/'].includes(path)||/^\/api\/admin\/users\/\d+\/registration\/$/.test(path);
  var method=options.method||"GET",controller=new win.AbortController(),headers={"Accept":"application/json","X-CSRFToken":csrf},
      timer=options.form?null:win.setTimeout(function(){controller.abort()},sendsEmail?25000:10000);
  if(!options.form)headers["Content-Type"]="application/json";
  try{
   var response=await win.fetch(path,{method:method,credentials:"same-origin",signal:controller.signal,headers:headers,body:options.form||(options.data===undefined?undefined:JSON.stringify(options.data))});
   if(response.status===413)throw new Error("上传文件超过服务器允许的大小");
   var data;try{data=await response.json()}catch(e){throw new Error("账号服务暂不可用，请稍后重试")}
   if(data.csrf_token)csrf=data.csrf_token;
   if(!response.ok){if(response.status===401&&current){current=null;win.dispatchEvent(new win.Event("cabin-session"))}
    var error=new Error(data.message||"操作失败");error.errors=data.errors||{};error.status=response.status;error.retryAfter=Number(data.retry_after)||0;throw error}
   return data;
  }catch(e){if(e.name==="AbortError")throw new Error("请求超时，请重试");throw e}finally{if(timer!==null)win.clearTimeout(timer)}
 }
 async function bootstrap(){
  if(!/^https?:$/.test(win.location.protocol))return null;
  try{var data=await request("/api/bootstrap/");if(!data.public||!data.csrf_token)return null;online=true;current=data.user;return data}catch(e){return null}
 }
 async function refreshSession(){var data=await request("/api/auth/session/");current=data.user;win.dispatchEvent(new win.Event("cabin-session"));return data}
 return {request:request,bootstrap:bootstrap,refreshSession:refreshSession,isOnline:function(){return online},getUser:function(){return current},setUser:function(user){current=user}};
}

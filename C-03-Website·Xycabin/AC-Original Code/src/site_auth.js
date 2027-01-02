// Account operations are authoritative on the server; credentials are never stored in localStorage.
// Keep the native field as the only copy of the credential. No timer may reveal it.
function cabinPasswordEye(doc,input,button,show="显示密码",hide="隐藏密码"){
 function part(tag,attrs){
  const el=doc.createElementNS("http://www.w3.org/2000/svg",tag);
  for(const key in attrs)el.setAttribute(key,attrs[key]);
  return el;
 }
 const eye=part("svg",{class:"auth-eye",viewBox:"0 0 24 24",width:17,height:17,"aria-hidden":"true"});
 eye.append(part("path",{d:"M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"}),
  part("circle",{cx:12,cy:12,r:3}),part("path",{class:"auth-eye-slash",d:"M4 4l16 16"}));
 button.type="button";button.className="auth-password-icon";button.replaceChildren(eye);
 button.setAttribute("aria-controls",input.id);
 button.setAttribute("aria-label",show);
 let blink,fade;
 function change(visible,animate){
  input.type=visible?"text":"password";
  button.title=visible?hide:show;
  button.setAttribute("aria-pressed",String(visible));
  if(blink)blink.cancel();
  if(fade)fade.cancel();
  if(!animate||!eye.animate||!input.animate||doc.defaultView.matchMedia("(prefers-reduced-motion: reduce)").matches)return;
  blink=eye.animate({transform:["scaleY(1)","scaleY(.1)","scaleY(1)"]},{duration:260,easing:"ease-in-out"});
  if(input.value)fade=input.animate([
   {opacity:0,filter:"blur(4px)",transform:"translateY("+(visible?4:-4)+"px)"},
   {opacity:1,filter:"none",transform:"none"}
  ],{duration:300,easing:"ease-out"});
 }
 button.addEventListener("click",()=>change(input.type==="password",true));
 change(false);
 return ()=>change(false);
}
// gate:member-start
// A public identity contains only the current display name, id and versioned image.
function cabinAvatar(doc,person,cls="cabin-avatar"){
 const circle=doc.createElement("span");
 circle.className=cls;
 circle.setAttribute("aria-hidden","true");
 circle.textContent=(Array.from(person.name||"")[0]||"").toUpperCase();
 if(/^\/(?:media|api)\/avatars\/\d+\/[a-zA-Z0-9_-]+$/.test(person.avatar||"")){
  const image=doc.createElement("img");
  image.alt="";image.decoding="async";image.draggable=false;
  image.addEventListener("error",()=>image.remove(),{once:true});
  image.src=person.avatar;circle.append(image);
 }
 return circle;
}
function cabinPerson(item,doc=document){
 const label=doc.createElement("span");
 let person=item.person;
 if(!person?.id){
  label.textContent=item.owner||item.uploader||"未记录";
  return label;
 }
 // A resort or redraw may still hold a pre-edit response in memory.
 if(person.id===cabinPerson.current?.id)person=cabinPerson.current;
 const name=doc.createElement("bdi");
 label.className="cabin-person";label.dataset.cabinPerson=person.id;
 name.textContent=label.title=person.name;
 label.append(cabinAvatar(doc,person),name);
 return label;
}
function cabinClientName(client,version){
 const name=client==="word"?"WordUpdater":client==="excel"?"Excel-Iterate":"网页";
 return version?name+" "+version:name;
}
// One device list for personal settings and the account manager. A browser
// alias is always bound to the caller's own signed browser cookie.
function cabinDevicePanel(doc,win,api,holder,user,personal){
 const actor=api.getUser()?.id;
 const endpoint=personal?"/api/auth/devices/":"/api/admin/accounts/"+user.id+"/devices/";
 function node(tag,cls,text){
  const el=doc.createElement(tag);
  if(cls)el.className=cls;
  if(text!==undefined)el.textContent=text;
  return el;
 }
 const status=node("div","profile-note"),list=node("div","device-list"),
       heading=node("div","device-heading"),count=node("span","device-count");
 let busy=false,alias,form;
 if(personal){
  form=node("form","profile-form device-alias");
  const label=node("label","","当前浏览器别名"),save=node("button","profile-send","保存别名");
  alias=node("input");alias.name="alias";alias.autocomplete="off";alias.maxLength=48;
  alias.placeholder="例如，办公电脑";
  label.append(alias);save.type="submit";
  form.append(label,save,node("div","profile-hint","别名会用于该账号在此浏览器的历史和后续访问记录。留空可清除。"));
  form.addEventListener("submit",event=>{
   event.preventDefault();load({action:"alias",alias:alias.value.trim()});
  });
  holder.append(form);
 }
 status.setAttribute("role","status");
 heading.append(node("strong","","加载项设备"),count);
 holder.append(status,heading,list);
 function render(devices){
  count.textContent="已登录 "+devices.filter(d=>d.active).length+" / 3";
  list.replaceChildren();
  if(!devices.length)list.append(node("div","profile-hint","暂无已登录或受信任的加载项设备。"));
  for(const device of devices){
   const row=node("section","device-row"),title=node("div","device-name"),times=node("dl"),
         action=device.active?(personal?"退出该设备":"强制下线并撤销信任"):"撤销信任",
         button=node("button","device-revoke",action);
   title.append(node("bdi","",device.device_name),node("span",device.active?"is-active":"",device.active?"已登录":"仅保留信任"));
   for(const [label,value] of [["登录时间",device.login_at],["最近活跃",device.last_seen],["信任到期",device.trust_until]]){
    times.append(node("dt","",label),node("dd","num",value?new Date(value).toLocaleString("zh-CN",{hour12:false,timeZone:"Asia/Hong_Kong"}):"—"));
   }
   button.type="button";
   button.addEventListener("click",()=>{
    const detail=device.active?"两款加载项会在下次联网复核时退出。":"";
    if(!busy&&win.confirm("确认撤销对“"+device.device_name+"”的信任？"+detail+"下次登录需要邮箱验证。")){
     load({action:"revoke",id:device.id});
    }
   });
   row.append(title,node("div","device-client",cabinClientName(device.client,device.version)+" · "+device.system),times,button);
   list.append(row);
  }
 }
 function current(){return holder.isConnected&&api.getUser()?.id===actor}
 async function load(data){
  if(busy||!current())return;
  busy=true;
  holder.setAttribute("aria-busy","true");
  status.classList.remove("is-error");
  status.textContent=data?"正在保存…":"正在读取设备…";
  holder.querySelectorAll("button,input").forEach(el=>{el.disabled=true});
  try{
   const response=await api.request(endpoint,data?{method:"POST",data:personal?{...data,account:user.id}:data}:{});
   if(!current())return;
   if(personal&&data?.action!=="revoke")alias.value=response.alias||"";
   if(form)form.hidden=false;
   render(response.devices);
   status.textContent=!data?"":data.action==="alias"?(response.alias?"浏览器别名已保存。":"浏览器别名已清除。"):"已撤销设备信任。";
   if(data?.action==="alias")doc.getElementById("ac-visit-log")?.dispatchEvent(new win.Event("cabin-browser-renamed"));
  }catch(error){
   if(!current())return;
   status.textContent=error.message;
   status.classList.add("is-error");
   if(!data){
    if(form)form.hidden=true;
    const retry=node("button","device-retry","重新加载");
    retry.type="button";retry.addEventListener("click",()=>load());list.replaceChildren(retry);
   }
  }finally{
   busy=false;
   holder.removeAttribute("aria-busy");
   holder.querySelectorAll("button,input").forEach(el=>{el.disabled=false});
  }
 }
 load();
}
// gate:member-end
function createCabinAuth(D,doc,win,beforeOpen,api,onChange,motion,mustSignIn){
 "use strict";
 var T=D.text,el=function(id){return doc.getElementById(id)},dialog=el("auth-dialog"),mode="register",ids={},generation=0,busy=false,opener=null,emailRequest=null,emailTimer=null,resendUntil=0,sentEmail="",requiresEmail=D.email_verification_enabled!==false,gateSlideLocked=false;
 const makeDateReel=typeof win.createCabinDateReel==="function"?win.createCabinDateReel:(typeof createCabinDateReel==="function"?createCabinDateReel:null);
 const birthHost=el("register-birthday-reel");
 const birthReel=makeDateReel&&birthHost?makeDateReel(doc,win,{
  triggerId:"register-birthday-trigger",
  placeholder:"选填 · 点击选择公历生日与时间",
  includeTimeDefault:true,
  onChange(value){
   const b=el("register-birthday"),t=el("register-birth-time");
   if(b)b.value=value.birthday||"";
   if(t)t.value=value.time||"";
  }
 }):null;
 if(birthReel&&birthHost)birthHost.replaceChildren(birthReel.element);
 var fields={
  register:["username","password","confirm","email","email-code","captcha"],
  login:["username","password","captcha"],
  device:[],
  reset:["email","captcha","email-code","password","confirm"]
 };
 var modes=Object.keys(fields),mailModes=["register","reset"],
     submitLabels={register:T.auth_submit_register,login:T.auth_login,reset:T.auth_reset_submit,device:"验证并登录"};
 const codes={},passwords={};
 const reduced=()=>win.matchMedia("(prefers-reduced-motion: reduce)").matches;
 function item(tag,cls,text){
  const n=doc.createElement(tag);n.className=cls;
  if(text!==undefined)n.textContent=text;
  return n;
 }
 // Use Unicode code points, decimal digits, punctuation and symbols, like NewPasswordValidator.
 function passwordChecks(password,confirm,submit){
  const box=item("div","auth-checks"),meter=item("div","auth-strength"),label=item("span","auth-grade"),
        rules=item("ul","auth-rules"),match=item("small","auth-match");
  password.removeAttribute("maxlength");confirm.removeAttribute("maxlength");
  box.id=password.id+"-rules";match.id=confirm.id+"-match";
  password.setAttribute("aria-describedby",((password.getAttribute("aria-describedby")||"")+" "+box.id).trim());
  confirm.setAttribute("aria-describedby",((confirm.getAttribute("aria-describedby")||"")+" "+match.id).trim());
  match.setAttribute("role","status");
  const bars=Array.from({length:4},()=>item("i",""));
  const checks=["8–64 个字符","包含数字","包含符号"].map(t=>item("li","",t));
  meter.append(...bars,label);rules.append(...checks);box.append(meter,rules);
  password.parentElement.after(box);confirm.parentElement.before(match);
  submit.classList.add("auth-commit");
  function update(){
   const value=password.value,length=Array.from(value).length;
   const passed=[length>=8&&length<=64,/\p{Nd}/u.test(value),/[\p{P}\p{S}]/u.test(value)];
   const valid=passed.every(Boolean),same=!!confirm.value&&value===confirm.value;
   const score=valid?3+Number(length>=12||(/[A-Z]/.test(value)&&/[a-z]/.test(value))):
    length?Math.max(1,passed.filter(Boolean).length):0;
   checks.forEach((n,i)=>{
    n.classList.toggle("is-pass",passed[i]);
    n.setAttribute("aria-label",n.textContent+(passed[i]?"，符合":"，未符合"));
   });
   meter.dataset.score=score;
   bars.forEach((n,i)=>n.classList.toggle("is-lit",i<score));
   label.textContent=["","弱","一般","强","很强"][score];
   match.textContent=confirm.value?(same?"一致":"不一致"):"";
   match.classList.toggle("is-pass",same);
   submit.classList.toggle("auth-sleep",!valid||!same);
   submit.classList.toggle("auth-awake",valid&&same);
   if(!passed[0])return "密码需要 8–64 个字符。";
   if(!passed[1])return "请在密码中加入数字。";
   if(!passed[2])return "请加入符号，例如 !、@ 或中文标点。";
   return "";
  }
  password.addEventListener("input",update);confirm.addEventListener("input",update);update();
  return {update,validate(){
   const issue=update();
   if(issue||confirm.value!==password.value){
    (issue?password:confirm).focus();
    return issue||T.auth_confirm_invalid;
   }
   return "";
  }};
 }
 async function confirmSuccess(button){
  if(reduced()||doc.hidden)return;
  button.classList.add("auth-success");
  try{await new Promise(resolve=>win.setTimeout(resolve,620))}
  finally{button.classList.remove("auth-success")}
 }
 // One native OTP input keeps selection, Backspace and mobile autofill intact.
 // The six cells are only the visual representation, never additional form fields.
 function emailCode(purpose,email,input,send,note,account,refresh){
  const track=input.parentElement, cells=Array.from({length:6},()=>item("span","auth-digit"));
  const success=item("span","auth-verified","已验证");
  for(const n of [...cells,success])n.setAttribute("aria-hidden","true");
  track.append(...cells,success);
  let revision=0,sentTo="",state="",expiry,shake,request;
  const address=()=>email?.value.trim().toLowerCase()||"";
  function draw(){
   const start=input.selectionStart??input.value.length,end=input.selectionEnd??start;
   cells.forEach((cell,i)=>{
    const digit=input.value[i]||"";
    if(cell.textContent!==digit)cell.textContent=digit;
    cell.classList.toggle("is-filled",!!digit);
    cell.classList.toggle("is-current",start===end?i===Math.min(start,5):i>=start&&i<end);
   });
  }
  function set(next,message){
   state=track.dataset.state=next;
   input.disabled=next==="idle";
   input.readOnly=next!=="ready";
   input.setAttribute("aria-invalid",String(next==="error"));
   input.setAttribute("aria-busy",String(next==="checking"));
   if(message!==undefined){note.textContent=message;note.hidden=!message}
   note.classList.toggle("auth-code-error",next==="error"||next==="idle"&&!!message);
   if(codes[purpose]&&next!=="idle"&&next!=="error")error(input.id,"");
   draw();refresh?.();
  }
  function reset(message=""){
   revision++;request?.abort();request=null;
   win.clearTimeout(expiry);win.clearTimeout(shake);
   sentTo="";input.value="";set("idle",message);
  }
  function reject(message,retire){
   const seq=++revision;
   if(retire){win.clearTimeout(expiry);sentTo=""}
   set("error",message);
   function clear(){
    if(revision!==seq)return;
    input.value="";set(retire?"idle":"ready",message);note.classList.add("auth-code-error");
    if(!retire)input.focus();
   }
   if(reduced())clear();else shake=win.setTimeout(clear,420);
  }
  function expires(seconds){
   win.clearTimeout(expiry);
   expiry=win.setTimeout(()=>reject("验证码已过期，请重新获取。",true),seconds*1000);
  }
  async function verify(){
   const seq=++revision, data={purpose,email:sentTo,code:input.value};
   if(account!==undefined)data.account=account;
   request=new win.AbortController();
   set("checking","正在验证…");
   const wave=reduced()?null:new Promise(resolve=>win.setTimeout(resolve,480));
   try{
    const result=await api.request("/api/auth/verify-email-code/",{method:"POST",data,signal:request.signal});
    await wave;
    if(seq!==revision||address()!==sentTo)return;
    if(!result.verified){reject(result.message||"验证码不正确，请重新输入。",result.remaining===0);return}
    expires(result.expires_in);
    set("verified","已验证");
   }catch(e){
    if(seq===revision)reject(e.message||"暂时无法验证，请重试。",e.status===403);
   }finally{if(seq===revision)request=null}
  }
  input.addEventListener("input",()=>{
   if(state!=="ready")return;
   input.value=input.value.replace(/[^0-9]/g,"").slice(0,6);
   set("ready","");
   // Device verification completes login and requires a deliberate form submit.
   if(email&&input.value.length===6)verify();
  });
  input.addEventListener("paste",e=>{
   const digits=e.clipboardData?.getData("text").replace(/[^0-9]/g,"");
   if(state==="ready"&&digits?.length===6){
    e.preventDefault();input.value=digits;input.dispatchEvent(new win.Event("input",{bubbles:true}));
   }
  });
  input.addEventListener("keydown",e=>{
   if(state==="checking"&&e.key==="Enter")e.preventDefault();
  });
  input.addEventListener("click",e=>{
   if(state!=="ready"||!e.detail)return;
   const rect=track.getBoundingClientRect(),pos=Math.min(input.value.length,Math.floor(6*(e.clientX-rect.left)/rect.width));
   input.setSelectionRange(pos,pos);draw();
  });
  for(const e of ["select","focus","keyup","selectionchange"])input.addEventListener(e,draw);
  email?.addEventListener("input",()=>{
   if(sentTo&&sentTo!==address())reset("邮箱已更换，请重新获取验证码。");
  });
  reset();
  return {reset,reject,set,sent(to,result){
   reset();
   if(to!==address()){set("idle","邮箱已更换，请重新获取验证码。");return}
   sentTo=to;set("ready",result.message);expires(result.expires_in||600);input.focus();
  },valid(){
   return state==="verified"&&address()===sentTo;
  },focus(){
   (input.disabled?send:input).focus();
  },failed(error){
   if(error.errors?.email_code)reject(error.errors.email_code,true);
  },get checking(){return state==="checking"},
    get locked(){return state==="checking"||state==="verified"},
    get inactive(){return state==="idle"}};
 }
 function codeField(form,purpose,email,send,account,refresh){
  const wrapper=item("div","auth-field"),head=item("div","auth-code-head"),
        track=item("div","auth-otp"),label=item("label","","邮箱验证码"),
        code=item("input",""),note=item("small","auth-field-hint");
  code.name="code";code.type="text";code.id=purpose+"-email-code";
  code.inputMode="numeric";code.maxLength=6;code.autocomplete="one-time-code";
  label.htmlFor=code.id;note.id=code.id+"-note";note.setAttribute("role","status");
  code.setAttribute("aria-describedby",note.id);
  send.classList.add("auth-code-button");
  head.append(label,send);track.append(code);wrapper.append(head,track,note);form.append(wrapper);
  const control=emailCode(purpose,email,code,send,note,account,refresh);
  note.hidden=false;note.textContent="请先获取验证码。";
  return control;
 }
 function openActivation(){
  var popup=doc.createElement("dialog"),form=doc.createElement("form");
  popup.className="activation-dialog";popup.setAttribute("aria-label","首次登录");
  doc.body.append(popup);popup.append(form);
  function add(tag,label){var item=doc.createElement(tag);item.textContent=label;form.append(item);return item}
  function input(label,type,autocomplete){
   var wrap=add(type==="password"?"div":"label",label),x=doc.createElement("input");
   x.type=type;x.required=true;x.autocomplete=autocomplete;
   if(type==="password")passwordField(wrap,x);else wrap.append(x);
   return x;
  }
  add("h2","首次登录");add("p","验证邮箱并设置新密码，完成后即可进入 Hub。");
  const email=input("常用邮箱","email","email"),send=item("button","","获取验证码");
  let until=0,waiting=false,control;
  function tick(){
   const seconds=Math.max(0,Math.ceil((until-Date.now())/1000));
   send.disabled=waiting||!!seconds||!!control?.locked;
   send.textContent=seconds?seconds+" 秒后重发":"获取验证码";
  }
  control=codeField(form,"activate",email,send,undefined,tick);
  const pw=input("新密码","password","new-password"),repeat=input("确认新密码","password","new-password"),
        hint=add("p",""),submit=add("button","完成激活"),back=add("button","返回登录");
  const checks=passwordChecks(pw,repeat,submit),timer=win.setInterval(tick,1000);
  send.type=back.type="button";submit.type="submit";hint.setAttribute("role","status");
  function lock(value){waiting=submit.disabled=back.disabled=email.readOnly=value;tick()}
  function leave(){win.clearInterval(timer);control.reset();popup.close();popup.remove()}
  send.onclick=async function(){
   if(waiting||!email.reportValidity())return;
   const address=email.value.trim().toLowerCase();
   lock(true);hint.textContent="正在发送验证码…";
   try{
    const result=await api.request("/api/auth/activate/",{method:"POST",data:{send:true,email:address}});
    until=Date.now()+60000;hint.textContent="";control.sent(address,result);
   }catch(e){hint.textContent=e.message}finally{lock(false)}
  };
  back.onclick=async function(){
   lock(true);
   try{await api.request("/api/auth/logout/",{method:"POST",data:{}});leave();await refreshCaptcha("login")}
   catch(e){hint.textContent=e.message;lock(false)}
  };
  popup.oncancel=function(e){e.preventDefault();if(!back.disabled)back.click()};
  form.onsubmit=async function(e){
   e.preventDefault();if(waiting||control.checking)return;
   if(!control.valid()){hint.textContent="请先完成邮箱验证。";control.focus();return}
   const issue=checks.validate();if(issue){hint.textContent=issue;return}
   lock(true);hint.textContent="";
   try{
    const result=await api.request("/api/auth/activate/",{method:"POST",data:{email:email.value,
     code:form.elements.code.value,password:pw.value,confirm:repeat.value}});
    await confirmSuccess(submit);
    leave();await signedIn(result.user);
   }catch(err){control.failed(err);hint.textContent=err.message}finally{lock(false)}
  };
  popup.showModal();email.focus()
 }
 function error(id,message){el(id+"-error").textContent=message||"";el(id).setAttribute("aria-invalid",message?"true":"false")}
 function status(message,success){
  var n=el(mode+"-status");n.textContent=message||"";n.hidden=!message;
  n.classList.toggle("auth-status-error",!!message&&!success);
 }
 function buttons(){
  if(gateSlideLocked)return;
  var blocked=!api.isOnline()||busy||!!emailRequest||
   (mode==="device"?deviceInput.readOnly||deviceInput.value.length!==6:mode==="reset"?!sentEmail:!ids[mode])||
   (mode==="register"&&D.registration_enabled===false);
  modes.forEach(function(which){
   var submit=el(which+"-submit");submit.disabled=blocked;submit.textContent=busy?T.auth_busy:submitLabels[which];
  });
  el("device-back").disabled=busy;
  el("auth-close").disabled=mode==="device"&&busy&&!api.getUser();
  emailButton();
 }
 function emailHint(which,message){
  var hint=el(which+"-email-preview");hint.textContent=message||"";hint.hidden=!message;
 }
 function emailButton(){
  var left=Math.max(0,Math.ceil((resendUntil-Date.now())/1000));
  if(mode==="device"){
   const send=el("device-send-code");
   send.disabled=busy||left>0||!api.isOnline();
   send.textContent=left?left+" 秒后重发":"重新发送";
  }
  mailModes.forEach(function(which){
   var button=el(which+"-send-code"),sending=!!emailRequest&&mode===which;
   button.disabled=!api.isOnline()||which!==mode||sending||busy||!!codes[which]?.locked||!ids[which]||left>0||(which==="register"&&D.registration_enabled===false);
   button.textContent=sending?"发送中…":left>0?left+" "+T.auth_send_again:T.auth_send_code;
  });
  if(!left&&emailTimer!==null){win.clearInterval(emailTimer);emailTimer=null}
 }
 function cooldown(seconds){
  resendUntil=Date.now()+Math.max(0,Number(seconds)||0)*1000;
  if(emailTimer!==null)win.clearInterval(emailTimer);
  emailTimer=win.setInterval(emailButton,1000);emailButton();
 }
 function isEmail(value){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value)}
 const concealPasswords=[];
 let passwordId=0;
 function passwordField(wrap,input){
  const label=doc.createElement("label"),box=doc.createElement("div"),button=doc.createElement("button");
  input.id="account-secret-"+(++passwordId);label.htmlFor=input.id;label.textContent=wrap.textContent;
  wrap.className="auth-secret-field";box.className="auth-password-wrap";
  cabinPasswordEye(doc,input,button);box.append(input,button);wrap.replaceChildren(label,box);
 }
 mailModes.forEach(function(which){
  var emailInput=el(which+"-email"),captchaInput=el(which+"-captcha"),codeInput=el(which+"-email-code");
  passwords[which]=passwordChecks(el(which+"-password"),el(which+"-confirm"),el(which+"-submit"));
  codes[which]=emailCode(which,emailInput,codeInput,el(which+"-send-code"),el(which+"-email-preview"),undefined,emailButton);
  el(which+"-send-code").addEventListener("click",async function(){
   if(which!==mode||emailRequest||busy||codes[which].locked||Date.now()<resendUntil||!api.isOnline()||!ids[which])return;
   var email=emailInput.value.trim().toLowerCase(),captcha=captchaInput.value.trim();
   error(emailInput.id,"");error(captchaInput.id,"");
   if(!isEmail(email)){error(emailInput.id,T.auth_email_invalid);emailInput.focus();return}
   if(!captcha){error(captchaInput.id,T.auth_captcha_invalid);captchaInput.focus();return}
   var generationAtSend=generation,request={},renewCaptcha=which==="reset";
   function sameForm(){return generationAtSend===generation&&dialog.open&&mode===which}
   emailRequest=request;buttons();emailHint(which,"正在发送验证码…");
   try{
    var endpoint=which==="reset"?"/api/auth/reset-email-code/":"/api/auth/email-code/";
    var result=await api.request(endpoint,{method:"POST",data:{email:email,captcha:captcha,captcha_id:ids[which]}});
    if(!sameForm())return;
    if(emailInput.value.trim().toLowerCase()!==email){
     emailHint(which,"邮箱已更换，请重新获取验证码。");renewCaptcha=true;return;
    }
    sentEmail=email;codes[which].sent(email,result);cooldown(result.retry_after||60);
   }catch(e){
    if(!sameForm())return;
    Object.keys(e.errors||{}).forEach(function(k){if(k==="email"||k==="captcha")error(which+"-"+k,e.errors[k])});
    emailHint(which,e.message);
    if(e.retryAfter)cooldown(e.retryAfter);
    renewCaptcha=renewCaptcha||!!(e.errors&&e.errors.captcha);
   }finally{
    if(emailRequest===request){emailRequest=null;buttons()}
    if(sameForm()&&renewCaptcha)await refreshCaptcha(which);
   }
  });
  emailInput.addEventListener("input",function(){
   error(codeInput.id,"");
   if(sentEmail&&this.value.trim().toLowerCase()!==sentEmail){
    sentEmail="";resendUntil=0;codeInput.value="";
    emailHint(which,"邮箱已更换，请重新获取验证码。");
    refreshCaptcha(which);
   }
  });
 });
 const deviceInput=el("device-email-code"),deviceCode=emailCode("device",null,deviceInput,el("device-send-code"),el("device-status"),undefined,()=>{
  if(mode==="device")buttons();
 });
 async function signedIn(user){
  if(!user)throw Error("请重新登录。");
  api.setUser(user);syncHeader();
  if(onChange){
   const outcome=await onChange(user,{mode:mode,submit:el(mode+"-submit"),panel:el(mode+"-panel"),dialog:dialog});
   if(mustSignIn&&outcome==="slide"){gateSlideLocked=true;return}
  }
  close();
 }
 async function device(sending){
  if(mode!=="device"||!dialog.open||busy||el(sending?"device-send-code":"device-submit").disabled)return;
  const sequence=generation,inactive=deviceCode.inactive;
  busy=true;deviceCode.set("checking",sending?"正在发送…":"正在验证…");
  try{
   const result=await api.request("/api/auth/device/",{method:"POST",data:sending?{send:true}:{code:deviceInput.value}});
   if(!dialog.open||sequence!==generation)return;
   if(sending){
    deviceCode.sent("",result);
    cooldown(result.retry_after??60);
   }else{
    deviceCode.set("verified","已验证");
    await signedIn(result.user);
   }
  }catch(e){
   if(!dialog.open||sequence!==generation)return;
   if(e.status===409){
    display("login");status(e.message);focusForm();await refreshCaptcha("login");
   }else{
    deviceCode.reject(e.message,inactive||e.remaining===0);
    if(e.retryAfter)cooldown(e.retryAfter);
   }
  }finally{busy=false;buttons()}
 }
 el("device-send-code").addEventListener("click",()=>device(true));
 el("device-form").addEventListener("submit",e=>{e.preventDefault();return device(false)});
 function syncHeader(){
  // gate:member-start
  var user=api.getUser(),name=el("account-name");
  el("register-open").hidden=el("login-open").hidden=!!user;
  name.hidden=el("logout-button").hidden=!user;
  name.textContent=user?(user.nickname||user.username):"";
  name.title=user?user.username:"";
  const settings=el("logout-button");
  const person=user?{id:user.id,name:user.nickname||user.username,avatar:user.avatar}:null;
  cabinPerson.current=person;
  if(person&&!mustSignIn){
   settings.setAttribute("aria-label","个人设置");
   settings.replaceChildren(cabinAvatar(doc,person), "设置");
   doc.querySelectorAll("[data-cabin-avatar]").forEach(old=>{
    if(old.dataset.cabinAvatar!==String(person.id))return;
    const next=cabinAvatar(doc,person,old.className);
    next.dataset.cabinAvatar=person.id;next.dataset.cabinAvatarName=person.name;
    old.replaceWith(next);
   });
   doc.querySelectorAll("[data-cabin-person]").forEach(label=>{
    if(label.dataset.cabinPerson===String(person.id))label.replaceWith(cabinPerson({person},doc));
   });
  }

  el("register-open").disabled=D.registration_enabled===false;
  if(!user&&profile&&profile.open)profile.close();
  // gate:member-end
 }
 async function refreshCaptcha(which){
  var sequence=++generation;ids[which]=null;buttons();
  if(!api.isOnline()){el(which+"-captcha-image").hidden=true;return}
  try{var data=await api.request("/api/auth/captcha/?purpose="+which);if(sequence!==generation||!dialog.open||mode!==which)return;if(!/^data:image\/png;base64,/.test(data.image))throw new Error("验证码加载失败");ids[which]=data.id;el(which+"-captcha-image").src=data.image;el(which+"-captcha-image").hidden=false;el(which+"-captcha-image").alt=T.auth_captcha_alt;el(which+"-captcha").value="";error(which+"-captcha","")}
  catch(e){if(sequence===generation)status(e.message)}finally{if(sequence===generation)buttons()}
 }
 function reset(){
  generation++;ids={};
  if(emailTimer!==null)win.clearInterval(emailTimer);
  emailTimer=null;resendUntil=0;sentEmail="";emailRequest=null;
  if(mode==="device"){deviceCode.reset();el("auth-intro").textContent=""}
  mailModes.forEach(function(m){codes[m].reset()});
  modes.forEach(function(m){
   el(m+"-form").reset();passwords[m]?.update();
   fields[m].forEach(function(name){error(m+"-"+name,"")});
   el(m+"-status").hidden=true;el(m+"-status").textContent="";
  });
  concealPasswords.forEach(resetEye=>resetEye());
  const birthday=el("register-birthday"),birthTime=el("register-birth-time");
  if(birthday)birthday.value="";
  if(birthTime)birthTime.value="";
  if(birthReel)birthReel.reset();
  el("register-email-code-field").hidden=!requiresEmail;el("register-email-code").required=requiresEmail;
 }
 function display(which,challenge){
  reset();mode=which;
  modes.forEach(function(m){el(m+"-panel").hidden=m!==mode});
  el("auth-title").textContent=challenge?"验证新设备":T["auth_"+mode+"_title"];
  el("auth-intro").textContent=challenge?"验证码已发送至 "+challenge.masked_email+"。":T["auth_"+mode+"_intro"];
  var hint=challenge?"验证后将信任此浏览器 30 天。请勿在公用设备上登录。":
   mode==="reset"?T.auth_reset_disclaimer:mode==="login"?(mustSignIn?"游客可浏览公开内容，下载和投稿需登录。":"登录已有账号。"):
   D.registration_enabled===false?T.auth_registration_closed:requiresEmail?T.auth_disclaimer:"提交注册后，请等待审核通知。";
  el("auth-disclaimer").textContent=api.isOnline()?hint:T.auth_offline_hint;
  dialog.scrollTop=0;
  if(mode==="reset")emailHint(mode,T.auth_reset_hint);
  if(requiresEmail&&mode==="register")emailHint(mode,"请先填写图形验证码，再获取邮件验证码；邮件验证码10分钟内有效。");
  if(motion)motion.enter(el(mode+"-panel"));
  if(challenge){deviceCode.sent("",challenge);cooldown(challenge.retry_after??60)}
  buttons();
 }
 function focusForm(){el(mode+(mode==="reset"?"-email":"-username")).focus({preventScroll:true})}
 function open(which,source,message){
  if(beforeOpen)beforeOpen();opener=source||doc.activeElement;display(which);
  if(!dialog.open){if(mustSignIn&&doc.body?.id==="login-gate")dialog.show();else dialog.showModal()}
  if(message)el("auth-disclaimer").textContent=api.isOnline()?message:message+T.auth_offline_hint;
  doc.documentElement.classList.add("auth-open");focusForm();refreshCaptcha(mode);
 }
 // A pending verification can create a real session. Keep the dialog and the
 // account header in sync until the server accepts or rejects that request.
 function canClose(){return !!api.getUser()||!mustSignIn&&!(mode==="device"&&busy)}
 function close(){if(dialog.open&&canClose())dialog.close()}
 if(mustSignIn)el("auth-close").hidden=true;
 dialog.addEventListener("cancel",function(e){if(!canClose())e.preventDefault()});
 dialog.addEventListener("close",function(){reset();doc.documentElement.classList.remove("auth-open");if(opener)opener.focus({preventScroll:true});opener=null});
 dialog.addEventListener("click",function(e){if(e.target!==dialog)return;var r=dialog.getBoundingClientRect();if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)close()});
 el("auth-close").addEventListener("click",close);el("register-open").addEventListener("click",function(){open("register",this)});el("login-open").addEventListener("click",function(){open("login",this)});
 doc.querySelectorAll("[data-auth-mode]").forEach(function(b){
  if(b.dataset.authMode==="register"&&D.registration_enabled===false)b.disabled=true;
  b.addEventListener("click",function(){display(this.dataset.authMode);focusForm();refreshCaptcha(mode)});
 });
 doc.querySelectorAll("[data-auth-placeholder]").forEach(function(n){n.placeholder=T[n.dataset.authPlaceholder]||""});
 doc.querySelectorAll("[data-captcha-mode]").forEach(function(b){b.setAttribute("aria-label",T.auth_captcha_alt);b.addEventListener("click",function(){if(!busy&&!emailRequest)refreshCaptcha(mode)})});
 doc.querySelectorAll("[data-password-target]").forEach(function(b){
  concealPasswords.push(cabinPasswordEye(doc,el(b.dataset.passwordTarget),b,T.auth_show_password+T.auth_password,T.auth_hide_password+T.auth_password));
 });
 ["register","login"].forEach(function(m){el(m+"-form").addEventListener("input",function(e){if(fields[m].some(function(k){return e.target.id===m+"-"+k})){error(e.target.id,"");status("")}});el(m+"-form").addEventListener("submit",async function(e){
  e.preventDefault();if(mode!==m||busy||emailRequest||codes[m]?.checking)return;if(!api.isOnline()){status(T.auth_offline_hint);return}var data={},errors=[];fields[m].forEach(function(k){data[k]=el(m+"-"+k).value;error(m+"-"+k,"")});
  function fail(key,message){errors.push(key);error(m+"-"+key,message)}
  if(m==="register")data.username=data.username.trim();
  if(!data.username.trim())fail("username",T.auth_username_required);
  else if(m==="register"&&(Array.from(data.username).length>15||/[\u0000-\u001f\u007f-\u009f\u2028\u2029\ud800-\udfff]/u.test(data.username)))fail("username",T.auth_username_invalid);
  if(m==="register"&&!data.password.trim())fail("password",T.auth_password_required);
  if(m==="register"){
   const issue=passwords.register.update();if(issue)fail("password",issue);
   if(data.confirm!==data.password)fail("confirm",T.auth_confirm_invalid);
   if(!isEmail(data.email.trim()))fail("email",T.auth_email_invalid);
   if(requiresEmail&&!codes.register.valid())fail("email-code","请先完成邮箱验证。");
  }
  if(m==="register"){
   const picked=birthReel?birthReel.getValue():{birthday:el("register-birthday")?.value||"",time:el("register-birth-time")?.value||""};
   if(picked.birthday){
    const today=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);
    if(!/^\d{4}-\d{2}-\d{2}$/.test(picked.birthday)||picked.birthday>today){
     status("请填写有效的公历生日");(birthReel?.trigger||el("register-birthday"))?.focus();return;
    }
    data.birthday=picked.birthday;
    if(picked.time){
     if(!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(picked.time)){
      status("请填写有效的出生时间");(birthReel?.trigger||el("register-birthday"))?.focus();return;
     }
     data.time=picked.time;
    }
   }
  }
  if(!data.captcha.trim())fail("captcha",T.auth_captcha_invalid);
  if(errors.length){if(errors[0]==="email-code")codes.register.focus();else el(m+"-"+errors[0]).focus();return}
  busy=true;buttons();data.captcha_id=ids[m];if(m==="register"&&requiresEmail)data.email_code=data["email-code"].trim();delete data["email-code"];status("");
  try{
   const sequence=generation;
   var result=await api.request("/api/auth/"+(m==="register"?"register":"login")+"/",{method:"POST",data:data});
   if(result.device_required){
    if(dialog.open&&mode===m&&sequence===generation)display("device",result);
    return;
   }
   if(result.activation){el("login-password").value="";openActivation();return}
   if(m==="register"){
    await confirmSuccess(el("register-submit"));
    if(!dialog.open||mode!==m)return;
   }
   if(m==="register"&&result.status==="pending"){
    display("login");status(result.message,true);focusForm();await refreshCaptcha("login");
   }else{
    await signedIn(result.user);
   }
  }
  catch(failure){if(dialog.open&&mode===m){codes[m]?.failed(failure);Object.keys(failure.errors||{}).forEach(function(k){var field=k==="email_code"?"email-code":k;if(fields[m].indexOf(field)>=0)error(m+"-"+field,failure.errors[k])});status(failure.message);await refreshCaptcha(m)}}finally{busy=false;buttons()}
 })});
 // gate:member-start
 var trigger=el("logout-button"),profile=null,profileUntil=0;
 trigger.addEventListener("click",openProfile);
 function openProfile(){
  var owner=api.getUser();
  if(!owner||profile)return;
  if(beforeOpen)beforeOpen();
  function node(tag,cls,value){
   var item=doc.createElement(tag);
   if(cls)item.className=cls;
   if(value!==undefined)item.textContent=value;
   return item;
  }
  var icons={
   close:"M6 6l12 12M6 18L18 6",back:"M14 5l-7 7 7 7",next:"M9 6l6 6-6 6",
   nickname:"M16 7a4 4 0 1 1-8 0 4 4 0 1 1 8 0M4 21v-1a8 6 0 0 1 16 0v1",
   email:"M4 5h16q2 0 2 2v10q0 2-2 2H4q-2 0-2-2V7q0-2 2-2Zm-1 2 9 6 9-6",
   password:"M7 10V7a5 5 0 0 1 10 0v3M6 10h12q2 0 2 2v7q0 2-2 2H6q-2 0-2-2v-7q0-2 2-2ZM12 14v3",
   devices:"M4 4h16q2 0 2 2v9q0 2-2 2H4q-2 0-2-2V6q0-2 2-2ZM12 17v4m-4 0h8",
   uploads:"M15 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8l-5-5Zm0 0v5h5M8 12h8m-8 4h6",
   theme:"M20.8 14.5A9 9 0 0 1 9.5 3.2 9 9 0 1 0 20.8 14.5Z",
   logout:"M10 4H5q-2 0-2 2v12q0 2 2 2h5m6-13 5 5-5 5m5-5H9"
  };
  function icon(name){
   var svg=doc.createElementNS("http://www.w3.org/2000/svg","svg"),
       path=doc.createElementNS(svg.namespaceURI,"path");
   svg.setAttribute("viewBox","0 0 24 24");svg.setAttribute("aria-hidden","true");
   path.setAttribute("d",icons[name]);svg.append(path);
   return svg;
  }
  function button(label,cls,handler){
   var b=node("button",cls);b.type="button";b.setAttribute("aria-label",label);
   b.addEventListener("click",handler);return b;
  }
  var box=profile=node("dialog","profile-box"),body=node("div","profile-content"),
      dismiss=button("关闭设置","profile-dismiss",closeProfile),waiting=false,timer=null,activeCode=null;
  box.id="account-panel";box.setAttribute("aria-label","个人设置");
  dismiss.append(icon("close"));box.append(body,dismiss);doc.body.append(box);
  function closeProfile(){if(!waiting)box.close()}
  function clearTimer(){if(timer!==null)win.clearInterval(timer);timer=null;activeCode?.reset();activeCode=null}
  box.addEventListener("cancel",function(e){if(waiting)e.preventDefault()});
  box.addEventListener("click",function(e){
   if(e.target!==box)return;
   var r=box.getBoundingClientRect();
   if(e.clientX<r.left||e.clientX>r.right||e.clientY<r.top||e.clientY>r.bottom)closeProfile();
  });
  box.addEventListener("close",function(){
   clearTimer();box.remove();profile=null;
   trigger.setAttribute("aria-expanded","false");
   if(!trigger.hidden)trigger.focus({preventScroll:true});
  });
  function lock(flag){
   waiting=flag;dismiss.disabled=flag;
   body.querySelectorAll("input,button").forEach(function(x){x.disabled=flag});
  }
  function home(message,focus){
   clearTimer();body.replaceChildren();box.scrollTop=0;
   var name=owner.nickname||owner.username,summary=node("div","profile-summary"),
       badges=node("div","profile-badges"),menu=node("div","profile-list");
   badges.append(node("span","",owner.is_superuser?"超级管理员":owner.is_admin?"管理员":"普通用户"));
   if(owner.created_at)badges.append(node("span","",owner.created_at.slice(0,10).replace(/-/g,".")+" 加入"));
   const portrait=button("更换头像","profile-portrait",editAvatar);
   portrait.append(cabinAvatar(doc,{name,avatar:owner.avatar},"profile-avatar"),node("span","","更换头像"));
   summary.append(portrait,node("strong","",name),
                  node("div","profile-account","登录账号 · "+owner.username),badges);
   body.append(summary);
   if(focus==="avatar")portrait.focus({preventScroll:true});
   if(message){
    var hint=node("div","profile-saved",message);hint.setAttribute("role","status");body.append(hint);
   }
   body.append(menu);
   function entry(id,label,detail,handler){
    var b=button(label,"profile-entry profile-"+id,handler);
    b.append(icon(id),node("span","",label),node("small","",detail));
    if(id!=="logout")b.append(icon("next"));
    menu.append(b);
    if(focus===id)b.focus({preventScroll:true});
    return b;
   }
   entry("nickname","个人资料","昵称",function(){edit("nickname","个人资料")});
   entry("email","绑定邮箱",owner.email?(owner.email_verified?"已验证":"待验证"):"未绑定",function(){edit("email","绑定邮箱")});
   entry("password","修改密码","",function(){edit("password","修改密码")});
   entry("devices","我的设备","浏览器与加载项",function(){
    const header=node("div","profile-title"),panel=node("div","device-panel"),
          back=button("返回个人设置","profile-back",()=>home("","devices"));
    back.append(icon("back"));header.append(back,node("strong","","我的设备"));
    body.replaceChildren(header,panel);box.scrollTop=0;back.focus({preventScroll:true});
    cabinDevicePanel(doc,win,api,panel,owner,true);
   });
   entry("uploads","我的投稿","",function(){
    closeProfile();win.location.hash="#upload";
    win.requestAnimationFrame(function(){el("upload-history-title").scrollIntoView({block:"center"})});
   });
   var theme=entry("theme","切换主题",themeName(),function(){
    if(typeof win.cabinToggleTheme==="function"){
     win.cabinToggleTheme(theme,function(){theme.querySelector("small").textContent=themeName()});
    }else{
     el("theme-toggle").click();theme.querySelector("small").textContent=themeName();
    }
   });
   entry("logout","退出登录","",async function(){
    lock(true);
    try{
     await api.request("/api/auth/logout/",{method:"POST",data:{}});
     box.close();api.setUser(null);syncHeader();if(onChange)onChange(null);
    }catch(e){win.alert(e.message)}finally{lock(false)}
   });
  }
  function editAvatar(){
   const header=node("div","profile-title"),panel=node("div","avatar-editor");
   const back=button("返回个人设置","profile-back",()=>home("","avatar"));
   back.append(icon("back"));header.append(back,node("strong","","更换头像"));
   const input=node("input"),canvas=node("canvas","avatar-crop"),zoom=node("input");
   const previous=cabinAvatar(doc,{name:owner.nickname||owner.username,avatar:owner.avatar},"profile-avatar");
   const choose=button("选择图片","avatar-pick",()=>input.click());
   const reset=button("恢复默认头像","avatar-reset",()=>{release();restore=true;render()});
   const save=button("保存头像","avatar-save",persist);
   const help=node("div","profile-hint"),status=node("div","profile-note");
   const slider=node("label","avatar-scale","缩放");
   input.type="file";input.accept="image/png,image/jpeg,image/webp";input.hidden=true;
   canvas.width=canvas.height=256;canvas.tabIndex=0;
   canvas.setAttribute("aria-label","裁切头像，拖动或按方向键调整位置");
   zoom.type="range";zoom.min="1";zoom.max="4";zoom.step="0.01";zoom.value="1";
   slider.append(zoom);status.setAttribute("role","status");
   choose.textContent="选择图片";reset.textContent="恢复默认头像";save.textContent="保存头像";
   panel.append(previous,canvas,slider,help,input,choose,reset,status,save);
   body.replaceChildren(header,panel);box.scrollTop=0;
   let image=null,restore=false,dx=0,dy=0,drag=null;
   function release(){image?.close();image=null;drag=null}
   function leave(){release();box.removeEventListener("close",leave)}
   back.addEventListener("click",leave);
   box.addEventListener("close",leave,{once:true});
   function render(){
    previous.hidden=!!image;canvas.hidden=slider.hidden=!image;
    if(restore)previous.querySelector("img")?.remove();
    reset.hidden=!owner.avatar||restore;save.disabled=!restore&&!image;
    help.textContent=image?"拖动照片或按方向键调整位置，圆框内为显示范围。":
     restore?"保存后将使用昵称或登录账号的首字。":"支持 PNG、JPEG、WebP，最大 10 MB。";
    status.textContent="";status.classList.remove("is-error");
    if(image)draw();
   }
   function draw(){
    const ctx=canvas.getContext("2d");
    const scale=canvas.width/Math.min(image.width,image.height)*Number(zoom.value);
    const w=image.width*scale,h=image.height*scale;
    const clamp=(offset,size)=>Math.max((256-size)/2,Math.min((size-256)/2,offset));
    dx=clamp(dx,w);dy=clamp(dy,h);
    ctx.clearRect(0,0,256,256);ctx.imageSmoothingQuality="high";
    ctx.drawImage(image,128-w/2+dx,128-h/2+dy,w,h);
   }
   input.addEventListener("change",async()=>{
    const file=input.files[0];input.value="";
    if(!file||waiting)return;
    lock(true);status.textContent="正在读取图片…";
    let problem="";
    try{
     if(!["image/png","image/jpeg","image/webp"].includes(file.type))throw Error("请选择 PNG、JPEG 或 WebP 图片。");
     if(file.size>10*1024*1024)throw Error("图片超过 10 MB，请选择较小的图片。");
     const picture=await win.createImageBitmap(file);
     if(picture.width*picture.height>24000000){
      picture.close();throw Error("图片超过 2400 万像素，请缩小尺寸后重试。");
     }
     if(!box.open){picture.close();return}
     release();image=picture;restore=false;dx=dy=0;zoom.value="1";
    }catch(e){problem=e.name==="Error"?e.message:"图片无法读取，请换一张图片。"}
    finally{
     lock(false);render();
     if(problem){status.textContent=problem;status.classList.add("is-error")}
     else if(image)canvas.focus({preventScroll:true});
    }
   });
   zoom.addEventListener("input",draw);
   canvas.addEventListener("pointerdown",e=>{
    if(waiting||!e.isPrimary||e.button!==0)return;
    canvas.setPointerCapture(e.pointerId);
    drag={id:e.pointerId,x:e.clientX,y:e.clientY};
   });
   canvas.addEventListener("lostpointercapture",()=>{drag=null});
   canvas.addEventListener("pointermove",e=>{
    if(!drag||waiting||drag.id!==e.pointerId)return;
    const scale=canvas.width/canvas.getBoundingClientRect().width;
    dx+=(e.clientX-drag.x)*scale;dy+=(e.clientY-drag.y)*scale;
    drag.x=e.clientX;drag.y=e.clientY;draw();
   });
   canvas.addEventListener("keydown",e=>{
    const offset={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(!offset||waiting)return;
    e.preventDefault();const step=e.shiftKey?10:1;
    dx+=offset[0]*step;dy+=offset[1]*step;draw();
   });
   async function persist(){
    if(waiting||!restore&&!image)return;
    lock(true);status.classList.remove("is-error");status.textContent="正在保存头像…";
    try{
     let options={method:"DELETE",data:{account:owner.id}};
     if(!restore){
      const blob=await new Promise(resolve=>canvas.toBlob(resolve,"image/png"));
      if(!blob)throw Error("无法裁切图片，请换一张重试。");
      const form=new win.FormData();
      form.append("account",owner.id);form.append("avatar",blob,"avatar.png");
      options={method:"POST",form};
     }
     const result=await api.request("/api/avatar/",options);
     owner=result.user;api.setUser(owner);syncHeader();leave();
     home(restore?"已恢复默认头像":"头像已保存","avatar");
    }catch(e){status.textContent=e.message;status.classList.add("is-error")}
    finally{lock(false)}
   }
   render();choose.focus({preventScroll:true});
  }
  function themeName(){return doc.documentElement.dataset.theme==="dark"?"深色":"浅色"}
  function edit(action,title){
   var header=node("div","profile-title"),form=node("form","profile-form"),
       back=button("返回个人设置","profile-back",function(){home("",action)}),
       status=node("div","profile-note"),save=node("button","profile-save","保存修改"),
       email,send,checks;
   back.append(icon("back"));header.append(back,node("strong","",title));
   body.replaceChildren(header,form);box.scrollTop=0;
   function field(id,label,type,auto,limit){
    var wrap=node(type==="password"?"div":"label","",label),input=node("input");
    input.name=id;input.type=type;input.autocomplete=auto;input.required=true;if(limit)input.maxLength=limit;
    if(type==="password")passwordField(wrap,input);else wrap.append(input);
    form.append(wrap);return input;
   }
   function hint(value){form.append(node("div","profile-hint",value))}
   function notice(message,error){
    status.textContent=message;status.classList.toggle("is-error",!!error);
   }
   if(action==="nickname"){
    hint("登录账号 · "+owner.username);
    var nick=field("nickname","昵称","text","nickname",24);
    nick.required=false;nick.value=owner.nickname||"";nick.placeholder=owner.username;
    hint("最多 24 个字符，留空恢复显示登录账号。修改昵称不会改变登录账号。");
   }else{
    if(action==="email")hint(owner.email?"当前邮箱 · "+owner.email+(owner.email_verified?"（已验证）":"（待验证）"):"尚未绑定邮箱。验证后可用于找回密码。");
    else hint("修改后本设备保持登录，其他设备需重新登录。");
    var account=node("input");account.name="username";account.autocomplete="username";account.hidden=true;account.value=owner.username;form.append(account);
    field("current","当前密码","password","current-password");
    if(action==="email"){
     email=field("email",owner.email_verified?"新邮箱":"邮箱地址","email","email",254);
     if(!owner.email_verified)email.value=owner.email||"";
     email.addEventListener("input",function(){notice("")});
     send=button("获取验证码","profile-send",function(){
      if(form.elements.current.reportValidity()&&email.reportValidity())submit(true);
     });
     activeCode=codeField(form,"profile",email,send,owner.id,tick);
     save.textContent="验证并保存";tick();
     timer=win.setInterval(tick,1000);
    }else{
     const next=field("password","新密码","password","new-password",64),
           confirm=field("confirm","确认新密码","password","new-password",64);
     checks=passwordChecks(next,confirm,save);save.textContent="更新密码";
    }
   }
   function tick(){
    var left=Math.ceil((profileUntil-Date.now())/1000);
    send.disabled=waiting||left>0||!!activeCode?.locked;
    send.textContent=waiting?"请稍候…":left>0?left+" 秒后重发":"获取验证码";
   }
   async function submit(sending){
    if(waiting||activeCode?.checking)return;
    var data={account:owner.id};
    form.querySelectorAll("input:not([hidden])").forEach(function(x){data[x.name]=x.value});
    if(checks){const issue=checks.validate();if(issue){notice(issue,true);return}}
    if(sending)delete data.code;
    else if(activeCode&&!activeCode.valid()){notice("请先完成邮箱验证。",true);activeCode.focus();return}
    lock(true);notice(sending?"正在发送验证码…":"正在保存…");if(send)tick();
    try{
     var result=await api.request("/api/auth/profile/"+(sending?"email-code":action)+"/",{method:"POST",data:data});
     if(sending){
      profileUntil=Date.now()+1000*(result.retry_after||60);notice("");
      activeCode.sent(data.email.trim().toLowerCase(),result);
     }else{
      owner=result.user;api.setUser(owner);syncHeader();
      if(checks)await confirmSuccess(save);
      home({nickname:"昵称已保存",email:"邮箱已验证并保存",password:"密码已更新"}[action],action);
     }
    }catch(e){
     if(!sending)activeCode?.failed(e);
     if(sending&&e.retryAfter)profileUntil=Date.now()+e.retryAfter*1000;
     notice(e.message,true);
    }finally{
     lock(false);if(send)tick();
     if(activeCode)form.elements.code.disabled=activeCode.inactive;
    }
   }
   status.setAttribute("role","status");save.type="submit";form.append(status,save);
   form.addEventListener("submit",function(e){e.preventDefault();submit(false)});
   form.querySelector("input:not([hidden])").focus({preventScroll:true});
  }
  home();trigger.setAttribute("aria-expanded","true");box.showModal();
 }
 // gate:member-end
 el("reset-form").addEventListener("input",function(e){
  if(fields.reset.some(function(key){return e.target.id==="reset-"+key})){error(e.target.id,"");status("")}
 });
 el("reset-form").addEventListener("submit",async function(e){
  e.preventDefault();
  if(mode!=="reset"||busy||emailRequest||codes.reset.checking)return;
  if(!api.isOnline()){status(T.auth_offline_hint);return}
  var email=el("reset-email").value.trim().toLowerCase(),code=el("reset-email-code").value.trim(),
      password=el("reset-password").value,confirm=el("reset-confirm").value,
      errors=[],sequence=generation;
  fields.reset.forEach(function(key){error("reset-"+key,"")});
  function fail(key,message){error("reset-"+key,message);errors.push(key)}
  if(!isEmail(email))fail("email",T.auth_email_invalid);
  else if(email!==sentEmail)fail("email","请先为这个邮箱获取验证码。");
  if(!codes.reset.valid())fail("email-code","请先完成邮箱验证。");
  const issue=passwords.reset.update();if(issue)fail("password",issue);
  if(confirm!==password)fail("confirm",T.auth_confirm_invalid);
  if(errors.length){if(errors[0]==="email-code")codes.reset.focus();else el("reset-"+errors[0]).focus();return}
  busy=true;buttons();status("");
  try{
   var result=await api.request("/api/auth/reset-password/",{method:"POST",data:{email:email,email_code:code,password:password,confirm:confirm}});
   await confirmSuccess(el("reset-submit"));
   if(dialog.open&&mode==="reset"&&sequence===generation){
    display("login");status(result.message,true);focusForm();await refreshCaptcha("login");
   }
  }catch(failure){
   if(dialog.open&&mode==="reset"&&sequence===generation){
    codes.reset.failed(failure);
    Object.keys(failure.errors||{}).forEach(function(key){
     var field=key==="email_code"?"email-code":key;
     if(fields.reset.includes(field))error("reset-"+field,failure.errors[key]);
    });
    status(failure.message);
   }
  }finally{busy=false;buttons()}
 });
 syncHeader();
 return {open:open,close:close,sync:syncHeader};
}

// One viewport, independent of the height and number of home sections.
function cabinAtmosphere(gate){
 const root=document.documentElement,host=document.getElementById(gate?"welcome-view":"welcome-page");
 const canvas=document.createElement("canvas"),ctx=canvas.getContext("2d");
 if(!ctx)return;
 canvas.className="cabin-atmosphere";
 canvas.setAttribute("aria-hidden","true");
 (gate?host:document.body).prepend(canvas);
 const reduce=matchMedia("(prefers-reduced-motion:reduce)"),contrast=matchMedia("(forced-colors:active)");
 const {sin,cos,PI}=Math;
 const fade=window.CSS?.supports("color","rgb(from red r g b / 0)")?
  color=>"rgb(from "+color+" r g b / 0)":()=>"transparent";
 let w,h,ink,glint,dark,frame=0,last=0,t=0,progress=0,paused=false;
 let x=.5,y=.42,tx=x,ty=y;
 const stars=Array.from({length:92},(_,i)=>({
  u:(i*.618034)%1,v:(i*.317837)%1,phase:i*7.12,r:.75+(i%5)*.24
 }));
 function line(color,alpha,width=1){
  ctx.globalAlpha=alpha;ctx.strokeStyle=color;ctx.lineWidth=width;ctx.stroke();
 }
 function light(cx,cy,r,color,alpha){
  const g=ctx.createRadialGradient(cx,cy,0,cx,cy,r);
  g.addColorStop(0,color);g.addColorStop(1,fade(color));
  ctx.fillStyle=g;ctx.globalAlpha=alpha;ctx.fillRect(cx-r,cy-r,2*r,2*r);
 }
 function spark(a,b,r,color,alpha){
  ctx.beginPath();ctx.arc(a,b,r,0,2*PI);
  ctx.globalAlpha=alpha;ctx.fillStyle=color;ctx.fill();
 }
 function floorGrid(){
  const cx=w*(.5+.08*(x-.5)),cy=h*(.53+.045*(y-.5));
  const depth=h-cy,pitch=Math.max(82,w/15);
  ctx.beginPath();
  for(let i=-38;i<=38;i++){
   ctx.moveTo(cx+i*pitch*.09,cy);ctx.lineTo(cx+i*pitch,h);
  }
  line(ink,.14,.8);
  for(let i=0;i<20;i++){
   const p=((i+t*.65)%20)/20;
   const row=cy+depth*p*p;
   ctx.beginPath();ctx.moveTo(0,row);ctx.lineTo(w,row);line(glint,.05+.17*p);
  }
  for(let i=0;i<16;i++){
   const p=(i*.38197+t*(.09+i%3*.021))%1;
   const dx=((i%2?-1:1)*(2+i*7%17))*pitch;
   const z=p*p;
   ctx.beginPath();
   ctx.moveTo(cx+dx*(.09+.91*z),cy+depth*z);
   ctx.lineTo(cx+dx*(.09+.91*z*.8),cy+depth*z*.8);
   line(glint,.8*sin(PI*p),1.8);
   light(cx+dx*(.09+.91*z),cy+depth*z,5+z*8,glint,.5*sin(PI*p));
  }
  const points=[],reach=Math.min(185,w*.12+52);
  for(let i=0;i<Math.min(stars.length,20+w/19);i++){
   const s=stars[i],a=w*s.u+18*cos(t*.29+s.phase),b=h*.58*s.v+23*sin(t*.27+s.phase);
   const focus=1-Math.min(1,Math.hypot(a-x*w,b-y*h)/190);
   for(const [u,v] of points){
    const d=(a-u)**2+(b-v)**2;
    if(d<reach**2){
     ctx.beginPath();ctx.moveTo(a,b);ctx.lineTo(u,v);
     line(ink,(.29+focus*.42)*(1-d/reach**2),.9);
    }
   }
   points.push([a,b]);
   spark(a,b,s.r+focus*1.5,ink,.36+.3*focus+.16*sin(t+s.phase));
   if(i%6===0||focus>.5)light(a,b,10,glint,.36);
  }
 }
 // Project a rippling surface. Highlight a short travelling segment of each crest.
 function terrain(){
  const phase=t*.32+progress*3.4,span=gate ? .16 : .31;
  const count=w<640?17:27,n=Math.ceil(w/16);
  const center=gate ? .48 : .59-.14*progress;
  const scale=Math.min(h,980)*(gate?1:w<640 ? .55 : 1);
  const opacity=gate ? .32 : w<640 ? .10 : .17;
  for(let i=0;i<count;i++){
   const z=i/(count-1),color=i%4?ink:glint;
   const shift=phase+z*2;
   const pulse=(t*.052+i*.193)%1;
   ctx.beginPath();
   for(let j=0;j<=n;j++){
    const u=j/n;
    const v=(z-.5)*span+span*(.47*sin(5*u+shift)+.24*cos(10*u-1.2*z-phase*.72)+
     .1*sin(14*u+shift+.5*t)+.34*(y-.5)*cos(5*(u-x)));
    const a=w*u,b=h*center+scale*v;
    ctx.lineTo(a,b);
   }
   line(color,opacity*(.45+.55*sin(z*PI)),.94);
   if(i%6===0){
    const a=w*pulse,beam=ctx.createLinearGradient(a-w*.1,0,a,0);
    beam.addColorStop(0,fade(color));beam.addColorStop(.91,color);beam.addColorStop(1,fade(color));
    line(beam,opacity*2.4,1.95);
   }
  }
 }
 function draw(now){
  frame=0;
  const active=!reduce.matches&&!paused;
  if(active)frame=requestAnimationFrame(draw);
  if(last&&now-last<(gate?39:55))return;
  if(active){
   t+=Math.min(now-last,80)/1000;
   x+=(tx-x)*.13;y+=(ty-y)*.13;
   if(!gate)progress+=(scrollY/Math.max(1,root.scrollHeight-h)-progress)*.1;
  }
  last=now;
  ctx.clearRect(0,0,w,h);
  const r=Math.max(w*.42,h*.56),drift=.08*sin(.2*t+progress*3);
  light(w*(.12+drift),h*(.4+drift),r,ink,gate ? .24 : .11);
  light(w*(.86-drift),h*(.5-drift),r,glint,gate ? .26 : .12);
  if(gate){
   floorGrid();
   ctx.save();ctx.scale(1,.21);
   light(w*.5,h*.53/.21,w*.71,glint,dark ? .56 : .34);
   ctx.restore();
  }else{
   ctx.beginPath();
   for(let a=0;a<w;a+=66){ctx.moveTo(a,0);ctx.lineTo(a,h)}
   for(let b=-(progress*250%66);b<h;b+=66){ctx.moveTo(0,b);ctx.lineTo(w,b)}
   line(ink,.035);
  }
  terrain();
 }
 function refresh(){
  cancelAnimationFrame(frame);frame=last=0;
  canvas.hidden=host.hidden||contrast.matches;
  if(document.hidden||canvas.hidden)return;
  const style=getComputedStyle(root);
  ink=style.getPropertyValue("--word").trim();glint=style.getPropertyValue("--horizon").trim()||ink;
  dark=root.dataset.theme==="dark";
  w=canvas.clientWidth;h=canvas.clientHeight;
  if(!w||!h)return;
  const ratio=Math.min(1.6,devicePixelRatio,Math.sqrt(2300000/(w*h)));
  canvas.width=Math.round(w*ratio);canvas.height=Math.round(h*ratio);
  ctx.setTransform(ratio,0,0,ratio,0,0);
  paused=!!document.querySelector(gate?"dialog[open]:not(#auth-dialog)":"dialog[open]");
  draw(performance.now());
 }
 const observer=new MutationObserver(refresh);
 observer.observe(root,{attributes:true,attributeFilter:["data-theme","data-palette"]});
 observer.observe(host,{attributes:true,attributeFilter:["hidden"]});
 observer.observe(document.body,{attributes:true,attributeFilter:["open"],subtree:true});
 document.addEventListener("pointermove",event=>{
  if(canvas.hidden||paused||reduce.matches||event.pointerType==="touch")return;
  tx=event.clientX/w;ty=event.clientY/h;
 },{passive:true});
 document.addEventListener("visibilitychange",refresh);
 for(const query of [reduce,contrast])query.addEventListener("change",refresh);
 window.addEventListener("resize",refresh);
 refresh();
}

// Account operations are authoritative on the server; credentials are never stored in localStorage.
function createCabinAuth(D,doc,win,beforeOpen,api,onChange,motion,mustSignIn){
 "use strict";
 var T=D.text,el=function(id){return doc.getElementById(id)},dialog=el("auth-dialog"),mode="register",ids={},generation=0,busy=false,opener=null,emailRequest=null,emailTimer=null,resendUntil=0,sentEmail="",requiresEmail=D.email_verification_enabled!==false;
 var fields={
  register:["username","password","confirm","email","email-code","captcha"],
  login:["username","password","captcha"],
  reset:["email","captcha","email-code","password","confirm"]
 };
 var modes=Object.keys(fields),mailModes=["register","reset"],
     submitLabels={register:T.auth_submit_register,login:T.auth_login,reset:T.auth_reset_submit};
 function openActivation(){
  var popup=doc.createElement("dialog"),form=doc.createElement("form");
  popup.className="activation-dialog";popup.setAttribute("aria-label","首次登录");
  doc.body.append(popup);popup.append(form);
  function add(tag,label){var item=doc.createElement(tag);item.textContent=label;form.append(item);return item}
  function input(label,type,autocomplete){
   var wrap=add("label",label),x=doc.createElement("input");
   x.type=type;x.required=true;x.autocomplete=autocomplete;wrap.append(x);return x;
  }
  add("h2","首次登录");add("p","验证邮箱并设置新密码，完成后即可进入 Cabin。");
  var email=input("常用邮箱","email","email"),send=add("button","发送验证码"),
      code=input("邮箱验证码","text","one-time-code"),pw=input("新密码（至少 8 位）","password","new-password"),
      repeat=input("再次输入新密码","password","new-password"),hint=add("p",""),
      submit=add("button","完成激活"),back=add("button","返回登录");
  code.maxLength=6;code.inputMode="numeric";send.type=back.type="button";hint.setAttribute("role","status");
  send.onclick=async function(){
   if(!email.reportValidity())return;
   send.disabled=true;
   try{hint.textContent=(await api.request("/api/auth/activate/",{method:"POST",data:{send:true,email:email.value}})).message;code.focus()}
   catch(e){hint.textContent=e.message}finally{send.disabled=false}
  };
  back.onclick=async function(){
   try{await api.request("/api/auth/logout/",{method:"POST",data:{}});popup.close();popup.remove();await refreshCaptcha("login")}
   catch(e){hint.textContent=e.message}
  };
  popup.oncancel=function(e){e.preventDefault();if(!back.disabled)back.click()};
  form.onsubmit=async function(e){
   e.preventDefault();submit.disabled=back.disabled=send.disabled=true;
   try{
    var result=await api.request("/api/auth/activate/",{method:"POST",data:{email:email.value,code:code.value,password:pw.value,confirm:repeat.value}});
    popup.close();popup.remove();api.setUser(result.user);syncHeader();if(onChange)await onChange(result.user);close()
   }catch(err){hint.textContent=err.message}finally{submit.disabled=back.disabled=send.disabled=false}
  };
  popup.showModal();email.focus()
 }
 function error(id,message){el(id+"-error").textContent=message||"";el(id).setAttribute("aria-invalid",message?"true":"false")}
 function status(message,success){
  var n=el(mode+"-status");n.textContent=message||"";n.hidden=!message;
  n.classList.toggle("auth-status-error",!!message&&!success);
 }
 function buttons(){
  var blocked=!api.isOnline()||busy||!!emailRequest||
   (mode==="reset"?!sentEmail:!ids[mode])||(mode==="register"&&D.registration_enabled===false);
  modes.forEach(function(which){
   var submit=el(which+"-submit");submit.disabled=blocked;submit.textContent=busy?T.auth_busy:submitLabels[which];
  });
  emailButton();
 }
 function emailHint(which,message){
  var hint=el(which+"-email-preview");hint.textContent=message||"";hint.hidden=!message;
 }
 function emailButton(){
  var left=Math.max(0,Math.ceil((resendUntil-Date.now())/1000));
  mailModes.forEach(function(which){
   var button=el(which+"-send-code"),sending=!!emailRequest&&mode===which;
   button.disabled=!api.isOnline()||which!==mode||sending||busy||!ids[which]||left>0||(which==="register"&&D.registration_enabled===false);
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
 function setPasswordVisibility(button,visible){
  el(button.dataset.passwordTarget).type=visible?"text":"password";
  var action=(visible?T.auth_hide_password:T.auth_show_password);
  if(button.dataset.passwordIcon===undefined){
   button.textContent=action;
   button.setAttribute("aria-label",action+T.auth_password);
  }else{
   button.title=action+T.auth_password;
   button.setAttribute("aria-label",T.auth_show_password+T.auth_password);
  }
  button.setAttribute("aria-pressed",String(visible));
 }
 mailModes.forEach(function(which){
  var emailInput=el(which+"-email"),captchaInput=el(which+"-captcha"),codeInput=el(which+"-email-code");
  el(which+"-send-code").addEventListener("click",async function(){
   if(which!==mode||emailRequest||busy||Date.now()<resendUntil||!api.isOnline()||!ids[which])return;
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
    sentEmail=email;emailHint(which,result.message);cooldown(result.retry_after||60);codeInput.focus();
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
   if(sentEmail&&this.value.trim().toLowerCase()!==sentEmail){
    sentEmail="";resendUntil=0;codeInput.value="";
    emailHint(which,"邮箱已更换，请重新获取验证码。");
    refreshCaptcha(which);
   }
  });
 });
 function syncHeader(){
  var user=api.getUser(),name=el("account-name");
  el("register-open").hidden=el("login-open").hidden=!!user;
  name.hidden=el("logout-button").hidden=!user;
  name.textContent=user?(user.nickname||user.username):"";
  name.title=user?user.username:"";
  el("register-open").disabled=D.registration_enabled===false;
  if(!user&&profile&&profile.open)profile.close();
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
  mailModes.forEach(function(m){emailHint(m,"")});
  modes.forEach(function(m){
   el(m+"-form").reset();
   fields[m].forEach(function(name){error(m+"-"+name,"")});
   el(m+"-status").hidden=true;el(m+"-status").textContent="";
  });
  doc.querySelectorAll("[data-password-target]").forEach(function(b){setPasswordVisibility(b,false)});
  const birthday=el("register-birthday");
  if(birthday)birthday.max=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10);
  el("register-email-code-field").hidden=!requiresEmail;el("register-email-code").required=requiresEmail;
 }
 function display(which){
  reset();mode=which;
  modes.forEach(function(m){el(m+"-panel").hidden=m!==mode});
  el("auth-title").textContent=T["auth_"+mode+"_title"];
  el("auth-intro").textContent=T["auth_"+mode+"_intro"];
  var hint=mode==="reset"?T.auth_reset_disclaimer:mode==="login"?(mustSignIn?"登录后即可进入网站。":"登录已有账号。"):
   D.registration_enabled===false?T.auth_registration_closed:requiresEmail?T.auth_disclaimer:"提交注册后，请等待审核通知。";
  el("auth-disclaimer").textContent=api.isOnline()?hint:T.auth_offline_hint;
  dialog.scrollTop=0;
  if(mode==="reset")emailHint(mode,T.auth_reset_hint);
  if(requiresEmail&&mode==="register")emailHint(mode,"请先填写图形验证码，再获取邮件验证码；邮件验证码10分钟内有效。");
  if(motion)motion.enter(el(mode+"-panel"));
  buttons();
 }
 function focusForm(){el(mode+(mode==="reset"?"-email":"-username")).focus({preventScroll:true})}
 function open(which,source,message){
  if(beforeOpen)beforeOpen();opener=source||doc.activeElement;display(which);
  if(!dialog.open){if(mustSignIn&&doc.body?.id==="login-gate")dialog.show();else dialog.showModal()}
  if(message)el("auth-disclaimer").textContent=api.isOnline()?message:message+T.auth_offline_hint;
  doc.documentElement.classList.add("auth-open");focusForm();refreshCaptcha(mode);
 }
 function close(){if(dialog.open&&(!mustSignIn||api.getUser()))dialog.close()}
 if(mustSignIn){
  el("auth-close").hidden=true;
  dialog.addEventListener("cancel",function(e){if(!api.getUser())e.preventDefault()});
 }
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
  setPasswordVisibility(b,false);
  b.addEventListener("click",function(){setPasswordVisibility(this,el(this.dataset.passwordTarget).type==="password")});
 });
 ["register","login"].forEach(function(m){el(m+"-form").addEventListener("input",function(e){if(fields[m].some(function(k){return e.target.id===m+"-"+k})){error(e.target.id,"");status("")}});el(m+"-form").addEventListener("submit",async function(e){
  e.preventDefault();if(busy)return;if(!api.isOnline()){status(T.auth_offline_hint);return}var data={},errors=[];fields[m].forEach(function(k){data[k]=el(m+"-"+k).value;error(m+"-"+k,"")});
  function fail(key,message){errors.push(key);error(m+"-"+key,message)}
  if(m==="register")data.username=data.username.trim();
  if(!data.username.trim())fail("username",T.auth_username_required);
  else if(m==="register"&&(Array.from(data.username).length>15||/[\u0000-\u001f\u007f-\u009f\u2028\u2029\ud800-\udfff]/u.test(data.username)))fail("username",T.auth_username_invalid);
  if(!data.password.trim())fail("password",T.auth_password_required);
  if(m==="register"){
   if(data.password.length<8||data.password.length>64)fail("password",T.auth_password_invalid);
   if(data.confirm!==data.password)fail("confirm",T.auth_confirm_invalid);
   if(!isEmail(data.email.trim()))fail("email",T.auth_email_invalid);
   if(requiresEmail&&!/^\d{6}$/.test(data["email-code"].trim()))fail("email-code",T.auth_email_code_invalid);
  }
  if(m==="register"){
   const birthday=el("register-birthday");
   if(birthday?.value){
    if(!birthday.checkValidity()){status("请填写有效的公历生日");birthday.focus();return}
    data.birthday=birthday.value;
   }
  }
  if(!data.captcha.trim())fail("captcha",T.auth_captcha_invalid);if(errors.length){el(m+"-"+errors[0]).focus();return}
  busy=true;buttons();data.captcha_id=ids[m];if(m==="register"&&requiresEmail)data.email_code=data["email-code"].trim();delete data["email-code"];status("");
  try{
   var result=await api.request("/api/auth/"+(m==="register"?"register":"login")+"/",{method:"POST",data:data});
   if(result.activation){el("login-password").value="";openActivation();return}
   if(m==="register"&&result.status==="pending"){
    display("login");status(result.message,true);focusForm();await refreshCaptcha("login");
   }else{
    api.setUser(result.user);syncHeader();
    if(onChange)await onChange(result.user);
    close();
   }
  }
  catch(failure){if(dialog.open&&mode===m){Object.keys(failure.errors||{}).forEach(function(k){var field=k==="email_code"?"email-code":k;if(fields[m].indexOf(field)>=0)error(m+"-"+field,failure.errors[k])});status(failure.message);await refreshCaptcha(m)}}finally{busy=false;buttons()}
 })});
 // Keep the header ID shared by the signed-in shell and the lightweight login gate.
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
      dismiss=button("关闭设置","profile-dismiss",closeProfile),waiting=false,timer=null;
  box.id="account-panel";box.setAttribute("aria-label","个人设置");
  dismiss.append(icon("close"));box.append(body,dismiss);doc.body.append(box);
  function closeProfile(){if(!waiting)box.close()}
  function clearTimer(){if(timer!==null)win.clearInterval(timer);timer=null}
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
   summary.append(node("div","profile-avatar",Array.from(name)[0].toUpperCase()),node("strong","",name),
                  node("div","profile-account","登录账号 · "+owner.username),badges);
   body.append(summary);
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
   entry("uploads","我的投稿","",function(){
    closeProfile();win.location.hash="#upload";
    win.requestAnimationFrame(function(){el("upload-history-title").scrollIntoView({block:"center"})});
   });
   var theme=entry("theme","切换主题",themeName(),function(){el("theme-toggle").click();theme.querySelector("small").textContent=themeName()});
   entry("logout","退出登录","",async function(){
    lock(true);
    try{
     await api.request("/api/auth/logout/",{method:"POST",data:{}});
     box.close();api.setUser(null);syncHeader();if(onChange)onChange(null);
    }catch(e){win.alert(e.message)}finally{lock(false)}
   });
  }
  function themeName(){return doc.documentElement.dataset.theme==="dark"?"深色":"浅色"}
  function edit(action,title){
   var header=node("div","profile-title"),form=node("form","profile-form"),
       back=button("返回个人设置","profile-back",function(){home("",action)}),
       status=node("div","profile-note"),save=node("button","profile-save","保存修改"),
       email,send,code;
   back.append(icon("back"));header.append(back,node("strong","",title));
   body.replaceChildren(header,form);box.scrollTop=0;
   function field(id,label,type,auto,limit){
    var wrap=node("label","",label),input=node("input");
    input.name=id;input.type=type;input.autocomplete=auto;input.required=true;input.maxLength=limit;
    wrap.append(input);form.append(wrap);return input;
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
    field("current","当前密码","password","current-password",64);
    if(action==="email"){
     email=field("email",owner.email_verified?"新邮箱":"邮箱地址","email","email",254);
     if(!owner.email_verified)email.value=owner.email||"";
     email.addEventListener("input",function(){code.value="";notice("")});
     code=field("code","邮箱验证码","text","one-time-code",6);code.inputMode="numeric";code.pattern="[0-9]{6}";
     code.placeholder="6 位数字";
     send=button("发送验证码","profile-send",function(){
      if(form.elements.current.reportValidity()&&email.reportValidity())submit(true);
     });
     form.append(send);save.textContent="验证并保存";tick();
     timer=win.setInterval(tick,1000);
    }else{
     field("password","新密码（8 至 64 位）","password","new-password",64).minLength=8;
     field("confirm","确认新密码","password","new-password",64).minLength=8;
     save.textContent="更新密码";
    }
   }
   function tick(){
    var left=Math.ceil((profileUntil-Date.now())/1000);
    send.disabled=waiting||left>0;
    send.textContent=waiting?"请稍候…":left>0?left+" 秒后重发":"发送验证码";
   }
   async function submit(sending){
    if(waiting)return;
    var data={account:owner.id};
    form.querySelectorAll("input:not([hidden])").forEach(function(x){data[x.name]=x.value});
    if(action==="password"&&data.confirm!==data.password){notice("两次输入的新密码不一致",true);return}
    lock(true);notice(sending?"正在发送验证码…":"正在保存…");if(send)tick();
    try{
     var result=await api.request("/api/auth/profile/"+(sending?"email-code":action)+"/",{method:"POST",data:data});
     if(sending){
      profileUntil=Date.now()+1000*(result.retry_after||60);notice(result.message);code.value="";
     }else{
      owner=result.user;api.setUser(owner);syncHeader();
      home({nickname:"昵称已保存",email:"邮箱已验证并保存",password:"密码已更新"}[action],action);
     }
    }catch(e){
     if(sending&&e.retryAfter)profileUntil=Date.now()+e.retryAfter*1000;
     notice(e.message,true);
    }finally{
     lock(false);if(send)tick();
     if(sending&&!status.classList.contains("is-error"))code.focus();
    }
   }
   status.setAttribute("role","status");save.type="submit";form.append(status,save);
   form.addEventListener("submit",function(e){e.preventDefault();submit(false)});
   form.querySelector("input:not([hidden])").focus({preventScroll:true});
  }
  home();trigger.setAttribute("aria-expanded","true");box.showModal();
 }
 el("reset-form").addEventListener("input",function(e){
  if(fields.reset.some(function(key){return e.target.id==="reset-"+key})){error(e.target.id,"");status("")}
 });
 el("reset-form").addEventListener("submit",async function(e){
  e.preventDefault();
  if(mode!=="reset"||busy||emailRequest)return;
  if(!api.isOnline()){status(T.auth_offline_hint);return}
  var email=el("reset-email").value.trim().toLowerCase(),code=el("reset-email-code").value.trim(),
      password=el("reset-password").value,confirm=el("reset-confirm").value,
      errors=[],sequence=generation;
  fields.reset.forEach(function(key){error("reset-"+key,"")});
  function fail(key,message){error("reset-"+key,message);errors.push(key)}
  if(!isEmail(email))fail("email",T.auth_email_invalid);
  else if(email!==sentEmail)fail("email","请先为这个邮箱获取验证码。");
  if(!/^[0-9]{6}$/.test(code))fail("email-code",T.auth_email_code_invalid);
  if(password.length<8||password.length>64||!password.trim())fail("password",T.auth_password_invalid);
  if(confirm!==password)fail("confirm",T.auth_confirm_invalid);
  if(errors.length){el("reset-"+errors[0]).focus();return}
  busy=true;buttons();status("");
  try{
   var result=await api.request("/api/auth/reset-password/",{method:"POST",data:{email:email,email_code:code,password:password,confirm:confirm}});
   if(dialog.open&&mode==="reset"&&sequence===generation){
    display("login");status(result.message,true);focusForm();await refreshCaptcha("login");
   }
  }catch(failure){
   if(dialog.open&&mode==="reset"&&sequence===generation){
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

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
 function syncHeader(){var user=api.getUser();el("register-open").hidden=!!user;el("login-open").hidden=!!user;el("account-name").hidden=!user;el("logout-button").hidden=!user;el("account-name").textContent=user?user.username:"";el("account-name").title=user?user.username:"";el("register-open").disabled=D.registration_enabled===false}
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
 el("logout-button").addEventListener("click",async function(){this.disabled=true;try{await api.request("/api/auth/logout/",{method:"POST",data:{}});api.setUser(null);syncHeader();if(onChange)onChange(null)}catch(e){win.alert(e.message)}finally{this.disabled=false}});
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

// Exercise the production auth controller in an isolated DOM. Isolated DOM and API doubles; no browser CAPTCHA action.
"use strict";
const fs=require("fs"),path=require("path"),vm=require("vm"),assert=require("assert");
const html=fs.readFileSync(process.argv[2],"utf8").replace(/\r\n/g,"\n"),source=fs.readFileSync(path.resolve(__dirname,"../site_auth.js"),"utf8").replace(/\r\n/g,"\n");
const data=JSON.parse(html.match(/<script id="site-data" type="application\/json">([\s\S]*?)<\/script>/)[1]);
assert(html.includes(source),"HTML must use the production auth controller");
let count=0,clock=1000,sequence=0,timerID=0;const nodes=new Map(),all=[],timers=new Map();
function check(condition,message){assert(condition,message);count++}
const made=[];
class Element{
 append(...nodes){this.children=(this.children||[]).concat(nodes)}
 replaceChildren(...nodes){this.children=nodes}
 querySelectorAll(){return []}
 remove(){}

 constructor(tag,attrs){this.tagName=tag;this.attrs=attrs;this.id=attrs.id||"";this.dataset={};Object.keys(attrs).filter(k=>k.startsWith("data-")).forEach(k=>{this.dataset[k.slice(5).replace(/-([a-z])/g,(_,c)=>c.toUpperCase())]=attrs[k]});this.value="";this.type=attrs.type||"text";this.hidden="hidden" in attrs;this.textContent="";this.open=false;this.disabled=false;this.events={};this.classes=new Set();this.classList={add:k=>this.classes.add(k),remove:k=>this.classes.delete(k),contains:k=>this.classes.has(k),toggle:(k,on)=>on?this.classes.add(k):this.classes.delete(k)}}
 addEventListener(event,handler){(this.events[event]||(this.events[event]=[])).push(handler)}
 async emit(event,detail={}){await Promise.all((this.events[event]||[]).map(f=>f.call(this,Object.assign({target:this,preventDefault(){}},detail))));await new Promise(r=>setImmediate(r))}
 removeAttribute(key){delete this.attrs[key]}
 after(n){this.next=n}
 before(n){this.prev=n}
 setAttribute(key,value){this.attrs[key]=value}
 getAttribute(key){return this.attrs[key]??null}
 focus(){doc.activeElement=this}
 reset(){all.filter(n=>n.tagName==="input"&&n.id.startsWith(this.id.replace(/-form$/,"-"))).forEach(n=>{n.value=""})}
 closest(selector){assert.equal(selector,"form");return nodes.get(this.id.startsWith("register")?"register-form":"login-form")}
 showModal(){this.open=true}
 close(){this.open=false;this.emit("close")}
 getBoundingClientRect(){return {left:100,right:500,top:100,bottom:800}}
 get validity(){return {typeMismatch:this.type==="email"&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(this.value)}}
}
for(const match of html.matchAll(/<([a-z][a-z0-9-]*)\b([^>]*)>/g)){const attrs={};for(const a of match[2].matchAll(/([\w-]+)(?:="([^"]*)")?/g))attrs[a[1]]=a[2]||"";const node=new Element(match[1],attrs);all.push(node);if(node.id)nodes.set(node.id,node)}
const doc={activeElement:null,documentElement:new Element("html",{}),getElementById(id){assert(nodes.has(id),"Missing control "+id);return nodes.get(id)},querySelectorAll(selector){if(selector===".auth-submit")return all.filter(n=>(n.attrs.class||"").split(" ").includes("auth-submit"));const match=selector.match(/^\[([\w-]+)\]$/);assert(match,"Unexpected selector "+selector);return all.filter(n=>match[1] in n.attrs)}};

doc.createElement=tag=>{const n=new Element(tag,{});made.push(n);return n};
doc.createElementNS=(_,tag)=>doc.createElement(tag);
for(const node of all)if(node.tagName==='input')node.parentElement=doc.createElement('div');
doc.body=doc.createElement('body');
const win={AbortController,clearTimeout,setTimeout,matchMedia(){return {matches:true}},alert(){throw Error('Unexpected alert')},setInterval(f){timers.set(++timerID,f);return timerID},clearInterval(id){timers.delete(id)}};
Object.defineProperty(win,'localStorage',{get(){throw Error('Never persist credentials')}});
let online=true,user=null,serial=0,fail=null,changed=null;const calls=[];
const api={isOnline:()=>online,getUser:()=>user,setUser:value=>{user=value},async request(url,options){calls.push({url,options});if(url.includes('/captcha/'))return {id:'challenge-'+(++serial),image:'data:image/png;base64,TEST'};if(fail){const error=fail;fail=null;throw error}if(url.includes('/verify-email-code/'))return options.data.code==='000042'?{verified:true,expires_in:600}:{verified:false,remaining:4,message:'验证码不正确，还可尝试 4 次'};if(url.includes('/email-code/'))return {message:'验证码已发送',retry_after:60};if(url.includes('/logout/'))return {user:null};if(url.endsWith('/reset-password/'))return {message:'密码已重置，请用新密码登录。'};return {user:{id:10,username:'test_member',is_admin:false}}}};
const context=vm.createContext({console,Date:class extends Date{static now(){return clock}}});vm.runInContext(source,context);
const apiSource=fs.readFileSync(path.resolve(__dirname,'../site_api.js'),'utf8').replace(/\r\n/g,'\n');assert(html.includes(apiSource));vm.runInContext(apiSource,context);
const auth=context.createCabinAuth(data,doc,win,null,api,value=>{changed=value});
const el=id=>doc.getElementById(id),click=id=>el(id).emit('click'),submit=m=>el(m+'-form').emit('submit');
async function signOut(){
 const current=user;
 await click('logout-button');
 check(user===current&&made.some(n=>n.id==='account-panel'&&n.open),'Settings must open without signing out');
 await made.filter(n=>n.attrs['aria-label']==='退出登录').pop().emit('click');
}
function fill(mode,values){Object.entries(values).forEach(([key,value])=>{el(mode+'-'+key).value=value})}
async function deviceFlow(){
 const normal=api.request,requests=[],code=el('device-email-code'),send=el('device-send-code'),submitCode=el('device-submit');
 const pending={device_required:true,masked_email:'a***@example.test',retry_after:60,expires_in:600};
 const owner={id:19,username:'owner',is_superuser:true};
 let resolve,answer,loginReply=pending;
 api.request=async(url,options)=>{
  if(url==='/api/auth/login/'&&options.data.username==='owner')return loginReply;
  if(url!=='/api/auth/device/')return normal(url,options);
  requests.push(options);
  if(answer instanceof Error)throw answer;
  return answer;
 };
 const write=async value=>{code.value=value;await code.emit('input')};
 const advance=seconds=>{clock+=seconds*1000;for(const tick of Array.from(timers.values()))tick()};
 const start=async()=>{
  if(!el('auth-dialog').open)await click('login-open');
  fill('login',{username:'owner',password:'test-only',captcha:'TEST'});await submit('login');
 };
 try{
  await start();
  check(user===null&&changed===null&&el('login-panel').hidden&&!el('device-panel').hidden,'Password alone does not sign in on a new device');
  check(!el('login-password').value&&!el('login-captcha').value&&el('auth-intro').textContent.includes(pending.masked_email)&&el('auth-disclaimer').textContent.includes('30 天'),'Only masked delivery address and trust duration are displayed');
  check(!code.disabled&&doc.activeElement===code&&submitCode.disabled&&send.disabled&&timers.size===1,'Device form focuses input and starts cooldown');
  await write('00004');await submit('device');await click('device-send-code');
  check(requests.length===0&&submitCode.disabled,'Partial input and premature resend are blocked');
  const previousCalls=calls.length;
  await write('00-0042');
  check(!submitCode.disabled&&requests.length===0&&previousCalls===calls.length,'Six digits enable explicit login without automatic verification');
  answer=Object.assign(Error('还可尝试 4 次'),{remaining:4,status:400});
  await submit('device');
  check(requests[0].method==='POST'&&JSON.stringify(requests[0].data)==='{"code":"000042"}','Device login sends only the six-digit code');
  check(!user&&code.value===''&&!code.disabled&&submitCode.disabled&&el('device-status').textContent===answer.message,'A wrong code allows retry without signing in');
  answer=Object.assign(Error('请重新获取验证码。'),{remaining:0,status:400});
  await write('000044');await submit('device');
  check(code.disabled&&submitCode.disabled&&!user,'Spent codes retire until resend');
  advance(60);check(!send.disabled&&!timers.size,'Cooldown ends');
  answer=Object.assign(Error('请稍后再试。'),{retryAfter:7,status:429});await click('device-send-code');
  check(send.disabled&&code.disabled&&send.textContent.includes('7'),'Server cooldown extends disabled state for spent codes');
  advance(7);
  answer=pending;await click('device-send-code');
  check(JSON.stringify(requests.at(-1).data)==='{"send":true}'&&!code.value&&!code.disabled&&doc.activeElement===code&&send.disabled&&!user,'Resend clears and refocuses input without authenticating');
  await write('002002');advance(60);
  answer=Object.assign(Error('旧验证码已失效。'),{status:503,remaining:0,retryAfter:60});await click('device-send-code');
  check(send.disabled&&code.disabled&&!code.value&&submitCode.disabled&&el('device-status').textContent===answer.message,'Failed delivery retires the old code and restarts cooldown');
  advance(60);answer=pending;await click('device-send-code');
  check(!code.disabled&&send.disabled&&!code.value&&!user,'A successful retry re-enables input without signing in');
  await write('001000');await click('device-back');
  check(!el('login-panel').hidden&&el('device-panel').hidden&&!code.value&&code.disabled&&!timers.size&&!el('auth-intro').textContent.includes(pending.masked_email)&&!el('login-submit').disabled,'Back clears challenge and renews password form');
  await start();await write('000041');await click('auth-close');
  check(!user&&!code.value&&code.disabled&&!timers.size&&!el('auth-intro').textContent,'Closing clears pending credentials, address and timer');
  await click('login-open');
  loginReply=new Promise(done=>{resolve=done});const late=start();
  await click('auth-close');await click('login-open');resolve(pending);await late;loginReply=pending;
  check(!el('login-panel').hidden&&el('device-panel').hidden&&!timers.size&&!user,'An abandoned login cannot replace a new form with a late challenge');
  await start();await write('000002');
  answer=Object.assign(Error('请重新登录。'),{status:409});await submit('device');
  check(!el('login-panel').hidden&&el('login-status').textContent===answer.message&&!code.value&&!timers.size&&!user,'Stale challenges return to login with fresh CAPTCHA');
  await start();await write('000001');
  answer=new Promise(done=>{resolve=done});const before=requests.length,submitted=submit('device');
  await submit('device');await click('device-send-code');
  check(submitCode.disabled&&code.readOnly&&el('device-back').disabled&&requests.length===before+1&&!user,'Concurrent device requests are blocked');
  let prevented=false;
  await el('auth-dialog').emit('cancel',{preventDefault(){prevented=true}});await click('auth-close');
  check(prevented&&el('auth-dialog').open&&el('auth-close').disabled,'A pending login cannot leave the header out of sync with a successful response');
  resolve({user:owner});await submitted;
  check(user===owner&&changed===owner&&!el('auth-dialog').open&&!code.value&&!timers.size,'Device verification completes normal sign-in once');
  await signOut();
 }finally{api.request=normal;auth.close()}
}
async function main(){
 await click('register-open');check(el('auth-dialog').open&&!el('register-panel').hidden,'Register opens');check(doc.activeElement===el('register-username'),'Initial focus');check(!el('register-email-code-field').hidden,'Email verification shown');check(el('register-captcha-image').src==='data:image/png;base64,TEST','Server raster challenge displayed');
 await submit('register');check(el('register-username-error').textContent===data.text.auth_username_required,'Required fields rejected');check(calls.every(c=>!c.url.endsWith('/register/')),'Invalid fields never submitted');
 check(el('register-username').getAttribute('maxlength')===null,'Native UTF-16 length does not truncate supplementary characters');
 check(el('register-email-code').disabled,'Cannot type until sent');
 for(const [value,valid] of [['中文汉字测试12',false],['中文汉字测试1。',true],['Passw0rd',false],['Password!',false],['1!'+'😀'.repeat(62),true],['1!'+'😀'.repeat(63),false]]){
  fill('register',{password:value,confirm:value});await el('register-confirm').emit('input');
  check(el('register-submit').classList.contains('auth-awake')===valid,'Unicode password controls readiness');
 }
 fill('register',{username:'🙂'.repeat(16),password:'Test-password-123',confirm:'wrong',email:'test@example.test',captcha:'TEST'});
 await submit('register');check(el('register-username-error').textContent===data.text.auth_username_invalid,'16 Unicode characters rejected');
 fill('register',{username:'杨浩'});await submit('register');check(el('register-confirm-error').textContent===data.text.auth_confirm_invalid&&!el('register-username-error').textContent,'Two-character Chinese username accepted');
 fill('register',{confirm:'Test-password-123',password:'short'});await submit('register');check(el('register-password-error').textContent.includes('8–64'),'Short new password rejected');
 fill('register',{password:'Test-password-123',email:'invalid'});await submit('register');check(el('register-email-error').textContent===data.text.auth_email_invalid,'Malformed email rejected');
 fill('register',{email:'test@example.test'});await submit('register');check(el('register-email-code-error').textContent.includes('邮箱验证'),'Email code required');await click('register-send-code');check(el('register-send-code').disabled&&timers.size===1,'Successful send begins cooldown');const otp=el('register-email-code');
 check(!otp.disabled&&doc.activeElement===otp,'Sending unlocks and focuses email code');
 fill('register',{'email-code':'999999'});await otp.emit('input');
 check(otp.value===''&&el('register-email-preview').textContent.includes('4 次'),'Wrong digit feedback and clear');
 fill('register',{'email-code':'000042'});await otp.emit('input');
 check(otp.readOnly&&otp.parentElement.dataset.state==='verified','Email preview locks until submission');
 await submit('register');const registration=calls.find(c=>c.url.endsWith('/register/'));check(registration.options.method==='POST'&&registration.options.data.captcha_id==='challenge-1','Registration sends challenge ID');check(registration.options.data.email_code==='000042'&&!('email-code' in registration.options.data),'Email code sent to server');check(user&&changed===user&&!el('auth-dialog').open,'Only server success signs in');check(timers.size===0,'Closing cancels countdown');check(el('register-password').value===''&&el('register-confirm').value==='','Sensitive inputs cleared');check(el('login-open').hidden&&!el('logout-button').hidden&&el('account-name').textContent===user.username,'Authenticated header');
 await signOut();check(user===null&&changed===null&&!el('login-open').hidden,'Logout clears account after server response');
 await click('login-open');await submit('login');check(el('login-username-error').textContent===data.text.auth_username_required&&el('login-captcha-error').textContent===data.text.auth_captcha_invalid&&!el('login-password-error').textContent,'Login validates username and captcha while permitting empty password for passwordless accounts');
 fill('login',{username:'test_member',password:'',captcha:'TEST'});await submit('login');check(user&&!el('auth-dialog').open,'Empty password login submits cleanly to server');
 await signOut();await click('login-open');
 fill('login',{username:'test_member',password:'123456',captcha:'TEST'});fail=Object.assign(new Error('用户名或密码不正确'),{status:401,errors:{password:'凭据无效'}});const oldSerial=serial;await submit('login');check(user===null&&el('auth-dialog').open,'Failed login never authenticates');check(el('login-password-error').textContent==='凭据无效','Server field error shown');check(serial>oldSerial&&el('login-captcha').value==='','Consumed challenge refreshed');
 fill('login',{captcha:'TEST'});await submit('login');check(user&&!el('auth-dialog').open,'Seed-length password permitted for login');
 await signOut();await click('login-open');await click('auth-forgot');
 check(!el('reset-panel').hidden&&el('login-panel').hidden&&doc.activeElement===el('reset-email'),'Recovery panel and initial focus');
 fill('reset',{email:'test@example.test',captcha:'TEST'});
 await click('reset-send-code');
 const sendReset=calls.find(c=>c.url.endsWith('/reset-email-code/'));
 check(sendReset.options.data.email==='test@example.test'&&sendReset.options.data.captcha_id,'Recovery sends email and CAPTCHA to its own endpoint');
 check(el('reset-send-code').disabled&&timers.size===1,'Recovery email cooldown');
 fill('reset',{'email-code':'000042',password:'Recovered-123',confirm:'nonmatching'});
 await el('reset-email-code').emit('input');
 check(calls.at(-1).options.data.purpose==='reset'&&el('reset-email-code').readOnly,'Reset checks separate purpose');
 await submit('reset');check(el('reset-confirm-error').textContent===data.text.auth_confirm_invalid,'Recovery requires matching passwords');
 fill('reset',{confirm:'Recovered-123'});await submit('reset');
 const recovery=calls.find(c=>c.url.endsWith('/reset-password/'));
 check(recovery.options.data.email_code==='000042'&&recovery.options.data.password==='Recovered-123','Recovery sends code and new password');
 check(!el('login-panel').hidden&&!el('login-status').hidden&&user===null,'Recovery returns to login with success');
 check(el('reset-password').value===''&&el('reset-confirm').value===''&&timers.size===0,'Recovery clears sensitive fields and timer');
 const eyes=doc.querySelectorAll('[data-password-target]');
 check(eyes.length===5&&eyes.every(b=>b.getAttribute('aria-controls')===b.dataset.passwordTarget&&b.children[0].tagName==='svg'&&b.children[0].children[2].attrs.class==='auth-eye-slash'),'Login, sign-up and recovery share one eye control');
 fill('login',{password:'sensitive'});const toggle=doc.querySelectorAll('[data-password-target]').find(n=>n.dataset.passwordTarget==='login-password');
 check(toggle.getAttribute('type')==='button'&&toggle.getAttribute('aria-controls')==='login-password','Eye button identifies its password field');
 await toggle.emit('click');check(el('login-password').type==='text'&&toggle.getAttribute('aria-pressed')==='true'&&toggle.textContent==='','Password visibility uses the eye and announced state');
 await toggle.emit('click');check(el('login-password').type==='password'&&el('login-password').value==='sensitive','Second click conceals the same value');
 await toggle.emit('click');await click('auth-close');check(el('login-password').value===''&&el('login-password').type==='password'&&toggle.getAttribute('aria-pressed')==='false','Closing clears and conceals password');
 await deviceFlow();
 online=false;await click('register-open');check(doc.querySelectorAll('.auth-submit').every(n=>n.disabled),'Offline registration blocked');await submit('register');check(el('register-status').textContent===data.text.auth_offline_hint,'Offline does not claim authentication');auth.close();
 const network=[],responses=[];const apiWin={location:{protocol:'https:'},AbortController,setTimeout,clearTimeout,Event,dispatchEvent(){},fetch:async(url,options)=>{network.push({url,options});return responses.shift()}};
 const reply=(body,status=200)=>({ok:status<400,status,json:async()=>body});const client=context.createCabinAPI(apiWin);
 responses.push(reply({public:{registration_enabled:true},user:null,csrf_token:'token-one'}));await client.bootstrap();check(client.isOnline(),'API bootstrap connects');
 responses.push(reply({user:{id:1},csrf_token:'token-two'}));await client.request('/api/auth/login/',{method:'POST',data:{password:'not-persisted'}});check(network[1].options.headers['X-CSRFToken']==='token-one'&&network[1].options.credentials==='same-origin','CSRF and same-origin cookie');
 responses.push(reply({items:[]}));await client.request('/api/admin/users/?q=a%40example.test');check(network[2].options.headers['X-CSRFToken']==='token-two','Rotated token used');
 for(const url of ['https://example.test/api/','//example.test/api/','/api/../secret','/api/auth/\\escape']){let rejected=false;try{await client.request(url)}catch(e){rejected=true}check(rejected,'Reject unsafe API path '+url)}
 responses.push(reply({message:'禁止操作',errors:{role:'无权限'}},403));try{await client.request('/api/admin/users/');throw Error('Expected rejection')}catch(e){check(e.status===403&&e.errors.role==='无权限','API preserves errors')}
 let timerID=0;const uploadTimers=new Map(),uploads=[];
 class UploadRequest{
  constructor(){this.events={};this.uploadEvents={};this.status=0;this.responseText='';this.upload={addEventListener:(name,fn)=>{this.uploadEvents[name]=fn}};uploads.push(this)}
  open(method,path){this.method=method;this.path=path}setRequestHeader(){}send(form){this.form=form}
  addEventListener(name,fn){this.events[name]=fn}
  abort(){if(this.events.abort)this.events.abort()}
  fire(name,event){if(this.events[name])this.events[name](event||{})}
 }
 const uploadWin={location:{protocol:'https:'},AbortController,XMLHttpRequest:UploadRequest,
  setTimeout(fn){const id=++timerID;uploadTimers.set(id,fn);return id},clearTimeout(id){uploadTimers.delete(id)}};
 const uploadClient=context.createCabinAPI(uploadWin);let progressCount=0;
 const stalled=uploadClient.request('/api/learning/',{method:'POST',form:{fixture:true},progress(){progressCount++}});
 check(uploadTimers.size===1&&uploads.length===1,'Upload starts an inactivity watchdog');
 uploads[0].uploadEvents.progress({lengthComputable:true,loaded:5,total:10});
 check(progressCount===1&&uploadTimers.size===1,'Upload progress resets the watchdog');
 Array.from(uploadTimers.values()).forEach(fn=>fn());
 await assert.rejects(stalled,/请求超时/);check(uploadTimers.size===0,'Timed out upload settles and clears its watchdog');
 const completed=uploadClient.request('/api/learning/',{method:'POST',form:{fixture:true},progress(){}});
 uploads[1].uploadEvents.load();uploads[1].status=201;uploads[1].responseText='{"item":{"id":"new"}}';uploads[1].fire('load');
 const uploaded=await completed;check(uploaded.item.id==='new'&&uploadTimers.size===0,'Successful upload settles once and clears its watchdog');
 const offline=context.createCabinAPI({location:{protocol:'file:'},fetch(){throw Error('Offline must never fetch')}});check(await offline.bootstrap()===null&&!offline.isOnline(),'Offline documentation needs no server');
 console.log('AuthProbe: '+count+' PASS, 0 FAIL (production controllers; isolated DOM/API, no browser CAPTCHA action)');
}
main().catch(error=>{console.error(error);process.exitCode=1});

// Verify rapid navigation and reduced-motion behavior without a browser.
'use strict';
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const source=fs.readFileSync(require('path').resolve(__dirname,'../site_motion.js'),'utf8');
const context=vm.createContext({});vm.runInContext(source,context);
let checks=0;const check=(value,message)=>{assert(value,message);checks++};
function element(){
 const animations=[];
 return {animations,animate(frames,options){
  let done,fail;
  const animation={frames,options,finished:new Promise((yes,no)=>{done=yes;fail=no}),
   finish(){done()},cancel(){this.cancelled=true;fail(new Error('cancelled'))}};
  animations.push(animation);return animation;
 }};
}
async function loginProbe(){
 const read=name=>fs.readFileSync(require('path').resolve(__dirname,'../'+name),'utf8');
 const gate=read('site_gate.js'),head=read('site_template.html').match(/<script>([\s\S]*?)<\/script>/)[1];
 const dialog=element(),storage=new Map(),root={dataset:{role:'user'}};
 const env={
  document:{documentElement:root,querySelectorAll:()=>[],getElementById:id=>id==='auth-dialog'?dialog:{textContent:'{}'}},
  createCabinAPI:()=>({bootstrap:async()=>({public:{}})}),
  createCabinAuth:(config,doc,win,before,api,success)=>{env.success=success;return {open(){}}},
  sessionStorage:{setItem:(k,v)=>storage.set(k,v),getItem:k=>storage.get(k),removeItem:k=>storage.delete(k)},
  location:{hash:'',search:'',reload:()=>env.reloads++},reloads:0,
  matchMedia:()=>({matches:false}),URLSearchParams,setTimeout,clearTimeout
 };
 env.window=env;
 await vm.runInNewContext(gate,env);
 await env.success(null);
 check(!env.reloads&&!dialog.animations.length,'Failed sign-in leaves the form in place');
 const exit=env.success({id:1});
 check(dialog.inert&&!env.reloads&&dialog.animations.length===1,'Successful login fades before reload');
 dialog.animations[0].finish();await exit;
 check(env.reloads===1&&storage.size===1,'Exactly one login cue');
 const load=hash=>{
  root.dataset={role:'user'};env.location.hash=hash;
  vm.runInNewContext(head,env);
  return 'cabinArrival' in root.dataset;
 };
 check(load('')&&!load(''),'Fresh login plays once and refresh does not replay');
 storage.set('xy-cabin-arrival',String(Date.now()));
 check(!load('#skills')&&!load(''),'Deep links consume the cue without playing it');
 env.matchMedia=()=>({matches:true});
 await env.success({id:1});
 check(env.reloads===2&&dialog.animations.length===1&&!storage.size,'Reduced motion skips the gate animation');
}
async function main(){
 await loginProbe();
 const win={matchMedia:()=>({matches:false})},el=element(),motion=context.createCabinMotion({},win),calls=[];
 motion.change(el,()=>calls.push('first'),1);
 check(calls[0]==='first'&&el.animations.length===1,'Render immediately without an exit delay');
 const forward=el.animations[0];
 check(forward.frames.every(f=>f.opacity>0)&&forward.frames.at(-1).opacity===1,'No blank frame');
 check(forward.options.duration<=260&&/^translateX\([1-9]/.test(forward.frames[0].transform),'Short forward slide');
 motion.change(el,()=>calls.push('second'),-1);
 const back=el.animations[1];
 check(forward.cancelled&&back.frames[0].transform.startsWith('translateX(-'),'Reverse without waiting');
 await Promise.resolve();
 motion.cancel(el);
 check(back.cancelled&&calls.join(',')==='first,second','An interrupted animation never re-renders');
 const reduced=context.createCabinMotion({},{...win,matchMedia:()=>({matches:true})}),quiet=element();await reduced.change(quiet,()=>calls.push('reduced'));
 check(calls.at(-1)==='reduced'&&quiet.animations.length===0,'Reduced motion is immediate');
 const legacy=context.createCabinMotion({},win);await legacy.change({},()=>calls.push('legacy'));check(calls.at(-1)==='legacy','Older browser still switches pages');
 const hidden=context.createCabinMotion({hidden:true},win),quietHidden=element();
 await hidden.change(quietHidden,()=>calls.push('hidden'));
 check(calls.at(-1)==='hidden'&&quietHidden.animations.length===0,'Background pages switch without an animation');
 const stalled=element();
 motion.change(stalled,()=>calls.push('stalled'),1);
 check(calls.at(-1)==='stalled'&&stalled.animations.length===1,'A stalled animation never blocks content');
 motion.cancel(stalled);
 const tableBody=Object.assign(element(),{tagName:'TBODY'});
 motion.enter(tableBody);
 check(tableBody.animations.length===0,'Table body groups skip WAAPI layer animations');
 console.log('MotionProbe: '+checks+' PASS, 0 FAIL');
}
main().catch(e=>{console.error(e);process.exitCode=1});

// Verify rapid navigation and reduced-motion behavior without a browser.
'use strict';
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const source=fs.readFileSync(require('path').resolve(__dirname,'../site_motion.js'),'utf8');
const context=vm.createContext({});vm.runInContext(source,context);
let checks=0;const check=(value,message)=>{assert(value,message);checks++};
function element(){const animations=[];return {animations,animate(frames,options){let done,fail;const animation={frames,options,finished:new Promise((yes,no)=>{done=yes;fail=no}),finish(){done()},cancel(){fail(new Error('cancelled'))}};animations.push(animation);return animation}}}
async function main(){
 const win={matchMedia:()=>({matches:false}),getComputedStyle:()=>({opacity:'1'})},el=element(),motion=context.createCabinMotion({},win),calls=[];
 const first=motion.change(el,()=>calls.push('old'));check(calls.length===0,'Wait for fade out');
 const second=motion.change(el,()=>calls.push('new'));el.animations[1].finish();await first;await second;
 check(calls.join(',')==='new','Rapid navigation renders only newest route');
 check(el.animations[2].options.duration===240,'Content enters gently');el.animations[2].finish();
 const reduced=context.createCabinMotion({},{...win,matchMedia:()=>({matches:true})}),quiet=element();await reduced.change(quiet,()=>calls.push('reduced'));
 check(calls.at(-1)==='reduced'&&quiet.animations.length===0,'Reduced motion is immediate');
 const legacy=context.createCabinMotion({},win);await legacy.change({},()=>calls.push('legacy'));check(calls.at(-1)==='legacy','Older browser still switches pages');
 console.log('MotionProbe: '+checks+' PASS, 0 FAIL');
}
main().catch(e=>{console.error(e);process.exitCode=1});

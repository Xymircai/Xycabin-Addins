// Deterministic timers and same-origin invalidations, without credentials.
const assert=require("node:assert/strict"),vm=require("node:vm"),fs=require("node:fs"),path=require("node:path");
const source=fs.readFileSync(path.join(__dirname,"../site_session.js"),"utf8").replace(/\r\n/g,"\n");
assert(fs.readFileSync(process.argv[2],"utf8").replace(/\r\n/g,"\n").includes(source));
const create=vm.runInNewContext(source+"\ncreateCabinSession");
const events={},calls=[],timers=new Map();
let channel,n=0,reloads=0,left=0,music=0,request;
const user={id:1,is_admin:false,is_superuser:false,permissions:[]};
const addEventListener=(key,fn)=>{events[key]=fn};
const doc={documentElement:{dataset:{page:"welcome"}},hidden:false,addEventListener};
const win={addEventListener,location:{reload(){reloads++}},
 BroadcastChannel:class{constructor(){channel=this}},
 setTimeout(fn,ms){timers.set(++n,{fn,ms});return n},clearTimeout(id){timers.delete(id)}};
const api={getUser:()=>user,request:url=>{calls.push(url);return request()}};
function timer(ms){
 assert.equal(timers.size,1);
 const t=timers.get(n);assert.equal(t.ms,ms);timers.delete(n);return t.fn();
}
async function main(){
 const applied=[];
 const brand={version:0,saving:false,apply(kind){this.version++;applied.push(kind)}};
 create(doc,win,api,()=>left++,()=>music++,brand);
 assert.equal(calls.length,0);
 request=async()=>({user,music_defaults:{},brand_icon:"axis"});
 await timer(30000);
 assert.deepEqual(applied,["axis"]);
 assert.equal(calls[0],"/api/auth/session/?music=1");assert.equal(music,1);
 doc.hidden=true;events.visibilitychange();assert.equal(timers.size,0);
 await channel.onmessage();assert.equal(calls.length,1);
 doc.hidden=false;events.visibilitychange();await new Promise(setImmediate);
 assert.equal(music,2);
 doc.documentElement.dataset.page="admin";
 request=async()=>{throw Error("offline")};
 events.hashchange();await new Promise(setImmediate);assert.equal(reloads,0);
 let finish;
 request=()=>new Promise(resolve=>{finish=resolve});
 const inFlight=timer(10000),count=calls.length;
 await channel.onmessage();events["cabin-auth-stale"]();assert.equal(calls.length,count);
 brand.apply("prism"); // Another tab saved while the first request was pending.
 request=async()=>({user,brand_icon:"prism"});finish({user,brand_icon:"axis"});await inFlight;await new Promise(setImmediate);
 assert.deepEqual(applied,["axis","axis","prism","prism"]);
 brand.saving=true;
 request=async()=>({user,brand_icon:"ribbon"});
 await timer(10000);assert.equal(applied.at(-1),"prism");
 brand.saving=false;
 assert.equal(calls.length,count+2);
 request=async()=>({user:{...user,permissions:["review"]}});
 await timer(10000);assert.equal(reloads,1);assert.equal(left,1);
 console.log("SessionProbe: interval, music, hidden, resume, offline, concurrent events, stale brand response, changed grants PASS");
}
main().catch(error=>{console.error(error);process.exitCode=1});

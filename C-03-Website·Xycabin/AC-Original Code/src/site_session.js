// One monitor per signed-in page. Cross-tab signals never contain account data.
function createCabinSession(doc,win,api,leaveEditor,syncMusic,brand){
 "use strict";
 let timer,checking=false,pending=false,lastMusic=-Infinity;
 function schedule(){
  win.clearTimeout(timer);
  if(doc.hidden||!api.getUser())return;
  timer=win.setTimeout(check,doc.documentElement.dataset.projects!==undefined?5000:doc.documentElement.dataset.page==="admin"?10000:30000);
 }
 async function check(){
  const old=api.getUser();
  if(!old||doc.hidden)return;
  if(checking){pending=true;return}
  checking=true;
  const iconVersion=brand?.version;
  const music=syncMusic&&Date.now()-lastMusic>=30000;
  try{
   const data=await api.request("/api/auth/session/"+(music?"?music=1":""));
   const current=data.user;
   if(!current||old.id!==current.id||old.is_admin!==current.is_admin||
      old.is_superuser!==current.is_superuser||old.can_use_projects!==current.can_use_projects||
      JSON.stringify(old.permissions)!==JSON.stringify(current.permissions)){
    try{leaveEditor()}finally{win.location.reload()}
    return;
   }
   if(brand&&!brand.saving&&iconVersion===brand.version&&data.brand_icon)brand.apply(data.brand_icon);
   if(music&&data.music_defaults){
    syncMusic(data.music_defaults);
    lastMusic=Date.now();
   }
  }catch(error){
   // Offline or transient failure: retry on the next tick, never infer logout.
  }finally{
   checking=false;
   if(pending){pending=false;check()}else schedule();
  }
 }
 function resume(){
  win.clearTimeout(timer);
  if(!doc.hidden){lastMusic=-Infinity;check()}
 }
 doc.addEventListener("visibilitychange",resume);
 win.addEventListener("pageshow",event=>{if(event.persisted)resume()});
 win.addEventListener("hashchange",()=>{
  if(doc.documentElement.dataset.page==="admin"||doc.documentElement.dataset.projects!==undefined)check();
 });
 win.addEventListener("storage",event=>{if(event.key==="xy-music-revision")resume()});
 win.addEventListener("cabin-auth-stale",check);
 try{
  const channel=new win.BroadcastChannel("cabin-auth-change");
  channel.onmessage=check;
  win.addEventListener("pagehide",event=>{if(!event.persisted)channel.close()});
 }catch(error){/* The timer also works without cross-tab messaging. */}
 if(/^(?:#tools|#category\/tools)\/projects(?:\/|$)/.test(win.location?.hash||""))check();
 else schedule();
}

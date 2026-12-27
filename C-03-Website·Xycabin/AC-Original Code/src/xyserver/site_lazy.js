// Online only. All script URLs and integrity attributes come from this release.
const cabinFeatures=Object.create(null);
const cabinChunk = (() => {
 const {admin,food,travel,library,adminHash,foodHash,travelHash,libraryHash}=document.currentScript.dataset;
 const scripts={library:[library,libraryHash],admin:[admin,adminHash],food:[food,foodHash],travel:[travel,travelHash]};
 const pending=new Map();
 return function load(name){
  if(cabinFeatures[name])return Promise.resolve(cabinFeatures[name]);
  if(!pending.has(name)){
   const [src,integrity]=scripts[name];
   const request=new Promise((resolve,reject)=>{
    const script=document.createElement("script");
    script.src=src;
    script.integrity=integrity;
    script.onload=script.onerror=()=>{
     script.remove();
     if(cabinFeatures[name])resolve(cabinFeatures[name]);
     else reject(new Error("Unable to load "+name));
    };
    document.head.append(script);
   });
   pending.set(name,request.finally(()=>pending.delete(name)));
  }
  return pending.get(name);
 };
})();

function cabinChunkError(container,retry){
 const message=document.createElement("p");
 message.setAttribute("role","alert");
 message.textContent="暂时无法载入，请检查网络后重试。";
 const button=document.createElement("button");
 button.type="button";
 button.className="button";
 button.textContent="重试";
 button.onclick=retry;
 const link=document.createElement("a");
 link.href=cabinInlineURL();
 link.textContent="使用兼容模式重新打开";
 container.replaceChildren(message,button,link);
}

async function cabinDayTool(name,body,dialog,icon){
 body.textContent="正在载入…";
 try{
  const render=await cabinChunk(name);
  if(!body.isConnected||!dialog.open)return;
  body.replaceChildren();
  render(body,dialog,icon);
 }catch(error){
  console.error("Daybook module",name,error);
  if(body.isConnected&&dialog.open)cabinChunkError(body,()=>cabinDayTool(name,body,dialog,icon));
 }
}

// Preserve the last full route when an account refresh arrives during a load.
function createCabinLearning(...args){
 const gate=args[0].getElementById("learning-gate-text");
 let instance=null, pending=null;
 async function sync(...route){
  if(instance)return instance.sync(...route);
  if(!route[1]){pending=null;return}
  if(route.length===2&&pending)route=route.concat(pending.slice(2));
  pending=route;
  gate.textContent="正在载入资料库…";
  try{
   const module=await cabinChunk("library");
   if(pending!==route)return;
   instance=module.createCabinLearning(...args);
   pending=null;
   return instance.sync(...route);
  }catch(error){
   console.error("Library module",error);
   if(pending===route)cabinChunkError(gate,()=>sync(...route));
  }
 }
 return {sync};
}

// The admin invoice view shares the same implementation and network request.
function cabinInvoiceDesk(...args){
 return {async admin(container,...route){
  const token=container.ownerDocument.createElement("p");
  token.textContent="正在载入发票管理…";
  container.replaceChildren(token);
  try{
   const module=await cabinChunk("library");
   if(token.parentNode!==container)return;
   token.remove();
   return module.cabinInvoiceDesk(...args).admin(container,...route);
  }catch(error){
   if(token.parentNode===container)cabinChunkError(container,()=>cabinInvoiceDesk(...args).admin(container,...route));
  }
 }};
}

function createCabinAdmin(...args){
 const [,doc,,api]=args, root=doc.getElementById("admin-content");
 let instance=null, generation=0;
 function leaveRoute(){
  generation++;
  instance?.leaveRoute();
 }
 async function show(...route){
  if(!api.getUser()?.is_admin)return;
  if(instance)return instance.show(...route);
  const ticket=++generation;
  root.textContent="正在载入管理页面…";
  try{
   const mount=await cabinChunk("admin");
   if(ticket!==generation||doc.documentElement.dataset.page!=="admin"||!api.getUser()?.is_admin)return;
   root.replaceChildren();
   instance=mount(...args);
   return instance.show(...route);
  }catch(error){
   console.error("Admin module",error);
   if(ticket===generation)cabinChunkError(root,()=>show(...route));
  }
 }
 return {show,leaveRoute};
}

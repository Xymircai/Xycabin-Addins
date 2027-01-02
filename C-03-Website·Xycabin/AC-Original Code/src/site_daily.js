// The daybook only mounts for signed-in visitors.
function createCabinDaybook(api) {
 "use strict";
 const dock=document.createElement("aside"), dialog=document.createElement("dialog");
 dock.className="day-dock";
 dock.setAttribute("aria-label","今日小站");
 dialog.className="day-dialog";
 dialog.setAttribute("aria-labelledby","day-title");
 const icons={
  compass:'<circle cx="12" cy="12" r="10"/><path d="m16.5 7.5-3 6-6 3 3-6Z" fill="currentColor"/>',
  weather:'<circle cx="9" cy="9" r="4"/><path d="M9 1v2M1 9h2M3 3l1.5 1.5M15 3l-1.5 1.5M7 20a3.5 3.5 0 1 1 1-7 6 6 0 0 1 11 1 3 3 0 1 1 0 6Z"/>',
  fortune:'<path d="M10 3Q9 11 2 12q7 1 8 9 1-8 8-9-7-1-8-9ZM19 2v6m-3-3h6m-3 12v4m-2-2h4"/>',
  food:'<path d="M2 12h20q-1 8-10 8T2 12Zm7 10h6M5 9h13l4-6M9 9l12-7M4 3q-1.5 2 0 3m4-4Q6.5 4 8 6"/>',
  travel:'<circle cx="12" cy="12" r="10"/><ellipse cx="12" cy="12" rx="4.5" ry="10"/><path d="M2 12h20M4 6q8 3 16 0M4 18q8-3 16 0"/>',
  close:'<path d="m6 6 12 12M6 18 18 6"/>',back:'<path d="m14 5-7 7 7 7"/>',
  pin:'<circle cx="12" cy="10" r="2.7"/><path d="M12 22S4 15 4 10a8 8 0 1 1 16 0q0 5-8 12Z"/>',
  arrow:'<path d="M4 12h16m-6-6 6 6-6 6"/>'
 };
 function icon(name){return '<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">'+icons[name]+'</svg>'}
 function landscape(theme){

  const low=theme==="weather";
  return '<svg class="day-landscape" viewBox="0 0 440 132" preserveAspectRatio="xMaxYMid slice" aria-hidden="true"><circle cx="350" cy="55" r="47" fill="#ffefbe" opacity=".13"/><circle cx="350" cy="55" r="31" fill="#fff1cc"/>'+
   '<path d="M100 132 260 57 312 86 409 40 480 77V140Z" fill="#6e88bb" opacity=".44"/>'+
   '<path d="M0 125 130 95 196 112 272 70 355 110 430 68 455 80V140H0Z" fill="#213f72" opacity=".48"/>'+
   '<path d="M0 101Q100 124 176 110T302 113Q373 122 440 86V132H0" fill="#132f54" opacity=".59"/>'+
   (low?'<path d="M0 115H440V134H0" fill="#cfebef" opacity=".26"/><path stroke="#fff4c5" d="M328 117h46m-55 4h40m-36 4h49" opacity=".68"/>':'<g fill="white"><circle cx="250" cy="26" r="1.5"/><circle cx="309" cy="43" r="1"/><circle cx="400" cy="30" r="1.6"/><path d="m295 14 1.5 5 5 1.5-5 1.5-1.5 5-1.5-5-5-1.5 5-1.5Z"/></g>')+'</svg>';
 }
 const catalog={weather:["当地天气","七日天气与穿搭"],fortune:["模拟人生","我命由我不由天"],food:["酌味随心","200 道图文食谱"],travel:["云赴一城","探索 40 座城市"]};
 const periodNames={dawn:"清晨",day:"白天",dusk:"傍晚",night:"夜晚"};
 const sourceNames={device:"设备定位",ip:"IP 定位",city:"手动查询"};
 const WEATHER_CACHE_KEY="xy-cabin-weather-v3";
 const GEO_ASKED_KEY="xy-cabin-geo-asked";
 const wallpaperCache=new Map();
 dock.innerHTML='<button type="button" class="day-trigger" aria-expanded="false" aria-controls="day-menu">'+icon("compass")+'<span>今日小站</span></button>'+
  '<section hidden id="day-menu"><div class="day-banner">'+landscape("weather")+'<b></b><time></time><button type="button" aria-label="收起小站">'+icon("close")+'</button></div><div class="day-tiles">'+
  Object.entries(catalog).map(([k,v])=>'<button type="button" data-tool="'+k+'" aria-haspopup="dialog">'+icon(k)+'<strong>'+v[0]+'</strong><small>'+v[1]+'</small></button>').join("")+'</div></section>';
 document.body.append(dock,dialog);
 const welcomeView=document.getElementById("welcome-view");
 let returnFocus;
 let homeBadge=null;
 if(welcomeView){
  homeBadge=document.createElement("button");
  homeBadge.type="button";
  homeBadge.className="cabin-wx is-loading";
  homeBadge.setAttribute("aria-haspopup","dialog");
  homeBadge.setAttribute("aria-label","当地天气");
  homeBadge.innerHTML='<span class="cabin-wx-orb" aria-hidden="true"></span><span class="cabin-wx-text">正在定位当地天气…</span>';
  homeBadge.onclick=()=>open("weather");
 }
 const menu=dock.querySelector("section"),trigger=dock.querySelector(".day-trigger");
 // On phones the floating button would sit over the workbook controls.
 const compact=matchMedia("(max-width:600px)"),short=matchMedia("(max-height:540px)");
 const actions=document.querySelector(".top .header-actions");
 function placeDock(){
  const focused=(dock.contains(document.activeElement)||document.activeElement===homeBadge)&&document.activeElement;
  if(homeBadge){
   if(compact.matches)welcomeView.prepend(homeBadge);
   else document.body.insertBefore(homeBadge,dialog);
  }
  if((compact.matches||short.matches)&&actions)actions.prepend(dock);
  // Stick within the main content so the dock stops before the footer.
  else (document.getElementById("main")||document.body).append(dock);
  if(focused)focused.focus({preventScroll:true});
 }
 placeDock();
 compact.addEventListener("change",placeDock);
 short.addEventListener("change",placeDock);
 let tick=0, revision=0, city="",weather=null, lastMode="", zone, currentTool, manualWeather=false, syncWeatherDialog=null;
 function clock(){
  const now=new Date(),hour=now.getHours();
  menu.querySelector("b").textContent=hour<6?"夜深了":hour<12?"早上好":hour<14?"中午好":hour<18?"下午好":"晚上好";
  menu.querySelector("time").textContent=now.toLocaleString("zh-CN",{month:"long",day:"numeric",weekday:"short",hour:"2-digit",minute:"2-digit",hour12:false});
  const time=dialog.querySelector(".day-clock");
  if(time)time.textContent=now.toLocaleString("zh-CN",{timeZone:zone,month:"short",day:"numeric",hour:"2-digit",minute:"2-digit",second:"2-digit",hour12:false});
 }
 function timers(){
  clearInterval(tick);
  if(!document.hidden&&(!menu.hidden||dialog.open&&currentTool==="weather")){
   clock();tick=setInterval(clock,dialog.open?1000:15000);
  }
 }
 function panel(open){
  menu.hidden=!open;trigger.setAttribute("aria-expanded",String(open));timers();
 }
 trigger.onclick=()=>panel(menu.hidden);
 menu.querySelector("button").onclick=()=>{panel(false);trigger.focus()};
 document.addEventListener("visibilitychange",timers);
 function leaveDock(e){if(!menu.hidden&&!dock.contains(e.target))panel(false)}
 document.addEventListener("pointerdown",leaveDock);
 document.addEventListener("focusin",leaveDock);
 document.addEventListener("keydown",e=>{if(e.key==="Escape"&&!menu.hidden){panel(false);trigger.focus()}});
 window.addEventListener("hashchange",()=>{panel(false);if(dialog.open)dialog.close()});
 dialog.addEventListener("close",()=>{revision++;syncWeatherDialog=null;dialog.replaceChildren();dialog.oncancel=null;delete dialog.dataset.sky;delete dialog.dataset.night;delete dialog.dataset.period;delete dialog.dataset.weather;timers();if(document.documentElement.dataset.page==="welcome")(menu.hidden&&returnFocus||trigger).focus({preventScroll:true})});
 function dismiss(back=false){
  if(dialog.classList.contains("fortune-leave"))return;
  function done(){
   dialog.classList.remove("fortune-leave");
   if(!dialog.open)return;
   dialog.close();
   if(back)panel(true);
  }
  if(currentTool==="fortune"&&matchMedia("(prefers-reduced-motion:no-preference)").matches){
   dialog.classList.add("fortune-leave");
   setTimeout(done,150);
  }else done();
 }
 dialog.addEventListener("click",e=>{if(e.target===dialog)dismiss()});
 menu.querySelectorAll("[data-tool]").forEach(btn=>btn.onclick=()=>open(btn.dataset.tool));
 function open(tool){
  if(tool==="fortune"&&!api.getUser()){
   const source=document.activeElement;
   panel(false);window.cabinRequireLogin(source,()=>open(tool));return;
  }
  returnFocus=document.activeElement?.closest(".cabin-wx");
  panel(false);currentTool=tool;revision++;
  dialog.dataset.tool=tool;
  dialog.innerHTML='<div class="day-sheet"><header><button aria-label="返回小站" type="button">'+icon("back")+'</button><h2 id="day-title">'+catalog[tool][0]+'</h2><button type="button" aria-label="关闭">'+icon("close")+'</button></header><div class="day-body"></div></div>';
  dialog.querySelector("header button").onclick=()=>dismiss(true);
  dialog.querySelector("header button:last-child").onclick=()=>dismiss();
  dialog.showModal();
  ({weather:weatherView,fortune:fortuneView,food:foodView,travel:travelView})[tool](dialog.querySelector(".day-body"));
  timers();
 }
 function weatherName(code){
  if(code<=3)return ["晴","晴间多云","多云","阴"][code];
  if(code<=48)return "雾天";
  if(code>=95)return "雷暴";
  if(code>=71&&code<=77||code===85||code===86)return "降雪";
  if(code>=80)return "阵雨";
  return code<=57?"细雨":"有雨";
 }
 function weatherKind(code){
  if(code===0)return "clear";
  if(code<=2)return "cloudy";
  if(code===3)return "overcast";
  if(code<=48)return "fog";
  if(code>=95)return "storm";
  return (code>=71&&code<=77||code===85||code===86)?"snow":"rain";
 }
 function stampMinutes(stamp){
  if(typeof stamp!=="string"||!stamp.includes("T"))return null;
  const parts=stamp.split("T")[1].slice(0,5).split(":");
  if(parts.length!==2)return null;
  const h=Number(parts[0]),m=Number(parts[1]);
  return Number.isFinite(h)&&Number.isFinite(m)?h*60+m:null;
 }
 function localMinutes(tz){
  if(!tz)return null;
  try{
   const parts=new Intl.DateTimeFormat("en-GB",{timeZone:tz,hour:"2-digit",minute:"2-digit",hour12:false}).formatToParts(new Date());
   const h=Number(parts.find(p=>p.type==="hour")?.value),m=Number(parts.find(p=>p.type==="minute")?.value);
   if(Number.isFinite(h)&&Number.isFinite(m))return (h===24?0:h)*60+m;
  }catch(_){}
  return null;
 }
 function resolvePeriod(w){
  const rise=stampMinutes(w?.sunrise),set=stampMinutes(w?.sunset);
  const now=localMinutes(w?.timezone)??stampMinutes(w?.asof);
  if(now!=null&&rise!=null&&set!=null&&rise<set){
   const mid=(rise+set)/2;
   if(now>=rise-35&&now<Math.min(rise+75,mid))return "dawn";
   if(now>=Math.max(set-75,mid)&&now<=set+40)return "dusk";
   return now>=rise&&now<=set?"day":"night";
  }
  if(w?.period&&periodNames[w.period])return w.period;
  if(now!=null){
   if(now>=300&&now<480)return "dawn";
   if(now>=480&&now<1020)return w?.daylight===false?"night":"day";
   if(now>=1020&&now<1200)return "dusk";
   return "night";
  }
  return w?.daylight===false?"night":"day";
 }
 function outfit(w){
  const t=w.feels,d=w.days[0],wet=d.rain>=45||w.code>=51||d.code>=51;
  const layers=t<0?"羽绒服、保暖内搭和围巾":t<9?"厚外套叠穿毛衣，配长裤":t<16?"风衣或薄外套配针织衫":t<23?"长袖衬衫配轻便外套":t<29?"透气短袖和薄长裤":"浅色短袖、轻薄下装和遮阳帽";
  return layers+"。"+(wet?"带伞，选防滑防水的鞋。":"")+(w.wind>=24?"风较大，外层选防风面料。":"")+(d.high-d.low>=10?"昼夜温差大，早晚多带一层。":"");
 }
 function skyType(code,daylight){
  if(code===0)return daylight?"sun":"moon";
  if(code<=2)return daylight?"partly":"lunar";
  if(code<=48)return code===3?"overcast":"fog";
  if(code>=95)return "storm";
  return (code>=71&&code<=77||code===85||code===86)?"snow":"rain";
 }
 function symbol(code,daylight){
  const type=skyType(code,daylight);
  return '<span class="wx-icon wx-'+type+'" role="img" aria-label="'+weatherName(code)+'">'+
   '<i class="wx-orb"></i><i class="wx-cloud"></i><i class="wx-fall"></i></span>';
 }
 function wallpaperVariant(){
  return matchMedia("(max-aspect-ratio: 3/4) and (max-width: 1024px)").matches?"mobile":"hd";
 }
 function wallpaperUrl(period,kind){
  return "/media/weather-v3/"+period+"-"+kind+"-"+wallpaperVariant()+".webp";
 }
 function preloadWallpaperUrl(url,priority){
  const hit=wallpaperCache.get(url);
  if(hit&&hit.status==="ready")return Promise.resolve(url);
  if(hit&&hit.status==="loading")return hit.promise;
  if(wallpaperCache.size>12){
   const first=wallpaperCache.keys().next().value;
   if(first)wallpaperCache.delete(first);
  }
  const entry={url,status:"loading",img:null,promise:null};
  entry.promise=new Promise((resolve,reject)=>{
   const img=new Image();
   img.decoding="async";
   if(priority&&"fetchPriority" in img)img.fetchPriority=priority;
   entry.img=img;
   const finish=()=>{
    if(img.naturalWidth>0){entry.status="ready";resolve(url)}
    else{wallpaperCache.delete(url);reject(Error("empty"))}
   };
   const fail=()=>{wallpaperCache.delete(url);reject(Error("load"))};
   img.onload=()=>{
    if(typeof img.decode==="function")img.decode().then(finish,finish);
    else finish();
   };
   img.onerror=fail;
   img.src=url;
   if(img.complete&&img.naturalWidth>0){
    if(typeof img.decode==="function")img.decode().then(finish,finish);
    else finish();
   }
  });
  wallpaperCache.set(url,entry);
  return entry.promise;
 }
 function warmScene(w){
  if(!w)return;
  const url=wallpaperUrl(resolvePeriod(w),weatherKind(w.code));
  preloadWallpaperUrl(url,"low").catch(()=>{});
 }
 function shortPlace(loc){
  return String(loc||"").split(" · ")[0].trim()||"当前位置";
 }
 function updateHomeBadge(state,w){
  if(!homeBadge)return;
  homeBadge.classList.toggle("is-loading",state==="loading");
  homeBadge.classList.toggle("is-fallback",state==="fallback");
  if(state==="loading"){
   homeBadge.innerHTML='<span class="cabin-wx-orb" aria-hidden="true"></span><span class="cabin-wx-text">正在定位当地天气…</span>';
   homeBadge.title="正在根据位置或 IP 自动获取当地天气";
   homeBadge.setAttribute("aria-label","正在定位当地天气，点击查看详情");
   return;
  }
  if(state==="ready"&&w){
   const period=resolvePeriod(w),daylight=period!=="night",place=shortPlace(w.location),temp=Math.round(w.temp)+"°",desc=weatherName(w.code),pLabel=periodNames[period]||"";
   const srcLabel=sourceNames[w.source||lastMode]||"自动定位";
   homeBadge.dataset.period=period;
   homeBadge.dataset.weather=weatherKind(w.code);
   homeBadge.innerHTML=symbol(w.code,daylight)+'<span class="cabin-wx-loc"></span><span class="cabin-wx-sep" aria-hidden="true">·</span><strong class="cabin-wx-temp"></strong><span class="cabin-wx-desc"></span><span class="cabin-wx-period"></span>';
   homeBadge.querySelector(".cabin-wx-loc").textContent=place;
   homeBadge.querySelector(".cabin-wx-temp").textContent=temp;
   homeBadge.querySelector(".cabin-wx-desc").textContent=desc;
   homeBadge.querySelector(".cabin-wx-period").textContent=pLabel;
   homeBadge.title=w.location+" · "+temp+"（体感 "+Math.round(w.feels)+"°）· "+pLabel+" "+desc+" · "+srcLabel+" · 点击查看七日预报";
   homeBadge.setAttribute("aria-label",place+" "+temp+" "+desc+"，点击打开当地天气");
   return;
  }
  delete homeBadge.dataset.period;delete homeBadge.dataset.weather;
  homeBadge.innerHTML=symbol(1,true)+'<span class="cabin-wx-text">当地天气 · 点击定位</span>';
  homeBadge.title="点击查看当地天气或手动选择城市";
  homeBadge.setAttribute("aria-label","当地天气，点击查询城市或定位");
 }
 function saveWeatherCache(w,mode,savedCity){
  try{sessionStorage.setItem(WEATHER_CACHE_KEY,JSON.stringify({weather:w,mode,city:savedCity}))}catch(_){}
 }
 function readWeatherCache(){
  try{
   const raw=JSON.parse(sessionStorage.getItem(WEATHER_CACHE_KEY)||"null");
   if(raw?.weather&&Date.now()-raw.weather.loaded<900000&&raw.weather.hour===Math.floor(Date.now()/3600000))return raw;
  }catch(_){}
  return null;
 }
 function commitWeather(resp,mode,cityValue,isManual){
  if(!isManual&&manualWeather)return false;
  if(isManual)manualWeather=true;
  lastMode=mode;
  weather={...resp,source:resp.source||mode,loaded:Date.now(),hour:Math.floor(Date.now()/3600000)};
  city=mode==="city"?cityValue:(mode==="ip"||mode==="device"?shortPlace(weather.location):"");
  saveWeatherCache(weather,lastMode,city);
  updateHomeBadge("ready",weather);
  warmScene(weather);
  if(!isManual&&syncWeatherDialog&&dialog.open&&currentTool==="weather")syncWeatherDialog(weather);
  return true;
 }
 async function autoDetectWeather(){
  const cached=readWeatherCache();
  if(cached){
   weather=cached.weather;lastMode=cached.mode||"";city=cached.city||"";
   updateHomeBadge("ready",weather);
   warmScene(weather);
   return;
  }
  updateHomeBadge("loading");
  let resolved=false;
  const fetchIp=async()=>{
   try{
    const resp=await api.request("/api/daybook/weather/",{method:"POST",data:{mode:"ip"}});
    if(manualWeather||resolved)return false;
    resolved=true;
    return commitWeather(resp,"ip","",false);
   }catch(_){return false}
  };
  const fetchDevice=async(timeoutMs)=>{
   try{
    const pos=await new Promise((res,rej)=>navigator.geolocation.getCurrentPosition(res,rej,{timeout:timeoutMs,maximumAge:300000,enableHighAccuracy:false}));
    const lat=pos?.coords?.latitude,lon=pos?.coords?.longitude;
    if(!Number.isFinite(lat)||!Number.isFinite(lon))return false;
    const resp=await api.request("/api/daybook/weather/",{method:"POST",data:{mode:"device",lat:+lat.toFixed(2),lon:+lon.toFixed(2),resolve:true}});
    if(manualWeather)return false;
    resolved=true;
    return commitWeather(resp,"device","",false);
   }catch(_){return false}
  };
  const canGeo=!!(window.isSecureContext&&navigator.geolocation);
  let permState="prompt";
  if(canGeo&&navigator.permissions?.query){
   try{permState=(await navigator.permissions.query({name:"geolocation"})).state}catch(_){}
  }
  if(canGeo&&permState==="granted"){
   const ok=await fetchDevice(6500);
   if(!ok&&!manualWeather){
    const ipOk=await fetchIp();
    if(!ipOk&&!manualWeather&&!weather)updateHomeBadge("fallback");
   }
   return;
  }
  if(!canGeo||permState==="denied"){
   const ipOk=await fetchIp();
   if(!ipOk&&!manualWeather&&!weather)updateHomeBadge("fallback");
   return;
  }
  // Permission is "prompt": populate immediately via IP while gently trying device location once per session.
  const ipTask=fetchIp();
  let geoTask=Promise.resolve(false);
  let asked=false;
  try{asked=sessionStorage.getItem(GEO_ASKED_KEY)==="1"}catch(_){}
  if(!asked){
   try{sessionStorage.setItem(GEO_ASKED_KEY,"1")}catch(_){}
   geoTask=fetchDevice(9000);
  }
  const [ipOk,geoOk]=await Promise.all([ipTask,geoTask]);
  if(!ipOk&&!geoOk&&!manualWeather&&!weather)updateHomeBadge("fallback");
 }
 async function devicePosition(checkActive,status){
  if(!window.isSecureContext)throw Error("请在 HTTPS 网站上使用设备定位");
  if(!navigator.geolocation)throw Error("浏览器不支持设备定位，可改用 IP 定位");
  const policy=document.permissionsPolicy||document.featurePolicy;
  if(policy?.allowsFeature&&!policy.allowsFeature("geolocation"))throw Error("当前页面不允许定位，请在浏览器新窗口打开网站");
  function attempt(opts){
   return new Promise((resolve,reject)=>navigator.geolocation.getCurrentPosition(resolve,reject,opts));
  }
  try{
   try{return await attempt({timeout:11000,maximumAge:180000,enableHighAccuracy:false})}
   catch(error){
    if(!checkActive()||![2,3].includes(error.code))throw error;
    status.textContent="正在重试定位，也可改用 IP 或城市查询。";
    return await attempt({timeout:18000,maximumAge:0,enableHighAccuracy:true});
   }
  }catch(error){
   if(error.code===1||error.name==="SecurityError")throw Error("定位权限被拒绝。请允许地址栏的网站位置权限，并打开系统定位。");
   if(error.code===3)throw Error("定位超时，请稍后重试或改用 IP 定位。");
   throw Error("设备没有返回位置，请检查系统定位服务或改用 IP 定位。");
  }
 }
 // Dynamic anime weather atmosphere layered over the period x weather artwork.
 function paintWeather(fx,kind,period){
  const motion=matchMedia("(prefers-reduced-motion: reduce)");
  const storm=kind==="storm",snow=kind==="snow",rain=kind==="rain",fog=kind==="fog",clear=kind==="clear",cloudy=kind==="cloudy";
  const night=period==="night",dusk=period==="dusk",dawn=period==="dawn";
  const canvas=document.createElement("canvas"),ctx=canvas.getContext("2d");
  let frame=0,last=0,elapsed=0,width=0,height=0,drops=[],lights=[],mists=[],bolt,meteor=null;
  function lightning(){
   const mobile=width<820,x=width*.79,y=height*(mobile?.04:.14);
   const length=mobile?height*.12:Math.min(height*.46,width*.36);
   const path=new Path2D();
   function branch(sx,sy,dx,dy,level){
    const steps=level?16:54;
    let offset=0;
    path.moveTo(sx,sy);
    for(let i=1;i<=steps;i++){
     offset=offset*.86+(Math.random()-.5)*dy*.042;
     const u=sx+dx*i/steps+offset,v=sy+dy*i/steps;
     path.lineTo(u,v);
     if(!level&&i%12===0){
      branch(u,v,dy*(Math.random()>.5?.16:-.13),dy*(.11+Math.random()*.15),1);
      path.moveTo(u,v);
     }
    }
   }
   branch(x,y,length*(Math.random()-.5)*.26,length,0);
   const radius=Math.max(12,length*.85);
   const sky=ctx.createRadialGradient(x,y,0,x,y,radius);
   sky.addColorStop(0,dusk?"#f0d8ffbb":"#d3e4ffbb");sky.addColorStop(1,"#9fbfff00");
   return {path,sky};
  }
  function thunder(t){
   const phase=t%11;
   if(phase>2.4){bolt=null;return}
   if(!bolt)bolt=lightning();
   const pulse=Math.pow(Math.sin(Math.PI*phase/2.4),3);
   ctx.save();
   ctx.globalAlpha=.68*pulse;
   ctx.fillStyle=bolt.sky;ctx.fillRect(0,0,width,height);
   ctx.strokeStyle="#f4f8ff";ctx.lineWidth=1.5;
   ctx.shadowColor=dusk?"#d4a8ff":"#99c8ff";ctx.shadowBlur=10;
   ctx.stroke(bolt.path);ctx.restore();
  }
  function resize(){
   width=fx.clientWidth;height=fx.clientHeight;
   if(!width||!height)return;
   const ratio=Math.min(devicePixelRatio||1,1.35,Math.sqrt(1350000/(width*height)));
   canvas.width=Math.round(width*ratio);canvas.height=Math.round(height*ratio);
   ctx.setTransform(canvas.width/width,0,0,canvas.height/height,0,0);
   bolt=null;
   const density=Math.min(1.6,Math.max(.55,width/1400));
   function seeds(n){
    return Array.from({length:Math.round(n*density)},()=>({
     x:Math.random(),y:Math.random(),z:Math.random(),angle:6.28*Math.random()
    }));
   }
   drops=seeds(storm?340:rain?220:snow?145:0);
   lights=seeds(night&&(clear||cloudy)?135:clear||cloudy?72:rain?44:kind==="overcast"?26:0);
   mists=seeds(fog?18:0);
  }
  function precipitation(t){
   for(const p of drops){
    const depth=p.z*p.z;
    const speed=snow?26+88*depth:(storm?920:640)*(1+depth);
    const fall=(p.y*(height+80)+speed*t)%(height+80);
    const wind=snow?28*Math.sin(t*.78+p.angle)+t*12:-fall*(storm?.38:.16);
    const x=((p.x*width+wind)%width+width)%width,y=fall-40;
    ctx.globalAlpha=(snow?.36:.18)+depth*.44;
    ctx.beginPath();
    if(snow){
     const radius=1.1+depth*3.8;
     if(depth>.7){
      for(let arm=0;arm<6;arm++){
       const a=arm*Math.PI/3+p.angle+t*.55;
       ctx.moveTo(x,y);ctx.lineTo(x+radius*Math.cos(a),y+radius*Math.sin(a));
      }
      ctx.lineWidth=1.4;ctx.stroke();
     }else{
      ctx.arc(x,y,radius,0,Math.PI*2);ctx.fill();
     }
    }else{
     const length=11+depth*25;
     ctx.lineWidth=.65+depth*.95;
     ctx.moveTo(x,y);ctx.lineTo(x-length*(storm?.38:.16),y+length);ctx.stroke();
    }
   }
  }
  function drawFog(t){
   for(const m of mists){
    const speed=12+m.z*22;
    const x=((m.x*(width+520)+t*speed)%(width+520))-260;
    const y=height*(.32+m.y*.54)+Math.sin(t*.35+m.angle)*10;
    const rx=150+m.z*220,ry=36+m.z*52;
    const g=ctx.createRadialGradient(x,y,0,x,y,rx);
    const col=night?"155,184,218":dusk?"232,196,192":dawn?"244,226,232":"236,246,250";
    g.addColorStop(0,"rgba("+col+","+(.11+m.z*.08)+")");
    g.addColorStop(1,"rgba("+col+",0)");
    ctx.save();
    ctx.translate(x,y);ctx.scale(1,ry/rx);ctx.translate(-x,-y);
    ctx.fillStyle=g;ctx.beginPath();ctx.arc(x,y,rx,0,Math.PI*2);ctx.fill();
    ctx.restore();
   }
  }
  function atmosphere(t){
   if(night&&(clear||cloudy)){
    // Shooting star every ~13s on clear nights
    if(clear){
     const cycle=t%13;
     if(cycle<.9){
      if(!meteor)meteor={x:.18+Math.random()*.55,y:.06+Math.random()*.18};
      const prog=cycle/.9;
      const sx=meteor.x*width+prog*width*.18,sy=meteor.y*height+prog*height*.12;
      const tail=68*(1-Math.abs(prog-.5)*1.4);
      const grad=ctx.createLinearGradient(sx,sy,sx-tail*1.3,sy-tail*.85);
      grad.addColorStop(0,"rgba(255,255,255,"+(.85*Math.sin(Math.PI*prog))+")");
      grad.addColorStop(1,"rgba(180,220,255,0)");
      ctx.save();ctx.strokeStyle=grad;ctx.lineWidth=1.8;ctx.beginPath();ctx.moveTo(sx,sy);ctx.lineTo(sx-tail*1.3,sy-tail*.85);ctx.stroke();ctx.restore();
     }else meteor=null;
    }
    for(const p of lights){
     const phase=t*(.7+p.z)+p.angle;
     if(p.y<.42){
      ctx.globalAlpha=(.35+.52*Math.sin(phase))*(clear?1:.55);
      ctx.fillStyle="#d8ecff";
      ctx.beginPath();ctx.arc(p.x*width,p.y*height,.55+p.z*1.15,0,Math.PI*2);ctx.fill();
     }else if(p.y>.64&&p.z>.58){
      // Warm anime fireflies & cabin light glints near shoreline
      const fxPos=((p.x*width+Math.sin(t*.45+p.angle)*18)%width+width)%width;
      const fyPos=p.y*height+Math.cos(t*.6+p.angle)*10;
      ctx.globalAlpha=(.22+.48*Math.pow(Math.max(0,Math.sin(phase*.9)),2));
      ctx.fillStyle="#ffe18c";
      ctx.beginPath();ctx.arc(fxPos,fyPos,1.1+p.z*1.4,0,Math.PI*2);ctx.fill();
     }
    }
    return;
   }
   for(const p of lights){
    const phase=t*(.55+p.z*.8)+p.angle;
    if(rain){
     const age=phase%1,x=width*(.06+.88*p.x),y=height*(.66+.30*p.y);
     ctx.globalAlpha=(1-age)*.46;ctx.lineWidth=1;
     ctx.beginPath();ctx.ellipse(x,y,1.5+age*15,age*2.8,0,0,Math.PI*2);ctx.stroke();
    }else{
     // Drifting sunlit / twilight / dawn anime motes & water glints
     const x=((p.x*width+Math.sin(t*.3+p.angle)*26+t*6)%width+width)%width;
     const y=((p.y*height-t*(4+p.z*8))%height+height)%height;
     if(p.y>.68&&p.z>.5){
      ctx.globalAlpha=Math.pow(Math.max(0,Math.cos(phase)),4)*.55;
      ctx.fillRect(x,p.y*height,2+8*p.z,1.3);
     }else{
      ctx.globalAlpha=(.14+.30*Math.sin(phase)*Math.sin(phase))*(clear?1:.65);
      ctx.beginPath();ctx.arc(x,y,.9+p.z*1.8,0,Math.PI*2);ctx.fill();
     }
    }
   }
  }
  function draw(now){
   frame=0;
   if(!dialog.open||!fx.isConnected||document.hidden||motion.matches)return;
   const delta=now-last;
   if(delta>=(rain||storm?32:44)){
    elapsed+=Math.min(delta,75)/1000;last=now;
    ctx.clearRect(0,0,width,height);
    ctx.fillStyle=dusk?"#ffe2b0":dawn?"#ffe9e4":night?"#d6ecff":"#fffef4";
    ctx.strokeStyle=snow?(dusk?"#fff0f4":"#fff"):dusk?"#f0d6e4":dawn?"#eadde8":"#d7eaff";
    if(storm)thunder(elapsed);
    if(fog)drawFog(elapsed);
    if(drops.length)precipitation(elapsed);
    if(lights.length)atmosphere(elapsed);
   }
   frame=requestAnimationFrame(draw);
  }
  function stop(){
   cancelAnimationFrame(frame);frame=0;
   if(observer)observer.disconnect();
   canvas.remove();
  }
  const observer=ctx&&window.ResizeObserver?new ResizeObserver(resize):null;
  function sync(){
   stop();
   fx.classList.toggle("wx-paused",document.hidden);
   if(!observer||motion.matches||document.hidden||!dialog.open)return;
   fx.append(canvas);observer.observe(fx);frame=requestAnimationFrame(draw);
  }
  motion.addEventListener("change",sync);
  document.addEventListener("visibilitychange",sync);
  sync();
  return ()=>{
   stop();
   motion.removeEventListener("change",sync);
   document.removeEventListener("visibilitychange",sync);
  };
 }


 function weatherView(body){
  const sheet=body.closest(".day-sheet");
  body.innerHTML='<div class="wx-start"><div>'+symbol(1,true)+'</div><h3>今天，穿什么？</h3><time class="day-clock"></time></div>'+
   '<div class="wx-picker"><form class="day-search"><input aria-label="天气城市" placeholder="输入城市，如合肥" maxlength="45" required><button class="day-primary">查询天气</button></form>'+
   '<div class="day-pair"><button type="button" data-locate="ip" title="按公网 IP 自动估计城市">'+icon("pin")+' IP 定位</button><button type="button" data-locate="device" title="授权后使用近似坐标">'+icon("compass")+' 设备定位</button></div></div>'+
   '<p class="wx-status" role="status"></p><div class="day-forecast"></div>'+
   '<div class="wx-credit"><a href="https://open-meteo.com/" target="_blank" rel="noreferrer">Open-Meteo</a> · <a href="https://www.geonames.org/" target="_blank" rel="noreferrer">GeoNames</a></div>';
  const form=body.querySelector("form"),input=form.querySelector("input"),status=body.querySelector("[role=status]"),result=body.querySelector(".day-forecast");
  const picker=body.querySelector(".wx-picker"),intro=body.querySelector(".wx-start"),time=intro.querySelector("time");
  const fx=document.createElement("div");
  fx.className="wx-fx";fx.setAttribute("aria-hidden","true");dialog.prepend(fx);
  input.value=city;
  let stopEffects,effectTimer=0,sceneToken=0;
  dialog.addEventListener("close",()=>{clearTimeout(effectTimer);stopEffects?.();sceneToken++},{once:true});
  function setScene(w){
   const period=resolvePeriod(w),kind=weatherKind(w.code),daylight=period!=="night";
   const label=skyType(w.code,daylight),sceneKey=period+"-"+kind;
   dialog.dataset.sky=label;dialog.dataset.night=String(!daylight);
   dialog.dataset.period=period;dialog.dataset.weather=kind;
   if(fx.dataset.scene===sceneKey)return;
   const token=++sceneToken;
   clearTimeout(effectTimer);
   stopEffects?.();stopEffects=null;
   fx.dataset.scene=sceneKey;fx.dataset.period=period;fx.dataset.weather=kind;
   let light=fx.querySelector(".wx-light");
   if(!light){
    light=document.createElement("div");
    light.className="wx-light";
    fx.append(light);
   }
   const primaryUrl=wallpaperUrl(period,kind);
   const legacyScene=kind==="clear"?(period==="night"?"night":"sun"):kind==="cloudy"||kind==="overcast"?(period==="night"?"night":"cloud"):kind;
   const fallbacks=[
    primaryUrl,
    "/media/weather-v2/"+legacyScene+"-"+(wallpaperVariant()==="mobile"?"mobile":"hd")+".webp",
    "/media/daily-v1/"+(legacyScene==="fog"?"cloud":legacyScene==="storm"?"rain":legacyScene)+".webp"
   ];
   const mountPhoto=(url,instant)=>{
    if(token!==sceneToken||!fx.isConnected)return;
    const prevPhotos=[...fx.querySelectorAll(".wx-photo")];
    const img=new Image();
    img.className="wx-photo"+(instant?" is-ready":"");
    img.alt="";img.decoding=instant?"sync":"async";img.src=url;
    fx.insertBefore(img,light);
    if(instant){
     prevPhotos.forEach(p=>p.remove());
    }else{
     requestAnimationFrame(()=>requestAnimationFrame(()=>{
      if(token!==sceneToken)return;
      img.classList.add("is-ready");
      setTimeout(()=>prevPhotos.forEach(p=>p.remove()),420);
     }));
    }
   };
   const cached=wallpaperCache.get(primaryUrl);
   if(cached&&cached.status==="ready"){
    mountPhoto(primaryUrl,true);
   }else{
    (async()=>{
     for(const candidate of fallbacks){
      try{
       const readyUrl=await preloadWallpaperUrl(candidate,"high");
       mountPhoto(readyUrl,false);
       return;
      }catch(_){}
     }
    })();
   }
   // Defer canvas particle startup slightly so the dialog opening stays 60fps.
   effectTimer=setTimeout(()=>{
    if(token!==sceneToken||!dialog.open||!fx.isConnected)return;
    const stop=paintWeather(fx,kind,period);
    stopEffects=()=>stop();
   },140);
  }
  function show(w){
   const today=w.days[0],degree=v=>Math.round(v)+"°",rain=v=>v==null?"—":v+"%";
   const period=resolvePeriod(w),daylight=period!=="night",pName=periodNames[period]||"";
   picker.hidden=true;intro.hidden=true;sheet.scrollTop=0;
   zone=w.timezone;setScene(w);
   result.innerHTML='<div class="wx-place"><button class="wx-switch" aria-label="切换城市"><span></span> ▾</button>'+
    '<button class="wx-refresh" aria-label="刷新天气" title="刷新天气">↻</button><span class="wx-stamp"></span></div>'+
    '<div class="wx-now"><strong></strong><span></span>'+symbol(w.code,daylight)+'<div><b></b><span></span></div></div>'+
    '<div class="wx-hours" tabindex="0" aria-label="逐小时预报"></div><div class="wx-divider"><span>未来六天</span>'+
    '<button type="button" aria-pressed="false">降水概率</button></div>'+
    '<div class="day-days"></div><div class="wx-outfit"><b>穿搭</b><span></span></div>';
   const q=sel=>result.querySelector(sel),place=q(".wx-switch");
   place.querySelector("span").textContent=w.location;
   place.onclick=()=>{picker.hidden=!picker.hidden;if(!picker.hidden){input.focus();input.select();sheet.scrollTop=0}};
   q(".wx-stamp").append(time);clock();
   q(".wx-refresh").onclick=()=>query(lastMode||w.source||"ip",true);
   q(".wx-now strong").textContent=degree(w.temp);
   q(".wx-now>span").textContent="体感 "+degree(w.feels);
   q(".wx-now b").textContent=(pName?pName+" · ":"")+weatherName(w.code);
   q(".wx-now div span").textContent=degree(today.low)+" / "+degree(today.high);
   q(".wx-outfit span").textContent=outfit(w);
   const hourly=q(".wx-hours");
   hourly.hidden=!w.hours.length;
   hourly.onwheel=e=>{
    const max=hourly.scrollWidth-hourly.clientWidth;
    if(Math.abs(e.deltaX)>=Math.abs(e.deltaY)||e.deltaY>0&&hourly.scrollLeft>=max-1||e.deltaY<0&&hourly.scrollLeft<=1)return;
    e.preventDefault();
    hourly.scrollBy({left:Math.sign(e.deltaY)*hourly.clientWidth/5,behavior:"instant"});
   };
   hourly.onkeydown=e=>{
    if(!["ArrowRight","ArrowLeft"].includes(e.key))return;
    e.preventDefault();hourly.scrollBy({left:(e.key==="ArrowRight"?1:-1)*hourly.clientWidth/5,behavior:"instant"});
   };
   for(const h of w.hours){
    const unit=document.createElement("div");
    unit.innerHTML="<span></span>"+symbol(h.code,h.daylight)+"<strong></strong><small></small>";
    unit.firstChild.textContent=Number(h.time.slice(11,13))+"时";
    unit.querySelector("strong").textContent=degree(h.temp);
    unit.querySelector("small").textContent=rain(h.rain);
    q(".wx-hours").append(unit);
   }
   if(w.days.length!==7)q(".wx-divider span").textContent="天气预报";
   const low=Math.min(...w.days.map(d=>d.low)),high=Math.max(...w.days.map(d=>d.high)),range=Math.max(1,high-low);
   w.days.slice(1).forEach((d,i)=>{
    const line=document.createElement("div");
    line.innerHTML="<span></span>"+symbol(d.code,true)+"<span></span><span class='wx-cold'></span><div><i></i></div><b></b>";
    line.firstChild.textContent=i?new Date(d.date+"T12:00:00Z").toLocaleString("zh-CN",{weekday:"short",timeZone:"UTC"}):"明天";
    line.children[2].textContent=weatherName(d.code);line.children[2].dataset.prob=rain(d.rain);
    line.children[3].textContent=degree(d.low);line.lastChild.textContent=degree(d.high);
    const bar=line.children[4].firstElementChild;
    bar.style.left=(d.low-low)/range*100+"%";bar.style.width=Math.max(2,(d.high-d.low)/range*100)+"%";
    q(".day-days").append(line);
   });
   q(".wx-divider button").onclick=function(){
    const on=this.getAttribute("aria-pressed")!=="true";
    this.setAttribute("aria-pressed",String(on));this.textContent=on?"天气概览":"降水概率";
    [...q(".day-days").children].forEach((item,i)=>item.children[2].textContent=on?item.children[2].dataset.prob:weatherName(w.days[i+1].code));
   };
   const details=[];
   if(w.asof)details.push("预报更新 "+w.asof.replace("T"," "));
   if(w.wind!=null)details.push(w.wind+" km/h");
   body.querySelector(".wx-credit").firstChild.title=details.join(" · ");
  }
  syncWeatherDialog=(w)=>{
   if(!result.children.length){input.value=city;status.textContent="";show(w)}
  };
  if(weather&&Date.now()-weather.loaded<900000&&weather.hour===Math.floor(Date.now()/3600000))show(weather);else zone=undefined;
  async function query(mode,refresh=false){
   const ticket=++revision;
   const buttons=body.querySelectorAll("button");
   buttons.forEach(b=>b.disabled=mode!=="device"||b.dataset.locate==="device"||b.classList.contains("wx-refresh"));
   status.textContent=mode==="device"?"正在获取设备位置…":"正在查询天气…";
   try{
    const data={mode};
    if(mode==="city")data.city=refresh?city:input.value.trim();
    if(mode==="device"){
     const pos=await devicePosition(()=>ticket===revision&&dialog.open,status);
     if(!Number.isFinite(pos.coords?.latitude)||!Number.isFinite(pos.coords?.longitude))throw Error("未取得有效坐标，请改用 IP 定位或选择城市。");
     data.lat=+pos.coords.latitude.toFixed(2);data.lon=+pos.coords.longitude.toFixed(2);data.resolve=true;
    }
    if(ticket!==revision||!dialog.open)return;
    buttons.forEach(b=>b.disabled=true);
    status.textContent="正在查询天气…";
    const response=await api.request("/api/daybook/weather/",{method:"POST",data});
    if(ticket!==revision||!dialog.open)return;
    commitWeather(response,mode,data.city||"",true);
    input.value=city;
    status.textContent="";show(weather);
   }catch(err){
    if(ticket!==revision)return;
    picker.hidden=false;status.textContent=err.message+(result.children.length?" 下方为上次预报。":"");
   }finally{if(ticket===revision)buttons.forEach(b=>b.disabled=false)}
  }
  form.onsubmit=e=>{e.preventDefault();query("city")};
  body.querySelectorAll("[data-locate]").forEach(b=>b.onclick=()=>query(b.dataset.locate));
 }
 // Wait for the first authenticated home visit, including guest-to-login transitions.
 const weatherStart=new MutationObserver(startHomeWeather);
 function startHomeWeather(){
  if(!api.getUser()||document.documentElement.dataset.page!=="welcome")return;
  weatherStart.disconnect();
  autoDetectWeather();
 }
 weatherStart.observe(document.documentElement,{attributes:true,attributeFilter:["data-page","data-role"]});
 startHomeWeather();

 function fortuneView(body){
  dialog.oncancel=e=>{e.preventDefault();dismiss()};
  openCabinFortune(api,dialog,body,todayView);
 }

 function todayView(body,settings={}){
  body.innerHTML='<div class="day-banner">'+landscape("fortune")+'<small>每日手记</small><b>模拟人生</b></div><p role="status">正在读取…</p><div class="day-reading"></div>';
  const status=body.querySelector("[role=status]"),area=body.querySelector(".day-reading"),banner=body.querySelector(".day-banner");
  function edit(profile){
   const has=!!profile;
   area.innerHTML='<form><div class="day-birth-reel"><label for="day-birthday-trigger">公历生日与时间</label><div id="day-birthday-reel"></div></div>'+
    '<details class="day-extra"><summary>补充信息 <small>选填 · 或直接填写八字</small></summary>'+
    '<label>直接填写八字<input type="text" autocomplete="off" maxlength="20" placeholder="年柱 月柱 日柱 时柱"></label><small>直接填八字可不填生日与出生时间。</small></details>'+
    '<small>加密存入账号，默认仅用于模拟人生。周运和月运需另行开启，可修改或删除。</small><button class="day-primary">保存并查看</button></form>';
   const form=area.querySelector("form"),pillars=form.querySelector(".day-extra input[type=text]");
   const reelHost=form.querySelector("#day-birthday-reel");
   const reel=createCabinDateReel(document,window,{
    triggerId:"day-birthday-trigger",
    placeholder:"点击选择公历生日与时间",
    includeTimeDefault:true,
    initialDate:has?profile.birthday:"",
    initialTime:has?profile.time:""
   });
   reelHost.replaceChildren(reel.element);
   if(!has&&!status.textContent)status.textContent="填写生日即可查看模拟人生。";
   if(has){
    pillars.value=profile.pillars;
    form.querySelector("details").open=!!pillars.value;
   }
   form.onsubmit=e=>{
    e.preventDefault();
    const picked=reel.getValue(),manual=pillars.value.trim();
    if(picked.time&&manual){status.textContent="出生时间和八字任选一项即可";return}
    if(!picked.birthday&&!manual){status.textContent="请填写生日或直接补充八字";return}
    if(form.reportValidity())request("POST",{birthday:picked.birthday,time:picked.time,pillars:manual});
   };
   if(has){
    const back=document.createElement("button");back.textContent="取消修改";back.type="button";
    back.onclick=()=>request("GET");form.append(back);
   }
  }
  async function request(method,data,editing=false){
   const ticket=++revision;
   area.querySelectorAll("button").forEach(b=>b.disabled=true);
   status.textContent="正在读取…";
   try{
    const value=await api.request("/api/daybook/reading/?offset="+(-new Date().getTimezoneOffset())+(editing?"&edit=1":""),{method,data});
    if(ticket!==revision||!body.isConnected)return;
    status.textContent="";
    if(method==="POST"&&settings.saved){settings.saved();return}
    if(value.profile){edit(value.profile);return}
    if(!value.configured){
     banner.querySelector("small").textContent="每日手记";
     banner.querySelector("b").textContent="模拟人生";
     if(value.reset)status.textContent="原记录无法读取，请重新填写";
     if(method==="DELETE")status.textContent="运势资料已删除";
     edit(false);return;
    }
    banner.querySelector("small").textContent=value.date+" · "+value.day+"日 · "+value.mode+"推算 · 日主属"+value.element;
    banner.querySelector("b").textContent=value.title;
    area.innerHTML='<div class="ft-grid"><div class="ft-focus ft-today"><strong></strong><p></p><div class="ft-today-meta" role="group" aria-label="今日推算依据"><button type="button" data-basis="mode"></button><button type="button" data-basis="day"></button><button type="button" data-basis="element"></button></div><p class="ft-today-detail" role="status" aria-live="polite"></p><div class="ft-today-orbit" role="group" aria-label="今日节奏"><button type="button" data-step="0">起</button><button type="button" data-step="1">承</button><button type="button" data-step="2">合</button><b>✧</b></div></div><div class="ft-aside"><section class="ft-card ft-color-card"><small>今日色彩</small><div class="ft-color-line"><i></i><b></b></div><p></p></section><section class="ft-card ft-task-card"><small>一件小事</small><b></b><button type="button" class="ft-task-toggle" aria-pressed="false">做完再点亮</button></section><section class="ft-card ft-note-card"><small>今日小记</small><p></p></section></div></div><div class="day-pair"><button>补充或修改资料</button><button>删除记录</button></div>';
    area.querySelector("strong").textContent="宜 · "+value.focus;
    area.querySelector("p").textContent=value.advice;
    var basis=area.querySelectorAll(".ft-today-meta button"),detail=area.querySelector(".ft-today-detail");
    var basisCopy={mode:value.mode+"推算",day:value.day+"日",element:"日主属"+value.element};
    var basisDetail={mode:"按"+value.mode+"推算今日气势。",day:"今日干支为"+value.day+"日。",element:"日主属"+value.element+"，今日节奏以"+value.element+"为主。"};
    var orbit=area.querySelectorAll(".ft-today-orbit button"),orbitDetail=["先做一个小动作，让今天启动起来。","把注意力放在眼前这一节，不急着扩展。","收尾并记下今天完成的一小步。"];
    orbit.forEach(function(button){button.setAttribute("aria-pressed","false")});
    function choose(group,button,message){
     group.forEach(function(item){item.setAttribute("aria-pressed",String(item===button))});
     detail.textContent=message;
    }
    basis.forEach(function(button){
     var key=button.dataset.basis;button.textContent=basisCopy[key];
     button.addEventListener("click",function(){choose(basis,button,basisDetail[key])});
    });
    orbit.forEach(function(button){
     button.addEventListener("click",function(){choose(orbit,button,orbitDetail[Number(button.dataset.step)])});
    });
    choose(basis,basis[0],basisDetail.mode);
    var colors={"竹青":{color:"#4f9a72",note:"清爽、生长，适合把事情理顺。"},"琥珀":{color:"#c98a1e",note:"温暖、聚焦，适合把注意力收回来。"},"雾蓝":{color:"#6f8fb3",note:"安静、观察，适合先想清楚再行动。"},"月白":{color:"#c9d6e6",note:"留白、柔和，适合给今天留一点呼吸。"},"绛红":{color:"#d0525f",note:"热烈、行动，适合把想法落到现实。"},"松绿":{color:"#4f9a6a",note:"稳定、舒展，适合一步一步推进。"},"暮紫":{color:"#9a7bc8",note:"沉静、想象，适合整理情绪与灵感。"}};
    var colorInfo=colors[value.color]||{color:"var(--ft-accent)",note:"今天适合把一个小想法变成行动。"};
    var colorCard=area.querySelector(".ft-color-card"),colorName=colorCard.querySelector("b"),swatch=colorCard.querySelector("i");
    colorName.textContent=value.color;colorName.style.color=colorInfo.color;swatch.style.background=colorInfo.color;colorCard.querySelector("p").textContent=colorInfo.note;
    var taskCard=area.querySelector(".ft-task-card"),taskToggle=taskCard.querySelector(".ft-task-toggle");
    taskCard.querySelector("b").textContent=value.small;
    taskToggle.addEventListener("click",function(){
     var done=this.getAttribute("aria-pressed")==="true";
     this.setAttribute("aria-pressed",String(!done));this.textContent=done?"做完再点亮":"已点亮";taskCard.classList.toggle("done",!done);
    });
    area.querySelector(".ft-note-card p").textContent="把「"+value.focus+"」放进今天的一个小动作里。";
    var actions=area.querySelectorAll(".day-pair button");
    actions[0].onclick=()=>request("GET",undefined,true);
    actions[1].onclick=()=>{if(confirm("删除本账号保存的生日及运势补充资料？再次使用时需重新填写。"))request("DELETE")};
   }catch(err){
    status.textContent=err.message;
    area.querySelectorAll("button").forEach(b=>b.disabled=false);
    if(!area.children.length){
     const retry=document.createElement("button");retry.textContent="重试";retry.onclick=()=>request("GET");area.append(retry);
    }
   }
  }
  request("GET",undefined,settings.edit===true);
 }
 const dishes=`
000|江南家常|龙井虾仁|20|虾仁250克、龙井茶2克、蛋清半个、淀粉1茶匙、盐2克、油1汤匙|龙井用60毫升温热水冲开，留茶汤和嫩叶。/虾仁擦干，拌蛋清、淀粉和盐，静置8分钟。/中火滑炒至卷曲，加两汤匙茶汤和少许茶叶，炒至虾仁通体不透明。|茶汤最后放，久煮会发涩。
001|江南家常|葱油拌面|15|细面200克、小葱4根、生抽2汤匙、老抽半茶匙、糖1茶匙、油3汤匙|小葱擦干切段，葱白与葱绿分开。/冷油下葱白，小火煎2分钟，加葱绿熬至金黄。离火拌入酱油和糖。/另锅煮熟面条，沥干后趁热拌葱油汁。|葱段刚变褐就捞出，余温还会继续加热。
002|江南家常|毛豆烧茄子|25|长茄子2根、毛豆仁120克、蒜3瓣、生抽1汤匙、糖半茶匙、油2汤匙|毛豆煮熟沥干，茄子切条，蒜切末。/热锅加油，中火将茄子两面煎软。/加蒜末、毛豆、调料和半碗水，小火焖5分钟后收汁。|茄子煎软后再加水，容易入味。
003|江南家常|徽州一品锅|75|鸡腿肉350克、熟蛋饺6只、冬笋100克、豆腐200克、姜3片、盐3克、高汤700毫升|鸡腿切块焯水，冬笋焯熟切片，豆腐切厚片。/砂锅垫笋片，铺鸡块和姜，加汤煮开后小火炖35分钟。/码豆腐和蛋饺再煨15分钟，确认鸡肉熟透后调盐。|分层码放，沿锅边添汤，少翻动以保持完整。
004|江南家常|糖醋小排|50|小排400克、姜4片、香醋3汤匙、生抽2汤匙、冰糖20克、油1汤匙|小排冷水下锅，煮开撇沫，捞出沥干。/煎香姜和排骨，加生抽、冰糖、两汤匙醋和没过排骨的热水。/小火焖35分钟至熟软，转中火收汁，沿锅边补余醋。|汁浓时不停翻动，避免糖糊底。
005|江南家常|番茄炒蛋|12|番茄2个、鸡蛋3个、小葱1根、盐2克、糖半茶匙、油2汤匙|番茄切块，鸡蛋加少许盐打散。/热油中火炒蛋至成块盛出。/余油炒番茄加盐糖，出汁后倒回鸡蛋翻炒至完全凝固，撒葱。|选熟透的番茄，汁水不足时加两勺水。
006|江南家常|清炒虾皮丝瓜|15|丝瓜2根、干虾皮10克、蒜2瓣、油1汤匙、盐少许|丝瓜去皮切滚刀块，虾皮洗净沥水。/小火煸香蒜片和虾皮，转大火下丝瓜。/加两汤匙热水，盖锅焖2分钟，炒软后尝味加盐。|虾皮本身有咸味，最后再决定盐量。
007|江南家常|香菇蒸鸡腿|35|去骨鸡腿300克、鲜香菇5朵、姜3片、生抽1汤匙、淀粉1茶匙、油1茶匙|鸡腿切成小块，加姜丝、生抽、淀粉和油拌匀，冷藏腌10分钟。/香菇切片垫盘，鸡块均匀铺一层。/水开后大火蒸18至22分钟，检查最厚处熟透后出锅。|鸡块别堆得太厚，中心温度应达到74°C。
008|香辣过瘾|麻婆豆腐|20|嫩豆腐350克、牛肉末80克、豆瓣酱1汤匙、蒜2瓣、淀粉1茶匙、花椒粉少许、油1汤匙|豆腐切方块，热水焯1分钟，淀粉加水调开。/油热炒熟肉末，加蒜末和豆瓣酱炒出红油。/加水150毫升和豆腐，小火煨5分钟，分次勾芡撒花椒粉。|用锅铲背面轻推，豆腐不易碎。
009|香辣过瘾|辣椒炒肉|18|青辣椒200克、猪里脊200克、豆豉1汤匙、蒜3瓣、生抽1汤匙、油2汤匙|肉切薄片拌生抽，辣椒去蒂斜切。/干锅炒辣椒至起皮，暂时盛出。/热油炒肉片至熟透，加蒜和豆豉炒香，回锅辣椒大火翻匀。|辣椒干煸前擦去表面水分。
010|香辣过瘾|酸辣粉|20|红薯粉150克、熟花生25克、青菜4棵、陈醋2汤匙、生抽2汤匙、辣油1汤匙、热汤600毫升|红薯粉按包装泡软，花生压碎。/分碗放醋、生抽、辣油，冲入热汤。/粉条煮至无硬芯，青菜烫熟，捞入汤碗撒花生。|粉条粗细不同，按包装调整浸泡时间。
011|香辣过瘾|干锅花菜|20|花菜350克、五花肉100克、干辣椒3个、蒜3瓣、生抽1汤匙、盐1克|花菜掰小朵焯水1分钟后沥干，五花肉切薄片。/小火煸熟五花肉，放蒜和辣椒炒香。/转大火下花菜、生抽和盐，炒至边缘金黄。|花菜沥干，避免炒成炖菜。
012|香辣过瘾|宫保鸡丁|25|鸡胸肉250克、熟花生40克、葱1根、干辣椒4个、生抽和醋各1汤匙、糖2茶匙、淀粉2茶匙、油2汤匙|鸡肉切小丁，用一半淀粉和少量水抓匀。/糖、醋、生抽、余淀粉加两勺水调汁，热油炒鸡丁至熟透。/下葱段与辣椒煸香，倒汁收浓，关火拌入花生。|花生最后放才能保留脆感，鸡肉中心需达到74°C。
013|香辣过瘾|蒜香水煮鱼片|25|无刺鱼片300克、豆芽150克、豆瓣酱1汤匙、蒜4瓣、辣椒粉1茶匙、淀粉1茶匙、油2汤匙|鱼片裹薄芡，豆芽焯熟垫碗底。/用一半油炒香豆瓣酱和蒜末，倒500毫升水煮开。/逐片下鱼煮至熟透，浇入碗中，撒辣椒粉，淋余下热油。|轻推鱼片防粘连，鱼肉应不透明且容易分片。
014|香辣过瘾|泡椒藕丁|15|莲藕300克、泡椒5个、泡椒水1汤匙、蒜2瓣、糖1茶匙、油1汤匙|莲藕去皮切丁，冲掉淀粉，泡椒切碎。/沸水焯藕丁2分钟，捞起沥干。/油锅煸香泡椒和蒜末，加入藕丁、泡椒水和糖快炒均匀。|选脆藕，泡椒水分次放，避免过咸。
015|香辣过瘾|剁椒蒸金针菇|15|金针菇300克、剁椒1汤匙、蒜末1汤匙、葱1根、生抽2茶匙、油1汤匙|切去根部，把金针菇分小束洗净铺盘。/油锅炒香蒜末和剁椒，均匀铺到菇上。/水开后大火蒸10分钟至全熟，淋生抽撒葱花。|尽量平铺，让中心也能蒸透。
016|粉面主食|番茄牛腩面|85|牛腩350克、番茄3个、面条200克、姜3片、生抽2汤匙、油1汤匙、盐2克|牛腩切块焯水，番茄切碎。/热油炒姜和番茄至出汁，加牛腩、生抽及热水900毫升，焖约1小时至软烂。/另锅煮熟面条，分碗浇牛腩汤，调盐。|汤量减少时补热水，面条分开煮更清爽。
017|粉面主食|扬州炒饭|15|熟米饭400克、鸡蛋2个、虾仁80克、青豆50克、葱1根、油2汤匙、盐2克|青豆煮熟，虾仁切丁，鸡蛋打散。/热油炒熟虾仁和青豆，倒入蛋液炒散。/倒入米饭压散炒透，加盐和葱花翻匀。|冷藏米饭需彻底加热，勿用室温久放的剩饭。
018|粉面主食|鸡丝凉面|25|面条200克、熟鸡胸150克、黄瓜半根、芝麻酱2汤匙、生抽1汤匙、醋1汤匙、香油1茶匙|熟鸡胸撕丝，黄瓜洗净切丝。/芝麻酱加凉开水分次调开，拌入生抽和醋。/面条煮熟用凉开水过凉，拌香油，铺鸡丝黄瓜，淋酱。|面条沥干再加酱，做好尽快吃。
019|粉面主食|鲜肉小馄饨|35|馄饨皮30张、猪肉馅180克、姜末1茶匙、生抽1汤匙、紫菜5克、葱1根、盐1克|肉馅加姜末、生抽和两勺水，顺一个方向搅至上劲。/皮中央放少许肉馅，捏紧收口。/沸水分批下锅，煮至馅心熟透，盛入放有紫菜、盐和葱花的汤碗。|肉馅不宜过多，浮起后还要检查中心已熟。
020|粉面主食|香菇鸡肉焖饭|45|大米180克、鸡腿肉200克、香菇4朵、胡萝卜半根、生抽1汤匙、油1汤匙|米洗净，鸡腿肉切小块，香菇胡萝卜切丁。/油锅炒熟鸡肉，加蔬菜和生抽炒香。/米放电饭煲按刻度加水，铺上炒料，正常煮饭后焖5分钟拌匀。|炒料有汤汁时相应减少加水量。
021|粉面主食|雪菜肉丝面|20|面条200克、猪肉丝120克、雪菜80克、姜2片、淀粉1茶匙、油1汤匙、清汤700毫升|雪菜洗净切碎，肉丝加淀粉和少许水抓匀。/油锅下姜丝和肉丝炒熟，放雪菜炒香。/倒入清汤煮开，加入面条煮至无硬芯。|雪菜咸度不同，先尝汤再调味。
022|粉面主食|韭菜鸡蛋饼|15|面粉120克、鸡蛋2个、韭菜80克、盐2克、水160毫升、油1汤匙|面粉加水搅至无颗粒，打入鸡蛋拌匀。/韭菜切碎，和盐一起加入面糊。/平底锅刷油，薄薄铺开面糊，煎至两面金黄且内部完全凝固。|面糊分批摊薄，小火煎更均匀。
023|粉面主食|南瓜排骨焖饭|55|大米180克、小排250克、南瓜180克、姜2片、生抽1汤匙、油1汤匙|排骨焯水后与姜片煎香，加生抽和水炖20分钟。/南瓜切大块，米洗净放电饭煲。/倒入排骨和汤汁，补水至刻度，铺南瓜煮饭，焖熟拌匀。|选小块排骨，出锅确认贴骨处已熟。
024|清爽素食|荷塘小炒|20|莲藕150克、荷兰豆100克、鲜木耳60克、胡萝卜半根、油1汤匙、盐2克、淀粉1茶匙|藕和胡萝卜切片，荷兰豆去筋，木耳撕小片。/木耳和荷兰豆先煮熟，藕片胡萝卜焯水。/热油大火翻炒全部蔬菜，调盐，淋入水淀粉。|荷兰豆要充分加热，保持鲜绿即可。
025|清爽素食|菌菇豆腐煲|25|老豆腐300克、香菇5朵、白玉菇100克、姜片2片、生抽1汤匙、油2汤匙|豆腐切厚片，菌菇切去根部。/热油将豆腐煎黄盛出，余油炒香姜和菌菇。/放回豆腐，加生抽和水200毫升，焖10分钟至熟透。|先煎豆腐，焖煮后也不易散。
026|清爽素食|地三鲜|30|土豆1个、茄子1根、青椒1个、蒜3瓣、生抽2汤匙、淀粉1茶匙、油3汤匙|蔬菜切滚刀块，土豆煮至八成熟。/土豆和茄子分开煎软，盛出备用。/煸香蒜末和青椒，倒回其余食材，加生抽与水淀粉焖炒至熟。|土豆别切太大，煎前把水分擦干。
027|清爽素食|南瓜小米粥|35|南瓜250克、小米80克、去核红枣4颗、水900毫升|南瓜去皮切小丁，小米淘洗。/水开倒小米，转小火煮15分钟。/加入南瓜和红枣再煮15分钟，轻轻压碎部分南瓜。|锅盖留缝，隔几分钟搅动一次防粘。
028|清爽素食|蒜蓉油麦菜|10|油麦菜350克、蒜5瓣、油1汤匙、盐2克、生抽1茶匙|油麦菜洗净切段，蒜切细末。/热油下半份蒜，先炒菜梗再放菜叶。/菜叶变软后调盐和生抽，加余蒜翻匀出锅。|菜叶沥干后快炒，减少出水。
029|清爽素食|红烧冬瓜|20|冬瓜450克、香菇3朵、姜2片、生抽1汤匙、老抽半茶匙、油1汤匙|冬瓜去皮切厚块，切面浅划十字，香菇切片。/煎香冬瓜和姜片，放香菇翻炒。/倒酱油和水150毫升，焖10分钟至透亮，收汁。|划刀别切穿，方便吸汁又能保持形状。
030|清爽素食|凉拌黄瓜腐竹|15|泡发腐竹160克、黄瓜1根、蒜3瓣、米醋1汤匙、生抽1汤匙、香油1茶匙|泡好的腐竹切段，煮熟后沥水放凉。/黄瓜洗净拍开切段，蒜捣成泥。/调料和蒜泥拌匀，浇入腐竹与黄瓜翻拌。|干腐竹需提前冷藏泡发，计时从泡好开始。
031|清爽素食|松仁玉米|12|甜玉米粒250克、胡萝卜半根、豌豆50克、熟松仁20克、油1汤匙、盐1克|胡萝卜切成玉米粒大小，豌豆先煮熟。/热油中火炒胡萝卜，加入玉米和豌豆炒熟。/用盐调味，关火后撒松仁拌匀。|松仁最后加，避免受潮变软。
032|异国风味|泰式菠萝炒饭|15|熟米饭400克、菠萝120克、虾仁100克、咖喱粉1茶匙、油1汤匙、盐2克|菠萝切小丁沥干，虾仁擦干。/热油炒熟虾仁，加入米饭边炒边压散。/撒咖喱粉与盐，全部炒热后拌入菠萝丁。|菠萝别炒太久，果汁过多会让米饭发黏。
033|异国风味|罗勒番茄意面|25|意面180克、番茄3个、蒜3瓣、罗勒叶8片、橄榄油2汤匙、盐3克|沸水加盐按包装时间煮面，留半杯面汤。/橄榄油炒香蒜末，放番茄丁煮成浓酱。/加面条、少许面汤翻拌收汁，关火拌入罗勒。|面汤有盐，最后尝味。
034|异国风味|日式咖喱饭|30|熟米饭400克、土豆1个、胡萝卜1根、洋葱半个、咖喱块40克、油1汤匙|蔬菜切小块，洋葱炒至透明。/下土豆和胡萝卜，加水400毫升煮约15分钟至软。/关火放咖喱块搅化，小火煮浓后配热米饭。|咖喱块易粘底，加热时不断搅动。
035|异国风味|越南春卷|20|米纸8张、熟虾仁120克、细米粉80克、生菜4片、黄瓜半根、薄荷8片、甜辣酱2汤匙|米粉煮熟放凉，蔬菜洗净切丝，熟虾对半切。/米纸逐张沾温水铺开，摆虾、薄荷、米粉和蔬菜。/向内折起两侧，卷紧，搭配甜辣酱。|米纸稍微软化就能卷，泡太久容易破。
036|异国风味|韩式泡菜饼|18|泡菜150克、中筋面粉100克、洋葱半个、泡菜汁2汤匙、水90毫升、油2汤匙|泡菜和洋葱切细丝。/面粉、泡菜汁和水拌匀，放入菜丝。/热锅刷油，分两次摊薄，中小火煎至两面酥脆、内部熟透。|等边缘定型再翻面。
037|异国风味|西班牙土豆蛋饼|30|土豆250克、鸡蛋4个、洋葱半个、橄榄油2汤匙、盐2克|土豆切薄片，洋葱切丝，小火煎至土豆熟软。/鸡蛋加盐打散，拌入稍放凉的土豆洋葱。/倒回不粘锅小火盖盖，翻面煎至蛋液完全凝固。|利用平盘辅助翻面，注意热油。
038|异国风味|蒜香黄油虾|15|去壳虾250克、黄油20克、蒜4瓣、柠檬半个、盐1克、黑胡椒少许|虾仁擦干，撒盐和胡椒，蒜切碎。/融化一半黄油，虾仁平铺煎至两面变色。/放余下黄油和蒜末，翻炒至虾肉不透明，关火挤柠檬汁。|黄油易焦，蒜末在后段小火炒香。
039|异国风味|墨西哥豆泥卷|20|玉米饼4张、罐装熟红腰豆180克、熟玉米80克、番茄1个、牛油果1个、柠檬半个、盐2克|熟豆沥干加热后压泥，加盐调味。/番茄和牛油果切丁，拌玉米和柠檬汁。/饼皮加热，抹豆泥，铺上蔬菜丁卷紧。|使用已经煮熟的罐装豆，馅料控干再卷。
040|甜品小吃|杨枝甘露|30|芒果2个、西米50克、椰奶200毫升、西柚半个|西米沸水下锅，煮到剩小白芯后焖透，用凉开水冲凉。/芒果一半切丁，一半和椰奶打成泥。/混合西米与芒果泥，放芒果丁和剥好的西柚粒。|西米不提前浸泡，白芯消失再捞。
041|甜品小吃|酒酿圆子|12|小圆子150克、酒酿150克、干桂花少许、水450毫升、冰糖10克|锅中水烧开，倒入小圆子轻推。/按包装时间煮至中心熟透，加入冰糖。/倒入酒酿重新煮开，撒桂花。|酒酿含酒精，需避酒时改用红豆汤。
042|甜品小吃|红糖糍粑|15|糍粑200克、红糖35克、熟黄豆粉20克、油2汤匙、水50毫升|糍粑切成粗条，表面吸干水分。/平底锅放油，小火煎到四面微黄，内部软糯。/另锅红糖加水熬浓，淋在糍粑上再撒黄豆粉。|糖浆稍稠就停火，注意内部烫口。
043|甜品小吃|芋圆仙草|15|速冻芋圆180克、仙草冻200克、牛奶250毫升、熟蜜豆40克|仙草冻切丁，分入两碗。/芋圆按包装时间煮熟，过凉开水。/芋圆铺在仙草上，加入蜜豆和牛奶。|芋圆现煮口感更好，冷藏过久会变硬。
044|甜品小吃|牛奶炖蛋|20|鸡蛋2个、牛奶200毫升、糖15克|鸡蛋加糖轻轻搅散，倒入常温牛奶。/过筛两次，分入耐热碗，盖上小碟。/蒸锅水开后中小火蒸12至15分钟，中心完全凝固后取出。|火太大易出现蜂窝，深碗适当延长时间。
045|甜品小吃|焦糖香蕉吐司|10|吐司2片、香蕉1根、黄油15克、红糖10克、肉桂粉少许|吐司小火烤脆，香蕉切厚片。/平底锅融化黄油，加糖拌匀。/放香蕉片，两面稍煎，连糖浆铺上吐司，撒少许肉桂。|选有硬度的香蕉，翻面一次即可。
046|甜品小吃|桂花红豆沙|20|熟红豆300克、水300毫升、冰糖20克、糖桂花2茶匙|取一半熟红豆压成泥，另一半保留颗粒。/混合加水煮开，转小火搅煮12分钟。/加冰糖化开，盛碗后淋糖桂花。|从熟红豆开始计时，浓稠后勤搅动。
047|甜品小吃|酸奶水果杯|8|原味酸奶300克、草莓100克、香蕉1根、即食燕麦40克、熟坚果20克|水果洗净沥干，去蒂切块，熟坚果切碎。/玻璃杯底铺即食燕麦，加一层酸奶。/交替放水果和酸奶，最后撒坚果。|水果沥干后再放，坚果可换成烤椰片。
048|暖汤炖煮|冬瓜虾皮汤|18|冬瓜350克、干虾皮15克、姜2片、葱1根、水650毫升、油1茶匙|冬瓜去皮切薄片，虾皮洗净。/热油小火炒香姜片和虾皮，加水烧开。/放冬瓜中火煮8至10分钟，至边缘透明，撒葱花。|虾皮有咸味，先尝后调。
049|暖汤炖煮|玉米排骨汤|70|排骨350克、甜玉米1根、胡萝卜1根、姜3片、水1升、盐3克|排骨冷水焯过洗净，玉米、胡萝卜切块。/排骨和姜加水烧开，撇沫，小火炖35分钟。/加入玉米和胡萝卜再炖25分钟，熟软后加盐。|小火保持微沸，汤更清亮。
050|暖汤炖煮|紫菜蛋花汤|10|干紫菜6克、鸡蛋2个、葱1根、香油1茶匙、盐2克、水650毫升|紫菜撕碎，鸡蛋搅散。/水开后放入紫菜煮2分钟，轻轻搅出旋涡。/细流倒入蛋液，等蛋花完全凝固后调盐，撒葱淋香油。|倒蛋液时关小火，等定型再搅。
051|暖汤炖煮|奶油蘑菇汤|25|口蘑250克、洋葱半个、黄油20克、面粉15克、牛奶250毫升、水300毫升、盐2克|黄油融化，放洋葱碎和蘑菇片炒软。/撒面粉小火炒匀，分次加水搅至顺滑。/倒入牛奶小火煮10分钟，调盐后盛出。|牛奶下锅后保持微沸，勤搅防糊。
052|暖汤炖煮|萝卜牛肉汤|80|牛腱350克、白萝卜300克、姜4片、香菜1根、水1升、盐3克|牛腱切小块焯水，白萝卜切滚刀块。/牛肉和姜加水煮沸，转小火炖50分钟。/加萝卜煮约20分钟至牛肉软烂，调盐撒香菜。|萝卜后放，避免久炖散碎。
053|暖汤炖煮|番茄豆腐汤|15|番茄2个、嫩豆腐250克、葱1根、盐2克、油1汤匙、水550毫升|番茄切小丁，豆腐切小方块。/油热下番茄和少许盐炒出红汁。/加水煮开，轻推入豆腐，小火煮6分钟，撒葱花。|用勺背推开豆腐，别用力搅。
054|暖汤炖煮|白菜粉丝煲|20|白菜350克、粉丝60克、鲜香菇4朵、蒜2瓣、生抽1汤匙、油1汤匙、水400毫升|粉丝按包装泡软，白菜梗和叶分开，香菇切片。/热油炒蒜和香菇，放菜梗炒软。/加水与生抽煮开，放菜叶和粉丝焖至全熟。|粉丝吸汤快，出锅前留点汤汁。
055|暖汤炖煮|山药鸡汤|55|鸡腿2只、山药250克、红枣4颗、姜3片、水900毫升、盐3克|鸡腿切块焯水后冲净，山药去皮切段。/姜片和鸡块加水煮沸，转小火炖30分钟。/放山药和红枣再炖15分钟，鸡肉熟透后调盐。|处理生山药可戴手套，鸡肉中心达到74°C再盛出。
056|家常小炒|可乐鸡翅|35|鸡中翅8只、可乐250毫升、生抽1汤匙、姜4片|翅中两面划刀，焯水后擦干。/皮朝下煎出油，加入姜片、生抽和可乐。/加盖小火焖20分钟至全熟，开盖翻动收汁。|选含糖可乐，最后几分钟勤翻防焦。
057|煎烤风味|蒜香鸡腿|35|去骨鸡腿2只、蒜5瓣、生抽1汤匙、蜂蜜1茶匙、油1茶匙|鸡腿厚处划开，用蒜末、生抽腌15分钟。/抹掉蒜末，鸡皮向下中小火煎8分钟。/翻面加少量水焖至熟透，刷蜂蜜煎至上色。|先把鸡腿厚处片薄，受热更均匀。
058|异国风味|咖喱土豆鸡|35|鸡腿肉280克、土豆2个、咖喱块40克、洋葱半个、油1汤匙、水350毫升|鸡腿肉和土豆切块，洋葱切丝。/炒软洋葱，下鸡块煎黄，加土豆和水焖18分钟。/关火化开咖喱块，再小火搅煮至鸡肉熟透。|咖喱块含盐，出锅前再尝咸淡。
059|江南家常|葱油手撕鸡|40|鸡腿2只、香葱6根、姜4片、盐3克、油2汤匙|鸡腿抹盐，放姜片和两根葱。/水开后蒸25分钟以上至熟透，稍凉后撕条。/剩余葱切段，小火熬葱油，拌入鸡丝及少量蒸汁。|葱段变浅褐色就关火。
060|家常小炒|黄焖鸡|45|鸡腿肉350克、香菇5朵、土豆1个、青椒1个、黄豆酱1汤匙、姜3片、油1汤匙|鸡块与姜煎香，土豆切滚刀块。/下黄豆酱、香菇和土豆，加水至食材一半。/盖锅焖25分钟至熟透，放青椒炒至断生。|中途翻动，避免土豆粘底。
061|香辣过瘾|辣子鸡|30|鸡腿肉300克、干辣椒15克、花椒2克、生抽1汤匙、淀粉1汤匙、油3汤匙|鸡肉切小丁，用生抽和淀粉抓匀。/中火分批煎至熟透、外壳干香，盛出。/余油小火煸香花椒和辣椒，倒回鸡丁炒匀。|炒辣椒时保持通风。
062|煎烤风味|照烧鸡排|25|去骨鸡腿2只、生抽2汤匙、黄酒1汤匙、蜂蜜1汤匙、水60毫升|鸡腿抹干，鸡皮向下煎至金黄。/翻面，倒入混匀的调味汁，加盖小火焖至全熟。/开盖收汁，切条浇汁。|汁能挂勺时即可关火。
063|家常小炒|青椒炒鸡丝|20|鸡胸肉220克、青椒2个、蒜2瓣、生抽1汤匙、淀粉1茶匙、油2汤匙|鸡胸横纹切丝，加生抽、淀粉拌匀。/热油滑炒鸡丝至熟，盛起。/蒜片爆香，放青椒丝炒软，鸡丝回锅翻匀。|鸡丝尽量切得粗细一致。
064|家常小炒|腰果鸡丁|20|鸡腿肉250克、熟腰果50克、黄瓜半根、胡萝卜半根、生抽1汤匙、淀粉1茶匙、油1汤匙|鸡肉切丁用生抽和淀粉拌匀，蔬菜切丁。/先炒胡萝卜，再加鸡丁炒熟。/加黄瓜翻炒半分钟，关火拌入腰果。|腰果最后放，口感更脆。
065|香辣过瘾|口水鸡|45|鸡腿2只、姜4片、辣椒油2汤匙、香醋1汤匙、生抽1汤匙、花生碎20克、蒜3瓣|鸡腿加姜冷水入锅，微沸煮约30分钟至熟透。/盛进干净盘中放凉切块。/辣油、醋、蒜泥和生抽调汁，浇上后撒花生。|可用少量煮熟的鸡汤稀释料汁。
066|暖汤炖煮|香菇炖鸡|55|带骨鸡块400克、鲜香菇8朵、姜4片、红枣4颗、水900毫升、盐3克|鸡块焯水，香菇去蒂切半。/鸡块、姜、红枣加水烧开转小火炖25分钟。/下香菇续炖20分钟至鸡肉全熟，放盐。|若用干香菇，提前在冰箱里泡发。
067|粉面主食|鸡肉滑蛋饭|20|去骨鸡腿200克、鸡蛋3个、洋葱半个、熟米饭2碗、生抽2汤匙、糖1茶匙、水120毫升|水、生抽和糖煮开，放洋葱丝。/下薄鸡片，加盖焖煮至鸡肉熟透。/淋入蛋液，小火盖焖至完全凝固，铺在饭上。|蛋液分两次倒入更有层次。
068|煎烤风味|黑椒鸡胸肉|25|鸡胸肉2小块、黑胡椒1茶匙、盐2克、橄榄油1汤匙|鸡胸剖成约1厘米厚片，抹盐和胡椒静置10分钟。/锅中加油，中火两面煎至金黄。/加两勺水盖焖至中心熟透，静置后切片。|切片前静置两分钟，汁水更足。
069|煎烤风味|柠檬烤鸡翅|45|鸡中翅8只、柠檬1个、蒜3瓣、生抽1汤匙、油1茶匙|鸡翅划刀，挤半个柠檬汁，加蒜末和生抽腌15分钟。/剩余柠檬切片铺盘，摆鸡翅刷油。/预热200℃烤约25分钟，中途翻面，烤至熟透。|柠檬片去籽可减轻苦味。
070|家常小炒|板栗烧鸡|40|鸡腿肉300克、熟栗仁150克、生抽2汤匙、姜4片、糖1茶匙、油1汤匙|用姜片爆锅，下鸡块煎黄。/加生抽、糖和250毫升水，盖焖20分钟。/放栗仁再煮10分钟至鸡肉熟透，收汁。|熟栗仁不要频繁翻动。
071|家常小炒|芦笋炒鸡片|18|鸡胸肉200克、芦笋200克、姜2片、盐2克、淀粉1茶匙、油1汤匙|鸡胸切片拌淀粉和一半盐。/芦笋削去老皮切段，焯水40秒。/姜片炝锅，下鸡片炒熟后加芦笋和剩余盐快炒。|笋尖可以比笋茎晚些下锅。
072|家常小炒|葱爆羊肉|15|羊腿肉片250克、大葱2根、姜2片、生抽1汤匙、香醋1茶匙、油2汤匙|葱白斜切大片，羊肉擦干。/热锅放油和姜，铺开羊肉大火炒熟。/倒入葱段和生抽翻炒，出锅前沿锅边淋醋。|一次少炒一些可减少出水。
073|香辣过瘾|孜然羊肉|20|羊腿肉300克、洋葱半个、孜然粒2茶匙、辣椒粉1茶匙、盐2克、油1汤匙|羊肉切薄片，洋葱切丝。/热锅煎炒羊肉至熟，加入洋葱炒至透明。/撒捣碎的孜然、盐和辣椒粉炒香。|孜然粒现压，香味更浓。
074|暖汤炖煮|白萝卜炖羊排|100|羊排450克、白萝卜350克、姜5片、白胡椒粉少许、盐3克、水1.2升|羊排剁段焯去血沫，萝卜切块。/羊排与姜加水烧开，小火炖65分钟。/放萝卜再炖25分钟，撒盐和白胡椒。|用厚底锅小火慢炖，汤汁不易烧干。
075|暖汤炖煮|红烧羊肉|105|羊肩肉400克、姜4片、八角1颗、生抽2汤匙、老抽1茶匙、冰糖10克、油1汤匙|羊肉切块焯水沥干。/热油煸姜和八角，下羊肉及两种酱油。/加入冰糖和没过肉的热水，盖焖90分钟至软，开盖收浓。|老抽只用少量提色。
076|粉面主食|羊肉抓饭|55|羊腿肉250克、大米180克、胡萝卜1根、洋葱半个、孜然1茶匙、盐3克、油1汤匙|肉切小丁炒至表面金黄，加入洋葱丝、胡萝卜条炒软。/加孜然盐翻匀，与洗净沥干的大米铺入电饭锅。/按刻度加水，正常煮饭至肉饭全熟，焖10分钟拌松。|蔬菜已有水分，水量不宜超过刻度。
077|煎烤风味|香煎羊排|30|羊肋排4块、迷迭香2枝、蒜4瓣、盐2克、橄榄油1汤匙|肋排擦干抹盐，静置10分钟。/中火先煎脂肪边再煎两面。/转小火放蒜和迷迭香，反复淋油煎至中心熟透。|厚排可以加盖小火补熟。
078|暖汤炖煮|羊肉粉丝汤|25|羊肉片250克、粉丝60克、小白菜150克、姜3片、葱1根、盐3克、水800毫升|粉丝温水泡软，小白菜洗净。/姜葱加水煮开，羊肉片逐片下锅煮熟撇沫。/下粉丝和小白菜煮软，加盐。|粉丝容易吸汤，临吃前再下锅。
079|煎烤风味|烤羊肉串|45|羊腿肉350克、洋葱半个、孜然粉2茶匙、辣椒粉1茶匙、盐3克、油1汤匙|肉切2厘米小块，加洋葱碎、盐、油和一半孜然腌20分钟。/串上金属签，放入预热210℃烤箱。/烤约18分钟，中途翻面，撒余下香料烤至全熟。|肉块间留缝，便于热风通过。
080|暖汤炖煮|胡萝卜焖羊肉|100|羊腩400克、胡萝卜2根、姜4片、生抽2汤匙、桂皮1段、油1汤匙|羊腩切块焯水，胡萝卜切滚刀块。/姜和桂皮炒香，羊腩加生抽翻匀，倒热水没过炖65分钟。/加胡萝卜焖25分钟至软糯。|胡萝卜晚放可保持形状。
081|家常小炒|香菜炒羊肉|15|羊肉片250克、香菜100克、蒜3瓣、生抽1汤匙、油2汤匙|香菜切段分开茎和叶，蒜切片。/热锅放油和蒜片，下羊肉大火炒熟。/加生抽、香菜茎翻炒，关火拌香菜叶。|香菜洗后沥干，香气更集中。
082|粉面主食|羊肉水饺|50|羊肉馅250克、大葱1根、饺子皮30张、姜末1茶匙、生抽1汤匙、盐2克、香油1茶匙|肉馅加姜末、盐、生抽和3汤匙水顺向拌黏。/放葱末香油拌匀，包入饺子皮捏紧。/宽水煮开，下饺子轻推，煮至馅心全熟。|第一只切开确认馅心熟透再出锅。
083|粉面主食|羊肉烩面|25|熟羊肉150克、羊汤800毫升、宽面220克、油菜6棵、香菜2根、盐少许|熟羊肉切片，羊汤烧开后加肉热透。/另锅将宽面煮熟，最后一分钟烫熟油菜。/面和菜捞入碗，浇羊汤，尝味加盐撒香菜。|分锅煮面能让羊汤保持清亮。
084|家常小炒|黑椒牛柳|20|牛里脊250克、彩椒1个、洋葱半个、黑胡椒1茶匙、蚝油1汤匙、淀粉1茶匙、油2汤匙|牛肉逆纹切条，拌淀粉和半份蚝油。/油热滑炒牛柳至熟盛起，炒香洋葱和彩椒条。/倒回牛柳，加胡椒与剩余蚝油翻匀。|胡椒现磨香气更足。
085|暖汤炖煮|土豆炖牛腩|110|牛腩400克、土豆2个、姜4片、生抽2汤匙、八角1个、油1汤匙|牛腩切块焯净，土豆切块。/姜和八角煸香，加入牛腩、生抽和足量热水焖80分钟。/放土豆再焖20分钟至软。|土豆切大块，防止过早散开。
086|家常小炒|青椒牛肉丝|20|牛里脊220克、青椒2个、蒜3瓣、生抽1汤匙、淀粉1茶匙、油2汤匙|牛肉逆纹切丝，加生抽和淀粉拌匀。/大火滑炒牛肉至熟盛出。/蒜片炝锅，加青椒丝断生，倒回牛肉炒匀。|分两次下肉更容易炒散。
087|家常小炒|西芹炒牛肉|18|牛肉片200克、西芹200克、姜2片、蚝油1汤匙、淀粉1茶匙、油1汤匙|芹菜撕筋斜切，牛肉用淀粉拌匀。/油热炒香姜丝，放牛肉快炒至熟。/加入芹菜和蚝油再炒1分钟。|较粗的芹菜先焯水。
088|粉面主食|洋葱肥牛饭|20|肥牛片250克、洋葱1个、熟米饭2碗、生抽2汤匙、糖1茶匙、水150毫升|洋葱切丝，肥牛焯去浮沫。/生抽、糖加水煮洋葱至软。/放肥牛煮熟后连汁浇饭。|留一些汤汁拌饭。
089|暖汤炖煮|番茄炖牛腩|120|牛腩400克、番茄4个、洋葱半个、姜3片、盐3克、油1汤匙|牛腩切块焯水，番茄切丁。/炒软洋葱和一半番茄，下牛腩和姜，加水没过焖90分钟。/放剩余番茄和盐再煮15分钟。|成熟番茄容易炒出浓汁。
090|香辣过瘾|水煮牛肉|30|牛里脊250克、豆芽150克、豆瓣酱1汤匙、辣椒粉和花椒粉各1茶匙、蒜3瓣、淀粉1茶匙、油2汤匙|牛肉切薄片拌淀粉，豆芽煮熟垫碗。/少油炒豆瓣酱，加400毫升水烧开，逐片放牛肉煮熟倒入碗中。/撒蒜末和椒粉，浇上余下热油。|豆瓣酱有咸味，先尝再调。
091|香辣过瘾|孜然牛肉|20|牛肉片260克、洋葱半个、孜然粒1汤匙、辣椒面1茶匙、盐2克、油1汤匙|孜然小火炒香碾碎。/油热下牛肉片快速煸熟，下洋葱片。/加入孜然、辣椒面和盐炒到表面干香。|孜然分两次加入层次更丰富。
092|暖汤炖煮|酱牛肉|145|牛腱500克、黄豆酱2汤匙、生抽3汤匙、老抽1茶匙、八角2颗、姜5片|牛腱对半切开焯水洗净。/放入小锅加全部调料，热水没过肉，小火加盖卤2小时。/筷子可轻松穿过后捞出，稍凉逆纹切片。|需要冷切时及时冷藏，切片更整齐。
093|家常小炒|西兰花炒牛肉|20|牛肉片220克、西兰花250克、蒜3瓣、蚝油1汤匙、淀粉1茶匙、油2汤匙|西兰花切朵焯熟，牛肉拌淀粉。/蒜片煸香后下肉滑炒至熟。/加西兰花、蚝油和少许水翻匀。|花梗削皮同炒。
094|家常小炒|金针菇肥牛卷|25|肥牛片240克、金针菇180克、生抽1汤匙、蚝油1汤匙、糖1茶匙、油1茶匙|金针菇切去根部分束，肥牛片卷紧。/收口朝下放进油锅，中火煎至定形。/加调味料和100毫升水，盖焖8分钟至内外熟透。|菇束不要太粗。
095|煎烤风味|蒜香牛肉粒|20|牛排肉280克、去皮蒜瓣12粒、黑胡椒半茶匙、生抽1汤匙、黄油15克|牛肉切方丁擦干。/小火融黄油，蒜瓣煎黄盛出。/中大火煎熟牛肉，加蒜、生抽和胡椒炒匀。|肉丁平铺，避免挤在一起。
096|粉面主食|干炒牛河|20|鲜河粉400克、牛肉片160克、豆芽100克、韭黄40克、生抽2汤匙、老抽半茶匙、油2汤匙|河粉轻轻分开，韭黄切段。/热油滑熟牛肉盛出，大火炒熟豆芽。/加河粉和酱油翻匀，放牛肉与韭黄炒香。|用筷子挑散河粉，减少断裂。
097|粉面主食|咖喱牛肉饭|35|牛肉片200克、土豆1个、胡萝卜半根、咖喱块40克、米饭2碗、油1汤匙|蔬菜切丁炒香，加入350毫升水煮软。/下牛肉片煮熟，关火融入咖喱。/小火搅至浓稠，淋在热饭旁。|咖喱浓时可少量补热水。
098|粉面主食|牛肉炒饭|18|牛肉末150克、熟米饭400克、鸡蛋2个、豌豆50克、生抽1汤匙、油2汤匙|鸡蛋炒熟盛起，豌豆煮熟。/牛肉末下锅压散炒透。/加米饭、鸡蛋、豌豆翻炒，沿锅边淋生抽炒热。|米饭提前拨散。
099|煎烤风味|香煎牛排|20|牛排两块各180克、盐3克、黑胡椒半茶匙、黄油15克、蒜2瓣、油1茶匙|牛排擦干撒盐。/厚锅加油，两面煎出焦壳。/加入黄油和蒜，转小火淋油至中心熟透，撒胡椒静置3分钟。|厚度不同，中心熟度需单独确认。
100|江南家常|红烧肉|90|五花肉400克、冰糖15克、生抽2汤匙、老抽1茶匙、姜4片、黄酒2汤匙|五花肉切方块，焯水擦干。/小火煸出油，放姜和冰糖炒至上色。/加黄酒、酱油和没过肉的热水，小火炖70分钟后收汁。|收汁时推动锅底防粘。
101|香辣过瘾|鱼香肉丝|25|猪里脊200克、胡萝卜半根、鲜木耳60克、泡椒2只、蒜3瓣、糖醋各1汤匙、生抽1汤匙、淀粉1茶匙、油2汤匙|肉和配菜切丝，糖醋生抽淀粉加水搅匀。/热油炒熟肉丝盛出，蒜末泡椒爆香。/放配菜炒熟，加肉丝和料汁快速翻匀。|料汁入锅前再搅一次。
102|香辣过瘾|回锅肉|45|带皮五花肉300克、蒜苗4根、豆瓣酱1汤匙、豆豉1茶匙、姜3片|肉加姜煮至全熟放凉切薄片。/小火煸出油，下豆瓣酱和豆豉炒红。/先下蒜苗白再下叶翻炒。|薄片炒到微卷即可加酱。
103|家常小炒|蒜苗炒肉片|18|猪瘦肉200克、蒜苗200克、生抽1汤匙、淀粉1茶匙、油2汤匙|肉片用生抽淀粉拌匀，蒜苗切段。/热油下肉片滑炒至熟。/加蒜苗梗炒软，最后放叶翻匀。|粗梗拍松更易入味。
104|江南家常|梅菜扣肉|145|五花肉400克、泡发梅干菜180克、生抽2汤匙、老抽1茶匙、糖1茶匙、姜3片|整块肉加姜煮30分钟，切厚片抹老抽。/肉皮朝下码碗，梅菜用生抽和糖炒香铺顶。/盖盘蒸100分钟至软烂，稍凉倒扣。|先将碗中热汁舀出，倒扣后再淋回。
105|家常小炒|京酱肉丝|20|猪里脊250克、葱白2根、甜面酱2汤匙、淀粉1茶匙、糖半茶匙、油2汤匙|葱白切细丝铺盘，肉切丝拌淀粉。/热油滑炒肉丝至熟后捞出。/小火炒甜面酱、糖和两勺水，肉丝回锅裹匀盛盘。|酱微微冒泡就放肉。
106|香辣过瘾|蒜泥白肉|45|五花肉300克、黄瓜1根、蒜6瓣、生抽2汤匙、红油1汤匙、醋1茶匙、姜4片|肉加姜煮至全熟，放凉切薄片。/黄瓜削长片，和白肉交叠摆盘。/蒜捣泥加调料搅匀，吃前淋上。|肉块过厚可先分成两条。
107|江南家常|肉末蒸蛋|25|鸡蛋3个、猪肉末100克、温水220毫升、生抽1汤匙、葱1根、油1茶匙|蛋液加温水打匀过筛。/盖盘小火蒸约15分钟至中间凝固。/肉末用油炒透，加生抽少许水煮开，铺在蒸蛋上撒葱。|盖盘防水汽滴落。
108|暖汤炖煮|萝卜烧排骨|65|猪排骨400克、白萝卜300克、姜3片、生抽2汤匙、老抽1茶匙、油1汤匙|排骨焯水，白萝卜切块。/姜片和排骨炒香，加酱油及热水焖35分钟。/下萝卜再焖20分钟至软烂。|萝卜能吸味，不要过早加盐。
109|江南家常|粉蒸肉|85|五花肉320克、蒸肉米粉90克、红薯1个、生抽1汤匙、姜末1茶匙|肉切厚片，加姜末和生抽拌匀。/米粉加少量水拌湿裹肉，红薯块垫碗。/肉片铺开，上汽后蒸约70分钟至熟软。|蒸锅提前加够水。
110|家常小炒|青椒肉丝|20|猪里脊220克、青椒3个、蒜2瓣、生抽1汤匙、淀粉1茶匙、油2汤匙|肉切丝拌生抽和淀粉，青椒去籽切丝。/油热将肉丝炒熟盛出。/爆香蒜末，下青椒炒软，肉丝回锅炒匀。|青椒丝顺长切更脆。
111|粉面主食|叉烧饭|25|熟叉烧200克、米饭2碗、青菜6棵、生抽1汤匙、蜂蜜1茶匙、淀粉半茶匙|叉烧蒸热切片，青菜焯熟。/生抽、蜂蜜和淀粉加80毫升水煮至透亮。/叉烧青菜铺在热饭上，淋汁。|叉烧本身有甜味，酱汁酌量放。
112|鱼虾海鲜|虾仁滑蛋|12|虾仁180克、鸡蛋4个、牛奶2汤匙、盐2克、油1汤匙|蛋液加盐牛奶打匀。/虾仁擦干炒至熟透。/倒蛋液转小火，从外向内轻推至凝固。|使用不粘锅更容易聚成大片。
113|鱼虾海鲜|白灼虾|12|鲜虾350克、姜4片、小葱2根、生抽2汤匙、米醋1汤匙|鲜虾去虾线剪须。/水加姜葱煮沸，放入鲜虾煮至肉心不透明。/沥干装盘，生抽加醋作蘸汁。|大虾分批下锅避免水温骤降。
114|鱼虾海鲜|椒盐虾|20|鲜虾300克、椒盐1茶匙、淀粉2汤匙、蒜末1汤匙、油3汤匙|虾开背去线擦干，拍淀粉。/热油煎至壳脆肉熟盛出。/余油炒香蒜末，虾回锅撒椒盐。|薄薄拍粉更酥脆。
115|鱼虾海鲜|西兰花炒虾仁|15|西兰花250克、虾仁180克、蒜3瓣、盐2克、油1汤匙|西兰花切小朵焯熟沥水。/蒜末炝锅，虾仁炒熟。/加入西兰花和盐翻匀。|虾仁提前吸去水分。
116|鱼虾海鲜|油焖大虾|20|大虾350克、姜丝10克、番茄酱1汤匙、生抽1汤匙、糖1茶匙、油2汤匙|虾剪须去线，背部划开。/热油煎虾压出虾油，加姜丝炒香。/加酱料和半碗水，焖至熟透后收浓。|留少许浓汁拌饭。
117|鱼虾海鲜|蒜蓉粉丝蒸虾|30|大虾10只、粉丝60克、蒜8瓣、生抽2汤匙、葱花少许、油2汤匙|粉丝泡软铺盘，虾开背去线摆好。/半份蒜末炒至微黄，拌余蒜和生抽铺虾背。/上汽后蒸约9分钟至熟，撒葱。|虾背轻划断筋更平整。
118|鱼虾海鲜|腰果虾仁|18|虾仁220克、熟腰果50克、黄瓜半根、胡萝卜半根、盐2克、油1汤匙|黄瓜胡萝卜切丁，胡萝卜焯熟。/热油炒熟虾仁，加菜丁和盐。/关火前撒入腰果拌匀。|腰果用原味熟果仁。
119|鱼虾海鲜|虾仁豆腐|18|嫩豆腐300克、虾仁160克、姜2片、盐2克、淀粉1茶匙、油1汤匙|豆腐切块，淀粉用凉水调开。/姜片爆香，下虾仁炒至变色。/放豆腐、盐和150毫升水煮至虾熟，淋淀粉水推匀。|轻晃锅身代替翻炒。
120|鱼虾海鲜|清蒸鲈鱼|25|净鲈鱼450克、葱3根、姜5片、蒸鱼豉油2汤匙、油1汤匙|鱼两侧划刀，葱姜垫盘。/水开后大火蒸约12分钟至厚处熟透。/倒掉蒸汁，铺葱丝，淋豉油和热油。|鱼厚处能轻易分离再出锅。
121|鱼虾海鲜|红烧鲫鱼|30|净鲫鱼2条共400克、姜4片、葱2根、生抽2汤匙、糖1茶匙、油2汤匙|鱼擦干改刀。/煎至两面金黄后放葱姜。/加酱油、糖、250毫升热水焖15分钟至熟，收汁。|鲫鱼小刺多，食用时仔细挑刺。
122|香辣过瘾|酸菜鱼|25|无刺鱼片300克、酸菜180克、姜3片、泡椒3只、淀粉1茶匙、油1汤匙|鱼片拌淀粉，酸菜切段。/姜和泡椒炝锅，加酸菜炒香，加600毫升水煮8分钟。/逐片放鱼片，煮熟后盛出。|酸菜偏咸可先漂洗。
123|鱼虾海鲜|香煎三文鱼|18|三文鱼排2块共300克、柠檬半个、盐2克、黑胡椒少许、油1汤匙|鱼排吸干水分抹盐。/皮朝下中火煎脆，再翻面煎至中心熟透。/装盘磨入胡椒，挤柠檬汁。|先煎带皮一侧更容易定形。
124|鱼虾海鲜|糖醋鱼块|25|无刺鱼块300克、淀粉2汤匙、番茄酱2汤匙、醋和糖各1汤匙、油3汤匙|鱼块擦干拍粉。/中火煎至外脆内熟取出。/番茄酱、糖、醋和少许水煮浓，倒回鱼块裹汁。|裹汁后立即装盘。
125|鱼虾海鲜|清炒鱿鱼圈|15|鱿鱼筒300克、彩椒1个、姜3片、蒜2瓣、盐2克、油1汤匙|鱿鱼切圈快速焯水沥干。/热油炒姜蒜与彩椒片。/放鱿鱼圈大火炒熟，加盐。|焯后充分沥水可减少腥味。
126|鱼虾海鲜|葱姜炒蛤蜊|15|已吐沙活蛤蜊500克、姜5片、葱3根、黄酒1汤匙、油1汤匙|挑去破损死贝，刷洗外壳。/姜葱爆香，下蛤蜊和黄酒，加少量水盖煮。/开口后继续煮至熟透，撒葱段。|丢弃煮后未开口的贝。
127|暖汤炖煮|冬瓜鱼丸汤|20|冬瓜300克、熟鱼丸200克、姜2片、盐2克、水700毫升|冬瓜去皮去瓤切薄片。/水加姜片烧开，鱼丸煮透。/放冬瓜煮至半透明，加盐。|鱼丸含盐，尝味后调味。
128|清爽素食|清炒芦笋|12|芦笋300克、蒜2瓣、盐2克、油1汤匙|芦笋去老根斜切。/沸水焯半分钟沥干。/热油炒香蒜片，加笋段和盐快炒至熟。|根部纤维粗可削皮。
129|清爽素食|白灼菜心|10|菜心350克、生抽1汤匙、蒜3瓣、油1汤匙|菜心洗净，粗梗剖开。/沸水先烫梗，再浸入叶子烫熟捞起。/蒜末炒香加生抽和少许水煮开淋上。|焯后沥干再浇汁。
130|香辣过瘾|手撕包菜|12|包菜半个、干辣椒3只、蒜3瓣、醋和生抽各1汤匙、油2汤匙|包菜去硬梗撕片擦干。/蒜片辣椒小火煸香。/大火下包菜快炒断生，加生抽，临出锅淋醋。|炒至边缘微焦更香。
131|清爽素食|香菇青菜|15|青菜300克、香菇6朵、生抽1汤匙、淀粉半茶匙、油1汤匙|青菜对切焯熟摆盘。/香菇切片炒香，加生抽和80毫升水煮熟。/淋入水淀粉收汁浇在菜上。|菇片切厚些保留口感。
132|清爽素食|醋溜土豆丝|15|土豆2个、青椒半个、米醋2汤匙、盐2克、油1汤匙|土豆切丝冲去淀粉沥干。/油热下土豆丝和青椒丝翻炒。/沿锅边烹醋，加盐炒熟。|切丝后冲洗能减少粘连。
133|清爽素食|蒜蓉西兰花|12|西兰花350克、蒜5瓣、盐2克、油1汤匙|西兰花分小朵洗净。/盐水焯至熟后沥干。/小火炒香蒜蓉，放入西兰花快速翻匀。|蒜蓉不要炒到发黑。
134|清爽素食|凉拌木耳|15|泡发木耳180克、蒜3瓣、香菜2根、陈醋2汤匙、生抽1汤匙、香油1茶匙|木耳去蒂撕小块，沸水煮熟。/沥干放凉，香菜切段。/拌蒜泥、醋、生抽、香油和香菜。|木耳冷藏短时泡发，现泡现用。
135|香辣过瘾|干煸四季豆|25|四季豆350克、干辣椒4个、蒜3瓣、盐2克、油2汤匙|四季豆去筋，掰段煮至完全熟透。/沥干后中火煸至起皱。/加蒜末、干辣椒、盐炒香。|先煮透再干煸，不能只看表皮。
136|清爽素食|家常烧豆腐|20|老豆腐350克、青椒1个、鲜木耳60克、生抽1汤匙、豆瓣酱1茶匙、油2汤匙|豆腐切三角块，煎至两面金黄。/下豆瓣酱、木耳翻炒，加生抽和半碗水。/焖熟后加入青椒片收汁。|豆腐煎定形再翻面。
137|清爽素食|香煎豆腐|15|北豆腐350克、葱2根、生抽1汤匙、白芝麻1茶匙、油2汤匙|豆腐切厚片吸干水分。/中火煎至两面金黄。/淋生抽和两勺水煮入味，撒葱和芝麻。|豆腐入锅前吸干表面水分。
138|清爽素食|葱拌豆腐|10|嫩豆腐300克、香葱3根、盐2克、香油1汤匙|豆腐切丁后用沸水煮透。/沥水放凉，香葱切末。/撒盐葱花，淋香油轻拌。|先沥水再拌味道更足。
139|清爽素食|番茄金针菇|15|金针菇200克、番茄2个、盐2克、蒜2瓣、油1汤匙|金针菇去根撕小束，番茄切丁。/蒜末炒香后放番茄压炒出汁。/加半碗水和金针菇焖煮至熟，加盐。|菇束分细更容易熟透。
140|清爽素食|素炒三丝|15|胡萝卜1根、土豆1个、青椒1个、盐2克、油1汤匙|三种蔬菜切丝，土豆丝过水沥干。/先炒胡萝卜，再加土豆丝炒熟。/加青椒丝和盐炒匀。|丝越均匀越容易同时成熟。
141|清爽素食|清炒山药|15|山药300克、胡萝卜半根、葱1根、盐2克、油1汤匙|山药去皮切片泡清水。/油热加葱段和胡萝卜片。/下山药片加少量水翻炒至熟，加盐。|处理山药时可戴手套防痒。
142|清爽素食|蒜蓉蒸茄子|20|长茄子2根、蒜6瓣、生抽1汤匙、香油1茶匙、葱1根|茄子切长条，码入浅盘。/水开蒸12分钟至软。/蒜末拌生抽、香油浇上再蒸两分钟，撒葱。|蒸好后倒去多余水分。
143|清爽素食|拍黄瓜|10|黄瓜2根、蒜4瓣、生抽1汤匙、米醋2汤匙、香油1茶匙、盐少许|洗净黄瓜拍裂切块。/少盐拌5分钟，倒出水分。/加蒜泥、生抽、米醋和香油拌匀。|用干净的熟食砧板处理。
144|粉面主食|蛋炒饭|10|熟米饭400克、鸡蛋3个、葱2根、盐2克、油2汤匙|葱切末，米饭拨松。/油热倒蛋液炒成小块。/下饭炒至热透，撒葱花和盐。|米饭稍干更易炒散。
145|粉面主食|酱油炒饭|12|熟米饭400克、鸡蛋2个、生抽1汤匙、老抽半茶匙、葱1根、油1汤匙|生抽老抽拌入米饭。/鸡蛋打散炒熟盛出。/下饭炒香热透，回锅鸡蛋撒葱。|先拌酱油上色均匀。
146|粉面主食|腊肠煲仔饭|50|大米180克、腊肠2根、青菜6棵、生抽1汤匙、香油1茶匙|淘米放入电饭煲，按刻度加水。/腊肠切片铺上，选择煮饭至熟透。/青菜烫熟摆好，淋生抽香油。|选煲仔饭模式可出锅巴。
147|粉面主食|咸蛋黄炒饭|15|熟咸蛋黄3个、米饭400克、玉米粒60克、葱1根、油1汤匙|咸蛋黄压碎，玉米煮熟。/热油小火炒蛋黄至起泡。/加入米饭玉米翻炒热透，撒葱。|蛋黄够咸可不加盐。
148|粉面主食|紫菜饭团|15|热米饭400克、即食海苔4片、肉松40克、熟芝麻1汤匙|海苔剪成宽条。/米饭拌芝麻，分四份包入肉松。/按成三角形，包上海苔。|手套沾少量凉开水防粘。
149|粉面主食|扬州炒面|20|鲜面250克、虾仁80克、火腿50克、青菜100克、生抽1汤匙、油2汤匙|面煮至八分熟捞起。/虾仁和火腿条炒熟，放青菜。/倒面和生抽翻炒至熟。|面捞起后拌几滴油。
150|粉面主食|番茄鸡蛋面|18|面条200克、番茄2个、鸡蛋3个、盐3克、油1汤匙|鸡蛋炒熟盛出。/番茄丁炒出汁，加水700毫升烧开。/下面条煮熟，放蛋块和盐。|番茄切小块更易出汁。
151|粉面主食|麻酱拌面|15|面条220克、芝麻酱3汤匙、黄瓜1根、生抽1汤匙、醋1汤匙|芝麻酱分次加温水澥开，加醋和生抽。/面条煮熟沥水。/铺黄瓜丝，淋酱拌匀。|调酱时顺同一方向搅拌。
152|粉面主食|葱花鸡蛋面|12|挂面180克、鸡蛋2个、葱3根、生抽1汤匙、香油1茶匙|水微沸打入鸡蛋，小火煮熟捞出。/面条煮熟。/碗里放葱花和调料，冲入面汤，放面和蛋。|水微沸时下蛋不易散。
153|粉面主食|素菜炒河粉|15|鲜河粉400克、豆芽150克、胡萝卜半根、韭菜50克、生抽2汤匙、油2汤匙|河粉拆散，胡萝卜切丝。/热锅炒熟豆芽和萝卜丝。/加入河粉、生抽、韭菜大火炒透。|少用锅铲切压。
154|粉面主食|肉末炸酱面|25|猪肉末180克、面条220克、甜面酱2汤匙、黄瓜1根、葱1根、油1汤匙|葱末炝锅，肉末炒透。/加面酱和半碗水，小火熬至浓稠。/面煮熟，码黄瓜丝和肉酱。|酱汁稍稀更容易拌开。
155|香辣过瘾|酸汤水饺|18|速冻猪肉水饺20只、香醋2汤匙、生抽1汤匙、辣油1汤匙、葱2根|醋、酱油、辣油、葱花分装两碗。/水开下饺子，按包装煮至馅心熟透。/舀热汤冲调料，捞入水饺。|先少加汤再调酸度。
156|粉面主食|鲜虾粥|45|大米100克、鲜虾200克、姜3片、葱2根、水1升、盐2克|米加水小火煮35分钟。/虾去头去线开背。/下姜丝和虾煮至全熟，放葱盐。|米粥煮稠后勤搅底。
157|粉面主食|皮蛋瘦肉粥|50|大米100克、皮蛋2个、猪瘦肉120克、姜3片、水1升、盐2克|大米加水煮至开花。/皮蛋切丁，瘦肉切细丝。/下姜丝、皮蛋和肉丝搅散煮熟，加盐。|肉丝分散下锅防结团。
158|粉面主食|葱油饼|40|面粉200克、温水120毫升、葱5根、盐2克、油3汤匙|面粉加水揉团，盖住醒20分钟。/擀薄抹油撒盐葱花，卷起盘圆再擀薄。/平底锅中小火煎至两面金黄且内层熟透。|卷好松弛几分钟再擀。
159|粉面主食|香煎锅贴|25|冷冻锅贴16只、油1汤匙、淀粉1茶匙、水160毫升、芝麻少许|冷锅刷油排好锅贴，煎至底色微黄。/淀粉和水调匀倒入，盖焖至馅心熟透。/揭盖蒸干水汽，煎脆撒芝麻。|水量按锅贴包装调整。
160|暖汤炖煮|玉米浓汤|25|甜玉米粒300克、牛奶200毫升、洋葱半个、黄油15克、水300毫升、盐少许|黄油炒软洋葱丁。/加玉米、水煮熟，留一勺玉米，余下用手持搅拌棒打细。/加牛奶和玉米粒，小火煮热调盐。|留整粒能增加口感。
161|暖汤炖煮|南瓜浓汤|25|南瓜350克、牛奶200毫升、黄油10克、洋葱半个、水300毫升、盐少许|洋葱切丁用黄油炒香。/加去皮南瓜丁和水煮软。/离火用手持搅拌棒打匀，加牛奶小火加热调味。|选粉糯南瓜更浓稠。
162|暖汤炖煮|丝瓜蛋汤|12|丝瓜2根、鸡蛋2个、油1汤匙、水650毫升、盐2克|丝瓜切块，鸡蛋打散。/热油略炒丝瓜，加水煮软。/淋蛋液煮熟加盐。|丝瓜现切现煮。
163|暖汤炖煮|鲫鱼豆腐汤|35|净鲫鱼1条350克、豆腐250克、姜4片、水900毫升、油1汤匙、盐3克|鱼擦干用油煎黄两面。/加姜和开水滚煮10分钟。/放豆腐块再煮15分钟至鱼熟，加盐。|吃鱼注意细刺。
164|暖汤炖煮|海带排骨汤|75|排骨350克、泡发海带200克、姜4片、水1升、盐2克|海带洗净切条，排骨焯水。/排骨加姜水炖40分钟。/下海带再炖25分钟调盐。|海带有盐味，出锅前尝汤。
165|暖汤炖煮|番茄蛋花汤|12|番茄2个、鸡蛋2个、水650毫升、盐2克、油1茶匙、葱1根|番茄切丁炒软。/加水煮5分钟调盐。/沿锅边淋蛋液，煮熟撒葱。|蛋液定形后再搅。
166|暖汤炖煮|菌菇汤|20|口蘑120克、香菇4朵、白玉菇100克、水700毫升、盐2克、油1茶匙|菇类去根洗净切片。/少油炒出香味。/加水烧开再煮12分钟至熟，加盐。|菇片略煎至上色更鲜。
167|暖汤炖煮|萝卜丸子汤|30|猪肉馅200克、白萝卜250克、姜末1茶匙、淀粉1汤匙、盐3克、水800毫升|肉馅加姜末、淀粉和半份盐搅黏。/水微沸，挤入肉丸。/放萝卜丝煮至丸子中心熟透，加余盐。|丸子大小一致更好控制火候。
168|暖汤炖煮|山药排骨汤|80|排骨350克、山药250克、姜4片、水1升、盐3克|排骨焯净加姜水烧开。/盖锅小火炖50分钟。/山药去皮切块，加入再炖20分钟调盐。|山药最后放可防散碎。
169|暖汤炖煮|菠菜豆腐汤|15|菠菜200克、豆腐250克、水700毫升、盐2克、香油1茶匙|菠菜焯水切段。/豆腐切块加水煮6分钟。/放菠菜再煮开，加盐和香油。|菠菜先焯水再入汤。
170|甜品小吃|银耳雪梨羹|65|泡发银耳100克、雪梨1个、冰糖15克、水800毫升|银耳去硬蒂撕碎。/加水煮开转小火煮40分钟。/雪梨去核切块，放入加冰糖煮15分钟。|银耳撕小朵更易出胶。
171|粉面主食|红枣小米粥|35|小米100克、去核红枣8颗、水900毫升|小米洗净，红枣切开。/水开下米和枣，小火煮30分钟。/关火焖5分钟。|锅盖留缝防溢。
172|暖汤炖煮|萝卜丝虾汤|18|虾仁160克、白萝卜300克、姜2片、油1茶匙、水700毫升、盐2克|萝卜切丝，姜切末。/热油炒姜末萝卜丝，加水煮至透明。/下虾仁煮熟加盐。|虾仁最后入锅更嫩。
173|暖汤炖煮|番茄土豆汤|30|番茄3个、土豆2个、洋葱半个、油1汤匙、水750毫升、盐3克|食材切小块。/先炒洋葱和番茄至出汁。/加入土豆和水煮20分钟至软，加盐。|压碎几块土豆可增稠。
174|暖汤炖煮|莲藕排骨汤|90|排骨400克、莲藕350克、姜3片、水1.2升、盐3克|排骨焯水，莲藕去皮切块。/排骨加姜和水炖35分钟。/放藕再炖45分钟，加盐。|炖汤选粉藕。
175|暖汤炖煮|冬瓜薏米汤|65|冬瓜350克、薏米60克、姜2片、水1升、盐2克|薏米提前冷藏泡软，冬瓜去皮去瓤切块。/薏米和姜加水煮45分钟。/加冬瓜煮15分钟调盐。|时间从薏米泡好后算。
176|异国风味|奶油蘑菇意面|25|意面180克、口蘑160克、淡奶油120毫升、蒜2瓣、黄油15克、盐2克|意面按包装煮熟，留半杯面汤。/黄油煎香蒜末和口蘑片。/加入奶油和面条，小火拌到挂汁加盐。|用面汤调整浓度。
177|异国风味|黑椒牛肉意面|25|意面180克、牛肉丝180克、洋葱半个、黑椒酱2汤匙、油1汤匙|煮熟意面沥干。/热油把牛肉丝炒熟，放洋葱丝炒软。/加黑椒酱和两勺面汤，倒入意面拌匀。|黑椒酱含盐，无需额外加盐。
178|异国风味|三文鱼饭团|25|三文鱼150克、热米饭400克、海苔4条、盐1克、熟芝麻1汤匙|鱼撒盐蒸约12分钟至熟透。/去皮剔刺，压碎后拌入饭和芝麻。/分四份用保鲜膜捏成三角形，包海苔。|海苔临吃再包。
179|异国风味|泡菜炒饭|15|泡菜150克、熟米饭400克、鸡蛋2个、韩式辣酱1汤匙、油1汤匙|鸡蛋煎至全熟盛起。/泡菜切碎炒香，加辣酱。/下米饭炒透，装盘盖煎蛋。|少量泡菜汁可增加酸香。
180|异国风味|日式厚蛋烧|18|鸡蛋4个、牛奶40毫升、糖1茶匙、盐1克、油1茶匙|鸡蛋加牛奶糖盐搅匀。/平底锅薄刷油，少量蛋液摊平凝固后卷起。/逐次补蛋液重复卷起，煎至中心熟透，切段。|全程小火，蛋皮不易焦。
181|异国风味|芝士培根三明治|15|吐司4片、培根4片、芝士片2片、番茄1个、生菜4片|培根两面煎熟，吐司烤香。/码上芝士和热培根。/加洗净的生菜、番茄片，合起对切。|番茄片吸干水分再夹。
182|异国风味|金枪鱼沙拉|12|水浸金枪鱼罐头150克、生菜150克、小番茄8个、黄瓜半根、橄榄油1汤匙、柠檬半个|金枪鱼沥汁压松。/蔬菜洗净切小块。/淋橄榄油和柠檬汁，与鱼肉拌匀。|沥干蔬菜水分再拌。
183|异国风味|煎蛋牛油果吐司|12|厚吐司2片、牛油果1个、鸡蛋2个、柠檬汁1茶匙、盐少许、油1茶匙|面包烤脆，牛油果压泥拌柠檬汁。/鸡蛋用油煎至全熟。/吐司抹果泥，盖蛋撒盐。|选轻按微软的牛油果。
184|甜品小吃|芒果西米露|30|芒果2个、西米60克、椰奶300毫升|沸水煮西米至中间剩白点，焖至透明沥干。/一半芒果与椰奶打匀。/拌入西米，放上剩余果丁。|西米不用提前浸泡。
185|甜品小吃|草莓松饼|25|草莓150克、低筋面粉100克、鸡蛋1个、牛奶100毫升、糖15克、泡打粉3克、油少许|蛋奶加糖打匀，筛入面粉和泡打粉轻拌。/锅薄刷油，倒小勺面糊，小火煎至冒泡。/翻面煎至里外熟透，叠放配草莓片。|面糊不要过度搅拌。
186|甜品小吃|蛋挞|30|冷冻挞皮6个、蛋黄2个、牛奶80毫升、淡奶油70毫升、糖20克|预热烤箱200℃。/蛋黄、牛奶、奶油和糖搅匀过筛，倒入挞皮八分满。/烤约22分钟至蛋液凝固、表面上色。|挞皮保持冷冻状态入炉。
187|甜品小吃|紫薯牛奶羹|25|紫薯250克、牛奶350毫升、糖10克|紫薯去皮切小块，上汽蒸约18分钟。/趁热压泥加糖。/倒入牛奶搅细，小火煮热。|过筛后口感更细。
188|甜品小吃|椰蓉牛奶小方|140|牛奶300毫升、玉米淀粉35克、白糖25克、椰蓉40克|冷牛奶搅匀淀粉和糖。/小火不断搅到浓稠冒泡，继续搅煮两分钟倒盒。/稍凉冷藏2小时，切块滚椰蓉。|盒底先撒椰蓉便于脱模。
189|甜品小吃|红豆糯米饼|25|糯米粉150克、温水110毫升、红豆沙100克、油1汤匙|糯米粉逐渐加水揉成团。/分六份包入豆沙，压成薄饼。/刷油小火两面煎熟至内层无生粉。|面团开裂可少量补水。
190|甜品小吃|拔丝地瓜|30|红薯350克、白糖70克、水30毫升、油3汤匙|红薯切块蒸至刚熟，晾干表面。/中火煎至外壳金黄盛出。/另锅糖加水熬至浅琥珀色，关火倒入红薯翻匀。|糖浆温度很高，稍凉再吃。
191|甜品小吃|蜂蜜烤南瓜|30|贝贝南瓜1个、蜂蜜1汤匙、油1茶匙、白芝麻1茶匙|南瓜刷净去籽切月牙片。/拌油铺盘，预热200℃烤20分钟。/刷蜂蜜撒芝麻再烤5分钟至软。|蜂蜜后刷避免焦苦。
192|甜品小吃|香蕉燕麦饼|18|香蕉2根、即食燕麦80克、鸡蛋2个、油1茶匙|香蕉压泥拌鸡蛋和燕麦。/静置5分钟让燕麦吸水。/薄油锅摊小饼，小火两面煎至中心熟透。|小饼更容易翻面。
193|甜品小吃|苹果肉桂吐司|15|苹果1个、吐司2片、黄油10克、肉桂粉半茶匙、糖1茶匙|苹果去核切薄片。/融化黄油，加苹果和糖炒软撒肉桂。/吐司烤香铺上苹果片。|选酸甜苹果平衡甜味。
194|甜品小吃|芋泥奶茶|35|芋头200克、红茶包2个、牛奶300毫升、糖20克、热水200毫升|芋头去皮切小块，蒸25分钟至完全熟透。/加一半糖和少量热牛奶压泥铺杯底。/红茶泡5分钟，加入余下糖和热牛奶倒入杯。|处理生芋头可戴手套。
195|甜品小吃|火龙果酸奶碗|8|红心火龙果1个、原味酸奶300克、即食燕麦40克、熟坚果20克|火龙果取肉切丁。/半份果肉压泥与酸奶拌匀。/分碗铺余下果丁、燕麦和坚果。|最后再撒燕麦和坚果。
196|甜品小吃|蓝莓奶昔|5|蓝莓150克、香蕉1根、牛奶300毫升、酸奶100克|蓝莓洗净沥水，香蕉切段。/与牛奶酸奶一起放入搅拌杯。/搅打至顺滑，分杯倒出。|预留几颗蓝莓点缀。
197|甜品小吃|芝麻汤圆|15|速冻黑芝麻汤圆16个、水1升、干桂花少许|水烧开，汤圆无需解冻下锅。/用勺背轻推防粘，转中火按包装时间煮至馅心熟透。/舀碗撒桂花。|馅心很烫，稍凉后小口吃。
198|甜品小吃|南瓜饼|30|去皮南瓜200克、糯米粉160克、白糖15克、油2汤匙|南瓜切片蒸软，沥水压泥加糖。/逐次拌入糯米粉揉团，分八份压扁。/中小火两面煎至金黄熟透。|南瓜含水量不同，糯米粉逐次加。
199|甜品小吃|芒果布丁|155|芒果2个、牛奶250毫升、吉利丁片8克、糖15克|吉利丁片冷水泡软，芒果取肉打泥。/牛奶加糖温热离火，搅入沥干的吉利丁。/混入果泥分杯，冷藏约两小时至凝固。|牛奶无需煮开，预留果肉装饰。
`.trim().split("\n").map(line=>{
  const [photo,type,name,minutes,ingredients,steps,tip]=line.split("|");
  return {photo,type,name,minutes:Number(minutes),ingredients,steps:steps.split("/"),tip};
 });
 // Each permanent image key is independent of recipe ordering.
 const foodFamilies=[
  ["鸡肉",/鸡(肉|胸|翅|中翅|腿|排|丁|块|丝|片)|手撕鸡|口水鸡|辣子鸡/],
  ["羊肉",/羊(肉|排|腿|肋|肩|腩)/],
  ["牛肉",/牛(肉|腩|柳|腱|排|里脊)|肥牛/],
  ["猪肉",/猪(肉|里脊|瘦肉|排骨)|五花肉|小排|排骨|叉烧|腊肠|培根/],
  ["海鲜",/虾|鱼(?!香)|蛤蜊|鱿/]
 ];
 const normalizeFood=s=>s.trim().replaceAll("西红柿","番茄").replaceAll("洋芋","土豆").replaceAll("马铃薯","土豆").replaceAll("地瓜","红薯").replaceAll("花椰菜","花菜");
 for(const dish of dishes){
  const base=dish.name+" "+dish.ingredients;
  dish.search=normalizeFood(base+" "+dish.type+" "+foodFamilies.filter(([,pattern])=>pattern.test(base)).map(([key])=>key).join(" "));
 }
 function foodView(body){
  body.innerHTML='<div class="food-tools"><div class="food-combo">'+
   '<input type="search" role="combobox" autocomplete="off" aria-label="菜名或食材" placeholder="菜名或食材" maxlength="40" aria-autocomplete="list" aria-haspopup="listbox" aria-controls="food-choices" aria-expanded="false">'+
   '<button type="button" aria-label="展开菜式" aria-controls="food-choices" aria-expanded="false"><svg aria-hidden="true" viewBox="0 0 24 24" fill="none"><path d="m5.5 9 6.5 6 6.5-6" stroke="currentColor" stroke-width="2.25" stroke-linecap="round" stroke-linejoin="round"/></svg></button></div>'+
   '<button type="button" class="day-primary">换一道</button></div>'+
   '<div role="listbox" id="food-choices" aria-label="菜式和菜名" hidden></div>'+
   '<div class="day-dish" aria-live="polite"></div>';
  const input=body.querySelector("input"),toggle=body.querySelector(".food-combo button"),choices=body.querySelector("[role=listbox]");
  const next=body.querySelector(".day-primary"),card=body.querySelector(".day-dish");
  const categories=[...new Set(dishes.map(d=>d.type))],quick=foodFamilies.map(([name])=>name);
  let last,queue=[],active=-1,composing=false,typing;
  function candidates(){
   const words=normalizeFood(input.value).split(/[\s、，,]+/).filter(Boolean);
   return dishes.filter(x=>words.every(w=>x.search.includes(w)));
  }
  function setOpen(open){
   choices.hidden=!open;
   input.setAttribute("aria-expanded",String(open));
   toggle.setAttribute("aria-expanded",String(open));
   toggle.setAttribute("aria-label",open?"收起菜式":"展开菜式");
   input.removeAttribute("aria-activedescendant");
   active=-1;
  }
  function choose(value){
   input.value=value;input.focus({preventScroll:true});
   setOpen(false);pick(true);
  }
  function suggest(showAll){
   const term=input.value.trim();
   const list=!term||showAll?["",...quick,...categories]:
    [...quick,...categories].filter(w=>w.includes(term)).concat(candidates().slice(0,8).map(d=>d.name));
   choices.replaceChildren();setOpen(list.length>0);
   for(const [i,value] of list.entries()){
    const b=document.createElement("button");
    b.type="button";b.id="meal-choice-"+i;b.tabIndex=-1;b.textContent=value||"全部菜谱";
    b.setAttribute("role","option");b.setAttribute("aria-selected","false");
    b.onmousedown=e=>e.preventDefault();b.onclick=()=>choose(value);
    choices.append(b);
   }
  }
  input.onclick=()=>suggest(false);
  toggle.onclick=()=>{input.focus({preventScroll:true});choices.hidden?suggest(true):setOpen(false)};
  body.addEventListener("focusout",e=>{if(!body.contains(e.relatedTarget))setOpen(false)});
  body.addEventListener("pointerdown",e=>{if(!e.target.closest(".food-combo,#food-choices"))setOpen(false)});
  input.onkeydown=e=>{
   if(e.isComposing)return;
   if(e.key==="Escape"&&!choices.hidden){e.preventDefault();e.stopPropagation();setOpen(false);return}
   if(e.key==="Tab"){setOpen(false);return}
   if(e.key==="Enter"){
    e.preventDefault();
    if(active>=0)choices.children[active].click();
    else{setOpen(false);if(typing)pick(true)}
    return;
   }
   if(!["ArrowDown","ArrowUp"].includes(e.key))return;
   e.preventDefault();
   if(choices.hidden)suggest(false);
   const count=choices.children.length;
   if(!count)return;
   if(active>=0)choices.children[active].setAttribute("aria-selected","false");
   active=(active+(e.key==="ArrowDown"?1:active<0?0:-1)+count)%count;
   const item=choices.children[active];
   item.setAttribute("aria-selected","true");
   input.setAttribute("aria-activedescendant",item.id);
   item.scrollIntoView({block:"nearest"});
  };
  function pick(reset){
   clearTimeout(typing);typing=0;
   const pool=candidates();
   next.disabled=pool.length<2;
   if(!pool.length){
    queue=[];
    card.innerHTML='<div class="day-advice">没有匹配的菜谱，试试其他菜名或食材。</div>';
    return;
   }
   if(reset||!queue.length){
    queue=pool.slice();
    for(let i=queue.length-1;i>0;i--){
     const j=Math.floor(Math.random()*(i+1));[queue[i],queue[j]]=[queue[j],queue[i]];
    }
    if(queue.length>1&&queue[queue.length-1]===last)queue.unshift(queue.pop());
    const exact=queue.findIndex(x=>x.name===input.value.trim());
    if(reset&&exact>=0)queue.push(queue.splice(exact,1)[0]);
   }
   display(queue.pop(),pool);
  }
  function display(d,pool){
   last=d;queue=queue.filter(v=>v!==d);
   card.innerHTML='<article><div class="food-lead"><img width="305" height="305" decoding="async"><div class="food-title"><small></small><h3></h3><b></b></div></div>'+
    '<h4>准备食材</h4><p></p><h4>烹饪步骤</h4><ol></ol><div class="food-tip"><strong>小贴士</strong><span></span></div></article><div class="day-chips"></div>';
   const image=card.querySelector("img");
   image.alt=d.name+" · AI 成品示意图";
   image.onerror=()=>{image.hidden=true};
   image.src="/media/daily-v1/dish-"+d.photo+".webp";
   card.querySelector("small").textContent=d.type+" · 可选 "+pool.length+" 道";
   card.querySelector("h3").textContent=d.name;
   card.querySelector("b").textContent="两人份 · 约 "+d.minutes+" 分钟";
   card.querySelector("p").textContent=d.ingredients;
   card.querySelector(".food-tip span").textContent=d.tip;
   for(const s of d.steps){
    const li=document.createElement("li");li.textContent=s;card.querySelector("ol").append(li);
   }
   for(const other of pool.filter(x=>x!==d&&x.type===d.type).slice(0,3)){
    const btn=document.createElement("button");btn.textContent=other.name;
    btn.onclick=()=>{display(other,pool);body.closest(".day-sheet").scrollTop=0};
    card.lastChild.append(btn);
   }
  }
  function search(){
   if(composing)return;
   clearTimeout(typing);next.disabled=true;
   setOpen(false);
   typing=setTimeout(()=>{
    if(!body.isConnected)return;
    pick(true);
    if(document.activeElement===input&&input.value.trim()&&candidates().length>1)suggest(false);
   },190);
  }
  input.oncompositionstart=()=>{composing=true;clearTimeout(typing)};
  input.oncompositionend=()=>{composing=false;search()};
  next.onclick=()=>{setOpen(false);pick(false)};input.oninput=search;pick(true);
 }
 // Coordinates are [longitude, latitude]. Coastlines derived from Natural Earth 1:110m land (public domain).
 const places=[
  ["杭州","中国",120.16,30.25,"3–4 月 · 9–10 月","雨后的西湖像一幅水墨画。清晨从断桥走上白堤，傍晚去杨公堤看水面染金。春天看柳，秋天闻桂。","西湖 · 白堤 · 满觉陇"],
  ["京都","日本",135.77,35.01,"4 月 · 11 月","沿鸭川穿过木屋与石桥，清早走进岚山竹林。春樱和秋枫各有颜色，避开正午更安静。","岚山 · 鸭川 · 清水寺"],
  ["大理","中国",100.23,25.59,"3–5 月 · 10–11 月","苍山的云在洱海铺下大片倒影。沿西岸骑行，在喜洲看白墙和田野，等山风把云吹散。","洱海 · 喜洲 · 苍山"],
  ["新加坡","新加坡",103.82,1.35,"2–4 月","从植物园的热带绿意走到滨海湾，落日后看灯光倒映在海面。午后常有阵雨，适合穿插室内行程。","植物园 · 滨海湾 · 牛车水"],
  ["阿斯旺","埃及",32.9,24.09,"11 月至次年 2 月","尼罗河在金色沙丘与花岗岩小岛之间舒展开来。黄昏搭一艘三角帆船，听风掠过船帆。","菲莱神庙 · 尼罗河 · 象岛"],
  ["开普敦","南非",18.42,-33.93,"11 月至次年 3 月","桌山像一道平坦的天际线。天气晴好时从高处望向海湾，再沿海岸去看巨石与企鹅。","桌山 · 巨石滩 · 好望角"],
  ["毛里求斯","毛里求斯",57.5,-20.2,"5–10 月","珊瑚礁把印度洋分出深浅两层蓝。早晨沿西海岸散步，再走进黑河谷看瀑布落进森林。","莫纳山 · 黑河谷 · 西海岸"],
  ["罗弗敦","挪威",14.56,68.23,"6–7 月","尖峰从海面直起，红色小木屋沿港湾错落。夏季的午夜阳光把山脊染成金色，适合慢慢走。","雷讷 · 哈姆讷伊 · 海岸公路"],
  ["雷克雅未克","冰岛",-21.94,64.15,"9 月至次年 3 月","港口对面是层叠的山影。冬半年在晴朗夜晚远离城市灯光，有机会遇见极光，白天可看地热与瀑布。","老港 · 黄金圈 · 海滨步道"],
  ["里斯本","葡萄牙",-9.14,38.72,"4–6 月 · 9–10 月","穿过瓷砖外墙的小巷，登上观景台俯瞰红瓦和特茹河。黄昏沿河散步，看渡轮驶过长桥。","阿尔法玛 · 贝伦塔 · 特茹河"],
  ["皇后镇","新西兰",168.66,-45.03,"3–5 月","秋色沿瓦卡蒂普湖铺开，山影在水里起伏。清晨去湖边，午后到箭镇看白杨和金黄的街巷。","瓦卡蒂普湖 · 箭镇 · 天际缆车"],
  ["悉尼","澳大利亚",151.21,-33.87,"9–11 月 · 3–5 月","从环形码头乘渡轮出发，换个角度看歌剧院的白帆。邦迪向南的海岸步道串起一个个小海湾。","悉尼港 · 邦迪 · 库吉"],
  ["旧金山","美国",-122.42,37.77,"9–10 月","晨雾绕过金门大桥，山坡上的彩色木屋沿街排列。午后走上海岸步道，在太平洋边等日落。","金门大桥 · 兰兹角 · 海湾"],
  ["班夫","加拿大",-115.57,51.18,"7–9 月","落基山的森林向冰川湖延伸，湖水在阳光下泛出青绿。夏末可沿路易斯湖岸散步，远望雪峰。","路易斯湖 · 梦莲湖 · 弓河"],
  ["库斯科","秘鲁",-71.97,-13.53,"5–9 月","在古城石墙与红瓦之间慢慢走，沿圣谷看安第斯山层层展开。旱季更适合眺望云雾中的马丘比丘。","圣谷 · 太阳神殿 · 马丘比丘"],
  ["埃尔卡拉法特","阿根廷",-72.27,-50.34,"10 月至次年 3 月","蓝白色冰壁在阿根廷湖的尽头延展开来。沿栈道变换视角，听冰川深处传来的低沉回声。","莫雷诺冰川 · 阿根廷湖 · 冰川国家公园"],
  ["合肥","中国",117.286,31.861,"3–5 月 · 9–11 月","从环城公园沿水走到包公园，树荫掩映着石桥和亭台。黄昏去巢湖北岸，等落日将水面铺成金色。","包公园 · 逍遥津 · 巢湖"],
  ["北京","中国",116.397,39.914,"4–5 月 · 10 月","沿中轴线从城楼走进红墙深处，在景山俯瞰连绵的琉璃屋顶。暮色降临时，再去什刹海看灯。","故宫 · 景山 · 什刹海"],
  ["上海","中国",121.49,31.24,"3–5 月 · 10–11 月","从外白渡桥顺着江岸散步，浦江两侧的钟楼和天际线在水面交错。再坐一程渡轮，把夜景看个尽兴。","外滩 · 苏州河口 · 陆家嘴"],
  ["成都","中国",104.067,30.658,"3–5 月 · 9–11 月","在公园竹影里喝一碗盖碗茶，再去锦江边看桥上的灯陆续亮起来。留一天去都江堰听水声。","人民公园 · 锦江 · 都江堰"],
  ["桂林","中国",110.298,25.275,"4–5 月 · 9–10 月","江雾还没散时，石峰一重重隐入远处。沿漓江向南，透过竹林看山和筏子的倒影。","象鼻山 · 漓江 · 阳朔"],
  ["苏州","中国",120.63,31.316,"3–5 月 · 10–11 月","在园林的窗洞里框住一树花和一池水。傍晚沿平江路走，小船贴着白墙慢慢划过。","拙政园 · 平江路 · 虎丘"],
  ["香港","中国",114.17,22.297,"10–12 月","乘天星小轮从尖沙咀看港岛楼群，再上太平山等日落。海港两岸的灯火会一直铺到山脚。","维港 · 太平山 · 中环"],
  ["重庆","中国",106.572,29.56,"3–5 月 · 10–11 月","在两江交汇的地方看桥梁穿过高楼。入夜后沿嘉陵江走，吊脚楼的暖光一层层映进水里。","洪崖洞 · 朝天门 · 南山"],
  ["厦门","中国",118.087,24.459,"3–5 月 · 10–11 月","从轮渡码头望向小岛的红瓦，穿过榕树下的老街。夕阳落下时沿海边骑行，听浪花拍岸。","鼓浪屿 · 沙坡尾 · 环岛路"],
  ["东京","日本",139.754,35.679,"3–4 月 · 11 月","清晨从浅草寺走到隅田川，穿过繁忙车站后再登高望城。晴天的远处，富士山露出一角。","浅草寺 · 隅田川 · 东京塔"],
  ["曼谷","泰国",100.496,13.748,"11 月至次年 2 月","乘船沿湄南河穿过老城，岸边金色屋顶在树梢间闪动。傍晚隔河看郑王庙的塔身被落日染亮。","大皇宫 · 卧佛寺 · 郑王庙"],
  ["伊斯坦布尔","土耳其",28.978,41.012,"4–5 月 · 9–10 月","圆穹和尖塔勾出老城天际线。搭一趟跨海峡的渡轮，在海鸥声里看欧亚两岸逐渐拉远。","圣索菲亚 · 金角湾 · 加拉塔塔"],
  ["迪拜","阿联酋",55.274,25.197,"11 月至次年 3 月","从运河两岸的风塔老巷走到现代高楼脚下。黄昏登高，可看见城市的灯光在沙漠边缘铺开。","迪拜湾 · 哈利法塔 · 朱美拉海滩"],
  ["巴黎","法国",2.338,48.857,"4–6 月 · 9–10 月","沿塞纳河走过一座座石桥，在花园里歇一歇脚。蓝调时刻登上蒙马特，看铁塔与屋顶一起亮起。","卢浮宫 · 塞纳河 · 蒙马特"],
  ["伦敦","英国",-0.126,51.505,"5–7 月 · 9 月","沿泰晤士河南岸从西敏桥走向塔桥，河对岸是新旧建筑拼成的城市侧影。雨后路灯倒映在石板路上。","西敏桥 · 圣保罗大教堂 · 塔桥"],
  ["罗马","意大利",12.483,41.894,"4–5 月 · 9–10 月","晨光照在古罗马广场的石柱上，沿小巷走到喷泉前。落日时登上山丘，整座城变成暖陶色。","斗兽场 · 万神殿 · 纳沃纳广场"],
  ["威尼斯","意大利",12.333,45.436,"4–5 月 · 9–10 月","清早坐水上巴士驶过大运河，拱窗和宫殿在波光里摇晃。走进小巷，偶遇一座通向安静广场的桥。","大运河 · 里亚托桥 · 圣马可广场"],
  ["阿姆斯特丹","荷兰",4.893,52.368,"4–5 月 · 9 月","沿环状运河看山墙屋和自行车投在水里的影子。黄昏桥灯渐亮，拱桥在水中连成一串圆环。","绅士运河 · 约旦区 · 博物馆广场"],
  ["布拉格","捷克",14.417,50.086,"5–6 月 · 9 月","趁清早走过查理大桥，河面薄雾托起城堡轮廓。在老城塔楼上，红瓦一路延伸到远山。","老城广场 · 查理大桥 · 城堡区"],
  ["纽约","美国",-73.98,40.754,"4–6 月 · 9–10 月","从中央公园的树影穿过曼哈顿街区，黄昏去布鲁克林一侧看摩天楼的灯光落进东河。","中央公园 · 高线公园 · 布鲁克林桥"],
  ["里约热内卢","巴西",-43.19,-22.93,"5–9 月","花岗岩山峰从大西洋边拔地而起。乘缆车到面包山俯瞰海湾，曲折的沙滩向远处延伸。","面包山 · 伊帕内玛 · 科帕卡巴纳"],
  ["温哥华","加拿大",-123.12,49.282,"6–9 月","清晨沿海堤骑车，一边是高大的雪松，一边是漂着帆船的海湾。晴朗时抬头就能看见北岸群山。","斯坦利公园 · 英吉利湾 · 格兰维尔岛"],
  ["布宜诺斯艾利斯","阿根廷",-58.383,-34.609,"3–5 月 · 10–11 月","从老城的彩色房屋走到港区的红砖仓库。春天的蓝花楹盛开时，整条街都被染成浅紫。","博卡区 · 五月广场 · 马德罗港"],
  ["巴塞罗那","西班牙",2.168,41.393,"4–6 月 · 9–10 月","方形街区一直延伸向地中海。穿过高迪设计的彩色廊柱，在公园露台上看城市与海岸相接。","圣家堂 · 古埃尔公园 · 哥特区"]
 ];
 function travelView(body){
  const land="M361 501l-1 2 0 1 -7 0 -6 0 -4 -1 -2 -1 7 0 6 0 3 -1 1 -1 3 1ZM62 499l-5 1 -4 -1 -2 -1 -2 -1 2 -1 5 0 3 1 3 1 0 1ZM405 495l3 1 2 2 0 2 0 1 -5 1 -5 1 -5 0 -6 1 -8 0 -3 -1 0 -1 6 -1 3 -1 2 -1 1 -2 2 -1 2 -1 2 0 4 -1 5 1ZM176 482l4 0 4 -1 -2 2 -3 0 -4 0 -3 -1 1 -1 3 1ZM163 481l5 2 -2 0 -4 -1 -4 -1 2 0 3 0ZM243 477l3 0 4 0 1 2 -2 -1 -4 0 -3 0 -4 1 -3 -1 -2 -1 2 -1 4 1 4 0ZM335 474l0 1 -1 1 0 2 -4 0 -3 1 -4 -1 1 -1 -3 1 -4 0 -2 -1 0 -1 3 -1 2 -1 4 1 1 -2 0 -1 0 -2 1 -2 3 0 2 1 1 1 1 1 1 2 1 1ZM364 453l-1 1 -2 0 -3 0 -2 1 -2 0 -2 1 0 1 0 2 2 1 -2 0 -3 1 -2 1 -2 0 -2 2 0 1 1 1 2 1 2 1 2 1 2 1 0 1 1 1 2 1 0 1 1 3 1 1 0 1 1 1 0 2 -2 1 -2 1 -4 1 -1 1 -2 1 -5 1 -4 0 -3 1 -4 1 -3 1 -5 0 -5 0 -5 0 -5 0 1 1 5 1 3 1 2 1 -3 1 -5 -1 -5 1 0 1 0 2 3 1 1 1 4 1 6 0 6 1 4 1 5 1 8 0 7 1 5 1 6 1 3 2 1 1 4 -1 5 -1 5 -1 6 -1 6 -1 7 0 8 1 6 0 2 -1 4 -1 7 0 6 -1 6 0 6 -1 7 0 4 -1 -2 -1 -1 -1 0 -1 -6 0 -6 0 -6 0 -1 -1 1 -2 1 -1 4 0 5 -1 4 -1 4 -1 2 -1 4 -1 5 0 2 0 4 0 5 -1 3 0 4 -1 3 -1 4 -1 3 -1 3 -1 1 -1 -3 0 1 -2 2 -1 3 0 3 -1 3 -1 2 -1 2 -1 2 -1 4 0 1 1 4 0 0 -1 1 -1 4 0 0 1 4 0 4 0 4 0 3 0 1 1 4 -1 3 -1 3 0 3 0 3 -1 4 -1 2 0 2 -1 2 0 4 0 2 1 1 2 4 -1 1 -1 3 -1 4 0 1 1 3 -1 3 0 4 0 3 0 3 0 3 0 2 1 2 1 3 0 4 -1 3 0 3 0 3 0 3 0 3 -1 3 -1 3 0 2 -1 2 -1 2 -1 3 0 1 1 2 1 4 0 2 1 2 0 3 0 1 -2 3 0 3 -1 3 -1 3 0 3 -1 2 -1 3 0 2 0 3 -1 2 -1 3 0 2 0 1 -1 2 -1 3 -1 3 0 3 -1 2 1 3 0 2 1 1 1 2 1 2 1 4 0 2 1 2 1 3 0 3 -1 2 -1 3 1 3 0 3 1 3 0 3 0 2 3 0 1 0 1 -3 1 -3 1 1 1 3 0 0 1 -2 1 -1 2 2 1 4 0 3 -1 2 -1 1 -1 1 -1 2 -1 1 -1 2 -1 1 -1 4 0 3 0 3 -1 1 -1 1 -1 2 -1 3 -1 3 0 1 -1 2 -1 2 0 3 0 3 0 3 -1 3 0 2 0 2 -2 1 0 1 2 3 0 3 1 3 -1 3 1 3 0 2 -1 2 1 2 0 3 0 3 0 3 -1 3 1 2 -1 2 -1 2 -1 3 -2 2 0 3 1 2 1 4 2 2 0 3 0 3 0 4 -1 2 -1 2 -1 4 0 2 0 2 0 2 1 2 1 3 0 2 1 4 1 3 0 4 0 2 -1 2 -1 3 -1 2 1 3 0 3 0 3 0 3 0 2 0 3 0 3 -1 3 0 4 0 3 0 2 0 1 -2 0 -1 2 1 1 1 1 1 1 1 2 1 4 0 4 0 2 -1 4 0 3 0 4 1 3 0 3 1 -1 1 2 1 3 0 4 1 3 1 4 0 4 1 3 0 2 -1 2 1 3 0 2 1 4 0 4 1 1 1 3 1 3 1 3 0 4 0 3 0 3 0 4 1 3 0 3 1 4 0 2 1 -1 1 -1 1 -2 2 -1 1 -1 1 -4 0 -2 1 -4 1 -1 1 -2 1 -2 1 -2 2 0 1 -1 1 0 1 2 1 1 1 1 2 6 0 1 1 -5 1 -5 0 -6 0 -2 2 -1 2 -1 1 -2 1 4 1 2 1 2 1 4 1 4 1 5 1 7 1 1 1 9 1 3 1 8 -1 7 1 5 1 0 16 -1080 0 0 -16 3 -2 5 1 1 0 1 0 1 -1 1 0 1 0 4 2 4 -2 9 0 3 0 1 1 5 1 8 0 7 1 12 1 8 -1 13 1 7 1 8 -1 9 -1 0 -1 -11 0 -10 -1 -3 -1 -8 -1 1 -1 1 -2 1 -1 -1 -1 -5 -1 -2 -1 -5 -1 8 0 7 0 4 1 5 -1 5 -1 3 -1 -1 -1 -4 -1 -5 -1 -6 0 -5 -1 -6 0 -2 -1 -4 -1 -2 -1 -1 -3 1 0 3 1 5 0 5 -1 2 1 5 0 4 0 4 -1 3 -1 5 -1 0 -1 -1 -1 0 -1 4 0 2 1 5 -1 3 -1 4 0 4 0 4 -1 4 0 3 -1 3 0 2 0 4 0 4 0 4 0 4 0 4 0 5 1 4 -1 4 0 5 1 4 -1 3 0 4 -1 3 1 4 -1 3 -1 2 1 1 1 2 1 3 -1 4 1 4 1 3 1 5 -1 3 0 5 0 4 0 4 1 2 -1 -2 -1 -2 -1 -4 -1 -1 -1 -1 -1 -1 -2 2 0 4 0 4 0 4 1 3 1 1 1 4 0 4 -1 4 0 4 -1 3 1 4 0 2 -2 3 1 3 1 4 -1 2 1 4 1 4 0 4 1 2 -2 1 -1 3 2 4 -1 3 1 2 1 4 0 3 -1 3 -1 4 0 4 -1 4 0 3 -1 2 -1 1 -1 -1 -1 -1 -1 -1 -1 -1 -2 0 -1 -1 -1 1 -1 1 -1 1 -1 1 -2 -1 -1 0 -1 1 -1 2 -1 2 -1 2 -1 2 -1 1 -1 2 -1 2 -1 3 0 2 -1 2 -1 2 0 3 -1 1 -1 3 0 1 1 -1 1 -3 0ZM337 423l4 1 4 1 -1 2 -3 0 -2 -1 -1 1 -2 1 -4 -1 -2 0 -3 -1 -4 -2 -3 -1 -4 -3 2 0 5 2 4 1 1 -1 1 -2 3 -1 2 0 1 1 2 3ZM364 414l3 2 -1 1 -4 1 -2 -1 -2 1 -2 -1 4 -2 3 1 1 -2ZM751 410l-5 0 0 -1 1 -2 2 1 3 0 0 1 -1 1ZM976 383l3 1 2 0 2 -1 2 1 0 3 -1 1 0 3 -1 -1 -2 2 -1 0 -2 0 -2 -3 0 -2 -2 -3 0 -1 2 0ZM1059 384l1 1 2 -1 1 1 0 1 -1 2 -2 2 -2 1 1 2 -2 0 -3 1 0 2 -2 3 -3 1 -1 1 -3 0 -2 -1 -3 0 0 -1 1 -3 4 -3 2 0 2 -1 3 -2 1 -1 2 -3 1 0 0 -2 2 -2 1 2ZM1064 369l2 4 0 -2 1 0 1 3 2 1 2 0 2 -1 2 0 -1 3 -1 1 -2 0 -1 1 0 2 -1 2 -2 2 -2 1 -1 -1 -1 0 2 -3 -1 -1 -4 -1 1 -2 2 -1 0 -2 0 -2 -1 -2 -1 -2 -3 -2 -1 -2 1 -1 2 2 2 1 1 2ZM1041 327l-1 1 -1 -1 -3 -1 -2 -2 -1 -2 -1 -1 1 0 2 1 1 1 1 1 3 2 1 1ZM1075 313l1 1 0 1 -2 1 -2 -1 0 -1 1 -1 1 1 1 -1ZM1078 311l-2 1 0 -1 1 -1 1 0 2 -1 0 2 -2 0ZM0 311l0 -2 1 0 -1 2ZM1044 310l-1 1 -1 -2 2 1ZM1041 306l1 2 -1 0 -1 0 0 -1 0 -2 1 1ZM690 302l1 3 0 2 0 1 0 1 -1 -2 -1 1 1 2 -1 2 -1 0 0 3 -1 3 -1 4 -2 6 -1 4 -2 4 -2 1 -3 1 -1 -1 -3 -1 -1 -2 0 -2 -1 -3 0 -2 0 -2 2 -1 0 -1 1 -2 0 -2 0 -1 -1 -2 0 -3 1 -1 0 -2 2 0 2 -1 1 -1 1 0 2 -1 2 -2 1 -2 0 -1 1 0 2 -2 0 -2 1 -1 1 1 0 2 1 2ZM971 302l1 3 2 -1 1 1 1 1 0 1 0 3 1 1 1 1 0 2 0 2 1 2 3 1 3 2 2 1 -1 1 2 2 1 3 1 -1 1 2 1 -1 1 3 2 2 1 1 3 3 0 2 0 2 0 2 2 2 0 3 -1 1 -1 3 0 2 0 2 -2 3 -2 1 -1 2 -1 2 -1 3 -1 1 -1 2 0 2 0 1 -2 1 -3 0 -3 2 -1 1 -2 1 -3 -1 -1 -1 0 -1 -2 0 -2 2 -3 0 -1 -1 -2 0 -3 -1 -2 -2 -1 -2 0 -2 -2 -1 -3 0 1 -2 0 -2 -2 2 -3 1 2 -2 1 -2 1 -1 -1 -2 -2 2 -2 1 -1 3 -2 -2 0 -1 -2 -2 -2 -1 1 -1 -4 -2 -2 0 -3 -2 -5 1 -4 1 -4 1 -3 0 -3 1 -2 1 -1 1 -1 2 -3 0 -1 0 -3 -1 -2 1 -2 0 -2 2 -1 -1 -1 1 -2 1 -2 0 -2 0 -3 -2 -2 0 0 -2 2 -1 0 -1 0 -2 0 -2 -2 -3 0 -2 0 -2 -1 -2 -1 -2 -1 -2 -2 -2 0 -2 1 2 -1 -3 2 1 1 1 0 -2 -2 -2 0 -1 -1 -1 1 -2 1 -2 -1 -2 1 -2 1 3 1 -3 2 -1 2 -1 2 -1 1 0 1 0 3 -1 2 0 0 -1 1 0 1 0 4 -1 1 -1 1 -2 2 -1 0 -2 0 -1 2 -3 1 3 2 -1 -1 -1 0 -2 2 1 0 -2 2 -2 1 -1 1 0 0 -1 1 0 0 -1 2 0 1 -1 2 2 2 2 2 0 2 0 -1 -2 2 -2 1 -1 0 -1 1 -1 2 -1 1 0 3 -1 0 -1 -3 -1 2 -1 2 1 2 1 2 1 1 0 2 1 2 -1 1 0 2 1 -1 2 -1 1 -1 0 0 1 -1 2 -1 1 1 1 2 2 2 1 2 1 2 1 1 0 1 1 1 1 3 1 2 -1 0 -2 1 -1 0 -1 1 -3 0 -1 0 -1 0 -2 0 -2 1 -1 -1 -1 1 -1 0 -2 0 -1 2 -1 0 1 1 2 0 1 0 1 2 2 0 1 0 1ZM1026 292l1 1 -2 0 -1 -1 2 0ZM902 292l-1 0 -4 -2 3 -1 1 1 1 1 0 1ZM1023 291l-2 0 -1 -1 -1 0 0 -1 2 0 1 1 1 1ZM1025 290l-3 -2 0 -2 1 0 1 2 1 2ZM913 291l-2 1 -1 0 1 -1 1 -2 3 -1 0 -1 3 -1 2 0 1 0 1 0 -1 1 -3 1 -3 1 -2 2ZM894 285l1 1 2 0 0 1 -3 1 -2 0 -2 0 1 -2 2 0 1 -1ZM909 285l-1 2 -4 1 -4 -1 0 -1 2 0 2 1 2 -1 3 -1ZM1020 286l0 1 -3 -2 -1 -1 -1 -1 1 1 3 1 1 1ZM1013 283l-1 0 -1 0 -2 -2 1 0 1 1 2 1ZM866 281l6 1 0 -2 6 2 1 2 4 0 4 2 -3 1 -4 -1 -2 0 -3 0 -3 -1 -4 -1 -2 0 -1 0 -6 -1 0 -1 -3 0 2 -3 4 0 2 1 1 0 1 1ZM944 280l-1 2 -1 -3 1 -1 0 -1 1 1 0 2ZM1008 281l-1 1 -1 -1 -2 -2 0 -3 0 1 1 1 2 2 1 1ZM996 277l-2 1 0 1 -2 0 -1 1 -2 0 -2 -1 -2 -1 0 -1 3 1 2 0 0 -2 1 2 1 -1 1 -1 2 -1 0 -1 1 -1 1 1 0 2 -1 1ZM922 271l-1 1 -2 0 -1 -1 3 -1 1 1ZM931 270l2 3 -3 -2 -3 0 -1 0 -2 0 0 -1 4 -1 3 1ZM999 274l-1 1 0 -1 -1 -2 -1 -1 -2 -1 -2 -1 1 0 1 0 1 1 2 1 1 1 1 1 0 1ZM942 264l1 5 3 2 3 -3 3 -2 3 0 3 1 2 1 3 1 5 2 6 2 2 1 1 2 1 1 5 2 1 2 -3 0 1 2 2 2 2 3 2 0 0 2 2 0 -1 1 3 1 0 1 -2 0 -1 -1 -2 0 -3 -1 -3 -2 -1 -1 -2 -3 -4 -1 -2 1 -2 1 0 2 -2 1 -2 -1 -3 0 -3 -2 -3 -1 0 1 -4 0 1 -2 2 -1 -1 -3 -1 -3 -6 -2 -3 -1 -4 -2 -1 1 -1 0 -1 -1 0 -1 -2 -2 3 -1 2 0 -4 0 -1 -2 -3 -1 -1 -1 4 -1 1 -1 5 1 0 1ZM916 257l-3 3 -2 0 -3 0 -5 0 -2 0 -1 3 3 2 1 -1 6 -1 0 1 -2 0 -1 2 -2 1 2 4 0 1 3 3 -1 2 -1 1 -1 -1 1 -3 -3 2 -1 -1 1 -1 -2 -2 0 -3 -2 1 0 3 0 5 -2 0 -1 -1 1 -3 -1 -3 -1 0 -1 -2 2 -2 0 -2 1 -4 1 -2 3 -2 2 1 4 0 3 0 3 -2 1 1ZM926 258l0 2 -2 0 0 2 1 1 -1 1 -1 -2 -1 -4 1 -2 1 -2 0 2 2 0 0 2ZM857 279l-3 0 -2 -3 -4 -2 -2 -2 -2 -3 -1 -2 -3 -4 -2 -3 -1 -2 -1 -2 -3 -2 -1 -3 -3 -2 -3 -3 0 -1 2 0 4 0 3 3 2 2 2 1 3 4 3 0 2 2 2 2 3 2 -2 2 2 1 1 0 1 2 1 2 2 0 1 2 0 4 -1 5ZM894 256l3 2 -4 1 -1 2 1 2 -3 2 0 3 -2 5 0 -1 -3 1 -2 -2 -2 0 -1 -1 -4 1 -1 -1 -2 0 -2 0 -1 -4 -1 -1 -2 -3 0 -2 0 -3 2 -2 2 1 3 -1 0 -2 1 -1 4 0 2 -3 2 -2 1 -1 2 -1 3 -2 1 -3 1 0 2 2 0 1 2 1 3 1 -1 1 -2 0 1 2 -2 1 -2 2 2 3 0 2ZM919 236l0 2 1 1 -1 3 -2 -3 -1 2 1 2 -1 1 -3 -1 -1 -3 1 -1 -2 -2 -1 2 -2 0 -2 1 0 -1 1 -2 2 -1 1 -1 2 1 2 -1 0 -1 2 0 0 -2 3 1 0 2 0 1ZM784 242l-3 1 -1 -2 -1 -5 1 -4 3 1 1 2 1 3 0 4 -1 0ZM357 231l-2 0 -1 0 1 -1 0 -1 2 -1 0 3ZM912 230l-1 1 -1 2 -1 1 -2 -2 1 -1 1 -1 0 -2 1 0 0 2 2 -3 0 3ZM896 233l-4 3 1 -2 2 -2 2 -2 2 -3 0 2 -2 2 -1 2ZM906 225l1 1 2 0 0 2 -1 1 -2 1 0 -2 0 -1 0 -2ZM917 225l0 3 -2 -1 0 1 1 2 -2 1 0 -3 -1 0 0 -1 2 0 0 -1 -2 -3 3 0 1 2ZM905 222l-1 2 -1 -1 -2 -2 3 0 1 1ZM904 205l2 1 1 0 0 2 1 2 -1 2 -2 1 0 3 0 2 2 0 1 0 4 2 0 1 1 1 -1 1 -2 -1 -1 -2 -1 1 -2 -1 -3 0 -1 -1 0 -1 1 -1 -1 0 0 1 -2 -2 0 -1 0 -3 1 1 0 -5 1 -3 2 0ZM343 206l-1 1 -2 0 -2 0 0 -1 1 -1 2 0 2 1ZM309 207l-1 1 -1 -1 -2 -1 2 -1 0 1 2 0 2 1 -2 0ZM322 201l3 1 0 -1 3 0 1 1 1 0 1 1 1 0 0 1 2 0 1 1 -1 1 -1 0 -2 0 -1 0 -2 0 -1 0 -1 2 -1 0 0 -1 -2 -1 -2 1 -1 -1 -2 1 -1 -1 0 -1 3 0 2 1 1 -1 -1 -1 0 -1 -2 -1 0 -1 2 0ZM871 205l-3 1 -2 -1 0 -2 1 -1 4 -1 1 0 1 1 -1 1 -1 2ZM73 204l-1 0 0 -1 0 -1 0 -1 0 -1 1 0 1 1 1 0 1 1 0 1 -2 0 -1 1ZM72 199l-1 0 -1 0 0 -1 1 0 1 1ZM70 197l0 1 -2 0 0 -1 2 0ZM67 197l-1 0 -1 -1 1 0 1 1ZM62 195l-1 0 0 -1 1 0 0 1ZM301 193l1 1 3 -1 1 1 3 2 1 1 1 0 2 1 0 1 2 0 2 1 0 1 -2 0 -2 0 -2 0 -4 0 2 -1 -1 -1 -2 0 -1 -1 -1 -2 -2 0 -3 0 -1 -1 -3 -1 -2 0 2 -1 -3 0 -2 1 -2 1 -2 1 -1 -1 2 -1 0 -1 2 0 1 -1 2 0 1 -1 3 1 2 0 3 1ZM307 190l-1 -2 -1 -1 0 -2 1 0 1 3 0 2ZM904 193l-2 2 -1 -2 -1 -3 2 -3 2 -2 2 1 -1 2 -1 5ZM307 181l-4 1 0 -1 1 -1 2 0 1 1ZM309 181l-1 2 0 -2 -1 -1 2 1ZM944 159l0 1 -1 1 -2 -1 -1 1 -1 2 -2 -1 0 -1 2 -2 1 0 2 -1 2 1ZM644 154l-2 1 0 1 -3 1 -2 0 0 -1 1 0 1 -1 2 0 3 -1ZM611 154l2 1 2 0 2 0 2 0 -1 1 -4 0 -3 -1 0 -1ZM587 146l-2 3 1 1 -1 1 -2 -1 -2 0 -4 -2 1 -1 3 0 3 0 3 -1ZM568 137l1 2 0 4 -1 0 -2 1 -1 -1 0 -3 -1 -2 2 0 2 -1ZM963 150l-1 2 0 1 -1 3 -4 1 -5 0 -5 4 -2 -2 0 -2 -5 1 -4 1 -3 0 3 3 -2 5 -2 1 -1 -1 0 -3 -2 -1 -1 -2 3 -1 2 -2 3 -1 2 -2 6 -1 3 0 3 -5 2 2 5 -3 1 -2 2 -3 0 -4 1 -2 3 0 2 4 0 2 -3 3 0 4ZM569 135l-1 2 -2 -1 0 -2 0 -1 2 -1 1 3ZM972 128l2 1 2 -1 1 3 -5 1 -2 3 -5 -2 -2 3 -3 0 -1 -3 2 -2 3 0 1 -4 1 -3 3 3 3 1ZM349 121l2 1 3 0 -2 1 -1 0 -3 -1 -1 -1 1 -1 1 1ZM355 114l-2 0 -4 -1 -3 -2 1 0 4 1 3 1 1 1ZM169 115l-1 1 -5 -1 -1 -2 -3 -1 -3 -1 -1 -2 3 0 2 1 3 0 1 1 1 2 3 1 1 1ZM372 109l-2 3 2 -1 2 0 -1 1 2 1 2 -1 3 1 -1 2 2 0 0 2 1 1 -1 3 -2 0 -2 0 1 -3 -1 0 -3 2 -2 0 2 -1 -3 -1 -3 0 -6 0 0 -1 2 -1 -2 -1 3 -1 3 -5 2 -2 2 -1 2 0 -1 1 -1 2ZM142 99l3 0 -1 3 2 2 -1 0 -2 -1 -1 -1 -1 -1 -1 -2 0 -1 2 1ZM971 109l3 5 -4 -1 -2 4 3 3 0 3 -3 -2 -2 2 0 -2 0 -3 0 -4 0 -2 1 -4 -2 -3 0 -4 3 -1 -1 -2 1 0 1 2 1 3 0 3 1 3ZM520 104l-6 2 -4 0 3 -4 -2 -3 4 -2 2 -1 3 -1 3 2 -2 2 1 3 -2 2ZM578 94l-2 3 -3 -2 0 -1 4 -1 1 1ZM81 90l-3 1 -2 -1 0 -1 3 -1 1 -1 2 0 2 1 -3 2ZM531 85l-3 3 3 0 3 0 -1 2 -2 3 3 0 3 4 2 1 2 3 0 1 4 1 0 2 -2 1 1 1 -2 2 -4 0 -5 0 -2 0 -2 1 -3 0 -2 1 -1 0 4 -4 3 0 -5 -1 -1 -1 3 -1 -1 -2 0 -1 5 0 0 -2 -2 -2 -4 0 0 -1 1 -2 -1 0 -2 1 0 -3 -1 -1 1 -3 2 -3 2 0 4 0ZM43 81l-2 1 -2 -1 -1 -1 3 0 2 0 0 1ZM302 75l-1 1 -1 0 -1 -1 1 -1 1 0 1 1ZM294 73l-3 2 -2 -1 -1 0 2 -2 4 0 0 1ZM25 70l2 0 2 0 2 1 3 0 -3 1 -2 -1 -1 0 -3 0 0 -1ZM285 64l0 1 2 0 1 1 4 1 3 1 0 1 3 0 2 1 -3 1 -5 -1 -1 -1 -3 1 -5 2 -1 -2 -4 0 3 -1 0 -2 1 -3 3 0ZM496 62l0 2 3 2 -4 2 -8 2 -3 1 -4 -1 -8 -1 3 -1 -7 -2 5 0 0 -1 -6 -1 2 -2 5 0 4 2 5 -2 4 1 4 -2 5 1ZM312 60l-3 0 -1 -2 2 -1 2 -1 3 1 0 1 -1 1 -2 1ZM15 61l2 1 -1 -2 8 0 6 3 -3 1 -5 1 0 3 -1 0 -3 0 -2 -1 -4 -1 -1 -1 -3 -1 -3 1 -2 -1 1 -1 -4 0 2 2 -2 1 0 -12 7 2 8 3 0 2ZM253 54l-2 1 -4 -1 -2 0 -4 -1 2 -1 2 -1 4 0 1 1 1 1 2 1ZM1080 49l-3 0 -1 -1 4 -2 0 3ZM4 48l-4 1 0 -3 3 0 4 1 0 1 -3 0ZM268 53l0 3 4 -3 4 2 -1 2 3 2 3 -2 2 -2 0 -4 5 1 4 0 4 2 0 1 -2 2 2 1 0 2 -6 2 -4 0 -3 -1 -1 2 -3 2 -1 2 -3 2 -5 0 -2 1 0 2 -4 0 -3 3 -4 3 -1 3 0 3 4 1 2 2 1 3 4 -1 6 1 3 2 2 1 4 1 3 1 5 0 3 1 0 2 1 3 2 4 4 2 3 -1 1 -3 -1 -4 -2 -2 4 -1 4 -3 1 -2 0 -2 -2 -2 -4 -2 4 -4 -1 -2 -1 -5 2 -1 5 1 3 0 2 0 3 1 4 1 1 2 5 0 0 2 1 4 3 1 2 1 4 -1 3 -4 2 -1 3 3 3 3 4 4 -1 2 4 2 2 1 5 1 2 1 1 3 3 0 1 1 0 4 -2 1 -2 1 -5 1 -4 2 -5 1 -7 -1 -4 0 -3 0 -3 2 -4 2 -4 4 -3 3 2 -1 5 -4 6 -2 5 -1 2 2 -2 2 1 3 1 2 3 2 5 -1 3 -3 1 2 2 1 -4 2 -7 2 -3 1 -3 2 -2 0 0 -2 5 -3 -5 0 -3 1 0 1 -3 1 -3 1 -3 1 -2 2 0 2 1 2 1 0 -1 -1 1 0 0 1 -2 1 -1 0 -3 0 -1 0 -2 0 -2 1 4 0 1 0 -4 1 -2 0 -1 1 1 0 -1 2 -2 2 0 -1 -1 0 -1 0 1 1 1 1 0 1 -1 1 -2 2 1 -2 -2 -1 0 -2 -1 1 1 2 -2 -1 2 1 0 3 1 0 0 1 1 3 -2 3 -3 0 -2 2 -2 0 -1 2 -1 1 -3 1 -2 2 -1 2 0 2 0 2 1 2 1 3 0 1 2 3 0 2 0 2 -1 1 -1 1 -2 -1 0 -1 -1 -1 -2 -2 -1 -2 -1 -2 1 -2 -1 -1 -2 -3 -1 0 -3 1 -1 0 -1 -1 -2 -1 -4 0 -2 0 -3 0 -1 0 1 1 0 2 0 1 -1 -1 -1 1 -3 0 -2 -2 -2 0 -3 0 -2 0 -2 1 -3 2 -3 1 -1 2 -1 1 0 2 0 1 1 1 -2 3 0 2 0 4 -1 2 1 1 1 2 0 2 2 2 1 2 1 2 3 0 2 2 2 -1 3 -1 2 0 2 -1 2 -1 0 -2 1 -2 0 -1 2 -1 3 0 3 0 2 -1 1 1 -1 1 -1 2 -1 2 1 1 -1 1 -1 2 0 -1 -1 0 0 1 1 0 0 1 -1 1 0 1 0 1 0 1 -1 1 -1 1 1 1 0 -1 1 1 1 0 0 -1 1 0 0 1 1 -1 1 1 2 0 1 -1 1 0 1 0 1 0 1 0 1 0 1 1 1 1 1 0 1 1 -1 0 0 1 0 1 0 1 -1 1 0 2 1 0 0 2 -1 0 0 1 0 1 -1 1 1 1 1 2 1 1 1 1 1 1 0 1 2 0 1 1 1 -1 1 0 2 -1 1 -1 2 0 0 1 1 0 2 0 1 1 1 1 1 0 3 -2 1 0 0 -1 1 -3 1 -1 2 0 0 -1 3 0 2 -1 1 -1 2 -1 1 0 1 1 -1 1 -2 1 1 1 0 2 -1 1 1 3 1 0 1 -3 -1 -1 0 -2 4 -1 -1 -2 1 0 1 2 2 0 2 1 0 1 3 0 3 0 2 1 2 1 2 -1 0 -1 4 0 3 0 -2 1 1 1 2 0 3 2 0 2 2 0 1 1 2 1 2 2 0 2 1 0 1 1 2 1 3 1 0 -1 3 0 3 1 1 0 2 1 4 2 0 2 1 -1 1 2 1 5 2 1 0 2 -2 2 1 1 5 1 0 3 3 -2 3 1 5 2 2 1 -1 2 4 -1 6 2 4 0 4 2 4 3 3 1 2 0 1 1 1 4 1 2 -1 5 -2 2 -4 4 -2 4 -2 2 -1 0 -1 2 0 6 0 5 -1 2 -1 1 0 4 -3 4 -1 3 -2 1 -1 2 -3 0 -5 1 -2 1 -3 1 -4 3 -2 3 -1 2 1 2 -1 3 -1 1 -2 2 -3 5 -3 2 -2 2 -1 3 -2 1 -1 2 -4 2 -2 -1 -2 1 -2 -2 -2 0 -2 -1 0 1 3 3 0 2 2 1 0 2 -3 4 -5 1 -6 1 -3 -1 1 2 -1 3 1 1 -2 1 -3 1 -3 -2 -1 1 0 3 2 1 2 -1 1 2 -3 1 -3 1 0 4 -1 1 -3 0 -2 2 -1 2 3 2 3 1 -1 2 -3 2 -2 4 -3 1 -1 1 1 3 2 2 -2 0 -2 0 -2 1 -3 1 0 2 -1 1 -4 -1 -3 -2 -4 -2 -1 -2 1 -2 -1 -2 -1 -5 1 -3 4 -2 -5 -1 3 -3 1 -5 3 1 2 -6 -2 -1 -1 4 -2 0 1 -5 1 -5 1 -2 -1 -3 0 -4 1 0 2 -4 2 -5 2 -5 -1 -4 1 -3 0 -3 1 -4 1 -6 1 -6 1 -7 0 -5 -1 -4 -3 -2 0 -1 -6 -3 -6 -3 -2 -2 -1 -3 -2 -4 -3 -6 -3 -6 -1 -1 -1 -2 -3 -2 -2 -2 1 -1 -1 -3 1 -2 2 -2 2 -2 -1 -1 -1 1 -2 -1 1 -1 -1 -3 1 0 1 -2 1 -2 0 -1 1 -1 2 -1 0 -1 1 0 0 -2 1 -1 1 0 1 -2 2 -2 -1 0 0 -2 -1 -3 1 -1 0 -2 -2 -2 -1 -1 0 -1 0 -1 -1 -1 -1 -1 -2 0 0 1 -1 1 -1 0 0 1 1 1 -1 1 -2 0 0 -1 -1 0 -1 0 0 -1 -1 -1 -1 0 -1 0 -1 1 0 -1 -2 0 0 -1 0 -1 -1 -1 -1 0 -1 -1 0 -1 -1 0 0 1 -1 -1 -1 0 0 -1 0 -1 -1 -1 1 0 -1 -1 -2 -1 0 -1 -2 -1 -1 -2 1 0 0 -1 -1 0 -1 1 -1 0 -2 -1 -1 0 -1 -1 -1 0 -2 -1 -2 0 -1 0 -2 -2 -3 -3 -2 -1 -2 -1 -2 1 -2 1 -2 0 -2 -1 -2 0 -3 -2 -2 0 -3 -2 -3 -1 -1 -1 -1 0 -4 -1 -1 -1 -3 -2 -1 -2 -1 -1 1 -1 -1 0 1 -1 0 -1 -1 -2 0 -1 -1 -1 -3 -3 -3 -3 -1 -2 -3 -1 0 -2 -1 -1 -2 -1 -1 -3 -2 0 -1 -1 -2 -2 0 -1 -1 -2 -1 -2 0 -2 -3 -1 -1 0 -1 0 -1 1 1 1 0 3 1 1 2 2 1 1 1 1 1 2 1 0 0 1 2 2 1 3 1 1 1 2 0 1 1 0 2 2 1 1 -2 2 -1 -2 -2 -2 -2 -1 -2 -1 1 -2 -1 -2 -1 -1 -2 -1 -1 0 -1 -1 -1 0 -2 -2 1 0 1 -1 1 -2 -3 -2 -2 -1 -1 -2 -1 -2 -1 -2 -1 -3 -1 -1 -2 -2 -1 0 -1 -1 -1 0 -1 -1 -3 0 -1 -1 0 -1 -3 -3 -3 -5 -1 -1 -2 -3 -1 -2 -1 -2 0 -2 0 -3 -1 -2 2 -3 0 -6 0 -4 -1 -2 -1 -2 5 1 1 3 1 -1 -1 -3 -1 -2 -6 -3 -2 -1 -5 -1 -2 -3 0 -2 -3 -1 -1 -3 -4 -2 0 -1 -1 -2 -3 0 -1 -3 -4 -3 -1 -2 -3 -1 -5 0 -3 -1 -7 -3 -2 0 -6 -1 -4 0 -6 -1 -3 -2 -4 1 1 2 -2 0 -3 1 -3 1 -3 1 -1 -2 2 -3 3 -1 -1 -1 -4 2 -2 2 -4 2 2 1 -3 3 -3 1 -3 1 -1 1 -4 2 -1 1 -4 1 -2 0 -3 1 -3 1 -2 1 -5 1 -1 -1 3 -1 3 -1 4 -2 3 0 2 -1 4 -2 1 -1 2 -1 0 -2 2 -2 -4 1 -1 0 -1 1 -2 -2 -1 1 -1 -1 -3 1 -2 0 0 -2 0 -1 -2 -1 -3 1 -3 -2 -2 -1 0 -1 -2 -2 1 -1 2 -2 1 -1 3 -1 2 1 2 -2 2 1 3 -1 -1 -2 -2 0 3 -1 -2 0 -3 0 -1 1 -3 -1 -4 1 -4 -1 -2 -1 -3 -2 4 -1 7 -2 2 0 0 2 6 0 -2 -2 -4 -1 -2 -2 -3 -1 -4 -1 1 -2 6 0 3 -1 1 -2 3 -1 3 0 6 -2 3 1 4 -2 5 1 2 1 1 -1 5 1 5 1 3 -1 6 1 6 1 2 0 4 0 5 0 3 1 6 1 4 1 3 0 3 -1 4 -1 4 0 5 -1 5 -1 2 2 2 -1 1 -1 2 0 5 3 4 -2 0 2 4 -1 1 -1 4 1 4 1 7 1 4 0 3 0 4 2 -4 1 6 1 8 0 2 -1 3 2 4 -2 -3 -1 1 -1 4 0 3 0 2 0 3 2 3 0 6 1 4 0 5 0 -1 -2 3 -1 5 1 0 3 2 -2 2 0 1 -3 -3 -2 -3 -1 0 -4 3 -2 4 1 3 1 4 3 -2 2 5 1ZM197 42l-1 1 7 -1 4 2 3 -2 3 1 2 3 2 -1 -2 -3 2 -1 3 1 4 1 2 3 1 2 5 2 5 1 0 1 -5 0 2 2 -1 1 -6 -1 -5 -1 -3 1 -6 1 -9 0 -4 0 -2 -1 -4 -1 -2 0 -4 -2 2 0 5 -1 4 0 4 0 -6 -1 -6 0 -5 0 -1 -1 7 -1 -5 0 -5 -1 2 -2 2 -1 8 -2 3 1ZM226 41l-2 2 -5 -2 1 -1 4 0 2 1ZM311 42l0 1 -3 -1 -3 0 -3 1 -1 0 -4 -2 0 -1 2 0 7 0 5 2ZM280 42l3 1 2 -2 8 -1 5 3 0 2 6 -1 3 -1 6 1 4 2 1 1 5 -1 3 2 8 1 2 2 3 2 -5 2 7 2 4 0 5 3 4 0 0 3 -6 3 -3 -1 -5 -3 -4 0 0 2 3 2 4 1 1 1 2 3 -1 2 -4 -1 -7 -2 4 2 3 2 1 1 -9 -1 -6 -2 -4 -1 1 -1 -4 -2 -5 -1 1 1 -9 0 -3 -1 2 -2 6 0 6 0 -1 -1 1 -2 4 -3 -1 -1 -1 -1 -5 -2 -6 -1 2 0 -3 -2 -3 0 -2 -2 -1 1 -6 1 -11 -1 -6 -1 -5 0 -3 -1 4 -2 -5 0 -1 -3 3 -2 3 -2 8 0 -3 2ZM239 39l4 1 5 0 1 1 -3 1 4 1 0 3 -5 1 -3 0 -2 -1 -8 -3 1 0 6 0 -4 -2 4 -2ZM971 41l-5 0 -6 0 2 -1 4 -1 4 2 1 0ZM260 43l-3 2 -3 0 -2 -3 0 -1 2 -2 2 0 7 0 5 0 -4 3 -4 1ZM179 47l-8 1 -2 -1 -7 -2 1 -1 3 -2 2 -2 -3 -2 10 0 5 0 7 0 3 1 3 2 -3 0 -8 2 -3 3 0 1ZM992 36l-3 1 -5 0 -6 -2 1 0 6 0 7 1ZM259 36l-1 1 -5 0 -3 -1 1 -1 4 -1 3 1 1 1ZM975 34l-2 3 -11 -1 -5 1 -6 -2 2 -2 3 0 8 0 11 1ZM244 31l3 1 0 2 -1 2 -5 0 -4 0 0 -2 -5 0 0 -2 4 0 4 -1 4 0ZM215 32l2 1 2 0 3 0 1 2 -2 1 -10 0 -8 2 -4 0 -1 -1 7 -1 -14 0 -4 -1 4 -3 3 0 8 1 6 1 5 1 -4 -3 2 -1 3 0 1 1ZM713 49l-2 0 -10 0 -1 -2 -5 0 -1 -2 3 -1 0 -1 6 -3 -2 0 7 -3 -1 -1 7 -2 10 -2 9 0 6 -1 5 -1 3 1 -2 1 -11 2 -9 1 -10 3 -4 3 -5 3 1 2 6 3ZM256 30l3 1 6 0 3 1 -1 1 4 0 1 1 4 0 5 1 5 -1 6 0 5 0 3 1 0 1 -1 1 -5 1 -4 -1 -8 1 -6 0 -5 -1 -8 -1 -1 -1 -1 -2 -3 -1 -6 0 -3 -1 1 -1 6 0ZM191 28l0 2 -2 1 -3 1 -6 1 -4 0 -5 0 6 -3 6 -2 4 1 4 -1ZM861 30l1 2 2 -1 9 0 7 1 2 1 0 2 -4 1 -8 2 -2 0 4 1 4 1 3 -1 2 2 1 -1 5 0 9 0 1 2 13 0 0 -2 6 0 5 0 5 2 1 2 -2 1 4 2 5 2 3 -4 5 2 5 -1 5 1 3 -1 5 1 -3 -3 4 -2 28 2 2 2 8 2 12 0 6 0 2 2 0 2 4 1 4 -1 5 0 6 1 6 -1 5 3 3 -1 -2 -2 1 -1 10 1 6 -1 9 2 4 1 0 12 -4 1 -4 0 3 2 2 2 1 1 0 1 0 1 -6 -1 -8 3 -3 0 -5 2 -4 2 -1 1 -4 -2 -8 3 -1 -1 -3 1 -4 -1 -1 2 -4 3 0 1 4 1 -1 5 -3 0 -1 2 1 1 -5 2 -1 3 -4 1 -1 3 -5 3 -1 -2 -1 -4 -2 -7 2 -4 2 -2 0 -1 5 -1 5 -4 6 -3 5 -2 2 -5 -3 1 -2 2 -8 3 -2 -3 -8 1 -7 5 2 2 -7 0 -4 1 0 -3 -5 0 -3 2 -10 -1 -9 1 -10 6 -12 7 5 0 2 2 2 1 2 -2 4 0 4 4 0 2 -2 3 0 4 -2 5 -4 4 -1 2 -4 4 -4 3 -2 2 -4 2 -2 0 -2 -2 -4 2 -1 1 -1 0 -1 1 -1 1 0 2 -1 1 -1 1 -1 0 -2 1 -1 1 0 1 -1 0 1 1 2 1 3 4 0 2 0 3 -1 2 -2 0 -3 2 -3 0 0 -2 1 -2 -2 -3 3 -1 -2 -2 -2 -1 0 1 -1 0 0 -1 -1 0 -1 0 1 -2 1 0 -1 -1 1 -1 0 -1 -2 0 -1 -1 -4 1 -3 1 -3 1 2 -1 -1 -1 3 -2 -2 -2 -3 1 -3 2 -2 2 -3 0 -1 2 1 2 3 0 0 2 2 1 3 -3 3 2 2 0 1 1 -5 1 -1 2 -3 1 -2 2 4 2 1 3 2 3 2 2 0 2 -2 1 1 2 1 1 0 2 -1 2 -2 1 -2 3 -2 4 -3 3 -4 3 -4 3 -4 0 -2 1 -1 -1 -1 2 -4 1 -4 1 -1 3 -1 0 -1 -2 1 -1 -4 -1 -2 0 -4 3 -2 3 -1 2 2 3 3 4 3 2 2 2 1 6 0 5 -3 2 -3 2 -3 2 -4 3 -1 -2 1 -2 -2 -1 -3 -1 -1 -1 -1 -4 -3 -1 -3 0 1 -2 -3 0 0 3 -2 4 -1 3 1 2 2 0 1 3 0 3 2 1 2 1 1 1 1 1 2 1 1 2 0 2 0 2 0 1 1 2 1 0 1 3 0 1 -2 0 -3 -2 -4 -2 0 -2 -2 -2 0 -2 -1 -2 0 -2 -1 -1 -1 -2 0 -1 -2 -2 -1 -1 -1 2 -1 -2 1 -2 1 -3 -1 -2 1 -2 -1 -2 1 -3 -2 -2 -1 -4 0 -3 -2 -3 -1 2 -4 2 -2 0 -1 -1 1 -4 -1 -3 -2 -3 0 -1 -2 -1 -2 -2 -1 -2 0 -1 0 -2 -2 -1 -3 0 1 1 -1 1 -1 0 -1 0 -1 0 -1 0 0 1 -2 0 -4 1 0 2 -2 2 -4 2 -3 3 -2 2 -3 2 0 1 -2 1 -3 1 -1 0 -1 3 1 3 0 3 -1 3 0 5 -2 0 -1 2 1 1 -3 1 -1 2 -1 1 -3 -3 -2 -4 -1 -3 -1 -1 -1 -3 -1 -4 -1 -2 -2 -4 -2 -6 -1 -4 0 -3 0 -3 -4 2 -3 -1 -4 -3 2 -1 -1 -2 -3 -2 -3 -1 -1 -2 -2 -2 -5 0 -5 0 -5 1 -5 -1 -3 -1 -4 0 -1 -4 -2 0 -2 0 -3 2 -4 -1 -3 -3 -2 -1 -2 -2 -3 -4 -1 0 -2 -1 -1 1 -2 0 1 1 -1 1 1 2 1 3 2 1 0 1 2 1 1 1 -1 1 1 1 1 1 0 1 0 1 0 -2 1 -2 1 0 1 1 0 1 -1 2 1 1 0 1 3 -1 2 1 2 0 2 -2 2 -2 2 -2 1 -1 0 1 0 1 0 2 2 2 1 1 2 1 2 0 2 2 0 1 1 0 0 1 -1 2 0 1 -1 1 -2 2 -1 0 -1 0 0 2 0 2 -1 0 -2 1 0 2 -1 0 -2 0 -1 1 0 1 -2 1 -1 0 -2 1 -2 0 -2 1 0 1 0 1 -3 1 -5 2 -3 2 -1 0 -1 0 -2 1 -2 1 -2 0 -1 0 -1 1 -1 0 0 1 -2 0 -3 0 0 -2 0 -1 -1 -1 0 -2 -1 -2 0 -1 0 -1 0 -1 0 -1 -1 -1 0 -1 -2 -1 -1 -3 -1 -2 -2 -3 -2 0 -2 -3 0 -2 0 -2 -2 -3 -1 -1 -2 -1 -1 -2 1 0 -1 -2 -1 0 -1 -3 -2 -2 -2 -2 -1 0 0 -2 0 -1 1 -1 0 -1 -1 2 -1 2 -1 2 -1 -1 -2 -1 -2 -5 0 1 1 3 2 3 2 5 1 1 1 2 3 3 -1 1 1 2 3 2 1 1 1 3 -1 0 0 4 1 3 2 1 1 1 2 3 1 3 1 2 5 3 1 1 2 2 1 1 1 1 1 1 0 1 -2 1 1 1 1 0 1 1 1 2 2 0 3 -1 3 0 3 -1 1 -1 1 0 2 0 1 0 1 -1 2 0 1 -1 1 0 0 1 0 2 0 1 0 1 -1 3 -2 4 -2 4 -2 4 -3 3 -3 4 -3 3 -5 3 -3 2 -3 4 -1 1 0 1 -2 1 -1 1 -1 1 -1 2 -1 1 0 2 -1 1 -2 4 0 1 2 2 0 2 0 1 0 1 1 2 1 3 1 1 0 1 0 3 1 3 0 5 0 1 -1 2 -1 2 -2 2 -2 1 -4 2 -3 3 -1 1 -2 2 -2 0 0 2 2 3 0 2 1 0 0 3 -1 2 1 0 -1 1 -1 1 -2 1 -4 2 -1 1 0 1 1 1 -1 1 0 2 -1 3 0 1 -2 2 -1 0 -1 2 -1 1 -2 2 -3 4 -2 1 -3 2 -3 1 -1 0 -1 1 -1 -1 -2 1 -3 -1 -2 1 -1 0 -3 1 -3 0 -2 1 -1 0 -1 -1 -1 0 -2 -1 0 -2 -1 -2 1 -1 0 -2 -2 -3 -2 -2 -2 -4 -2 -3 -1 -2 -1 -3 -1 -2 -1 -4 0 -4 0 -2 -1 -1 -2 -2 -2 -4 0 -2 -3 -3 0 -2 0 -2 0 -3 1 -2 1 -2 1 -2 0 -2 2 -2 1 -1 0 -2 0 -2 -1 -1 -1 -2 0 -1 0 -1 1 -1 -1 -3 -1 -2 -1 -2 0 -1 0 -1 -1 -2 -3 -3 -3 -3 -2 -3 -2 -3 0 -1 1 -1 1 -2 0 -2 1 -4 0 -2 -1 -2 -1 -1 -1 -1 -1 0 1 -1 -4 1 -1 0 -1 0 -2 0 -2 -2 -1 -2 -2 -2 -2 0 -3 0 -2 1 -3 0 -5 2 -1 1 -3 1 -3 -1 -1 0 -2 -1 -2 0 -4 1 -2 1 -3 1 -1 0 -3 -1 -3 -3 -2 -1 -2 -2 -1 -1 -2 -1 -2 -1 0 -1 -1 -3 -1 -1 -1 -2 -1 0 -1 -1 0 -1 -1 -1 -2 -1 -1 -1 -1 0 0 -1 -1 -1 -1 -2 1 -2 -1 -2 -2 -1 1 -1 2 -2 1 -1 -1 -2 1 -2 1 -2 -1 -3 0 -2 0 -1 -1 -2 -1 -1 0 -1 0 -2 1 0 1 -2 0 -1 1 -2 2 -2 1 -1 1 -1 0 -2 1 -2 2 -1 2 -3 1 -1 3 0 2 -2 2 -1 2 -3 0 -4 1 -2 0 -2 2 -2 3 -1 2 -1 2 -3 1 -2 2 0 2 1 3 0 3 0 1 0 3 -1 4 -1 2 -1 2 -1 5 0 5 -1 2 1 3 -1 3 0 1 0 2 0 4 -1 2 0 0 2 2 -1 -1 2 0 1 1 1 -1 2 -2 2 1 2 2 0 0 1 1 1 4 1 1 -1 3 1 4 1 1 3 3 0 4 2 3 1 2 -1 1 -1 -1 -2 1 -2 3 -1 2 -1 4 1 1 1 1 0 1 1 3 0 0 1 4 0 3 1 3 1 2 0 2 -1 1 0 3 -1 2 1 1 1 1 -1 2 1 2 0 2 -1 1 -1 -1 0 1 -1 1 -2 0 -1 1 -3 2 -2 0 -2 0 -1 -1 -2 1 -1 -1 0 -3 0 -2 1 -4 1 -3 -2 -3 0 -1 1 -2 1 -3 -2 -3 0 -2 -3 -2 -2 1 -2 -1 -1 3 -3 4 0 2 -3 5 1 4 -2 4 -1 5 0 5 2 4 1 4 0 2 0 4 -2 0 -1 -1 -2 -1 -1 -2 0 -1 -1 -4 -3 -3 -1 -3 -2 2 0 3 -3 -2 -1 4 -1 0 -1 -2 1 -3 0 -2 1 -3 0 -2 1 0 2 2 1 3 0 -1 1 -3 0 -4 2 -2 -1 1 -1 -4 -1 1 -1 3 -1 -1 0 -5 -1 0 -1 -3 0 -1 2 -2 2 0 1 -2 1 0 -1 -1 4 -2 1 -1 2 1 2 0 1 3 1 -1 1 -3 0 -1 1 -3 2 -1 -2 -2 -1 -1 0 -4 1 2 2 -1 0 -2 0 -2 -1 1 2 1 1 -1 1 2 1 1 1 0 2 -3 -1 1 2 -2 0 1 3 -2 0 -2 -2 -1 -2 -1 -2 -1 -1 -1 -2 -1 -1 0 -1 -2 -1 0 -1 0 -2 1 -1 -1 -1 -1 0 0 -1 -2 0 -2 -2 -2 -1 -3 -1 -2 -2 -1 -1 0 -1 -2 -1 -1 2 -1 -1 0 -1 0 -1 1 0 -3 0 -2 1 0 1 0 1 1 2 3 1 1 3 3 2 3 0 1 1 -1 0 2 1 3 1 2 2 0 2 -2 -2 -2 0 -2 2 3 1 -1 1 -1 0 -2 3 -1 0 0 -1 1 -1 0 -1 -1 -2 -1 -1 -1 -1 -1 -1 -2 0 -1 -2 -2 0 -3 -1 -2 -2 -2 -2 -1 -3 -2 0 -2 -1 -2 0 -1 2 -2 0 -2 2 -6 -1 -5 1 0 2 0 1 -3 2 -4 1 0 1 -2 2 -1 2 1 2 -1 1 -1 2 -2 1 -2 2 -4 0 -3 0 -2 1 -1 1 -2 0 -1 -1 -1 -2 -2 0 -2 0 -1 0 -2 0 1 -2 -1 -2 -1 0 -1 -1 1 -2 1 -1 0 -1 1 -2 0 -2 -1 -1 0 -1 0 -2 -1 -1 4 -2 4 0 4 0 3 1 2 0 5 0 2 -2 0 -6 -3 -3 -2 -2 -4 -1 -1 -2 4 -1 5 1 -1 -3 3 1 7 -2 1 -3 3 0 2 -1 1 -1 3 -4 4 -2 3 1 0 -1 3 0 2 -1 0 -1 0 -2 -2 -2 0 -3 1 0 1 -1 2 -1 1 0 3 -1 0 1 -1 1 0 1 2 1 -1 1 -1 -1 -2 3 1 1 0 1 3 1 0 1 3 -1 2 0 3 1 1 1 2 -1 5 -2 4 -1 3 1 0 1 3 0 1 -2 4 -1 -1 -2 0 -2 2 -2 3 -1 2 2 2 0 1 -2 0 -2 -1 0 -2 -1 0 -2 4 0 4 -1 3 1 3 0 3 -2 -3 -2 -5 1 -6 1 -4 0 -2 -1 -3 -1 1 -3 -2 -3 2 -2 2 -1 7 -4 2 0 0 -2 -4 -1 -5 1 -3 2 0 2 -5 2 -5 3 -3 4 2 2 3 2 -2 3 -4 1 -1 5 -1 3 -4 -1 -2 3 -3 0 -1 -3 -3 -3 -2 -5 -2 -1 -6 3 -4 1 -4 -2 -1 -3 -1 -7 3 -2 8 -2 6 -3 5 -5 7 -5 5 -3 9 -3 6 -2 5 0 5 -2 5 0 5 -1 10 3 -4 0 3 2 3 -1 5 2 9 1 11 3 2 2 0 2 -3 1 -5 1 -13 -2 -2 0 4 2 1 5 4 1 2 0 0 -1 -1 -1 2 -1 7 1 2 0 -2 -2 7 -3 3 0 3 1 2 -2 -3 -2 2 -2 -3 -2 9 1 1 2 -3 0 0 2 2 1 5 -1 0 -2 7 -1 10 -3 2 1 -3 1 4 1 2 -1 6 0 4 -2 4 2 3 -2 -3 -2 2 -1 9 1 4 1 11 4 2 -2 -4 -1 0 -1 -3 0 1 -2 -2 -2 0 -1 6 -3 2 -3 2 0 8 1 0 1 -2 3 1 1 1 2 0 4 3 2 -1 2 -6 4 3 0 1 -1 4 0 1 -2 2 -1 -2 -2 2 -2 -3 0 -1 -2 2 -3 -4 -2 6 -2 -1 -2 1 -1 2 2 -1 3 3 1 -1 -3 5 -1 6 0 6 2 -3 -3 0 -3 5 -1 7 1 6 -1 -2 -1 4 -2 3 0 6 -2 8 0 1 -1 8 0 2 0 7 -1 5 0 1 -2 3 -1 7 -1 5 1 -4 1 7 0ZM258 28l-1 1 -6 -1 0 -1 6 1 2 0 -1 0ZM209 28l-5 1 -5 -1 3 -1 4 0 4 0 -1 1ZM614 27l-7 2 -5 -1 2 -1 -2 -1 7 0 1 1 4 0ZM211 25l-4 1 -5 0 0 -1 3 -1 2 1 4 0ZM253 27l-5 0 -2 0 -2 -1 0 -2 4 1 2 0 3 1 0 1ZM240 26l1 1 -5 0 -5 -1 -7 0 3 -1 -3 -1 0 -1 5 1 9 1 2 1ZM855 26l-17 1 6 -4 2 0 3 0 7 2 -1 1ZM595 22l10 2 -8 1 -2 3 -2 0 -2 3 -3 0 -7 -2 3 -1 -4 -1 -6 -3 -3 -2 9 -1 1 1 4 0 2 -1 4 0 4 1ZM616 20l6 1 -4 1 -9 1 -9 -1 0 -1 -5 0 -3 -1 9 -1 5 1 3 -1 7 1ZM693 19l-4 1 -2 0 -1 0 -3 1 -3 -1 1 -1 -6 0 5 0 5 0 1 0 1 0 3 -1 5 1 -2 0ZM840 24l-7 1 -8 -1 -5 -1 -2 -2 -4 -1 7 -2 7 -1 6 2 7 3 -1 2ZM279 22l4 1 -5 1 -5 2 -5 0 -7 0 -3 -1 0 -1 3 -1 -6 0 -3 -1 -2 -1 2 -2 2 -1 3 0 -1 -1 7 0 4 2 5 0 5 1 2 2ZM334 12l9 0 6 0 5 1 0 1 -7 1 -7 1 -3 0 7 0 -8 2 -4 1 -6 3 -6 0 -2 1 -9 0 4 0 -2 1 3 1 -3 1 -5 1 -1 1 -4 1 0 1 5 0 0 1 -8 1 -8 0 -8 0 -5 0 -5 0 -1 -2 6 -1 -2 -2 2 0 8 1 -4 -2 -5 0 3 -1 5 -1 1 -1 -5 -1 -1 -2 8 0 3 1 4 -1 -6 -1 -11 0 -5 -1 -3 -1 -3 -1 -1 -1 5 0 3 0 6 -1 5 -1 3 0 3 1 3 -2 4 0 5 0 9 -1 2 1 9 -1 6 0 6 1ZM459 10l18 3 -5 1 -12 0 -16 0 2 1 10 0 9 1 6 -1 3 1 -4 2 8 -2 15 -1 9 1 1 1 -12 2 -2 1 -9 0 7 1 -4 2 -2 2 0 3 4 2 -5 0 -5 1 5 2 1 2 -3 1 4 2 -7 0 4 2 -1 1 -5 0 -4 0 4 2 0 1 -6 -1 -1 1 4 1 4 2 1 2 -6 1 -2 -2 -4 -1 1 2 -3 1 8 0 4 1 -8 2 -8 3 -9 1 -3 0 -3 1 -5 3 -6 2 -2 0 -4 1 -4 1 -3 1 0 3 -2 2 -4 2 1 2 -2 3 -1 3 -4 0 -5 -3 -6 0 -3 -1 -2 -3 -5 -4 -1 -2 -1 -3 -4 -2 1 -3 -2 -1 3 -3 5 -1 1 -1 0 -3 -3 1 -2 1 -2 0 -4 -1 0 -2 1 -1 3 -1 6 1 -5 -2 -3 -1 -3 1 -3 -1 4 -3 -2 -1 -2 -2 -4 -3 -4 -1 0 -2 -8 -1 -6 -1 -8 1 -8 0 -3 -1 -5 -2 8 -1 6 0 -13 -1 -7 -1 1 -1 11 -2 11 -1 1 -1 -8 -1 3 -2 10 -2 4 0 -1 -1 7 -1 9 -1 10 0 3 1 8 -1 7 1 4 0 6 1 -7 -2 1 -1 10 -2 10 0 4 -1 11 0 24 0Z";
  const prefix="/media/atlas-v1/";
  const zoomIcon='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><path d="M3 9V3h6m6 0h6v6M3 15v6h6m6 0h6v-6"/></svg>';
  body.innerHTML='<div class="atlas-controls"><div class="atlas-pick"><select aria-label="选择旅行目的地"></select><button aria-label="上一个城市">‹</button><button aria-label="下一个城市">›</button></div><button class="day-primary">随机一城 '+icon("compass")+'</button></div>'+
   '<div class="atlas-panes"><div class="atlas-globe">'+
   '<div class="day-world" tabindex="0" aria-label="互动世界地图"><div class="day-plane"><svg viewBox="0 0 1080 504" aria-hidden="true">'+
   '<defs><linearGradient id="land-ink" x1=".1" y1="0" x2=".8" y2="1"><stop stop-color="#69b8b8"/><stop offset=".5" stop-color="#447d9c"/><stop offset="1" stop-color="#2d5780"/></linearGradient>'+
   '<pattern id="land-dots" width="5" height="5" patternUnits="userSpaceOnUse"><circle cx="2" cy="2" r=".85" fill="#c9f5ff" opacity=".47"/></pattern>'+
   '<pattern id="land-grid" width="90" height="90" patternUnits="userSpaceOnUse"><path d="M0 90V0H90" stroke="#97d5f4" fill="none" stroke-width="1" opacity=".16"/></pattern>'+
   '<path id="atlas-coast" d="'+land+'"/></defs><use href="#atlas-coast" fill="url(#land-ink)" stroke="#a9ecff" stroke-width=".7"/><use href="#atlas-coast" fill="url(#land-dots)"/><rect width="1080" height="504" fill="url(#land-grid)"/>'+
   '<path class="atlas-trace" fill="none" stroke="#ffdc95" stroke-width="1.5" vector-effect="non-scaling-stroke" pathLength="1"/>'+
   '</svg></div></div>'+
   '<div class="atlas-instruments"><span>世界地图</span><button aria-label="缩小地图">−</button><button aria-label="放大地图">+</button><button aria-label="全景地图">'+zoomIcon+'</button></div>'+
   '<div class="atlas-coordinates"></div></div>'+
   '<div class="atlas-photo"><button class="atlas-cover" aria-label="放大查看"></button><div class="atlas-overlay"><small></small><h3></h3></div>'+
   '<div class="atlas-swap"><button>风景</button><button>另一面</button><button>城区</button></div></div></div>'+
   '<div class="atlas-detail"><button class="atlas-map-thumb" aria-label="查看城区布局"></button><div aria-live="polite"><div class="atlas-season"></div><p></p><strong></strong></div></div>'+
   '<div class="atlas-attribution"><span></span><span><a href="https://openfreemap.org/" target="_blank" rel="noreferrer">OpenFreeMap</a> · <a href="https://openmaptiles.org/" target="_blank" rel="noreferrer">OpenMapTiles</a> · <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noreferrer">© OpenStreetMap</a></span></div>';
  const q=s=>body.querySelector(s),box=q(".day-world"),plane=q(".day-plane"),select=q("select");
  const [minus,plus,reset]=body.querySelectorAll(".atlas-instruments button");
  const [previous,next,random]=body.querySelectorAll(".atlas-controls button");
  const cover=q(".atlas-cover"),mini=q(".atlas-map-thumb"),photo=q(".atlas-photo"),source=q(".atlas-attribution span");
  const switches=Array.from(body.querySelectorAll(".atlas-swap button"));
  const reduce=matchMedia("(prefers-reduced-motion: reduce)");
  let selected=-1,view=0,zoom=1,credits,drag,waitForClick=false;
  const groups={};
  const position=i=>[(places[i][2]+180)*3,(87-places[i][3])*3];
  const pins=places.map(([name,country],i)=>{
   const optgroup=groups[country]||document.createElement("optgroup");
   if(!groups[country]){optgroup.label=country;groups[country]=optgroup;select.append(optgroup)}
   optgroup.append(new Option(name+" · "+country,String(i)));
   const pin=document.createElement("button"),[x,y]=position(i);
   pin.style.left=x/10.8+"%";pin.style.top=y/5.04+"%";
   pin.classList.toggle("east",x>936);pin.classList.toggle("south",y>380);
   pin.setAttribute("aria-label",name);pin.title=name;
   pin.onclick=()=>{if(!waitForClick)focus(i,false)};
   plane.append(pin);return pin;
  });
  function link(label,href){
   const a=document.createElement("a");a.textContent=label;a.rel="noreferrer";a.target="_blank";a.href=href;return a;
  }
  function credit(){
   source.replaceChildren();
   if(view===2){source.textContent="城区范围示意";return}
   if(!credits){source.textContent="Wikimedia Commons";return}
   const [author,license,licenseUrl,url]=credits[selected][view];
   source.append(link("© "+author,url)," · ",licenseUrl?link(license,licenseUrl):license);
  }
  fetch(prefix+"credits.json",{credentials:"same-origin"}).then(r=>r.ok?r.json():null).then(data=>{credits=data;credit()}).catch(()=>credit());
  function filename(i,n){return prefix+String(i).padStart(2,"0")+"-"+(n===2?"map.webp":n+".jpg")}
  function placeImage(button,i,n){
   const img=new Image();
   img.alt=places[i][0]+["风景","城市风光","城区布局"][n];
   img.decoding="async";
   img.onload=()=>img.classList.add("loaded");
   img.onerror=()=>{if(img.isConnected)button.textContent="图片加载失败，点击重试"};
   button.replaceChildren(img);img.src=filename(i,n);
  }
  function choose(n){
   view=n;switches.forEach((btn,j)=>btn.setAttribute("aria-pressed",String(j===n)));
   photo.classList.toggle("is-map",n===2);placeImage(cover,selected,n);credit();
  }
  function full(on){
   body.classList.toggle("atlas-full",on);
   cover.setAttribute("aria-label",on?"还原视图":"放大查看");
   if(on)cover.focus({preventScroll:true});
  }
  cover.onclick=()=>cover.querySelector("img")?full(!body.classList.contains("atlas-full")):choose(view);
  mini.onclick=()=>{choose(2);full(true)};
  switches.forEach((btn,n)=>btn.onclick=()=>choose(n));
  dialog.oncancel=e=>{if(body.classList.contains("atlas-full")){e.preventDefault();full(false)}};
  function center(smooth){
   const pin=pins[selected];
   box.scrollTo({left:pin.offsetLeft-box.clientWidth/2,top:pin.offsetTop-box.clientHeight/2,behavior:smooth&&!reduce.matches?"smooth":"instant"});
  }
  function focus(i,move=true){
   const old=selected;selected=(i+places.length)%places.length;
   select.value=String(selected);
   const [name,country,lon,lat,season,text,sights]=places[selected];
   pins.forEach((p,j)=>p.setAttribute("aria-pressed",String(j===selected)));
   q(".atlas-overlay small").textContent=country;
   q(".atlas-overlay h3").textContent=name;
   q(".atlas-coordinates").textContent=Math.abs(lat).toFixed(2)+"°"+(lat>0?"N":"S")+"    "+Math.abs(lon).toFixed(2)+"°"+(lon>0?"E":"W");
   q(".atlas-season").textContent="推荐时节  "+season;
   q(".atlas-detail p").textContent=text;
   q(".atlas-detail strong").textContent=sights;
   if(old!==selected){
    const [x1,y1]=position(old<0?9:old),[x2,y2]=position(selected);
    const curve=q(".atlas-trace");
    curve.setAttribute("d","M"+x1+" "+y1+" Q"+(x1+x2)/2+" "+Math.max(4,Math.min(y1,y2)-Math.abs(x2-x1)*.32)+" "+x2+" "+y2);
    if(!reduce.matches&&curve.animate){
     curve.getAnimations().forEach(a=>a.cancel());
     curve.animate([{strokeDashoffset:1,opacity:.98},{strokeDashoffset:0,opacity:.96,offset:.72},{strokeDashoffset:0,opacity:.38}],{duration:1450,easing:"ease-out",fill:"both"});
    }
    const [px,py]=position(selected);
    plane.style.setProperty("--ax",px/10.8+"%");plane.style.setProperty("--ay",py/5.04+"%");
   }
   placeImage(mini,selected,2);choose(0);
   if(move)center(old>=0);
  }
  function scale(n){
   zoom=Math.min(5,Math.max(1,n));plane.style.width=zoom*100+"%";
   minus.disabled=zoom===1;plus.disabled=zoom===5;
   center(false);
  }
  box.onpointerdown=e=>{
   waitForClick=false;
   if(e.pointerType==="touch"||e.button!==0)return;
   drag={x:e.clientX,y:e.clientY,left:box.scrollLeft,top:box.scrollTop};
  };
  box.onpointermove=e=>{
   if(!drag)return;
   const dx=e.clientX-drag.x,dy=e.clientY-drag.y;
   if(!waitForClick&&Math.hypot(dx,dy)<4)return;
   waitForClick=true;box.setPointerCapture(e.pointerId);box.scrollTo(drag.left-dx,drag.top-dy);
  };
  box.onpointerup=box.onpointercancel=box.onlostpointercapture=()=>{drag=null;setTimeout(()=>waitForClick=false,0)};
  minus.onclick=()=>scale(zoom-1);plus.onclick=()=>scale(zoom+1);reset.onclick=()=>scale(1);
  box.ondblclick=e=>{if(!e.target.closest("button"))scale(zoom===5?1:zoom+1)};
  previous.onclick=()=>focus(selected-1);next.onclick=()=>focus(selected+1);
  random.onclick=()=>focus(selected+1+Math.floor(Math.random()*(places.length-1)));
  select.onchange=()=>focus(Number(select.value));
  focus(0);scale(1);
 }
}

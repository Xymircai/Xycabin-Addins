(async function () {
 "use strict";
 var D=JSON.parse(document.getElementById("site-data").textContent), api=createCabinAPI(window), bootstrap=await api.bootstrap();
 if(bootstrap&&!bootstrap.user&&!bootstrap.guest){window.location.reload();return}
 api.isGuest=()=>!!bootstrap?.guest&&!api.getUser();
 if(bootstrap)Object.keys(bootstrap.public).forEach(function(k){D[k]=bootstrap.public[k]});
 if(Array.isArray(D.music_tracks)){
  var builtinTracks=new Map(D.background.scenes.map(function(track){return [track.id,track]}));
  D.background.scenes=D.music_tracks.map(function(track){return Object.assign({},builtinTracks.get(track.id),track)});
  if(D.background.scenes.length)D.background.default_scene=D.background.scenes[0].id;
 }
 if(D.music_defaults&&typeof D.music_defaults==='object'){
  if(typeof D.music_defaults.background_volume==='number')D.background.volume=D.music_defaults.background_volume/100;
  if(typeof D.music_defaults.effects_volume==='number')D.sound.gain=D.sound.max_gain*D.music_defaults.effects_volume/100;
  if(typeof D.music_defaults.autoplay==='boolean')D.background.autoplay=D.music_defaults.autoplay;
  D.background.mode=D.music_defaults.mode;
  D.background.defaults_revision=Number(D.music_defaults.revision||0);
 }
 var previewMode=new URLSearchParams(location.search).get('preview')==='sidebar',motion=createCabinMotion(document,window);if(previewMode){document.documentElement.dataset.preview='sidebar';D.background.autoplay=false;D.background.play_on_first_interaction=false}var T=D.text,currentUser=previewMode?null:api.getUser(),adminUI;
 if(T.guide_overview==="概览")T.guide_overview="功能概览";
 // Preserve release records verbatim on disk while displaying the current name offline.
 if(!bootstrap)for(const p of D.products)for(const v of p.versions){
  v.summary=v.summary.replace(/AuditCabin|XyCabin/g,"FinAxis");
 }
 var $=function(id){return document.getElementById(id)}, resources=D.products.map(function(p){return Object.assign({category:"addins",summary:p.tagline},p)}).concat(D.catalog||[]);
 var categories=D.categories||[{id:"addins",name:"WPS 加载项",icon:"▦",caption:"表格与文档的好搭档"},{id:"skills",name:"Skill 文件",icon:"✧",caption:"给 AI 的专业工作方法"},{id:"tools",name:"效率工具",icon:"⚡",caption:"让重复操作少一点"}];
 var categoryIndex=new Map(categories.map(function(category){return [category.id,category]})),
     categoryTabs={addins:T.nav_addins,skills:T.nav_skills,tools:T.nav_tools},
     nav=document.querySelector(".top .nav");
 var activeResource=resources[0], activeMode="overview", activeFeature=0, currentPage="", selectedVersion=0, downloads, toastTimer;
 function node(tag,cls,text){var n=document.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n}
 function currentVersion(resource){return resource.download_version||resource.version}
 function icon(identity,fallback,tinted){
  var source=(D.icons||{})[identity];
  if(!source)return node("span","",fallback||"");
  if(tinted){
   var glyph=node("span","sidebar-icon-mask");
   glyph.style.maskImage='url("'+source+'")';glyph.setAttribute("aria-hidden","true");return glyph;
  }
  var img=node("img","site-icon site-icon--"+identity);img.src=source;img.alt="";img.width=24;img.height=24;img.setAttribute("aria-hidden","true");return img;
 }
 function button(text,cls,action){var b=node("button",cls,text);b.type="button";if(action)b.addEventListener("click",action);return b}
 function link(text,href,cls){var a=node("a",cls,text);return cabinLink(a,href)}
 function route(id,mode,index){return "#guide/"+id+"/"+(mode||"overview")+(mode==="feature"?"/"+index:"")}
 // Legacy guide IDs are stable even if an editor changes the display order.
 const caseExamples={
  word:{
   '01':['安装包 / 已授权','WPS 文字 / WordUpdater'],
   '02':['收入表 B3 / 128,600','报告营业收入 / 128,600'],
   '03':['报告旧值 / 128,600','源表更新 / 136,800'],
   '04':['正文 / 3 张分散表格','选中 / 3 张顶层表格'],
   '05':['默认按钮顺序','常用的链接命令置前'],
   '06':['正文中的 3 张表','统一为审计全框线表'],
   '07':['本年金额 100170','本年金额 10.02万'],
   '08':['送审稿 / 外部链接与批注','保留备份 / 静态定稿']
  },
  excel:{
   '01':['安装包 / 已授权','WPS 表格 / Excel-Iterate'],
   '02':['D5 = B5 × C5','B5、C5 → D5 → D9'],
   '03':['金额 / 1,234.568','四舍五入 / 1,234.57'],
   '04':['全部客户 / 8 列','华东客户 / 3 列'],
   '05':['旧底稿 / 2025.xlsx','新底稿 / 2026.xlsx'],
   '06':['发票.pdf / 底稿.xlsx','按类型归档 / PDF、表格'],
   '07':['扫描件001.pdf','甲公司-询证函.pdf'],
   '08':['12 张附表','目录 / 跳至应收账款'],
   '09':['甲表 A 列 / 乙表 C 列','合并表 / 客户名称'],
   '10':['应收 8,000 / 应付 8,000','内部往来余额 / 0'],
   '11':['默认窗口尺寸','按使用习惯调整布局'],
   '12':['回单扫描件.pdf','OCR 提取结果 / 00218']
  },
  'ppt-master':{'01':['季度经营简报.md','图表与演示文稿'],'02':['母版 / 品牌色','统一标题与页脚'],'03':['Skill 压缩包','演示环境 / 依赖就绪']},
  'image-to-editable-ppt':{'01':['销售趋势.png','可编辑标题与图形'],'02':['完整 Skill 包','重建环境 / 依赖就绪']},
  'eas-login-helper':{'01':['下载 Windows 程序','启动登录助手'],'02':['运行前检查','确认本机使用环境']}
 };
 function categoryRoute(id){return Object.hasOwn(categoryTabs,id)?"#"+id:"#category/"+id}
 function categoryName(category){
  if((category.id==="addins"&&category.name==="WPS 加载项")||(category.id==="skills"&&category.name==="Skill 文件"))return categoryTabs[category.id];
  return category.name;
 }
 function resourceIcon(p){return p.id==="word"?"W":p.id==="excel"?"X":p.category==="skills"?"✧":"↗"}
 function badge(p){return node("span","resource-icon "+(p.category==="addins"?p.id:p.category),resourceIcon(p))}
 function notify(message){clearTimeout(toastTimer);$("toast").textContent=message;$("toast").hidden=false;$("toast").classList.add("show");toastTimer=setTimeout(function(){$("toast").hidden=true;$("toast").classList.remove("show")},3600)}
 function store(key,value){try{localStorage.setItem(key,JSON.stringify(value))}catch(e){}}
 function saved(key,fallback){try{var v=JSON.parse(localStorage.getItem(key));return v===null?fallback:v}catch(e){return fallback}}
 document.querySelectorAll("[data-text]").forEach(function(n){n.textContent=T[n.dataset.text]||""});
 [["label","aria-label"],["placeholder","placeholder"],["title","title"]].forEach(function(pair){
  var key="data-"+pair[0]+"-text";
  document.querySelectorAll("["+key+"]").forEach(function(n){
   n.setAttribute(pair[1],T[n.getAttribute(key)]||"");
  });
 });
 document.querySelectorAll("[data-site]").forEach(function(n){n.textContent=D.site[n.dataset.site]||""});
 // Only the built-in wordmark gets the two-tone treatment. Custom site names remain literal text.
 document.querySelectorAll(".brand-word").forEach(word=>{
  if(word.textContent==="FinAxis")word.replaceChildren("Fin",node("span","brand-axis","Axis"));
 });
 // Keep the CSS timeline intact when the pointer or keyboard changes the speed.
 function brandTrace(mark){
  return mark.querySelector(".fx-trace")?.getAnimations?.().find(a=>a.animationName==="fx-pass");
 }
 document.querySelectorAll("a.brand,.footer-brand").forEach(link=>{
  let frame;
  function adjust(){
   cancelAnimationFrame(frame);
   const animation=brandTrace(link);
   if(!animation?.updatePlaybackRate)return;
   const from=animation.playbackRate,to=link.matches(":hover,:focus-visible")?1.6:1;
   if(from===to)return;
   const start=performance.now();
   function tick(now){
    if(!animation.effect?.target?.isConnected||animation.playState==="idle")return;
    const t=Math.min(1,Math.max(0,(now-start)/240));
    animation.updatePlaybackRate(from+(to-from)*t*t*(3-2*t));
    if(t<1)frame=requestAnimationFrame(tick);
   }
   frame=requestAnimationFrame(tick);
  }
  ["pointerenter","pointerleave","focus","blur","animationstart"].forEach(type=>link.addEventListener(type,adjust));
 });
 const brand={
  version:0,saving:false,
  apply(kind){
   if(!["axis","ribbon","prism"].includes(kind))return;
   if(kind!==document.documentElement.dataset.brandIcon){
    brand.version++;
    D.site.brand_icon=kind;
    document.documentElement.dataset.brandIcon=kind;
    document.querySelectorAll(".brand-mark").forEach((mark,i)=>{
     const previous=brandTrace(mark);
     mark.innerHTML=cabinBrandSVG(kind,"fx-"+i);
     const next=brandTrace(mark);
     if(next&&previous?.currentTime!=null){
      next.currentTime=previous.currentTime;
      next.updatePlaybackRate?.(previous.playbackRate);
     }
    });
    cabinBrandFavicon(kind);
   }
   document.querySelectorAll("[data-icon-choice]").forEach(choice=>{
    choice.setAttribute("aria-pressed",String(choice.dataset.iconChoice===kind));
   });
  }
 };
 brand.apply(D.site.brand_icon||"axis");
 // Keep other tabs on this origin current, including a guest page with no session monitor.
 if(bootstrap)brand.publish=cabinBrandChannel(kind=>{if(!brand.saving)brand.apply(kind)});
 document.querySelectorAll("[data-feedback]").forEach(function(n){n.textContent=D.feedback[n.dataset.feedback]||""});
 document.querySelectorAll("[data-site-icon]").forEach(function(n){
  if(n.closest(".nav"))return;
  var category=categoryIndex.get(n.dataset.categoryIcon);
  var fallback=n.textContent.trim()||(n.dataset.siteIcon==="music"?"♪":"");
  n.replaceChildren(icon((category&&category.icon)||n.dataset.siteIcon,fallback,n.matches(".sidebar-symbol,.nav-icon")));
 });
 var welcomeTitle=$("welcome-title"), headline=D.site.headline||[];
 if(welcomeTitle.textContent!==headline.join("")){
  welcomeTitle.replaceChildren(...headline.map(function(text,i){return node("span",i?"accent":"",text)}));
 }
 // Keep the ambient layer for other routes. The home page uses its own fixed canvas.
 const field=node("div","cabin-aurora");
 field.setAttribute("aria-hidden","true");
 field.append(node("i"),node("i"),node("i"));
 document.body.prepend(field);
 cabinAtmosphere(false);
 function renderMedia(container,items,label){
  container.replaceChildren();
  container.hidden=!items.length;
  if(items.length&&label)container.setAttribute("aria-label",label);
  items.forEach(function(item){
   var figure=node("figure","site-media-item"),visual;
   if(item.kind==="image"){
    visual=node("img");visual.src=item.src;visual.alt=item.alt;visual.loading="lazy";
   }else if(api.isOnline()){
    visual=node("video");visual.controls=true;visual.preload="none";visual.playsInline=true;
    visual.src=item.src;if(item.poster)visual.poster=item.poster;
    if(item.alt)visual.setAttribute("aria-label",item.alt);
   }else{
    if(item.poster){var poster=node("img");poster.src=item.poster;poster.alt=item.alt;figure.append(poster)}
    visual=node("p","site-media-notice",T.media_offline);
   }
   figure.append(visual);
   if(item.caption)figure.append(node("figcaption","",item.caption));
   container.append(figure);
  });
 }
 var pageMedia=D.media||{};
 document.querySelectorAll("[data-media]").forEach(function(n){renderMedia(n,pageMedia[n.dataset.media]||[],T.media_title)});

 // The same rail controls both workspaces. The flyout lives outside the scroll container.
 function railIcon(id){
  const paths={
   welcome:'M3 10 12 3l9 7v11H3z M9 21v-8h6v8',addins:'M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM17.5 14v7M14 17.5h7',
   skills:'m12 2 2.7 7.3L22 12l-7.3 2.7L12 22l-2.7-7.3L2 12l7.3-2.7z',tools:'M14 2 4 14h7l-1 8 10-12h-7z',
   learning:'M12 6Q7 2 2 5v15q5-3 10 0 5-3 10 0V5q-5-3-10 1v14',upload:'M4 15v5h16v-5M12 16V3m-5 5 5-5 5 5',
   team:'M3 20v-2a6 6 0 0 1 12 0v2M9 4a3.5 3.5 0 1 0 .01 0M16 5q6 3 0 6m1 2q5 1 4 7',
   links:'M10 7l2-2a5 5 0 0 1 7 7l-2 2m-3 3-2 2a5 5 0 0 1-7-7l2-2M9 15l6-6',
   feedback:'M3 4h18v13H9l-6 4zM7 9h10m-10 4h6',admin:'M3 5h3m4 0h11M3 12h11m4 0h3M3 19h5m4 0h9M6 5a2 2 0 1 0 4 0 2 2 0 1 0-4 0M14 12a2 2 0 1 0 4 0 2 2 0 1 0-4 0M8 19a2 2 0 1 0 4 0 2 2 0 1 0-4 0',
   content:'M4 4h16v16H4zM4 9h16M10 9v11',resources:'M2 6a2 2 0 0 1 2-2h6l3 3h7q2 0 2 2v9q0 2-2 2H4q-2 0-2-2z',
   uploads:'M4 3h16v18H4zM8 12l3 3 5-6',invoices:'M4 3h16v18l-4-2-4 2-4-2-4 2zM8 8h8m-8 5h6',
   visits:'M3 20h18M6 16v-5m6 5V4m6 12V8',recycle:'M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7m4 0v-7',
   settings:'M9.5 2h5l.6 2.8 2 .9 2.5-1.2 2.4 4.2-2.1 1.9v2.8l2.1 1.9-2.4 4.2-2.5-1.2-2 .9-.6 2.8h-5l-.6-2.8-2-.9-2.5 1.2L2 15.3l2.1-1.9v-2.8L2 8.7l2.4-4.2 2.5 1.2 2-.9zM15.5 12a3.5 3.5 0 1 1-7 0 3.5 3.5 0 1 1 7 0',
   music:'M9 18V5l12-2v13M9 18a3 3 0 1 1-6 0 3 3 0 1 1 6 0M21 16a3 3 0 1 1-6 0 3 3 0 1 1 6 0',
   back:'M20 12H4m7-7-7 7 7 7',toggle:'m14 6-6 6 6 6'
  };
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg'),path=document.createElementNS(svg.namespaceURI,'path');
  svg.setAttribute('viewBox','0 0 24 24');svg.setAttribute('aria-hidden','true');svg.setAttribute('class','rail-glyph');
  path.setAttribute('d',paths[id==='users'?'team':id]||paths.resources);svg.append(path);return svg;
 }
 function mountRail(list,toggle,compact,items){
  const pill=node('span','rail-highlight'),fly=node('nav','rail-flyout');
  fly.hidden=true;fly.setAttribute('aria-label','快捷导航');document.body.append(fly);
  pill.setAttribute('aria-hidden','true');list.prepend(pill);
  toggle.replaceChildren(railIcon('toggle'));
  let trigger=null,timer,raf,requestId=0;
  function close(){
   clearTimeout(timer);
   if(trigger)trigger.removeAttribute('aria-expanded');
   trigger=null;fly.hidden=true;fly.replaceChildren();
  }
  function delay(){clearTimeout(timer);timer=setTimeout(()=>{if(!fly.contains(document.activeElement))close()},220)}
  function open(a,focus){
   if(!compact())return;
   clearTimeout(timer);
   if(trigger!==a){
    close();trigger=a;
    const ticket=++requestId;
    function populate(choices){
     if(ticket!==requestId||trigger!==a||!compact())return;
     if(!choices?.length)return close();
     const focused=fly.contains(document.activeElement)?document.activeElement.dataset.route:null;
     fly.replaceChildren();
     a.setAttribute('aria-expanded','true');
     choices.forEach(([text,target,level])=>{
      const item=link(text,target,'rail-choice level-'+(level||0));
      if(target===location.hash)item.setAttribute('aria-current','page');
      fly.append(item);
     });
     fly.hidden=false;
     const r=a.getBoundingClientRect();
     fly.style.left=Math.min(innerWidth-fly.offsetWidth-10,r.right+21)+'px';
     fly.style.top=Math.max(8,Math.min(r.top-8,innerHeight-fly.offsetHeight-10))+'px';
     if(focused)([...fly.children].find(el=>el.dataset.route===focused)||fly.firstElementChild)?.focus({preventScroll:true});
     else if(focus&&document.activeElement===a)fly.firstElementChild?.focus({preventScroll:true});
    }
    // A pending root listing has no heading or placeholder to render.
    const initial=items(a,populate);
    if(initial!==null)populate(initial);
   }
   if(focus)fly.querySelector('a')?.focus();
  }
  function sync(){
   cancelAnimationFrame(raf);
   raf=requestAnimationFrame(()=>{
    const current=[...list.querySelectorAll('a[aria-current]')].reverse().find(a=>a.offsetWidth&&a.offsetHeight);
    if(pill.hidden!==!current)pill.hidden=!current;
    if(!current)return;
    const rect=(current.closest('.category-title')||current).getBoundingClientRect(),parent=list.getBoundingClientRect();
    pill.style.height=rect.height+'px';
    pill.style.transform='translateY('+(rect.top-parent.top+list.scrollTop)+'px)';
   });
  }
  list.querySelectorAll('.category-link,.sidebar-page,.admin-tab,.admin-back').forEach(a=>{
   a.addEventListener('pointerenter',e=>{if(e.pointerType!=='touch')open(a,false)});
   a.addEventListener('pointerleave',delay);
   // The anchor already targets the first permitted view. Let navigateLink handle it.
   a.addEventListener('click',close);
  });
  function keys(e){
   if(e.key==='Escape'&&trigger){trigger.focus();close();e.preventDefault();return}
   if(!['ArrowUp','ArrowDown','ArrowRight','ArrowLeft','Home','End'].includes(e.key))return;
   const all=[...e.currentTarget.querySelectorAll('a[data-route],summary:not(.category-title)')].filter(a=>a.offsetHeight);
   if(!all.length)return;
   const i=all.indexOf(e.target);
   e.preventDefault();
   if(e.key==='ArrowLeft'||e.key==='ArrowRight'){
    if(e.currentTarget===fly){if(e.key==='ArrowLeft'){trigger?.focus();close()}return}
    if(compact()&&e.key==='ArrowRight'){
     const target=e.target.closest('a[data-route]')||e.target.querySelector('a[data-route]');
     if(target)open(target,true);
     return;
    }
    const group=e.target.closest('details');
    if(group){group.open=e.key==='ArrowRight';group.querySelector('summary a,summary:not(.category-title)')?.focus()}
    return;
   }
   const j=e.key==='Home'?0:e.key==='End'?all.length-1:(i+(e.key==='ArrowUp'?-1:1)+all.length)%all.length;
   all[j].focus();
  }
  list.addEventListener('keydown',keys);fly.addEventListener('keydown',keys);
  fly.addEventListener('pointerenter',()=>clearTimeout(timer));
  fly.addEventListener('pointerleave',delay);
  fly.addEventListener('click',e=>{if(e.target.closest('a[data-route]'))close()});
  fly.addEventListener('focusout',e=>{if(!fly.contains(e.relatedTarget))delay()});
  document.addEventListener('pointerdown',e=>{if(!fly.contains(e.target)&&!trigger?.contains(e.target))close()});
  document.addEventListener('keydown',e=>{if(e.key==='Escape'&&trigger){trigger.focus();close()}});
  window.addEventListener('hashchange',close);
  window.addEventListener('resize',close);
  toggle.addEventListener('click',()=>{close();sync()});
  new ResizeObserver(sync).observe(list);
  new MutationObserver(sync).observe(list,{attributes:true,subtree:true,attributeFilter:['aria-current','open','hidden','class']});
  list.addEventListener('transitionend',e=>{if(e.target!==pill)sync()});
  sync();
  return sync;
 }
 // One resource index drives the sidebar, article pages, search, and feedback.
 var sidebarLinks=[], sidebarCategories=new Map(), sidebarPages=new Map(), currentTab=null;
 var hiddenNavigation=new Set(D.navigation_hidden||[]), resourceTree=$("resource-tree"), visibleResourceCount=0;
 function navigationCategoryKey(id){return Object.hasOwn(categoryTabs,id)?id:"category/"+id}
 document.querySelectorAll(".cabin-footer [data-route]").forEach(a=>{
  const page=a.dataset.route.slice(1).split("/")[0];
  a.hidden=!homePageVisible(page)||(a.dataset.route==="#welcome/updates"&&!homePageVisible("addins"));
 });
 function mountFooterMenus(footer){
  const links=footer.querySelector(".footer-links"),viewport=window.visualViewport;
  let active,showTimer,hideTimer;
  function close(){
   clearTimeout(showTimer);clearTimeout(hideTimer);
   if(!active)return;
   active.button.setAttribute("aria-expanded","false");
   active.menu.hidden=true;
   active=null;
  }
  function place(){
   if(!active)return;
   const {button,menu}=active,rect=button.getBoundingClientRect(),bounds=footer.getBoundingClientRect();
   const x=viewport?.offsetLeft||0,y=viewport?.offsetTop||0;
   if(rect.top>=y+(viewport?.height||innerHeight)||rect.bottom<=y)return close();
   // The shell clips horizontal overflow. Stay inside both it and the zoomed viewport.
   const left=Math.max(x,bounds.left)+8,right=Math.min(x+(viewport?.width||document.documentElement.clientWidth),bounds.right)-8;
   menu.style.maxWidth=Math.max(0,right-left)+"px";
   menu.style.maxHeight=Math.max(58,rect.top-Math.max(y,document.querySelector(".top").getBoundingClientRect().bottom)-14)+"px";
   menu.style.transform="";
   const box=menu.getBoundingClientRect(),shift=Math.max(left-box.left,Math.min(0,right-box.right));
   if(shift)menu.style.transform="translateX(calc(-50% + "+shift+"px))";
  }
  for(const group of links.children){
   const button=group.querySelector("button"),menu=group.querySelector(".footer-menu");
   const items=[...menu.querySelectorAll("a:not([hidden])")];
   group.hidden=!items.length;
   if(group.hidden)continue;
   function open(){
    close();
    active={group,button,menu};
    button.setAttribute("aria-expanded","true");
    menu.hidden=false;menu.scrollTop=0;
    place();
   }
   group.addEventListener("pointerenter",e=>{
    if(e.pointerType==="touch")return;
    clearTimeout(hideTimer);clearTimeout(showTimer);
    if(active?.group!==group)showTimer=setTimeout(open,70);
   });
   group.addEventListener("pointerleave",e=>{
    if(e.pointerType==="touch")return;
    clearTimeout(showTimer);
    hideTimer=setTimeout(()=>{if(!active?.menu.contains(document.activeElement))close()},220);
   });
   button.addEventListener("click",()=>active?.group===group?close():open());
   menu.addEventListener("click",e=>{if(e.target.closest("a[data-route]"))close()});
   group.addEventListener("focusout",e=>{if(active?.group===group&&!group.contains(e.relatedTarget))close()});
   group.addEventListener("keydown",e=>{
    if(!["ArrowUp","ArrowDown","Home","End"].includes(e.key))return;
    e.preventDefault();
    if(active?.group!==group)open();
    const i=items.indexOf(e.target),up=e.key==="ArrowUp";
    const next=e.key==="Home"?0:e.key==="End"?items.length-1:
     i<0?(up?items.length-1:0):(i+(up?-1:1)+items.length)%items.length;
    items[next].focus({preventScroll:true});
    items[next].scrollIntoView({block:"nearest",behavior:"instant"});
   });
  }
  links.hidden=!links.querySelector("div:not([hidden]) > button");
  document.addEventListener("pointerdown",e=>{if(!active?.group.contains(e.target))close()});
  document.addEventListener("keydown",e=>{
   if(e.key!=="Escape"||!active)return;
   if(active.group.contains(document.activeElement))active.button.focus({preventScroll:true});
   close();e.preventDefault();
  });
  window.addEventListener("hashchange",close);
  for(const target of [window,viewport])if(target){
   target.addEventListener("resize",place);
   target.addEventListener("scroll",place,{passive:true});
  }
  new ResizeObserver(place).observe(footer);
 }
 mountFooterMenus(document.querySelector(".cabin-footer"));
 $("footer-top").addEventListener("click",()=>{
  window.scrollTo({top:0,behavior:matchMedia("(prefers-reduced-motion: reduce)").matches?"instant":"smooth"});
  document.querySelector(".top .brand")?.focus({preventScroll:true});
 });
 var categoryNumber=0;
 function numberedLabel(text,index){
  var label=node("span","sidebar-caption"),number=node("span","sidebar-number num",String(index+1).padStart(2,"0"));
  number.setAttribute("aria-hidden","true");
  label.append(number,node("span","sidebar-caption-text",text));
  return label;
 }
 function categoryGlyph(category){
  if(!Object.hasOwn(categoryTabs,category.id)&&category.icon&&D.icons?.[category.icon])return icon(category.icon,"▦",true);
  return railIcon(category.id);
 }
 nav.querySelectorAll('[data-page]').forEach(tab=>tab.querySelector('.nav-icon')?.replaceChildren(railIcon(tab.dataset.page)));
 function addSidebarPage(tab){
  var page=tab.dataset.page;
  if(page==="admin"||hiddenNavigation.has(page))return;
  var item=link("",tab.dataset.route,"sidebar-page"), symbol=node("span","category-icon");
  symbol.append(railIcon(page));
  item.setAttribute('aria-label',tab.querySelector('[data-text]').textContent);
  item.append(symbol,node("span","sidebar-caption-text",tab.querySelector("[data-text]").textContent));
  sidebarPages.set(page,item);
  resourceTree.append(item);
 }
 addSidebarPage(nav.querySelector('[data-page="welcome"]'));
 categories.forEach(function(category){
  if(hiddenNavigation.has(navigationCategoryKey(category.id)))return;
  var items=resources.filter(function(p){return p.category===category.id}), group=node("details","sidebar-category");
  const hasProjects=category.id==="tools";
  visibleResourceCount+=items.length+Number(hasProjects);
  var summary=node("summary","category-title"), categoryIcon=node("span","category-icon"),
      categoryLink=link("",categoryRoute(category.id),"category-link"), name=categoryName(category);
  categoryIcon.appendChild(categoryGlyph(category));
  categoryLink.setAttribute('aria-label',name);
  categoryLink.dataset.category=category.id;
  categoryLink.append(categoryIcon,numberedLabel(name,categoryNumber++),node("span","category-count",String(items.length+Number(hasProjects))));
  summary.appendChild(categoryLink);
  if(items.length||hasProjects)summary.appendChild(node("span","chevron","›"));
  group.appendChild(summary);
  sidebarCategories.set(category.id,{group:group,link:categoryLink});
  if(hasProjects){
   const taskLink=link("","#tools/projects","resource-name pm-side-link");
   const glyph=badge({id:"projects",category:"tools"});
   glyph.setAttribute("aria-hidden","true");
   taskLink.append(glyph,node("span","sidebar-caption-text","项目集成管理（内测中）"));
   group.append(taskLink);
  }
  items.forEach(function(p,resourceIndex){
   var entry=node("details","sidebar-resource");entry.dataset.resource=p.id;
   var title=node("summary","resource-name");title.append(badge(p),numberedLabel(p.name,resourceIndex),node("span","chevron","›"));entry.appendChild(title);
   var links=node("div","resource-children");
   function add(text,mode,number,parent,index){
    var a=link("",route(p.id,mode,index),"sidebar-link");
    a.appendChild(numberedLabel(text,number));
    a.dataset.resource=p.id;
    sidebarLinks.push(a);
    parent.appendChild(a);
   }
   add(T.guide_overview,"overview",0,links);add(T.resource_download_address,"downloads",1,links);
   var features=node("details","sidebar-functions"),head=node("summary","function-title");
   head.append(numberedLabel(T.guide_features,2),node("span","chevron","›"));features.appendChild(head);
   p.guides.forEach(function(g,i){add(g.title,"feature",i,features,i)});links.appendChild(features);entry.appendChild(links);group.appendChild(entry);
  });resourceTree.appendChild(group);
 });
 nav.querySelectorAll('[data-page]:not([data-page="welcome"])').forEach(function(tab){
  if(Object.hasOwn(categoryTabs,tab.dataset.page))tab.hidden=!categoryIndex.has(tab.dataset.page);
  else addSidebarPage(tab);
 });
 // The API already returns public categories in sidebar order (position, id).
 const afterCategories=nav.querySelector('[data-page="learning"]');
 categories.forEach(function(category){
  const key=navigationCategoryKey(category.id);
  let tab;
  if(Object.hasOwn(categoryTabs,category.id)){
   tab=nav.querySelector('[data-page="'+key+'"]');
  }else{
   if(!category.show_in_nav)return;
   tab=link("",categoryRoute(category.id));
   tab.dataset.page=key;
   const symbol=node("span","nav-icon");
   symbol.setAttribute("aria-hidden","true");
   symbol.append(categoryGlyph(category));
   tab.append(symbol,node("span","",category.name));
  }
  nav.insertBefore(tab,afterCategories);
 });
 $("sidebar-count").textContent=String(visibleResourceCount);
 var root=document.documentElement,sidebar=$("resource-sidebar"),sidebarBody=$("sidebar-body"),sidebarToggle=$("sidebar-toggle"),desktopToggle=$("desktop-sidebar-toggle"),
     sidebarScrim=$("sidebar-scrim"),sidebarResizer=$("sidebar-resizer"),desktopSidebar=window.matchMedia("(min-width: 1081px)"),
     sidebarPrefs=saved("xy-sidebar-preferences",{}),sidebarWidth=Number.isFinite(sidebarPrefs.width)?sidebarPrefs.width:null,
     sidebarCollapsed=!previewMode&&sidebarPrefs?.collapsed===true,sidebarDrag=null;
 const syncRail=mountRail(resourceTree,desktopToggle,()=>desktopSidebar.matches&&sidebarCollapsed,(a,update)=>{
  const routeBase=a.dataset.route,category=a.dataset.category;
  const learning=routeBase==="#learning";
  if(!category&&!learning)return [];
  const choices=learning?[]:[[a.getAttribute('aria-label'),routeBase]];
  if(category==="tools")choices.push(["项目集成管理（内测中）","#tools/projects",1]);
  const listing=category?resources.filter(p=>p.category===category):[];
  const titles=items=>items.map(p=>[p.name,route(p.id),1]);
  if(!api.isOnline()||category==="addins")return choices.concat(titles(listing));
  const user=api.getUser()?.id;
  const url=learning?"/api/learning/":"/api/catalog/"+category+"/";
  api.request(url+"?rail=1").then(data=>{
   if(api.getUser()?.id!==user)return update([]);
   const roots=learning?data.items.filter(row=>row.kind==="folder"):data.items;
   const rows=roots.map(row=>[row.name,row.kind==="folder"?routeBase+"/"+row.id:
     "#learning/find/"+encodeURIComponent(row.name),1]);
   const allowed=new Set(data.resources||[]);
   update(choices.concat(rows,titles(listing.filter(p=>allowed.has(p.id)))));
  }).catch(()=>{if(learning)update([])});
  return learning?null:choices;
 });
 var sidebarMin=208,sidebarMax=420;
 function sidebarLimit(){return Math.min(sidebarMax,Math.floor(window.innerWidth*.4))}
 function clampSidebarWidth(width){return Math.max(sidebarMin,Math.min(sidebarLimit(),Math.round(width)))}
 function syncSidebarWidth(){
  var defaultWidth=parseFloat(getComputedStyle(root).getPropertyValue("--sidebar-width"))||224;
  var width=clampSidebarWidth(sidebarWidth===null?defaultWidth:sidebarWidth);
  root.style.setProperty("--sidebar-resized-width",width+"px");
  sidebarResizer.setAttribute("aria-valuemax",String(Math.max(sidebarMin,sidebarLimit())));
  sidebarResizer.setAttribute("aria-valuenow",String(width));
 }
 function saveSidebar(){store("xy-sidebar-preferences",{width:sidebarWidth,collapsed:sidebarCollapsed})}
 function syncSidebarToggle(){
  function update(control,expanded,label){
   control.setAttribute("aria-expanded",String(expanded));control.setAttribute("aria-label",label);control.title=label;
  }
  var drawerOpen=root.classList.contains("sidebar-open");
  sidebarBody.inert=!desktopSidebar.matches&&!drawerOpen;
  // Only the route link is interactive when the disclosure chevron is hidden.
  for(const summary of resourceTree.querySelectorAll(".category-title")){
   if(desktopSidebar.matches&&sidebarCollapsed)summary.tabIndex=-1;
   else summary.removeAttribute("tabindex");
  }
  update(sidebarToggle,drawerOpen,drawerOpen?T.sidebar_collapse:T.sidebar_open);
  update(desktopToggle,!sidebarCollapsed,sidebarCollapsed?T.sidebar_expand:T.sidebar_collapse);
 }
 function setDrawer(open){
  open=open&&!desktopSidebar.matches&&currentPage!=="welcome"&&currentPage!=="admin";
  root.classList.toggle("sidebar-open",open);sidebarScrim.hidden=!open;syncSidebarToggle();
 }
 function closeSidebar(){setDrawer(false)}
 function setSidebarCollapsed(collapsed,animate=true){
  root.classList.toggle("sidebar-interacted",animate);
  sidebarCollapsed=collapsed;root.classList.toggle("sidebar-collapsed",collapsed);syncSidebarToggle();
 }
 function syncSidebarLayout(){syncSidebarWidth();closeSidebar()}
 root.classList.toggle("sidebar-collapsed",sidebarCollapsed);
 syncSidebarLayout();
 desktopToggle.addEventListener("click",function(){setSidebarCollapsed(!sidebarCollapsed);saveSidebar()});
 sidebarToggle.addEventListener("click",function(){setDrawer(!root.classList.contains("sidebar-open"))});
 sidebarResizer.addEventListener("pointerdown",function(e){
  if(e.button!==0||!e.isPrimary)return;
  e.preventDefault();
  sidebarResizer.focus({preventScroll:true});
  sidebarDrag={id:e.pointerId,x:e.clientX,width:sidebar.getBoundingClientRect().width};
  sidebarResizer.setPointerCapture(e.pointerId);
  root.classList.add("sidebar-resizing");
 });
 sidebarResizer.addEventListener("pointermove",function(e){
  if(!sidebarDrag||sidebarDrag.id!==e.pointerId)return;
  sidebarWidth=clampSidebarWidth(sidebarDrag.width+e.clientX-sidebarDrag.x);
  syncSidebarWidth();
 });
 function finishSidebarResize(e){
  if(!sidebarDrag||sidebarDrag.id!==e.pointerId)return;
  sidebarDrag=null;
  root.classList.remove("sidebar-resizing");
  saveSidebar();
 }
 ["pointerup","pointercancel","lostpointercapture"].forEach(function(event){sidebarResizer.addEventListener(event,finishSidebarResize)});
 sidebarResizer.addEventListener("keydown",function(e){
  var width=sidebar.getBoundingClientRect().width;
  if(e.key==="ArrowLeft")width-=16;
  else if(e.key==="ArrowRight")width+=16;
  else if(e.key==="Home")width=sidebarMin;
  else if(e.key==="End")width=sidebarLimit();
  else return;
  e.preventDefault();
  sidebarWidth=clampSidebarWidth(width);syncSidebarWidth();saveSidebar();
 });
 sidebarResizer.addEventListener("dblclick",function(){sidebarWidth=null;syncSidebarWidth();saveSidebar()});
 sidebarScrim.addEventListener("click",closeSidebar);
 document.addEventListener("keydown",function(e){if(e.key==="Escape")closeSidebar()});
 $("resource-tree").addEventListener("click",function(e){if(e.target.closest("a"))closeSidebar()});

 D.products.forEach(function(p){
  var card=node("article","product "+p.id), head=node("div","product-top");head.append(badge(p),node("span","host",p.host),node("span","ver num","v"+currentVersion(p)));card.appendChild(head);
  var title=node("h3");title.append(p.name," ",cabinPolicyBadges(document,p));
  card.append(title,node("p","tagline",p.tagline),node("p","purpose",p.purpose));
  var features=node("div","features");
  p.features.forEach(function(f,index){
   var i=(p.feature_guides||[])[index],item=link("",Number.isInteger(i)?route(p.id,"feature",i):route(p.id),"feature"),
       arrow=node("span","feature-arrow","↗");
   arrow.setAttribute("aria-hidden","true");
   item.append(node("span","feature-label",f),arrow);
   features.appendChild(item);
  });
  const showcase=link('',route(p.id,'feature',1),'product-showcase');
  showcase.setAttribute('aria-label','演示 '+p.guides[1]?.title);
  if(p.guides.length>1){
   showcase.append(demoStage(p,p.guides[1],false),node('span','product-try','试一试 · '+p.guides[1].title+' ↗'));
   card.append(showcase);
  }
  card.appendChild(features);
  var actions=node("div","product-download-actions");
  actions.append(link(T.learn_product+" ↗",route(p.id),"product-link button-quiet"),resourceDownload(p,T.home_download_button,"button btn"));
  card.appendChild(actions);$("product-cards").appendChild(card);
 });
 (function buildTeamPage(){
  // Progressively upgrade #team-page markup so template & server HTML stay baseline-compatible.
  var teamPage=$("team-page");
  var hero=document.getElementById("team-hero");
  var heroActions=document.getElementById("team-hero-actions");
  var metrics=document.getElementById("team-metrics");
  if(teamPage&&!hero){
   var oldHead=teamPage.querySelector(".wrap > .sec-head");
   var titleNode=$("team-title"), introNode=teamPage.querySelector('[data-text="team_intro"]');
   hero=node("header","team-hero");hero.id="team-hero";
   var inner=node("div","team-hero-inner");
   var eyebrow=node("span","team-eyebrow");
   var dot=node("i");dot.setAttribute("aria-hidden","true");
   eyebrow.append(dot,"FINAXIS · MAKERS & ARCHITECTURE");
   inner.append(eyebrow);
   if(titleNode)inner.append(titleNode);
   inner.append(node("p","team-hero-lead","以工程之尺，丈量重复工作的终点。"));
   if(introNode){introNode.classList.add("team-hero-intro");inner.append(introNode)}
   heroActions=node("div","team-hero-actions");heroActions.id="team-hero-actions";
   inner.append(heroActions);
   metrics=node("div","team-metrics");metrics.id="team-metrics";metrics.setAttribute("aria-label","项目里程碑");
   hero.append(inner,metrics);
   if(oldHead)oldHead.replaceWith(hero);
   [["workflow","ENGINEERING CRAFT"],["future","NEXT HORIZON"]].forEach(function(pair){
    var sec=$(pair[0]), box=sec&&sec.querySelector(".sec-head > div");
    if(box&&!box.querySelector(".team-sec-tag"))box.prepend(node("span","team-sec-tag",pair[1]));
   });
   if($("workflow-steps"))$("workflow-steps").className="team-craft";
   if($("future-items"))$("future-items").className="plans team-plans";
  }
  var members=(D.team_members||[]).map(function(m,idx){
   var sig=String(m.signature||"—").replace(/^荟聚于此，但愿诸位，/,"");
   if(m.name==="向宇")sig="履职行稳致远，栖心自在圆满";
   if(m.name==="吴雨萌")sig="生活本身，即是馈赠";
   return Object.assign({},m,{signature:sig,index:idx,isOrigin:idx===0||m.name==="向宇"});
  });
  function openFeedback(kindIndex,preset){
   location.hash="#feedback";
   requestAnimationFrame(function(){
    var kind=$("feedback-kind"),msg=$("feedback-message");
    if(kind&&kind.options&&kind.options[kindIndex]){
     kind.selectedIndex=kindIndex;
     kind.dispatchEvent(new Event("change"));
    }
    if(msg&&preset&&!msg.value.trim()){
     msg.value=preset;
     msg.dispatchEvent(new Event("input"));
    }
    if(msg)msg.focus({preventScroll:true});
   });
  }
  function copyMotto(text){
   if(navigator.clipboard&&navigator.clipboard.writeText){
    navigator.clipboard.writeText(text).then(function(){notify("已复制个人铭言")},function(){notify("请长按或手动选择文字复制")});
   }else{
    notify("已选中铭言："+text);
   }
  }
  var memberLinks=[
   [
    {label:"Excel-Iterate 指南",href:route("excel","overview")},
    {label:"WordUpdater 指南",href:route("word","overview")},
    {label:"体验联动演示",href:"#welcome"},
    {label:"启学指南",href:"#learning"}
   ],
   [
    {label:"WPS 插件",href:"#addins"},
    {label:"Skill 仓库",href:"#skills"},
    {label:"网址导航",href:"#links"}
   ],
   [
    {label:"效率工具",href:"#tools"},
    {label:"启学指南",href:"#learning"},
    {label:"欢迎上传",href:"#upload"}
   ],
   [
    {label:"Skill 仓库",href:"#skills"},
    {label:"效率工具",href:"#tools"},
    {label:"问题反馈",action:function(){openFeedback(1,"")}}
   ]
  ];
  var memberTaglines=[
   "从零构建 FinAxis 全栈体系与双 WPS 加载项核心架构，持续打磨自动化审计与办公流转。",
   "专注界面体验与视觉秩序，让复杂工具在光影与节奏中回归简洁直觉。",
   "深耕前端交互与业务功能落地，打通日常资料协作与效率场景。",
   "探索更细腻的交互细节与功能边界，让每一次操作都有清晰回应。"
  ];

  // 1. Hero Actions & Interactive Project Milestones
  if(heroActions){
   heroActions.replaceChildren(
    link("探索 WPS 插件 →","#addins","button btn primary team-cta"),
    link("Skill 仓库","#skills","button btn team-cta"),
    link("启学指南","#learning","button btn team-cta"),
    link("参与共建上传","#upload","button btn team-cta"),
    button("向团队提建议","button btn ghost team-cta",function(){openFeedback(1,"")})
   );
  }
  if(metrics){
   var totalVersions=(D.products||[]).reduce(function(sum,p){return sum+(p.versions||[]).length},0);
   var schools=Array.from(new Set(members.map(function(m){return m.school}).filter(Boolean)));
   [
    {num:String((D.products||[]).length||2),unit:"款加载项",label:"Excel-Iterate · WordUpdater",run:function(){location.hash="#addins"}},
    {num:totalVersions+"+",unit:"次版本演进",label:"持续打磨稳定交付",run:function(){location.hash=route("excel","downloads")+"/versions"}},
    {num:String(members.length),unit:"位共建成员",label:schools.join(" · ")||"跨校协作",run:function(){$("team-members").scrollIntoView({behavior:"smooth",block:"start"})}},
    {num:String((D.workflow||[]).length),unit:"道工程工艺",label:"从想法到签名打包验收",run:function(){$("workflow").scrollIntoView({behavior:"smooth",block:"start"})}}
   ].forEach(function(item){
    var card=button("","team-metric-card",item.run);
    var top=node("div","team-metric-top");
    top.append(node("strong","num",item.num),node("span","team-metric-unit",item.unit));
    card.append(top,node("span","team-metric-label",item.label),node("span","team-metric-arrow","↗"));
    metrics.appendChild(card);
   });
  }

  // 2. Immersive Clickable Avatar Portrait Dossier Dialog
  var dossier=null, activeIdx=0;
  var likes=saved("cabin-team-likes",{});
  function ensureDossier(){
   if(dossier)return dossier;
   dossier=node("dialog","team-dialog");
   dossier.id="team-dossier";
   dossier.setAttribute("aria-label","成员档案");
   dossier.addEventListener("click",function(e){if(e.target===dossier)dossier.close()});
   dossier.addEventListener("keydown",function(e){
    if(e.key==="ArrowLeft"){e.preventDefault();openDossier((activeIdx-1+members.length)%members.length)}
    else if(e.key==="ArrowRight"){e.preventDefault();openDossier((activeIdx+1)%members.length)}
   });
   document.body.appendChild(dossier);
   return dossier;
  }
  function openDossier(index){
   if(!members.length)return;
   activeIdx=index;
   var m=members[index], dlg=ensureDossier(), links=memberLinks[index]||memberLinks[1];
   var head=node("div","team-dlg-head");
   head.append(
    node("span","team-dlg-index num",String(index+1).padStart(2,"0")+" / "+String(members.length).padStart(2,"0")+(m.isOrigin?" · ORIGIN":"")),
    button("关闭","button btn sm",function(){dlg.close()})
   );
   var body=node("div","team-dlg-body");
   var visual=node("div","team-dlg-visual");
   var frame=button("","team-dlg-photo-wrap",function(){visual.classList.toggle("is-zoomed")});
   frame.title="点击切换肖像缩放";
   frame.setAttribute("aria-label","缩放查看 "+m.name+" 的肖像");
   if(m.photo){
    var img=node("img");img.src=m.photo;img.alt=m.name+" 肖像";frame.append(img);
   }
   visual.append(frame,node("small","team-dlg-zoom-hint","点击肖像可放大 / 还原"));
   var info=node("div","team-dlg-info");
   var titleRow=node("div","team-dlg-title");
   titleRow.append(node("h2","",m.name),node("span","team-school-pill",m.school||"—"));
   var roleLine=node("p","team-dlg-role",m.responsibility||"—");
   var bioLine=node("p","team-dlg-bio",memberTaglines[index]||"参与 FinAxis 界面设计与功能共建。");
   var quoteBox=node("blockquote","team-dlg-quote",m.signature);
   var actions=node("div","team-dlg-tools");
   var liked=!!likes[m.name];
   var likeBtn=button(liked?"已点亮致谢 ✦":"点亮致谢 ✧","button btn sm team-like-btn"+(liked?" is-liked":""),function(){
    likes[m.name]=!likes[m.name];
    store("cabin-team-likes",likes);
    likeBtn.classList.toggle("is-liked",!!likes[m.name]);
    likeBtn.textContent=likes[m.name]?"已点亮致谢 ✦":"点亮致谢 ✧";
    if(likes[m.name])notify("已向 "+m.name+" 送出致谢 ✦");
   });
   actions.append(likeBtn,button("复制铭言","button btn sm",function(){copyMotto(m.signature)}));
   var linkTitle=node("div","team-dlg-link-title","关联站内模块与快捷入口");
   var linkRow=node("div","team-dlg-links");
   links.forEach(function(item){
    if(item.href){
     var a=link(item.label+" ↗",item.href,"team-chip-link");
     a.addEventListener("click",function(){dlg.close()});
     linkRow.append(a);
    }else if(item.action){
     linkRow.append(button(item.label+" ↗","team-chip-link",function(){dlg.close();item.action()}));
    }
   });
   info.append(titleRow,roleLine,bioLine,quoteBox,actions,linkTitle,linkRow);
   body.append(visual,info);
   var foot=node("div","team-dlg-foot");
   foot.append(
    button("← 上一位","button btn sm",function(){openDossier((activeIdx-1+members.length)%members.length)}),
    node("span","team-dlg-foot-hint","支持键盘 ← / → 切换成员"),
    button("下一位 →","button btn sm",function(){openDossier((activeIdx+1)%members.length)})
   );
   dlg.replaceChildren(head,body,foot);
   if(!dlg.open)dlg.showModal();
  }

  // 3. Member Roster: 1 Full-Width Architectural Origin Card (向宇) + 3 Peer Cards
  var roster=$("team-members");
  roster.replaceChildren();
  members.forEach(function(member,idx){
   var isOrigin=member.isOrigin;
   var card=node("article","team-member "+(isOrigin?"team-member--origin":"team-member--peer"));
   var portraitBtn=button("","team-portrait-btn",function(){openDossier(idx)});
   portraitBtn.setAttribute("aria-label","点击查看 "+member.name+" 的高清头像与成员档案");
   portraitBtn.title="点击查看 "+member.name+" 的高清头像与档案";
   var portrait=node("span","team-portrait");
   if(member.photo){
    var photo=node("img");photo.src=member.photo;photo.alt=member.name;photo.width=isOrigin?140:96;photo.height=isOrigin?140:96;photo.loading="lazy";
    portrait.append(photo);
   }
   portraitBtn.append(portrait,node("span","team-portrait-cue","查看档案"));

   var content=node("div","team-member-body");
   var topMeta=node("div","team-member-meta");
   topMeta.append(
    node("span","team-member-no num",String(idx+1).padStart(2,"0")+(isOrigin?" · ORIGIN":"")),
    node("span","team-school-pill",member.school||"—")
   );
   var heading=node("h2","",member.name);
   var role=node("div","team-member-role",member.responsibility||"—");
   var signature=node("blockquote","team-signature",member.signature||"—");
   signature.setAttribute("aria-label",T.team_signature);
   var bio=isOrigin?node("p","team-origin-bio",memberTaglines[0]):null;
   var links=memberLinks[idx]||memberLinks[1];
   var chips=node("div","team-member-links");
   links.slice(0,isOrigin?4:2).forEach(function(item){
    if(item.href)chips.append(link(item.label+" ↗",item.href,"team-chip-link"));
    else if(item.action)chips.append(button(item.label+" ↗","team-chip-link",item.action));
   });
   chips.append(button("成员档案","team-chip-link team-chip-dossier",function(){openDossier(idx)}));

   if(isOrigin){
    var visualCol=node("div","team-origin-visual");
    visualCol.append(portraitBtn);
    content.append(topMeta,heading,role,signature,bio,chips);
    card.append(visualCol,content);
   }else{
    var headRow=node("div","team-peer-head");
    headRow.append(portraitBtn,node("div","team-peer-id"));
    headRow.lastChild.append(topMeta,heading,role);
    content.append(headRow,signature,chips);
    card.append(content);
   }
   roster.appendChild(card);
  });

  // 4. Interactive 5-Stage Engineering Craft Track (#workflow-steps)
  var wfHost=$("workflow-steps");
  var wfSteps=D.workflow||[];
  if(wfHost&&wfSteps.length){
   wfHost.replaceChildren();
   var wfLinks=[
    [{label:"体验首页表格与文档联动演示",href:"#welcome"}],
    [{label:"浏览 Skill 仓库",href:"#skills"},{label:"查看效率工具",href:"#tools"}],
    [{label:"阅读 Excel-Iterate 使用指南",href:route("excel","overview")}],
    [{label:"查看加载项版本与下载",href:route("excel","downloads")}],
    [{label:"阅读 WordUpdater 使用指南",href:route("word","overview")},{label:"提交使用反馈",action:function(){openFeedback(0,"")}}]
   ];
   var rail=node("div","team-craft-rail"), panel=node("div","team-craft-panel");
   rail.setAttribute("role","tablist");rail.setAttribute("aria-label",T.workflow_title);
   var activeStep=0, tabBtns=[];
   function renderStep(idx){
    activeStep=idx;
    var s=wfSteps[idx], no=String(idx+1).padStart(2,"0");
    tabBtns.forEach(function(b,i){
     b.classList.toggle("active",i===idx);
     b.setAttribute("aria-selected",String(i===idx));
    });
    var wm=node("span","team-craft-wm num",no);wm.setAttribute("aria-hidden","true");
    var stage=node("div","team-craft-stage");
    stage.append(node("span","team-craft-kicker num","STAGE "+no+" / "+String(wfSteps.length).padStart(2,"0")),
     node("h3","",s.title),node("p","",s.text));
    var linkBar=node("div","team-craft-actions");
    (wfLinks[idx]||wfLinks[0]).forEach(function(item){
     if(item.href)linkBar.append(link(item.label+" ↗",item.href,"button btn sm primary"));
     else if(item.action)linkBar.append(button(item.label+" ↗","button btn sm primary",item.action));
    });
    var navBar=node("div","team-craft-nav");
    var prev=button("← 上一阶段","button btn sm",function(){renderStep((activeStep-1+wfSteps.length)%wfSteps.length)});
    var next=button("下一阶段 →","button btn sm",function(){renderStep((activeStep+1)%wfSteps.length)});
    navBar.append(prev,next);
    var foot=node("div","team-craft-foot");
    foot.append(linkBar,navBar);
    panel.replaceChildren(wm,stage,foot);
    motion.enter(panel);
   }
   wfSteps.forEach(function(s,i){
    var b=button("","team-craft-tab",function(){renderStep(i)});
    b.setAttribute("role","tab");
    b.append(node("span","team-craft-no num",String(i+1).padStart(2,"0")),node("span","team-craft-name",s.title));
    b.addEventListener("keydown",function(e){
     if(e.key==="ArrowRight"||e.key==="ArrowLeft"){
      e.preventDefault();
      var next=(i+(e.key==="ArrowRight"?1:-1)+wfSteps.length)%wfSteps.length;
      renderStep(next);tabBtns[next].focus({preventScroll:true});
     }
    });
    tabBtns.push(b);rail.appendChild(b);
   });
   wfHost.append(rail,panel);
   renderStep(0);
  }

  // 5. Interactive Future Horizon Blueprints (#future-items)
  var futureHost=$("future-items");
  var futurePlans=D.future||[];
  if(futureHost&&futurePlans.length){
   futureHost.replaceChildren();
   var futureCtas=[
    {tag:"稳定演进",label:"查看版本迭代历程 ↗",href:route("excel","downloads")+"/versions"},
    {tag:"需求共创",label:"提交功能建议 ↗",action:function(){openFeedback(1,"我希望下一版重点优化：")}},
    {tag:"生态共建",label:"进入启学指南 / 投稿 ↗",href:"#upload"}
   ];
   futurePlans.forEach(function(s,i){
    var item=node("article","plan team-plan-card"), cta=futureCtas[i]||futureCtas[0];
    var head=node("div","team-plan-head");
    head.append(node("span","plan-no num",String(i+1).padStart(2,"0")),node("span","team-plan-tag",cta.tag));
    var foot=node("div","team-plan-foot");
    if(cta.href)foot.append(link(cta.label,cta.href,"team-chip-link"));
    else if(cta.action)foot.append(button(cta.label,"team-chip-link",cta.action));
    item.append(head,node("h3","",s.title),node("p","",s.text),foot);
    futureHost.appendChild(item);
   });
  }
 })();

 var versionsSection=$("versions");
 function renderVersions(product,animate){
  $("version-lanes").replaceChildren();
  var activeVersion=currentVersion(product);
  var lane=node("div","lane "+product.id), title=node("div","lane-top");title.append(badge(product),node("strong","",product.name),node("span","",product.versions.length+T.version_iterations));lane.appendChild(title);
  var track=node("div","version-track");track.setAttribute("role","group");track.setAttribute("aria-label",product.name+" 历史版本");
  function chooseVersion(index){
   selectedVersion=index;renderVersions(product,true);
   var current=$("version-lanes").querySelectorAll(".version-node")[index];
   current.focus({preventScroll:true});
   current.scrollIntoView({block:"nearest",inline:"nearest"});
  }
  product.versions.forEach(function(v,i){var b=button("", "version-node",function(){chooseVersion(i)});b.setAttribute("aria-pressed",String(i===selectedVersion));b.append(node("span","version-point"),node("strong","num",v.version),node("small","",v.version===activeVersion?T.version_current:T.version_history));b.classList.toggle("active",i===selectedVersion);b.addEventListener("keydown",function(e){if(e.key==="ArrowRight"||e.key==="ArrowLeft"){e.preventDefault();chooseVersion((i+(e.key==="ArrowRight"?1:-1)+product.versions.length)%product.versions.length)}});track.appendChild(b)});lane.appendChild(track);$("version-lanes").appendChild(lane);
  var v=product.versions[selectedVersion], box=node("div","release-body");box.append(node("div","eyebrow",v.version===activeVersion?"LATEST RELEASE":"RELEASE NOTES"),node("h3","num",product.name+" · "+v.version));var list=node("ol","release-list");v.summary.split(/\n+|[；;、，,](?=\s*\d+[.、．])/).map(function(s){return s.trim()}).filter(Boolean).forEach(function(s){list.appendChild(node("li","",s.replace(/^\d+[.、．]\s*/,"")))});box.appendChild(list);$("timeline").replaceChildren(box);
  if(animate)motion.enter(box);
 }
 function allowDownload(source){
  if(currentUser||location.protocol==="file:")return true;
  if(authUI)window.cabinRequireLogin(source);
  return false;
 }
 var access=createCabinDownloadAccess(document,window,api,notify);
 api.downloadAccess=access;
 api.downloadCatalogResource=downloadCatalogResource;
 var transfers=createCabinTransfers(document,window);
 downloads=createCabinDownloads(D,document,window,function(){return activeResource},notify,allowDownload,access,badge);
 // The hero link only scrolls to the public download list. Individual actions require a session.
 let resumeLogin;
 window.cabinRequireLogin=function(source,continuation){
  const resume=continuation||(()=>source?.click());
  if(api.getUser()){resume();return}
  if(!authUI||!api.isOnline())return;
  resumeLogin={resume,hash:location.hash,y:scrollY};
  authUI.open("login",source,"登录后将继续刚才的操作。");
 };
 $("auth-dialog").addEventListener("close",async()=>{
  const pending=resumeLogin;
  resumeLogin=null;
  if(!pending||!api.getUser()||pending.hash!==location.hash)return;
  if(currentPage==="learning")await api.libraryReady;
  if(api.getUser()&&pending.hash===location.hash){
   window.scrollTo({top:pending.y,behavior:"instant"});
   pending.resume();
  }
 });
 function resourceDownload(resource,label,style,overrides){
  var control=button(label,style||"button btn primary",function(event){downloads.open(resource,event.currentTarget,overrides)});
  control.setAttribute("aria-haspopup","dialog");
  return control;
 }
 // The homepage uses the same permission-filtered resource set and stable guide IDs as the sidebar.
 function homePageVisible(id){
  return !hiddenNavigation.has(id)&&(!Object.hasOwn(categoryTabs,id)||categoryIndex.has(id));
 }
 function homeGuide(product,id){
  const p=D.products.find(item=>item.id===product);
  const index=p?.guides.findIndex(item=>item.id===id&&item.steps?.length);
  return index>=0?{p,g:p.guides[index],href:route(product,"feature",index)}:null;
 }
 function historyRoute(p,version=currentVersion(p)){
  return route(p.id,"downloads")+"/versions"+(version&&p.versions[0]?.version!==version?"/"+version:"");
 }
 function renderHomeMap(){
  const map=$("cabin-map"),total=D.products.reduce((sum,p)=>sum+p.guides.length,0);
  const tiles=[
   ["addins","WPS 加载项",D.products.map(p=>p.name).join(" / ")],
   ["skills",T.nav_skills,"给 AI 添加可复用的工作方法。"],
   ["tools",T.nav_tools,"查找办公工具和配置指南。"],
   ["learning",T.nav_learning,api.isOnline()?"整理项目资料，在授权目录中识别、查验发票。":"登录在线站点，使用资料库与发票识别、查验功能。"],
   ["links",T.nav_links,"查找审计、财税与 AI 常用网站。"],
   ["upload",T.nav_upload,"分享你用得顺手的工具或 Skill。"]
  ];
  for(const [id,name,detail] of tiles){
   if(!homePageVisible(id))continue;
   const tile=link("","#"+id,"map-tile map-"+id);
   const copy=node("div","map-copy");
   copy.append(node("h3","",name),node("p","",detail));
   if(id==="addins"){
    copy.append(node("span","map-count",total+" 篇操作指南"));
    tile.append(copy,$("cabin-paper").content.cloneNode(true));
   }else tile.append(railIcon(id),copy);
   map.append(tile);
  }
  $("welcome-map").hidden=!map.children.length;
  const secondary=document.querySelector(".welcome-secondary");
  secondary.hidden=$("welcome-map").hidden;
 }
 // One set of dividers per data table, independent of the sort/filter controls.
 function installColumnResize(){
  const widths=new Map(),known=new WeakSet(),motionOff=matchMedia('(prefers-reduced-motion: reduce)');
  const limit=(i,value)=>Math.max(i.min,Math.min(1200,Math.round(value)));
  function mount(table){
   const row=table.tHead?.rows[0];
   if(!row||!row.cells.length||known.has(table)||!table.isConnected)return;
   known.add(table);
   let host=table.parentElement;
   if(!host.matches('.ac-scroll,.iv-scroll,.admin-table-wrap,.learning-listing,.mail-help-table-wrap,.sf-table')){
    const box=document.createElement('div');
    table.before(box);box.append(table);host=box;
   }
   host.classList.add('col-viewport');
   const rail=document.createElement('div'),cols=document.createElement('colgroup');
   rail.className='col-dividers';host.append(rail);
   const items=Array.from(row.cells,(th,index)=>{
    const bar=document.createElement('span'),col=document.createElement('col');
    const label=(th.querySelector('.learning-sort')||th).textContent.replace(/[↑↓↕]/g,'').trim()||th.getAttribute('aria-label')||'第 '+(index+1)+' 列';
    bar.className='col-edge';bar.tabIndex=0;
    bar.setAttribute('role','separator');bar.setAttribute('aria-orientation','vertical');
    bar.setAttribute('aria-label','调整列宽 · '+label);
    bar.title='拖动调整列宽 · 双击自适应 · 左右键微调 · Home 恢复整表';
    const min=th.querySelector('input')||th.classList.contains('learning-select-col')?36:
     label==='操作'?114:th.querySelector('.ivf-heading')?108:th.querySelector('button')?72:52;
    bar.setAttribute('aria-valuemin',min);bar.setAttribute('aria-valuemax','1200');
    rail.append(bar);cols.append(col);
    return {th,bar,col,min,index,label};
   });
   const key=JSON.stringify([table.className,items.map(i=>i.label)]);
   let sizes=widths.get(key)?.slice(),grab,tap,frame;
   function layout(){
    if(!table.offsetWidth)return;
    const rect=table.getBoundingClientRect();
    rail.style.width=table.offsetWidth+'px';rail.style.height=table.offsetHeight+'px';
    for(const {th,bar} of items){
     const cell=th.getBoundingClientRect();
     bar.style.left=(cell.right-rect.left)+'px';
     bar.setAttribute('aria-valuenow',Math.round(cell.width));
    }
   }
   function apply(){
    if(!cols.parentNode){table.insertBefore(cols,table.tHead);table.classList.add('col-sized')}
    items.forEach(({col},i)=>col.style.width=sizes[i]+'px');
    table.style.width=sizes.reduce((a,b)=>a+b,0)+'px';
   }
   function change(item,value,save){
    if(!sizes)sizes=items.map(i=>i.th.getBoundingClientRect().width);
    sizes[item.index]=limit(item,value);
    apply();layout();
    if(save)widths.set(key,sizes.slice());
   }
   function positionTag(item,y){
    const rect=item.bar.getBoundingClientRect(),view=host.getBoundingClientRect();
    const x=Math.min(view.right-33,Math.max(view.left+33,rect.left+rect.width/2));
    const top=Math.max(view.top,80),bottom=Math.min(view.bottom,innerHeight);
    const tagY=Math.max(4,Math.min(bottom-32,Math.max(top+4,(y||top)-36))-rect.top);
    item.bar.style.setProperty('--tag-x',x-rect.left-rect.width/2+'px');
    item.bar.style.setProperty('--tag-top',tagY+'px');
   }
   function fit(item){
    const start=item.th.getBoundingClientRect().width;
    const fixed=table.classList.contains('col-sized'),width=table.style.width;
    let measured=0;
    try{
     cols.remove();table.style.removeProperty('width');
     table.classList.remove('col-sized');table.classList.add('col-measure');
     for(const row of table.rows){
      const cell=row.cells[item.index];
      if(cell&&cell.colSpan===1&&cell.getClientRects().length)
       measured=Math.max(measured,cell.getBoundingClientRect().width,cell.scrollWidth);
     }
    }finally{
     table.classList.remove('col-measure');table.style.width=width;
     if(fixed){table.insertBefore(cols,table.tHead);table.classList.add('col-sized')}
    }
    const target=limit(item,Math.ceil(measured)+6);
    const time=performance.now();
    function step(now){
     if(!table.isConnected)return;
     const t=motionOff.matches?1:Math.min(1,Math.max(0,(now-time)/310));
     const k=t===1?1:1-Math.exp(-5*t)*Math.cos(5*t);
     change(item,start+(target-start)*k,t===1);
     if(t<1)frame=requestAnimationFrame(step);
    }
    step(time);
   }
   function end(e){
    if(!grab||grab.id!==e.pointerId)return;
    const {item,moved,old}=grab;grab=null;
    item.bar.classList.remove('is-sizing');
    if(e.type!=='pointerup'){
     if(moved)restore(old);
     tap=null;return;
    }
    if(moved){widths.set(key,sizes.slice());tap=null;return}
    const now=performance.now();
    if(tap&&tap.item===item&&now-tap.time<560){tap=null;fit(item)}
    else tap={item,time:now};
   }
   function restore(old){
    sizes=old;
    if(sizes)apply();
    else{cols.remove();table.classList.remove('col-sized');table.style.removeProperty('width')}
    layout();
   }
   for(const item of items){
    const {bar,th}=item;
    bar.onfocus=()=>positionTag(item);
    bar.onpointerenter=e=>positionTag(item,e.clientY);
    bar.onpointerdown=e=>{
     if(grab||e.button!==0||!e.isPrimary)return;
     e.preventDefault();e.stopPropagation();cancelAnimationFrame(frame);
     bar.setPointerCapture(e.pointerId);
     grab={id:e.pointerId,item,x:e.clientX,w:th.getBoundingClientRect().width,old:sizes?.slice()};
     bar.classList.add('is-sizing');
     positionTag(item,e.clientY);
    };
    bar.onpointermove=e=>{
     if(!grab){positionTag(item,e.clientY);return}
     if(grab.id!==e.pointerId)return;
     const dx=e.clientX-grab.x;
     if(!grab.moved&&Math.abs(dx)<2)return;
     grab.moved=true;change(item,grab.w+dx,false);positionTag(item,e.clientY);
    };
    bar.onpointerup=bar.onpointercancel=bar.onlostpointercapture=end;
    bar.onclick=e=>{e.stopPropagation();e.preventDefault()};
    bar.onkeydown=e=>{
     if(grab||!['ArrowLeft','ArrowRight','Enter','Home'].includes(e.key))return;
     e.preventDefault();e.stopPropagation();cancelAnimationFrame(frame);
     if(e.key==='Home'){widths.delete(key);restore();return}
     if(e.key==='Enter'){fit(item);return}
     change(item,th.getBoundingClientRect().width+(e.key==='ArrowRight'?1:-1)*(e.shiftKey?16:4),true);
    };
   }
   if(sizes)apply();
   const observer=new ResizeObserver(layout);
   observer.observe(table);items.forEach(i=>observer.observe(i.th));
   layout();
  }
  // Pagination and lazy-loaded administration screens replace whole tables.
  function scan(root){
   if(root.nodeType!==1)return;
   if(root.tagName==='TABLE')mount(root);
   else if(root.tagName==='TH'||root.tagName==='THEAD'||(root.tagName==='TR'&&root.parentElement?.tagName==='THEAD')){
    const table=root.closest('table');if(table)mount(table);
   }else if(root.childElementCount&&root.tagName!=='TR'){
    for(const table of Array.from(root.getElementsByTagName('table')))mount(table);
   }
  }
  scan(document.body);
  new MutationObserver(records=>{
   for(const r of records)for(const el of r.addedNodes)scan(el);
  }).observe(document.body,{subtree:true,childList:true});
 }
 function installHomeStats(openHistory){
  const stats=$("hero-stats");
  if(!homePageVisible("addins"))return;
  // Keep the server-rendered counters and expose the destination to keyboard users.
  Array.from(stats.children).forEach((cell,i)=>{
   const p=D.products[i];
   if(!p&&!D.products.some(item=>item.guides.length))return;
   const label=p?"查看 "+p.name+" 版本记录":"搜索加载项操作指南";
   const fallback=p&&!p.versions.length;
   const target=fallback?link("",route(p.id),"stat-link"):
    button("","stat-link",()=>p?openHistory(p):openGuideFinder());
   if(!p)target.setAttribute("aria-haspopup","dialog");
   else if(p.versions.length)target.setAttribute("aria-controls","welcome-updates");
   target.dataset.product=p?.id||"guides";
   target.title=fallback?"打开 "+p.name:label;
   const caption=cell.querySelector("span");
   if(p&&caption?.textContent===p.name+T.hero_current_version){
    caption.replaceChildren(p.name,node("small","stat-qualifier",T.hero_current_version));
   }
   target.setAttribute("aria-label",target.title+"，"+cell.textContent.trim());
   target.append(...cell.childNodes);cell.append(target);
  });
 }
 function installHomeTheatre(){
  const tabs=$("theatre-tabs"),preview=$("theatre-preview");
  if(!homePageVisible("addins"))return;
  const scenes=[
   ["10",2,"往来抵消","核对内部应收和应付，预览抵消分录。"],
   ["02",0,"公式追踪","从金额单元格找到数量和单价。"],
   ["09",1,"批量复制与合并","两张表列序不同，按表头匹配数据。",homeGuide("excel","copy")],
   ["12",6,"OCR 与 PDF","提取回单编号，写入核对结果表。",homeGuide("word","pdf-export")]
  ].map(([id,step,title,detail,related])=>({guide:homeGuide("excel",id),step,title,detail,related}))
   .filter(item=>item.guide);
  if(!scenes.length)return;
  $("welcome-theatre").hidden=false;
  const vertical=matchMedia("(min-width: 881px)");
  function orient(){tabs.setAttribute("aria-orientation",vertical.matches?"vertical":"horizontal")}
  orient();vertical.addEventListener("change",orient);
  function select(index,focus){
   const {guide,step,title,related}=scenes[index],{p,g,href}=guide;
   const active=tabs.children[index];
   for(const tab of tabs.children){
    tab.tabIndex=tab===active?0:-1;
    tab.setAttribute("aria-selected",String(tab===active));
   }
   if(focus)active.focus({preventScroll:true});
   preview.setAttribute("aria-labelledby",active.id);
   const actions=node("div","theatre-links");
   const full=link("完整剧场 · "+g.steps.length+" 步",href,"home-link");
   full.setAttribute("aria-label","打开"+title+"完整剧场，共 "+g.steps.length+" 步");
   actions.append(full);
   if(related)actions.append(link(related.g.title,related.href,"home-link"));
   const stage=demoStage(p,g,true,Math.min(step,g.steps.length-1));
   stage.querySelector(".demo-toggle").addEventListener("click",()=>stage.classList.add("manual"));
   preview.replaceChildren(stage,actions);
  }
  scenes.forEach(({title,detail,guide},i)=>{
   const tab=button("","theatre-tab",()=>select(i,false));
   tab.id="cabin-scene-"+guide.g.id;
   tab.setAttribute("role","tab");tab.setAttribute("aria-controls",preview.id);
   tab.append(node("strong","",title),node("span","",detail));
   tabs.append(tab);
  });
  tabs.addEventListener("keydown",e=>{
   const i=Array.from(tabs.children).indexOf(e.target),size=scenes.length;
   const moves=vertical.matches?{ArrowUp:i-1,ArrowDown:i+1}:{ArrowLeft:i-1,ArrowRight:i+1};
   const next={...moves,Home:0,End:size-1};
   if(i<0||!Object.hasOwn(next,e.key))return;
   e.preventDefault();select((next[e.key]+size)%size,true);
  });
  select(0,false);
  if(window.IntersectionObserver){
   new IntersectionObserver(([entry])=>preview.classList.toggle("in-view",entry.isIntersecting)).observe(preview);
  }else preview.classList.add("in-view");
 }
 function renderHomeUpdates(){
  const section=$("welcome-updates"),feed=$("home-releases");
  const products=homePageVisible("addins")?D.products.filter(p=>p.versions.length):[];
  section.hidden=!products.length;
  $("welcome-pulse").hidden=section.hidden&&!api.isOnline();
  if(!products.length)return;
  const controls=node("div","release-switch"),track=node("ol","release-path");
  controls.setAttribute("role","group");controls.setAttribute("aria-label","选择加载项版本记录");
  const more=button("","release-more",()=>{
   const closing=more.getAttribute("aria-expanded")==="true";
   expand(!closing);
   if(closing)section.scrollIntoView({block:"start"});
  });
  track.id="release-path";more.setAttribute("aria-controls",track.id);
  const limit=3;
  function expand(all){
   const rest=Math.max(0,track.children.length-limit);
   Array.from(track.children).forEach((row,i)=>row.hidden=!all&&i>=limit);
   more.hidden=rest<=0;
   more.textContent=all?"收起历史版本":"展开更早的 "+rest+" 个版本";
   more.setAttribute("aria-expanded",String(all));
  }
  function select(p,jump=false){
   const current=currentVersion(p);
   const index=products.indexOf(p);
   section.dataset.product=p.id;
   Array.from(controls.children).forEach((b,i)=>b.setAttribute("aria-pressed",String(i===index)));
   track.setAttribute("aria-label",p.name+" 版本记录");
   track.replaceChildren();
   // Version routes resolve by number; the available download can lag the newest note.
   const entries=p.versions.slice().sort((a,b)=>b.version.localeCompare(a.version,"en",{numeric:true}));
   for(const item of entries){
    const row=node("li","home-release");
    const target=link("",historyRoute(p,item.version),"release-entry");
    const version=node("span","release-version");
    version.append(node("strong","num","v"+item.version));
    if(item.version===current){
     row.classList.add("is-current");
     version.append(node("small","","当前版本"));
    }
    const text=node("span","release-copy");
    const notes=(item.summary||"").split(/\n+|[；;、，,](?=\s*\d+[.、．])/)
      .map(note=>note.trim().replace(/^\d+[.、．]\s*/,"")).filter(Boolean);
    for(const note of notes.slice(0,row.classList.contains("is-current")?2:1)){
     text.append(node("span","",note));
    }
    if(!notes.length)text.textContent="查看版本详情";
    target.title="查看 "+p.name+" "+item.version+" 完整说明";
    target.append(version,text);row.append(target);track.append(row);
   }
   expand(false);
   if(jump){
    const selected=track.querySelector(".is-current");
    const older=selected?.hidden;
    if(older)expand(true);
    const focus=older?selected.querySelector("a"):controls.children[index];
    focus.focus({preventScroll:true});
    (older?selected:section).scrollIntoView({block:older?"center":"start",
     behavior:matchMedia("(prefers-reduced-motion: reduce)").matches?"instant":"smooth"});
   }
  }
  for(const p of products){
   const tab=button("","release-product",()=>select(p));
   tab.dataset.product=p.id;tab.setAttribute("aria-controls",track.id);
   const mark=node("span","release-mark",resourceIcon(p));mark.setAttribute("aria-hidden","true");
   tab.append(mark,node("span","",p.name),node("small","num",p.versions.length+" 版"));
   tab.setAttribute("aria-label",p.name+"，"+p.versions.length+" 个版本");
   controls.append(tab);
  }
  $("welcome-updates-title").after(controls);
  feed.append(track,more);select(products[0]);
  return p=>select(p,true);
 }
 function renderWelcomeDownloads(){
  const list=$("welcome-download-list");
  const entries=Array.isArray(D.welcome_downloads)?D.welcome_downloads:resources.map(p=>({resource_slug:p.id,category:p.category}));
  list.replaceChildren();
  const highlights={
   word:[["02","逐格链接"],["03","批量更新"],["locate","源表定位"]],
   excel:[["10","往来抵消"],["02","公式追踪"],["12","文件 OCR"]]
  };
  for(const [id,label] of Object.entries(categoryTabs)){
   const items=entries.filter(entry=>entry.category===id);
   if(!items.length)continue;
   const group=node("section","welcome-download-group");
   group.dataset.category=id;
   group.append(node("h3",id==="addins"?"sr":"",label));
   for(const entry of items){
    const p=resources.find(resource=>resource.id===entry.resource_slug);
    const name=entry.name||p?.name,summary=entry.summary||p?.summary||p?.tagline;
    const card=node("article","welcome-download-card"),title=node("div","welcome-card-title");
    if(p){
     card.dataset.product=p.id;
     title.append(badge(p));
    }
    const heading=node("h4","",name);
    heading.append(cabinPolicyBadges(document,entry));title.append(heading);
    if(p&&currentVersion(p)&&currentVersion(p)!=="待补充"){
     title.append(node("span","home-version num","v"+currentVersion(p)));
    }
    card.append(title,node("p","",summary));
    if(p&&Object.hasOwn(highlights,p.id)&&homePageVisible("addins")){
     const shortcuts=node("div","welcome-shortcuts");
     for(const [key,text] of highlights[p.id]){
      const guide=homeGuide(p.id,key);
      if(guide)shortcuts.append(link(text,guide.href));
     }
     if(shortcuts.children.length)card.append(shortcuts);
    }
    const actions=node("div","welcome-card-actions"),channels={};
    if(entry.download_url)channels.default=entry.download_url;
    if(entry.baidu_download_url)channels.baidu=entry.baidu_download_url;
    const control=resourceDownload({...p,name},T.home_download_button,"button btn primary",channels);
    control.setAttribute("aria-label","下载 "+name);
    if(api.isOnline()||!p||p.category==="addins"||D.downloads?.[p.id]?.default||D.downloads?.[p.id]?.baidu)actions.append(control);
    if(p)actions.append(link("使用指南",route(p.id),"home-link"));
    card.append(actions);group.append(card);
   }
   list.append(group);
  }
  if(!list.children.length)list.append(node("p","empty-state",T.home_no_downloads));
  // Only the configured homepage rows are eligible for direct download.
  const more=node("div","home-more");
  for(const id of ["skills","tools"]){
   if(!homePageVisible(id)||entries.some(e=>e.category===id))continue;
   const item=link(categoryName(categoryIndex.get(id)),categoryRoute(id),"home-link");
   item.prepend(railIcon(id));
   const pick=resources.find(p=>p.category===id&&p.guides?.length);
   const row=node("div");
   row.append(item);
   if(pick)row.append(link(pick.name,route(pick.id),"home-pick"));
   more.append(row);
  }
  if(more.children.length)list.append(more);
 }
 function copy(text,message){if(navigator.clipboard&&navigator.clipboard.writeText){navigator.clipboard.writeText(text).then(function(){notify(message)},function(){fallbackCopy(text)});}else fallbackCopy(text)}
 function fallbackCopy(text){$("copy-value").value=text;$("copy-dialog").showModal();$("copy-value").focus();$("copy-value").select()}
 $("close-copy").addEventListener("click",function(){$("copy-dialog").close()});
 $("copy-versions").addEventListener("click",function(){
  var p=activeResource;
  copy(p.name+"\n"+p.versions.map(function(v){return v.version+"\n"+v.summary}).join("\n\n"),T.copy_success);
 });

 function section(title,id){var s=node("section","article-section");if(id)s.id=id;s.appendChild(node("h2","",title));return s}
 function downloadCard(p){
  const s=section(T.resource_download_address,"resource-downloads"),card=node("div","download-methods");
  downloads.render(p,card);
  s.appendChild(card);
  return s;
 }
 function exampleFor(p,g){
  return g.example||caseExamples[p.id]?.[g.id]||[g.steps[0],g.steps.at(-1)];
 }
 // Each storyboard follows the guide's stable ID. A marked cell is both the
 // pointer target and the live before/after example used by the control bar.
 function demoInput(p,g,step){
  if(p.id!=='word'&&p.id!=='excel')return;
  if(g.id==='watermark'&&step>0)return ['水印文字','仅供复核',6];
  if(p.id==='word'){
   if(g.id==='02'||g.id==='03')return ['源表收入','136800'];
   if(g.id==='07')return ['本年金额','100170'];
   return;
  }
  if(g.id==='03')return step===2?['原数值','20']:['输入金额','1234.568'];
  if(g.id==='values')return ['计税金额','1200'];
  if(g.id==='convert'||g.id==='text')return ['原始编号',exampleFor(p,g)[0],16];
  if(g.id==='rename'&&step>0)return ['新表名','销售明细',12];
 }
 function guideScenes(p,g,value){
  const word=p.id==='word',excel=p.id==='excel';
  if(!word&&!excel)return [];
  const mark=(before,after=before)=>({before,after});
  const panel=(title,action,rows,result)=>({kind:'panel',title,action,rows,result});
  const files=(title,action,rows,result)=>({kind:'files',title,action,rows,result});
  const doc=(title,action,rows,result)=>({kind:'doc',title,action,rows,result});
  const sheet=(title,action,formula,rows,result)=>({kind:'sheet',title,action,formula,rows,result});
  const pdf=(title,action,pages,result,stamp)=>({kind:'pdf',title,action,pages,result,stamp});
  const money=n=>Number(n).toLocaleString('zh-CN',{maximumFractionDigits:2});
  const amount=money(value),app=word?'WPS 文字':'WPS 表格',file=word?'报告.docx':'底稿.xlsx';
  const setup=word?'WordUpdater_Setup.exe':'Excel_Iterate_Setup.exe';
  switch(g.id){
   case '01':return [
    panel('安装前检查','安装运行库',[['组件','Microsoft VSTO Runtime'],['使用环境',app],['组件状态',mark('待安装','安装完成')]],'运行库已就绪'),
    files('保存并退出','退出 WPS',[[file,mark('编辑中','已保存')],[app,mark('运行中','已关闭')],['WPS 后台进程',mark('1 个','0 个')]],'可以开始安装'),
    panel('加载项安装','确认授权',[['安装程序',setup],['安装位置','当前用户'],['发布者授权',mark('等待确认','已授权')]],'安装完成'),
    panel('功能区','启动 '+app,[['打开文件',file],['选项卡',mark('开始',p.name)],['常用功能',word?'链接 Excel  ·  更新链接':'追踪引用  ·  一键公式']],p.name+' 已启用')
   ];
   case 'pdf-export':return [
    panel('PDF 工具','转为 PDF',[['当前文件',file],['保存状态',mark('有修改','已保存')],['转换方式','当前文件  /  批量文件']],'批量转换前请关闭来源文件'),
    files('批量文件','调整顺序',[['01',mark('附表.xlsx','报告.docx')],['02',mark('报告.docx','附表.xlsx')],['转换后合并',mark('未选中','已勾选')]],'先正文，后附表'),
    pdf('交付稿.pdf','导出合订本',['报告封面','报告正文','横向附表'],'交付目录  /  交付稿.pdf')
   ];
   case 'watermark':return [
    panel('编辑 PDF','添加送审稿',[['工具',mark('拆分','水印')],['源文件',mark('选择文件','送审稿.pdf')],['适用范围','全部页面']],'送审稿已载入'),
    panel('水印设置','预览水印',[['水印文字',mark('请输入',value)],['指定页面',mark('全部','第 3 页')],['位置与角度','居中  ·  −30°  ·  40%']],'仅对第 3 页生效'),
    pdf('送审稿.pdf','添加水印',['第 2 页','第 3 页','第 4 页'],'已输出带水印的副本',value)
   ];
   case 'pdf-pages':return [
    panel('编辑 PDF','切到拆分',[['文件','合订本.pdf'],['总页数','7 页'],['处理方式',mark('合并','拆分')]],'按页码范围拆分'),
    pdf('拆分范围  ·  1-3,4-6,7','拆分文件',['1–3 页','4–6 页','第 7 页'],'输出目录  /  3 份 PDF'),
    files('合并顺序','合并 PDF',[['01  正文','1–3 页'],['02  附表','4–6 页'],['03  签字页','第 7 页'],['输出',mark('待合并','合订本.pdf  ·  7 页')]],'合并完成，顺序不变')
   ];
   case 'update':return [
    panel('扩展','检查更新',[['加载项',p.name],['版本查询',mark('尚未查询','查询完成')],['当前版本','v'+p.version]],'已获取版本信息'),
    panel('版本信息','查看发布记录',[['当前版本','v'+p.version],['最新版本',mark('读取中','v'+(p.download_version||p.version))],['发布记录','发布日期  ·  更新说明']],'核对版本后再决定是否下载'),
    files('下载页面','打开下载页',[[app,p.name],['下载入口',mark('检查更新','版本历程')],['安装包',setup]],'下载前请保存当前文件')
   ];
  }
  if(word&&g.id==='05'||excel&&g.id==='11')return [
   panel('扩展','打开 Agent-Evo',[['当前应用',app],['菜单',mark('扩展','Agent 扩展')],['当前页面',mark('未打开','Agent-Evo  /  概览')]],'查看功能与使用说明'),
   files('Agent-Evo  ·  全文','打开用户全文',[['用户全文',mark('无需口令',p.name+' 使用指南')],['开发全文','每次验证口令'],['文档配图','支持离线查看']],'用户指南已打开'),
   panel('自定配置','保存顺序',[['置顶命令',mark('默认排序',word?'更新链接':'追踪引用')],['命令名称','保存后立即生效'],['格式与尺寸','下次打开弹窗生效']],'新的排序已应用'),
   files('实验计划','保存记录',[['需求记录',word?'核对正文链接':'复核合并结果'],['保存状态',mark('草稿','可重新打开')],['OCR 识别','暂不可用']],'实验计划已保存')
  ];
  if(word){
   switch(g.id){
    case '02':return [
     sheet('利润表.xlsx','复制 A1:B2','A1:B2',[[1,mark('项目'),mark('本期')],[2,mark('营业收入'),mark(amount)],[3,'营业成本','86,000']],'已复制 2 × 2 个单元格'),
     doc('年度报告','框选 4 格',[[mark('项目'),mark('本期')],[mark('营业收入'),mark('______')],['源表 B2',amount]],'目标区域 2 × 2，与源表一致'),
     doc('年度报告','链接 Excel',[['项目','本期'],['营业收入',mark('______',amount)],['数据来源',mark('未链接','利润表  /  B2')]],'已建立 4 个链接并刷新')
    ];
    case '03':return [
     doc('经营情况说明','更新链接',[['本期营业收入',mark('128,600',amount)],['源表  /  B3',amount],['更新范围','当前选区']],'已刷新选中的金额'),
     doc('更新结果','查看变化',[['更新成功','1 项'],['更新失败','0 项'],['营业收入',mark('128,600',amount)]],'关闭提示后，变化处短暂标黄'),
     files('查看链接','核对全文',[['营业收入',amount],['来源',mark('查看来源','利润表.xlsx  /  B3')],['可用操作','全部更新  ·  跳转  ·  打开源文件']],'已定位收入的来源')
    ];
    case '04':return [
     doc('年度报告','全选表格',[[mark('一  /  资产'),mark('328,000')],[mark('二  /  负债'),mark('192,000')],[mark('三  /  权益'),mark('136,000')]],'已选中 3 张正文表格'),
     doc('表格工具','统一字体',[['资产表',mark('宋体  小四','等线  10 磅')],['负债表',mark('黑体  五号','等线  10 磅')],['权益表',mark('宋体  五号','等线  10 磅')]],'三张表格格式一致')
    ];
    case '06':return [
     panel('表格格式','管理与配置表格模板',[['范围','正文中的 3 张表'],['方案',mark('标准三线表','审计全框线表')],['操作','复制方案']],'保留原方案并编辑副本'),
     panel('实时预览','设置表头和合计行',[['边框',mark('三线表','全框线')],['表头',mark('无底色','蓝底白字')],['合计金额','双下划线']],'先预览，再决定是否应用'),
     doc('年度报告','保存并应用',[['资产表',mark('原样式','审计全框线表')],['负债表',mark('原样式','审计全框线表')],['权益表',mark('原样式','审计全框线表')]],'已应用到 3 张表格')
    ];
    case '07':{
     const wan=(Number(value)/10000).toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2})+'万';
     return [
      doc('经营情况说明','选中金额',[['本年金额',mark(value)],['上年金额','98,000'],['期间','2026年']],'仅处理完整选中的数字'),
      doc('数字格式','添加万字',[['本年金额',mark(value,wan)],['上年金额','98,000'],['期间','2026年']],'除以一万并保留两位小数')
     ];
    }
    case '08':return [
     panel('一键工具','清洁定稿',[['处理范围','整篇文档'],['外部链接','12 处'],['定稿前备份',mark('待核对','已勾选')]],'先保存文件，再确认定稿'),
     doc('年度报告','确认定稿',[['外部链接',mark('12 处','已断开')],['修订与批注',mark('4 条修订，2 条批注','已接受并清理')],['文字与底纹',mark('多色','黑字、无底纹')]],'核对备份和处理结果后再保存')
    ];
    case 'locate':return [
     doc('经营情况说明','查看链接',[['营业收入',mark('128,600')],['营业成本','86,000'],['利润','42,600']],'找到 1 个链接'),
     panel('链接来源','展开路径',[['工作簿',mark('财务报表.xlsx','底稿 / 财务报表.xlsx')],['工作表','利润表'],['源区域','B12']],'源工作簿、工作表和单元格已核对'),
     sheet('财务报表.xlsx','跳转到 B12','B12',[[11,'项目','本期'],[12,'营业收入',mark('128,600')],[13,'营业成本','86,000']],'利润表  /  B12')
    ];
    default:return [];
   }
  }
  switch(g.id){
   case '02':return [
    sheet('销售明细.xlsx','追踪引用','=B5*C5',[[4,'编号','数量','单价','金额'],[5,'A-01',mark('8'),mark('120'),'960'],[6,'A-02','2','40','80']],'D5 引用 B5 和 C5'),
    sheet('引用清单','跳转到 B5','B5  ·  数量',[[4,'编号','数量','单价','金额'],[5,'A-01',mark('8'),'120','960'],[6,'A-02','2','40','80']],'双击首项可返回 D5'),
    sheet('从属清单','追踪从属','=SUM(D5:D8)',[[5,'A-01','8','120','960'],[6,'A-02','2','40','80'],[9,'合计','','',mark('1,040')]],'D5 参与 D9 的合计')
   ];
   case '03':return [
    panel('一键公式','选择 ROUND',[['原公式','=B3'],['封装类型',mark('IFERROR','ROUND')],['原始值',value]],'ROUND  ·  保留两位小数'),
    sheet('公式预览','应用封装','=ROUND(B3,2)',[[2,'项目','原始值','计算结果'],[3,'金额',value,mark(value,amount)],[4,'范围','C3','2 位小数']],'仅处理开窗时选中的 C3'),
    sheet('数值计算','乘以 100','='+value+'*100',[[1,'原数值','倍数','计算结果'],[2,value,'100',mark('—',money(Number(value)*100))]],'已写入乘法公式')
   ];
   case '04':return [
    sheet('客户清单.xlsx','按列筛选','A1:C3',[[1,'客户','区域','金额'],[2,'甲公司',mark('华东'),'8,260'],[3,'乙公司','华南','2,850']],'已识别表头与数据范围'),
    panel('显示列','应用选择',[['搜索列名',mark('全部','金额')],['保留字段','客户  ·  区域  ·  金额'],['显示列数',mark('8 列','3 列')]],'已隐藏其余 5 列'),
    sheet('快捷高筛','筛选华东','条件  ·  区域 = 华东',[[1,'客户','区域','金额'],[2,'甲公司','华东','8,260'],[3,mark('乙公司','丙公司'),mark('华南','华东'),mark('2,850','3,090')]],'结果已输出到新表')
   ];
   case '05':return [
    panel('链接助手','扫描链接',[['扫描范围','当前工作簿'],['工作簿','余额表.xlsx'],['外部链接',mark('未扫描','找到 1 条')]],'已生成外部链接表'),
    sheet('外部链接','替换路径','C2  ·  新路径',[[1,'工作簿','原链接','新路径'],[2,'余额表','2025.xlsx',mark('','D:\\底稿\\2026.xlsx')],[3,'附注','无','']],'空白行已跳过'),
    files('处理结果','复制日志',[['余额表.xlsx',mark('处理中','替换成功')],['新路径','2026.xlsx'],['日志',mark('可复制','已复制')]],'失败原因可在逐条日志中查看'),
    panel('链接助手','扫描下一批',[['上批状态','已自动保存'],['本次扫描',mark('余额表.xlsx','往来表.xlsx')],['异常时','自动尝试回退']],'已切换到下一批文件')
   ];
   case '06':return [
    panel('文件整理','选择文件夹',[['来源',mark('浏览…','项目 / 待归档')],['整理方式','按文件类型'],['范围','包含子目录']],'列出原目录与文件'),
    files('原目录  /  2 份文件','执行整理',[['发票.pdf',mark('待归档','PDF / 发票.pdf')],['底稿.xlsx',mark('待归档','表格 / 底稿.xlsx')],['完成数量',mark('0 / 2','2 / 2')]],'处理日志已生成'),
    files('核对整理结果','确认操作',[['分类文件夹','PDF  ·  表格'],['原目录',mark('待确认','已移至回收站')],['本批记录',mark('可取消还原','已清理')]],'已保留整理结果')
   ];
   case '07':return [
    files('文件命名','生成清单',[['询证函 / 甲公司','第一层'],['扫描件001.pdf',mark('未读取','已列入清单')],['附件 / 子文件','跳过']],'仅读取文件夹第一层'),
    sheet('文件清单','填写新名称','C2',[[1,'序号','原文件名','新文件名'],[2,'01','扫描件001.pdf',mark('','甲公司-询证函')],[3,'02','回函.pdf','']],'保留原扩展名'),
    files('文件替换','执行替换',[['01',mark('扫描件001.pdf','甲公司-询证函.pdf')],['02','回函.pdf  ·  已跳过'],['处理状态',mark('未执行','成功 1 项')]],'核对无误后再确认操作')
   ];
   case '08':return [
    sheet('工作表目录','生成目录','目录  ·  12 张附表',[[1,'序号','工作表','链接'],[2,'01','应收账款',mark('','跳转')],[3,'02','预付账款',mark('','跳转')]],'已为每张附表建立链接'),
    sheet('应收账款','跳转工作表','应收账款!A1',[[1,mark('客户'),'期初','期末'],[2,'甲公司','6,000','8,260'],[3,'乙公司','2,100','2,850']],'已定位至应收账款')
   ];
   case '09':return [
    panel('表头匹配合并','设置目标',[['目标工作簿','合并表.xlsx'],['工作表',mark('请选择','客户明细')],['表头行','1']],'目标表头已读取'),
    sheet('列映射预检','读取表头','来源  ·  乙表.xlsx',[[1,'目标列','来源列','状态'],[2,'A 客户名称','C 客户名称',mark('待核对','已匹配')],[3,'B 金额','A 金额',mark('待核对','已匹配')]],'未发现缺失列'),
    sheet('合并表.xlsx','执行合并','客户明细!A3:B3',[[1,'客户名称','金额'],[2,'甲公司','8,260'],[3,mark('','乙公司'),mark('','2,850')]],'已追加 1 行，可取消还原')
   ];
   case '10':return [
    panel('合并抵消','选择来源',[['子功能','往来抵消'],['来源工作簿',mark('请选择','往来.xlsx')],['工作表','内部往来']],'已载入往来明细'),
    sheet('列映射','读取表头','内部往来  ·  第 1 行',[[1,'单位','应收','应付','坏账准备'],[2,'甲公司',mark('8,000'),'0','0'],[3,'乙公司','0',mark('8,000'),'0']],'借贷双方已匹配'),
    sheet('抵消分录','写入分录','新建工作表  ·  抵消分录',[[1,'科目','借方','贷方','余额'],[2,'应付','8,000','',mark('8,000','0')],[3,'应收','','8,000',mark('8,000','0')]],'写入 2 行，跳过 0 行')
   ];
   case '12':return [
    panel('文件提取名称','浏览文件夹',[['扫描目录',mark('请选择','回单 / 十二月')],['读取深度','当前层'],['起始列','1']],'文件清单已载入'),
    panel('文件 OCR','设置前缀',[['服务配置','服务商  /  版本  /  密钥'],['启用前缀',mark('未设置','回单编号')],['保留字符',mark('全部','数字  ·  字母')]],'前缀规则已在本机保存'),
    panel('PDF 页码','设置范围',[['文件','回单.pdf'],['页码',mark('1','1-3')],['可用选项','0 跳过  /  ALL 全部']],'选取前 3 页'),
    sheet('字符筛选','提取字符','X187向宇##',[[1,'数字','其他符号','数字和字母'],[2,mark('—','187'),mark('—','##'),mark('—','X187')]],'各前缀独立筛选'),
    panel('多候选核对','补填并组合',[['编号','12345'],['规格',mark('待核对','10kg')],['批次','98765'],['组合值',mark('—','12345-10kg-98765')]],'已复用本次识别缓存'),
    sheet('识别预览','适配列宽','预览  ·  6 列',[[1,'序号','文件','状态','前缀','候选','结果'],[2,'01','回单',mark('等待','完成'),'编号','1','00218']],'手调列宽后保留当前设置'),
    sheet('OCR 提取结果','写入结果','输出  ·  第 4 列',[[1,'序号','文件名','类型','组合值'],[2,'01','回单','PDF',mark('','00218')],[3,'02','发票','PDF',mark('','00156')]],'已写入 2 行并适配列宽')
   ];
   case 'copy':return [
    files('批量复制数据','添加工作簿',[['源工作簿',mark('请选择','甲余额表  ·  乙余额表')],['目标工作簿',mark('请选择','甲模板  ·  乙模板')],['配对依据','公司名称']],'源簿和目标簿各 2 份'),
    sheet('公司配对','核对区域','B3 → D6',[[1,'单位','余额表','模板'],[2,'甲公司','B3',mark('','D6')],[3,'乙公司','B3',mark('','D6')]],'预检通过 2 组'),
    sheet('复制结果','复制到模板','模板!D6',[[1,'单位','余额表 B3','模板 D6'],[2,'甲公司','8,260',mark('','8,260')],[3,'乙公司','2,850',mark('','2,850')]],'2 / 2 组写入完成')
   ];
   case 'process':return [
    panel('批量生成过程表','选择单体模板',[['功能组','报表生成'],['生成方式',mark('请选择','单体模板生成')],['模板类型','工作簿']],'生成方式已确定'),
    panel('单体模板生成','读取 Lead',[['模板','单体模板.xlsx'],['父合并表','合并表.xlsx  /  Lead'],['表头与数据行','第 1 行  /  第 2–3 行'],['命名字段',mark('请选择','公司名称')]],'已识别 2 家公司'),
    files('空输出目录','生成过程表',[['甲公司',mark('待输出','甲公司.xlsx')],['乙公司',mark('待输出','乙公司.xlsx')],['输出进度',mark('0 / 2','2 / 2')]],'已生成 2 份工作簿')
   ];
   case 'notes':return [
    sheet('报表模板','生成模板','合并层级  ·  一级',[[1,'公司','Lead 行数','模板'],[2,'甲公司','12',mark('预览','已生成')],[3,'乙公司','8',mark('预览','已生成')]],'公司与行数已核对'),
    panel('单体汇总链接','检查变量',[['项目文件夹','底稿 / 单体'],['年度','2026'],['重复变量',mark('未核对','未发现重复')]],'单体汇总链接准备就绪'),
    sheet('Notes 批量链接','预览位置','Notes  ·  收入',[[1,'甲公司','乙公司','丙公司'],[2,mark('待链接','8,260'),'空位',mark('待链接','3,090')]],'运行日志  /  未选乙公司，保留空位')
   ];
   case 'save':return [
    files('以勾选另存','勾选工作表',[['A1',mark('未选','已选')],['A2',mark('未选','已选')],['B1','未选']],'选中 2 张工作表'),
    files('原簿.xlsx','另存所选',[['01  /  A1',mark('原簿','新簿  /  第 1 张')],['02  /  A2',mark('原簿','新簿  /  第 2 张')],['03  /  B1','只在原簿']],'工作表顺序已保留'),
    panel('另存为','保存新簿',[['目标目录','交付 / 附表'],['文件名称',mark('工作簿1','选定附表.xlsx')],['格式','Excel 工作簿  .xlsx']],'原工作簿保持不变')
   ];
   case 'rename':return [
    files('命名簿表','扫描旧表名',[['甲.xlsx',mark('待读取','Sheet1')],['乙.xlsx',mark('待读取','Sheet1')],['出现次数',mark('—','2 次')]],'找到 2 份同名工作表'),
    panel('批量命名','预检名称',[['原工作表名','Sheet1'],['新工作表名',mark('填写新表名',value)],['冲突检查',mark('等待','通过')]],'工作表名称可用'),
    files('重命名结果','应用并保存',[['甲.xlsx',mark('Sheet1',value)],['乙.xlsx',mark('Sheet1',value)],['已保存',mark('0 / 2','2 / 2')]],'两份工作簿已更新')
   ];
   case 'convert':{
    const digits=value.replace(/[^0-9]/g,'')||'无数字';
    return [
     sheet('文本提取与过滤','选中编码','A2:A3',[[1,'原始编号','客户'],[2,mark(value),'甲公司'],[3,mark('CN-0018'),'乙公司']],'已选中 2 个编号'),
     panel('数字提取','提取数字',[['原始文本',value],['保留字符','数字'],['预览',mark('—',digits)]],'仅保留编号中的数字'),
     sheet('提取结果','执行提取','B2:B3  ·  文本',[[1,'原始编号','提取结果'],[2,value,mark('',digits)],[3,'CN-0018',mark('','0018')]],'前导零已保留')
    ];
   }
   case 'reference':return [
    sheet('相对与绝对引用','选择公式','=B2*C1',[[1,'项目','金额','税率 6%'],[2,'收入','1,200',mark('=B2*C1')]],'目标公式位于 C2'),
    panel('相对-绝对转换','固定税率',[['引用','C1'],['绝对引用',mark('未选择','固定行和列')],['公式预览',mark('=B2*C1','=B2*$C$1')]],'B2 保持相对引用'),
    sheet('填充检查','向下填充','=B3*$C$1',[[1,'项目','金额','税率 6%'],[2,'甲公司','1,200',mark('=B2*C1','=B2*$C$1')],[3,'乙公司','1,800',mark('=B3*C2','=B3*$C$1')]],'税率始终引用 C1')
   ];
   case 'values':{
    const tax=money(Number(value)*.06),formula='='+value+'*0.06';
    return [
     sheet('底稿副本.xlsx','选中计算列',formula,[[1,'计税金额','税额'],[2,value,mark(tax)],[3,'2,000',mark('120')]],'已选中 B2:B3'),
     panel('公式转数值','预览结果',[['转换区域','B2:B3'],['B2 公式',formula],['B2 数值',mark('—',tax)]],'确认后将移除原公式'),
     sheet('固定结果','转为数值',mark(formula,tax),[[1,'编辑栏','显示结果'],[2,mark(formula,tax),tax],[3,mark('=2000*0.06','120'),'120']],'数值已固定，显示结果不变')
    ];
   }
   case 'text':return [
    sheet('批量插入与删截','选中编号','A2:A3',[[1,'编号','部门'],[2,mark(value),'业务一部'],[3,mark('B-019'),'业务二部']],'已选中编码区域'),
    panel('插入','加上年度',[['位置','开头'],['插入文字','2026-'],['预览',mark(value,'2026-'+value)]],'在原编号前插入年度'),
    sheet('插入结果','批量插入','A2:A3',[[1,'新编号','部门'],[2,mark(value,'2026-'+value),'业务一部'],[3,mark('B-019','2026-B-019'),'业务二部']],'已更新 2 个编号')
   ];
   case 'sheets':return [
    files('工作表批量操作','读取文件夹',[['项目 / 底稿','当前层'],['甲.xlsx',mark('未加载','已加载')],['乙.xlsx',mark('未加载','已加载')]],'工作簿列表共 2 项'),
    panel('定位同名表','检查范围',[['工作表','明细'],['目标区域','A1:D20'],['命中数量',mark('待扫描','2 张工作表')]],'两份工作簿都含有目标区域'),
    files('逐簿结果','执行操作',[['甲.xlsx  /  明细',mark('A1:D20','已完成')],['乙.xlsx  /  明细',mark('A1:D20','已完成')],['处理进度',mark('0 / 2','2 / 2')]],'成功 2 份，失败 0 份')
   ];
   default:return [];
  }
 }
 function stepScene(p,g,index,value){
  const scene=guideScenes(p,g,value)[index];
  if(scene)return scene;
  const example=exampleFor(p,g);
  return {kind:'generic',title:g.title,action:'演示这一步',instruction:g.steps[index],
   rows:[['示例',example[0]],['进度',{before:'步骤 '+(index+1),after:'已演示 '+(index+1)+' / '+g.steps.length}]],
   result:index===g.steps.length-1?example[1]:'下一步  ·  '+g.steps[index+1]};
 }
 function drawScene(screen,p,scene){
  const {kind,title,action,result}=scene;
  const sourceSheet=kind==='sheet'&&p.id==='word';
  const bar=node('div','demo-bar'),logo=node('i','demo-logo',kind==='pdf'?'P':sourceSheet?'X':resourceIcon(p));
  bar.append(logo,node('b','',title),node('span','demo-chrome','─　□　×'));
  const ribbon=node('div','demo-ribbon');
  ribbon.append(node('span','','文件'),node('span','','开始'),node('b','',sourceSheet?'WPS 表格':p.name),node('em','',action));
  const desk=node('div','demo-desk');
  let target;
  function fill(cell,data){
   if(data&&typeof data==='object'){
    cell.classList.add('demo-mark');
    cell.append(node('span','demo-before',data.before),node('span','demo-after',data.after));
    if(!target)target=cell;
   }else cell.append(node('span','',data));
   return cell;
  }
  if(kind==='sheet'){
   const fx=node('div','demo-fx'),columns=scene.rows[0].length-1;
   fx.append(node('i','','ƒx'),fill(node('div'),scene.formula));
   desk.append(fx);
   const grid=node('div','demo-sheet');
   grid.style.setProperty('--columns',columns);
   grid.append(node('i','','◢'));
   for(let j=0;j<columns;j++)grid.append(node('i','',String.fromCharCode(65+j)));
   for(const [num,...row] of scene.rows){
    grid.append(node('i','',num));
    row.forEach(cell=>grid.append(fill(node('div'),cell)));
   }
   desk.append(grid);
  }else if(kind==='pdf'){
   scene.pages.forEach((name,i)=>{
    const page=node('div','demo-page');
    page.append(node('b','',name),node('i','demo-lines'),node('i','demo-lines short'));
    if(!scene.stamp||i===1)page.classList.add('demo-processed');
    if(i===1){
     target=page;
     if(scene.stamp)page.append(node('strong','demo-stamp',scene.stamp));
    }
    desk.append(page);
   });
  }else{
   const inset=node('div','demo-inset');
   if(kind==='doc')inset.append(node('strong','',title),node('i','demo-lines'));
   if(kind==='generic')inset.append(node('strong','demo-instruction',scene.instruction));
   if(kind==='panel')inset.append(node('strong','',title));
   for(const [label,value] of scene.rows){
    const row=node('div','demo-row');
    row.append(fill(node('div'),label),fill(node('div'),value));
    inset.append(row);
   }
   desk.append(inset);
  }
  if(target)target.append(node('i','demo-pointer'));
  const status=node('div','demo-foot');
  const message=node('div','demo-message');
  message.append(node('span','demo-before','就绪  ·  '+action),node('span','demo-after',result));
  status.append(node('i','demo-ready'),message,node('small','','100%'));
  screen.replaceChildren(bar,ribbon,desk,status);
 }
 function demoStage(p,g,interactive,index=0,values=[]){
  const stage=node('div','demo-stage'),screen=node('div','demo-window');
  const param=demoInput(p,g,index);
  const value=values[index]??param?.[1]??'';
  let scene=stepScene(p,g,index,value);
  stage.dataset.kind=scene.kind;
  stage.dataset.step=index+1;
  stage.dataset.scene=p.id+'-'+g.id+'-'+(index+1);
  screen.setAttribute('aria-hidden','true');
  drawScene(screen,p,scene);
  stage.append(screen);
  if(!interactive){
   stage.classList.add('mini');
   stage.setAttribute('aria-hidden','true');
   return stage;
  }
  const controls=node('div','demo-actions'),status=node('span','demo-state');
  const caption=node('span','demo-caption-text');
  const act=button(scene.action,'demo-toggle',()=>update(!stage.classList.contains('is-after')));
  function update(after){
   stage.classList.toggle('is-after',after);
   status.textContent=after?'已生效':'操作前';
   caption.textContent=scene.title+'，'+(after?scene.result:scene.action);
   act.textContent=after?'还原示例':scene.action;
   act.setAttribute('aria-pressed',String(after));
  }
  if(param){
   const [name,,limit]=param,input=node('input'),label=node('label','demo-param');
   if(limit)input.maxLength=limit;
   else{input.type='number';input.step='any'}
   input.value=value;input.setAttribute('aria-label',name);
   input.addEventListener('input',()=>{
    const next=input.value.trim();
    const badName=g.id==='rename'&&/[\\/:?*\[\]]/.test(next);
    act.disabled=!next||badName||!limit&&!Number.isFinite(input.valueAsNumber);
    input.setAttribute('aria-invalid',String(act.disabled));
    input.setCustomValidity(badName?'表名包含不可用字符':'');
    if(!act.disabled){
     // Continue the same example into later steps when navigating one step at a time.
     values[index]=next;
     if(!stage.closest('.case-all')){
      for(let j=index+1;j<g.steps.length;j++){
       if(demoInput(p,g,j)?.[0]===name)values[j]=next;
      }
     }
     scene=stepScene(p,g,index,next);
     drawScene(screen,p,scene);
    }
    update(false);
   });
   label.append(node('span','',name),input);controls.append(label);
  }
  status.setAttribute('aria-live','polite');
  update(false);controls.append(status,act);stage.append(controls);
  caption.setAttribute('aria-live','polite');
  stage.append(caption);
  return stage;
 }
 function caseMedia(g,index){
  // Online media are already ordered. Offline images keep their original slot.
  return (g.tutorials||[]).find((item,i)=>(item.step??i+1)===index+1);
 }
 function usableMedia(asset){
  return asset?.src&&(asset.kind==='image'||asset.kind==='video'&&api.isOnline());
 }
 function caseTile(p,g,i){
  const tile=link('',route(p.id,'feature',i),'case-tile');
  const count=(T.guide_step_badge||'{count} 步图解').replace('{count}',g.steps.length);
  tile.setAttribute('aria-label',g.title+' · '+count);
  const preview=node('div','case-preview'),asset=caseMedia(g,0);
  if(!p.download_protected&&usableMedia(asset)){
   const visual=node(asset.kind==='video'?'video':'img','case-media');
   if(asset.kind==='video'){
    visual.preload='none';visual.muted=true;visual.loop=true;visual.playsInline=true;
    if(asset.poster)visual.poster=asset.poster;
    else preview.append(demoStage(p,g,false));
    visual.addEventListener('playing',()=>preview.classList.add('playing'));
    const play=()=>{if(!matchMedia('(prefers-reduced-motion: reduce)').matches)visual.play().catch(()=>{})};
    tile.addEventListener('pointerenter',play);tile.addEventListener('focus',play);
    tile.addEventListener('pointerleave',()=>visual.pause());tile.addEventListener('blur',()=>visual.pause());
    preview.append(node('span','case-play','▶'));
   }else{visual.loading='lazy';visual.alt=asset.alt||g.title}
   visual.onerror=()=>{preview.replaceChildren(demoStage(p,g,false))};
   visual.src=asset.src;preview.append(visual);
  }else preview.append(demoStage(p,g,false));
  const copy=node('div','case-copy');
  copy.append(node('span','case-index',String(i+1).padStart(2,'0')),node('h3','',g.title),node('p','',g.summary));
  tile.append(preview,node('span','case-zoom',count),copy);
  return tile;
 }
 const viewer=node('dialog','case-viewer');
 viewer.setAttribute('aria-label','功能案例详览');
 document.body.append(viewer);
 let returnTo=null,stopPlayback=null;
 function clearCase(){
  stopPlayback?.();stopPlayback=null;
  viewer.onkeydown=null;
  viewer.querySelectorAll('video').forEach(v=>v.pause());
  viewer.replaceChildren();
 }
 function closeCase(){
  clearCase();viewer.close();
  const prev=returnTo;
  if(currentPage!=='guide'||activeMode!=='feature')return;
  if(prev?.home){
   history.back();
   return;
  }
  returnTo=null;
  history.replaceState(history.state,'',route(activeResource.id));
  activeMode='overview';
  if(prev)$('guide-search').value=prev.query;
  renderGuide();
  if(prev){
   window.scrollTo({top:prev.top,behavior:'instant'});
   const matched=[...document.querySelectorAll('.case-tile')].find(a=>a.dataset.route===prev.route);
   matched?.focus({preventScroll:true});
  }
 }
 viewer.addEventListener('cancel',e=>{e.preventDefault();closeCase()});
 viewer.addEventListener('click',e=>{if(e.target===viewer)closeCase()});
 function showCase(p,i){
  const g=p.guides[i];
  if(!g?.steps?.length)return;
  clearCase();
  const shell=node('div','case-sheet'),head=node('div','case-head'),main=node('div','case-layout');
  const size=g.steps.length,key='xy-guide-ticks:'+p.id+':'+p.version+':'+i;
  const prior=saved(key,[]),done=new Set(Array.isArray(prior)?prior.filter(n=>Number.isInteger(n)&&n>=0&&n<size):[]);
  const native=new Set(),values=[],invalid=new Set();
  let current=0,expanded=false,timer=null,playing=false,authorized=!p.download_protected||!api.isOnline();
  const exit=button('×','case-exit',closeCase);exit.setAttribute('aria-label','关闭案例');
  const mode=button('','case-mode',()=>{
   setPlaying(false);expanded=!expanded;renderView();viewer.scrollTop=0;
  });
  head.append(badge(p),node('strong','',p.name),node('span','num',(i+1)+' / '+p.guides.length),mode,exit);
  const scene=node('div','case-scene'),mount=node('div','case-mount'),steps=node('ol','case-steps');
  const progress=node('div','check-progress'),count=node('span'),bar=node('span','check-meter'),fill=node('i');
  bar.append(fill);progress.append(count,bar);
  function showProgress(){
   count.textContent=done.size+' / '+size+' 步已完成';
   fill.style.width=(100*done.size/size)+'%';
  }
  function stepRow(text,j){
   const row=node('li','case-step'),check=node('input');
   check.type='checkbox';check.checked=done.has(j);
   check.setAttribute('aria-label','标记第 '+(j+1)+' 步已完成');
   check.addEventListener('change',()=>{
    if(check.checked)done.add(j);else done.delete(j);
    store(key,[...done]);showProgress();
   });
   const select=button('','case-select',()=>{
    if(expanded){current=j;expanded=false;renderView();viewer.scrollTop=0;mode.focus({preventScroll:true})}
    else choose(j,true);
   });
   select.append(node('b','num',String(j+1).padStart(2,'0')),node('span','',text));
   row.append(check,select);
   return row;
  }
  const controls=node('nav','case-arrows');
  controls.setAttribute('aria-label',T.guide_feature_controls||'切换相邻功能');
  for(const delta of [-1,1]){
   const next=button(delta<0?'← 上一项':'下一项 →','button btn',()=>{location.hash=route(p.id,'feature',i+delta)});
   next.disabled=!p.guides[i+delta];controls.append(next);
  }
  const player=node('nav','case-player'),counter=node('span','case-counter num');
  player.setAttribute('aria-label','步骤播放');
  const prev=button('上一步','case-prev',()=>choose(current-1,true));
  const next=button('下一步','case-next',()=>choose(current+1,true));
  const auto=button(T.guide_step_auto||'自动连播','case-auto',()=>setPlaying(!playing));
  player.append(prev,auto,next);
  const marker=node('div','case-marker');
  marker.append(node('span','',T.guide_theater||'分步剧场'),counter);
  scene.append(marker,mount,player);
  function schedule(){
   clearTimeout(timer);
   if(!playing||document.hidden)return;
   timer=setTimeout(()=>choose((current+1)%size,false),5200);
  }
  function setPlaying(on){
   playing=on&&size>1&&!expanded;
   auto.setAttribute('aria-pressed',String(playing));
   schedule();
  }
  document.addEventListener('visibilitychange',schedule);
  stopPlayback=()=>{
   clearTimeout(timer);
   document.removeEventListener('visibilitychange',schedule);
  };
  // Editing a value, watching the recording or trying the example takes priority.
  mount.addEventListener('focusin',e=>{if(e.target.matches('input,video'))setPlaying(false)});
  mount.addEventListener('pointerdown',()=>setPlaying(false));
  mount.addEventListener('click',()=>setPlaying(false));
  function stageFor(j){
   const slot=node('div','case-slot'),asset=caseMedia(g,j);
   function paint(){
    slot.querySelectorAll('video').forEach(v=>v.pause());
    slot.replaceChildren();
    const available=usableMedia(asset)&&!invalid.has(j);
    const showReal=available&&authorized&&!native.has(j);
    const tools=node('div','case-source');
    if(showReal){
     const video=asset.kind==='video',visual=node(video?'video':'img','case-recording');
     if(video){
      visual.controls=true;visual.muted=true;visual.playsInline=true;visual.loop=true;
      visual.preload=expanded?'metadata':'auto';
      if(asset.poster)visual.poster=asset.poster;
      visual.autoplay=!expanded&&!matchMedia('(prefers-reduced-motion: reduce)').matches;
      visual.setAttribute('aria-label',asset.alt||g.title);
     }else{visual.alt=asset.alt||g.title;visual.loading=expanded?'lazy':'eager'}
     visual.onerror=()=>{
      if(!slot.contains(visual)||!shell.isConnected)return;
      invalid.add(j);paint();
     };
     visual.src=asset.src;slot.append(visual);
     if(asset.caption)tools.append(node('span','',asset.caption));
    }else slot.append(demoStage(p,g,true,j,values));
    if(available&&!authorized){
     tools.append(button('查看教程素材','case-unlock',e=>{
      access.authorize('resource',p.id,p.name,e.currentTarget,()=>{
       if(!shell.isConnected)return;
       authorized=true;renderView();
      });
     }));
    }else if(available){
     const label=showReal?(T.guide_step_native||'查看原生演示'):(T.guide_step_media||'查看实拍素材');
     tools.append(button(label,'case-native',()=>{
      if(showReal)native.add(j);else native.delete(j);
      paint();slot.querySelector('.case-native')?.focus({preventScroll:true});
     }));
    }
    if(tools.childElementCount)slot.append(tools);
   }
   paint();
   return slot;
  }
  function choose(j,manual){
   if(j<0||j>=size)return;
   if(manual)setPlaying(false);
   current=j;
   if(expanded){
    expanded=false;renderView();viewer.scrollTop=0;return;
   }
   for(const [n,row] of Array.from(steps.children).entries()){
    const b=row.querySelector('button');
    if(n===j)b.setAttribute('aria-current','step');else b.removeAttribute('aria-current');
   }
   counter.textContent=String(j+1).padStart(2,'0')+' / '+String(size).padStart(2,'0');
   prev.disabled=j===0;next.disabled=j===size-1;auto.disabled=size===1;
   mount.querySelectorAll('video').forEach(v=>v.pause());
   mount.replaceChildren(stageFor(j));
   const active=steps.children[j];
   if(steps.scrollHeight>steps.clientHeight){
    const bounds=steps.getBoundingClientRect(),item=active.getBoundingClientRect();
    if(item.top<bounds.top||item.bottom>bounds.bottom)steps.scrollTop+=item.top-bounds.top;
   }
   if(manual&&matchMedia('(max-width: 840px)').matches)viewer.scrollTop=0;
   schedule();
  }
  function renderView(){
   main.querySelectorAll('video').forEach(v=>v.pause());
   main.replaceChildren();mount.replaceChildren();
   mode.textContent=expanded?(T.guide_theater||'分步剧场'):(T.guide_steps_all||'展开全部步骤');
   mode.setAttribute('aria-expanded',String(expanded));
   main.classList.toggle('expanded',expanded);
   const intro=node('div','case-intro');
   intro.append(node('h2','',g.title),node('p','guide-summary',g.summary),progress);
   const note=node('div','note');
   if(g.note)note.append(node('strong','',T.guide_note),node('p','',g.note));
   showProgress();
   if(expanded){
    const all=node('ol','case-all');
    g.steps.forEach((text,j)=>{
     const row=stepRow(text,j);
     row.append(stageFor(j));all.append(row);
    });
    main.append(intro,all);
    if(g.note)main.append(note);
    main.append(controls);
   }else{
    const side=node('div','case-instructions');
    steps.replaceChildren(...g.steps.map(stepRow));
    side.append(intro,steps);
    if(g.note)side.append(note);
    side.append(controls);main.append(scene,side);
    choose(current,false);
   }
   const extra=(g.tutorials||[]).filter((asset,n)=>(asset.step??n+1)>size&&usableMedia(asset));
   if(extra.length){
    const more=node('details','case-extras'),summary=node('summary','',T.tutorial_title+' · '+extra.length);
    const gallery=node('div','site-media');
    more.append(summary,gallery);
    more.addEventListener('toggle',()=>{
     if(!more.open){gallery.querySelectorAll('video').forEach(v=>v.pause());return}
     setPlaying(false);
     if(authorized)renderMedia(gallery,extra);
     else access.authorize('resource',p.id,p.name,summary,()=>{
      if(more.open&&more.isConnected)renderMedia(gallery,extra);
     });
    });
    main.append(more);
   }
  }
  shell.append(head,main);viewer.dataset.product=p.id;
  viewer.replaceChildren(shell);
  setPlaying(false);renderView();
  viewer.showModal();viewer.scrollTop=0;exit.focus({preventScroll:true});
  viewer.onkeydown=e=>{
   if(e.defaultPrevented||e.isComposing||e.altKey||e.metaKey||e.ctrlKey||e.target.closest('input:not([type=checkbox]),video,textarea,select,[contenteditable=true]'))return;
   if(e.key==='ArrowLeft'||e.key==='ArrowRight'){
    e.preventDefault();controls.children[e.key==='ArrowLeft'?0:1].click();
   }else if(/^[1-9]$/.test(e.key)&&Number(e.key)<=size){
    e.preventDefault();choose(Number(e.key)-1,true);
   }
  };
 }
 function renderBreadcrumb(container,category,resource){
  function separator(){var s=node("span","breadcrumb-separator","/");s.setAttribute("aria-hidden","true");return s}
  var homeCrumb=link(T.nav_welcome,"#welcome","breadcrumb-link"),
      categoryCrumb=resource?link("",categoryRoute(category.id),"breadcrumb-link"):node("span","breadcrumb-current");
  homeCrumb.prepend(icon("home"));
  categoryCrumb.append(icon(category.icon||category.id),node("span","",categoryName(category)));
  container.replaceChildren(homeCrumb,separator(),categoryCrumb);
  if(resource)container.append(separator(),node("span","breadcrumb-current",resource.name));
 }
 function renderCategory(id){
  var category=categoryIndex.get(id)||{id:id,name:categoryTabs[id]}, items=categoryIndex.has(id)?resources.filter(function(p){return p.category===id}):[],
      list=$("category-resources"),showProjects=id==="addins"&&items.some(function(p){return D.products.some(function(project){return project.id===p.id})});
  $("products").hidden=!showProjects;
  $("category-page").dataset.category=id;
  var breadcrumb=$("category-breadcrumb");
  breadcrumb.hidden=id==="addins";
  if(!breadcrumb.hidden)renderBreadcrumb(breadcrumb,category);
  var heading=$("category-heading");
  heading.replaceChildren(node("span","",categoryName(category)));
  if(id!=="addins")heading.prepend(icon(category.icon||id));
  $("category-caption").textContent=category.caption||"";
  $("category-caption").hidden=!category.caption;
  list.replaceChildren();
  var cards=items.filter(function(p){return !showProjects||!D.products.some(function(project){return project.id===p.id})});
  if(id==="tools")list.append(link("项目集成管理（内测中）","#tools/projects","button btn pm-offline"));
  cards.forEach(function(p){list.append(resourceCard(p))});
  if(!items.length&&id!=="tools")list.appendChild(node("p","empty-state",T.guide_no_resources));
  renderMedia($("category-media"),pageMedia[id]||[],T.media_title);
 }
 // As in the Gooey Tab Bar, each edge has its own easing and arrival time.
 function stretchTabs(strip,selector){
  const indicator=node("span","tab-indicator");
  indicator.setAttribute("aria-hidden","true");
  strip.prepend(indicator);
  strip.classList.add("elastic-tabs");
  let previous=null;
  function align(animate){
   const active=strip.querySelector(selector);
   if(!active||!active.offsetWidth){
    indicator.hidden=true;
    previous=null;
    return;
   }
   const left=active.offsetLeft;
   const right=strip.clientWidth-left-active.offsetWidth;
   if(animate&&previous!==null&&previous!==left&&!document.hidden&&!window.matchMedia("(prefers-reduced-motion: reduce)").matches){
    const [lead,trail]=left>previous?["right","left"]:["left","right"];
    const ease=" cubic-bezier(.2,.75,.24,1)";
    indicator.style.transition=lead+" 205ms"+ease+", "+trail+" 230ms"+ease;
   }else if(previous===left&&indicator.style.right===right+"px"){
    return;
   }else{
    indicator.style.transition="none";
   }
   indicator.hidden=false;
   indicator.style.left=left+"px";
   indicator.style.right=right+"px";
   previous=left;
   if(left<strip.scrollLeft)strip.scrollLeft=left-6;
   if(left+active.offsetWidth>strip.scrollLeft+strip.clientWidth)strip.scrollLeft=6-right;
  }
  if(window.ResizeObserver){
   const observer=new ResizeObserver(()=>align(false));
   observer.observe(strip);
   strip.querySelectorAll("button,a").forEach(item=>observer.observe(item));
  }else window.addEventListener("resize",()=>align(false));
  align(false);
  return ()=>align(true);
 }
 const syncMainIndicator=stretchTabs(nav,"a.active");
 function setupWebDirectory(){
  var groups=D.web_directory||[], selected=-1;
  var tabs=$("directory-tabs"), output=$("directory-groups"), search=$("directory-search");
  var symbols = {
   "qcc.com":"企", "tianyancha.com":"天", "kjs.mof.gov.cn":"准", "ifrs.org":"IF",
   "download.rsmchina.com.cn":"↓", "mail.rccpa.com.cn":"@", "mail.google.com":"M",
   "mail.qq.com":"QQ", "github.com":"GH", "trae.ai":"T", "codebuddy.cn":"CB",
   "chatgpt.com":">_", "antigravity.google":"A", "claude.ai":"Cl", "qoder.com":"Q"
  };
  var filters=[button("全部","directory-tab",function(){choose(-1)})];
  tabs.append(filters[0]);
  function addFilters(){
   groups.forEach(function(group,index){
    const tab=button(group.name,"directory-tab",()=>choose(index));
    filters.push(tab);tabs.append(tab);
   });
  }
  addFilters();
  const syncDirectoryIndicator=stretchTabs(tabs,'button[aria-pressed="true"]');
  tabs.addEventListener("keydown",function(event){
   if(!["ArrowLeft","ArrowRight","Home","End"].includes(event.key))return;
   event.preventDefault();
   var next=filters.indexOf(event.target)+(event.key==="ArrowLeft"?-1:1);
   if(event.key==="Home")next=0;
   if(event.key==="End")next=filters.length-1;
   filters[(next+filters.length)%filters.length].focus();
   filters[(next+filters.length)%filters.length].click();
  });
  output.addEventListener("pointermove",function(event){
   var card=event.target.closest(".directory-link");
   if(!card||event.pointerType==="touch")return;
   var bounds=card.getBoundingClientRect();
   card.style.setProperty("--pointer-x",(event.clientX-bounds.left)+"px");
   card.style.setProperty("--pointer-y",(event.clientY-bounds.top)+"px");
  });
  function updateFilters(index){
   filters.forEach(function(tab,position){tab.setAttribute("aria-pressed",String(position===index+1))});
   syncDirectoryIndicator();
  }
  function choose(index){
   if(index===selected)return;
   var direction=index>selected?1:-1;
   selected=index;
   updateFilters(index);
   motion.change(output,render,direction);
  }
  function render(){
   var fragment=document.createDocumentFragment(), total=0;
   var query=search.value.trim().toLocaleLowerCase();
   groups.forEach(function(group,index){
    if(selected!==-1&&selected!==index)return;
    var links=group.links.filter(function(entry){
     return [entry.name,entry.description,entry.url,group.name].some(function(value){
      return value.toLocaleLowerCase().includes(query);
     });
    });
    if(!links.length)return;
    var panel=node("section","directory-group"), heading=node("h2","",group.name), list=node("ul","directory-list");
    heading.append(node("span","directory-count",links.length+" 个网址"));
    links.forEach(function(entry){
     var item=node("li"), target=link("",entry.url,"directory-link"), text=node("span","directory-link-content");
     var arrow=node("span","directory-arrow","↗");
     arrow.setAttribute("aria-hidden","true");
     target.target="_blank";target.rel="noopener noreferrer";
     var host=new URL(entry.url).hostname.replace(/^www\./,"");
     var mark=node("span","directory-symbol",entry.badge||symbols[host]||Array.from(entry.name)[0]);
     mark.setAttribute("aria-hidden","true");
     var hue=Array.from(host).reduce(function(value,char){return (value*31+char.charCodeAt(0))%65},0);
     mark.style.setProperty("--link-hue",[205,155,236,15][index%4]+hue-25);
     text.append(node("strong","",entry.name),node("small","directory-host",host));
     target.append(mark,text,arrow);
     if(entry.description)target.append(node("span","directory-description",entry.description));
     item.append(target);list.append(item);
    });
    total+=links.length;
    panel.append(heading,list);fragment.append(panel);
   });
   if(!total)fragment.append(node("p","directory-empty",query?"没有找到匹配的网址。":"此分组暂无网址。"));
   output.replaceChildren(fragment);
   $("directory-status").textContent="显示 "+total+" 个网址";
  }
  search.addEventListener("input",function(){motion.cancel(output);render()});
  updateFilters(selected);
  render();
  // Reuse one directory in the public view, the user's history and the review queue.
  const endpoint="/api/links/", settings="/api/admin/web-directory/";
  let revision=-1;
  function apply(data,preferred){
   if(!Array.isArray(data.groups)||data.revision<revision)return;
   if(data.revision===revision&&!preferred)return;
   const name=preferred||groups[selected]?.name;
   revision=data.revision;
   groups=D.web_directory=data.groups;
   selected=groups.findIndex(group=>group.name===name);
   if(preferred)search.value="";
   motion.cancel(output);
   filters.slice(1).forEach(tab=>tab.remove());
   filters.length=1;
   addFilters();
   updateFilters(selected);
   render();
  }
  function canPublish(){
   const user=api.getUser();
   return !!(user?.is_admin&&(user.is_superuser||user.permissions?.includes("navigation")));
  }
  function editor(title,submitLabel,build,save){
   const dialog=node("dialog","directory-dialog"),form=node("form","directory-form");
   const error=node("p","submission-error"),actions=node("div","directory-actions");
   const cancel=button("取消","button btn",()=>dialog.close());
   const submit=node("button","button btn primary",submitLabel);
   submit.type="submit";
   error.setAttribute("role","alert");
   dialog.setAttribute("aria-label",title);
   function field(caption,name,value,limit,placeholder="",kind="input"){
    const label=node("label","",caption),control=node(kind);
    control.name=name;
    if(limit)control.maxLength=limit;
    if(placeholder)control.placeholder=placeholder;
    if(kind==="textarea")control.rows=3;
    if(value)control.value=value;
    control.required=name!=="badge";
    label.append(control);
    form.append(label);
    return control;
   }
   form.append(node("h2","",title));
   build(form,field);
   actions.append(cancel,submit);
   form.append(error,actions);
   dialog.append(form);
   dialog.addEventListener("cancel",e=>{if(submit.disabled)e.preventDefault()});
   dialog.addEventListener("close",()=>dialog.remove(),{once:true});
   form.addEventListener("submit",async e=>{
    e.preventDefault();
    if(submit.disabled)return;
    const data=Object.fromEntries(new FormData(form));
    error.textContent="";
    submit.disabled=cancel.disabled=form.inert=true;
    try{
     await save(data);
     dialog.close();
    }catch(err){
     error.textContent=err.message;
     error.scrollIntoView({block:"nearest"});
    }finally{submit.disabled=cancel.disabled=form.inert=false}
   });
   document.body.append(dialog);
   dialog.showModal();
  }
  function editLink(item,refresh){
   const direct=canPublish(),initial=item?.group||groups[selected]?.name||groups[0]?.name;
   const title=item?"审核网址":"添加网址",action=item?"通过并发布":direct?"直接发布":"提交审核";
   editor(title,action,(form,field)=>{
    if(!item&&!direct)form.append(node("p","upload-hint","网址和新标签页将在管理员审核通过后公开。"));
    const url=field("网址","url",item?.url,2000,"example.com");
    url.inputMode="url";url.spellcheck=false;url.autocapitalize="none";
    field("网站名称","name",item?.name,80);
    const select=field("所属标签页","target",null,null,"","select");
    groups.forEach(group=>select.add(new Option(group.name,group.name)));
    select.add(new Option("＋ 新增标签页",""));
    select.required=false;
    select.value=groups.some(g=>g.name===initial)?initial:"";
    const extra=field("新标签页名称","newGroup",select.value?"":initial,60);
    function toggle(){
     extra.parentElement.hidden=extra.disabled=!!select.value;
    }
    select.addEventListener("change",toggle);
    toggle();
    field("简介","description",item?.description,160,"这个网站能帮你做什么？","textarea");
    field("短字徽章（选填）","badge",item?.badge,4,"1–2 个字符，留空自动生成");
   },async data=>{
    const fields={name:data.name.trim(),url:data.url.trim(),description:data.description.trim(),
     badge:data.badge.trim(),group:(data.target||data.newGroup||"").trim()};
    if(!fields.group||!fields.name||!fields.description||!fields.url)throw Error("请填写网址、网站名称、所属标签页和简介。");
    if(Array.from(fields.badge).length>2)throw Error("短字徽章最多 2 个字符。");
    if(item)fields.status="approved";
    const result=await api.request(item?endpoint+item.id+"/":endpoint,{method:item?"PATCH":"POST",data:fields});
    const published=result.item.status==="approved";
    apply(result,!item&&published?result.item.group:null);
    notify(published?"网址已发布":"已提交审核，可在「我的网址投稿」查看进度。");
    if(refresh)refresh();
    window.dispatchEvent(new Event("cabin-review-changed"));
   });
  }
  async function editGroups(){
   const source=$("directory-manage"),route=location.hash;
   source.disabled=true;
   try{
    const saved=await api.request(settings);
    if(route!==location.hash||!canPublish())return;
    apply(saved);
    let readGroups;
    editor("管理标签页","保存",(form)=>{
     const list=node("div","directory-tag-list");
     function row(group){
      const line=node("div","directory-tag-row"),input=node("input");
      input.name="group";input.maxLength=60;input.required=true;
      input.value=group.name;input.placeholder="标签页名称";
      input.setAttribute("aria-label",group.name?"修改标签页 "+group.name:"新标签页名称");
      const remove=button("删除","button btn sm danger",()=>line.remove());
      remove.disabled=!!group.links.length;
      if(remove.disabled)remove.title="请先在后台移走此标签页中的网址";
      const move=button("上移","button btn sm",()=>{
       if(line.previousElementSibling)list.insertBefore(line,line.previousElementSibling);
       move.focus();
      });
      line.append(input,node("small","",group.links.length+" 条"),move,remove);
      list.append(line);
      return {line,input,group};
     }
     const rows=saved.groups.map(row);
     form.append(node("p","upload-hint","可重命名、调整顺序或删除空标签页。"),list,
      button("＋ 新增标签页","button btn",()=>{
       const entry=row({name:"",links:[]});rows.push(entry);entry.input.focus();
      }));
     readGroups=()=>Array.from(list.children,line=>{
      const entry=rows.find(value=>value.line===line);
      return {name:entry.input.value.trim(),links:entry.group.links};
     });
    },async()=>{
     const result=await api.request(settings,{method:"PATCH",data:{revision:saved.revision,groups:readGroups()}});
     apply(result);notify("标签页已保存");
    });
   }catch(err){notify(err.message)}
   finally{source.disabled=false}
  }
  function history(container,review=false){
   const labels={pending:"待审核",approved:"已通过",rejected:"已驳回",withdrawn:"已撤回"};
   const heading=node("div","directory-queue-head"),filter=node("select");
   const list=node("div","directory-requests"),pager=node("div","submission-pages");
   const panel=node("section",(review?"admin-card ":"")+"directory-queue");
   const account=api.getUser()?.id;
   let ticket=0,page=1;
   heading.append(node("h3","",review?"网址投稿":"我的网址投稿"));
   if(review){
    const options=node("div","directory-actions");
    filter.setAttribute("aria-label","网址投稿审核状态");
    for(const [value,label] of Object.entries(labels))filter.add(new Option(label,value));
    filter.addEventListener("change",()=>load(1));
    options.append(filter,button("刷新","button btn sm",refresh));
    heading.append(options);
   }
   list.setAttribute("aria-live","polite");
   panel.append(heading,list,pager);
   if(review)container.append(panel);
   else container.replaceChildren(panel);
   function refresh(){return load(page)}
   function decide(item,reject){
    editor(reject?"驳回网址":"撤回投稿",reject?"确认驳回":"确认撤回",(form,field)=>{
     form.append(node("strong","",item.name),node("p","upload-hint",item.url));
     if(reject)field("驳回原因","note","",400,"请说明需要修改的地方。","textarea");
     else form.append(node("p","upload-hint","撤回后将停止审核，你可以重新提交。"));
    },async data=>{
     if(reject&&!data.note.trim())throw Error("请填写驳回原因。");
     const result=await api.request(endpoint+item.id+"/",reject?
      {method:"PATCH",data:{status:"rejected",note:data.note.trim()}}:{method:"DELETE"});
     apply(result);notify(reject?"已驳回":"已撤回投稿");refresh();
     window.dispatchEvent(new Event("cabin-review-changed"));
    });
   }
   function record(item){
    const row=node("article","directory-request"),head=node("div","directory-queue-head");
    const title=node("strong","",item.name),status=node("span","directory-state",labels[item.status]);
    status.dataset.status=item.status;
    head.append(title,status);
    const address=link(item.url,item.url,"directory-address");
    address.target="_blank";address.rel="noopener noreferrer";
    const meta=node("div","directory-meta");
    if(review&&item.person)meta.append(cabinPerson(item));
    if(item.badge)meta.append(node("span","","徽章 · "+item.badge));
    const isNew=item.status==="pending"&&!groups.some(g=>g.name===item.group);
    meta.append(node("span","",(isNew?"申请新标签页 · ":"")+item.group),
     node("time","",new Date(item.created_at).toLocaleString("zh-CN",{hour12:false})));
    row.append(head,address,meta,node("p","",item.description));
    if(item.note)row.append(node("p","directory-note","审核意见 · "+item.note));
    if(item.status==="pending"){
     const actions=node("div","directory-actions");
     if(review)actions.append(button("驳回","button btn sm danger",()=>decide(item,true)),
      button("编辑并审核","button btn sm primary",()=>editLink(item,refresh)));
     else actions.append(button("撤回","button btn sm",()=>decide(item,false)));
     row.append(actions);
    }
    return row;
   }
   async function load(number){
    const id=++ticket;
    list.inert=true;
    pager.hidden=true;
    list.setAttribute("aria-busy","true");
    try{
     const data=await api.request(endpoint+"?page="+number+(review?"&review=1&status="+filter.value:""));
     if(ticket!==id||api.getUser()?.id!==account)return;
     apply(data);
     list.replaceChildren(...data.items.map(record));
     if(!data.items.length)list.append(node("p","upload-hint",review?"暂无"+labels[filter.value]+"的网址。":"还没有提交过网址。"));
     page=data.page;
     const prev=button("上一页","button btn sm",()=>load(page-1)),next=button("下一页","button btn sm",()=>load(page+1));
     prev.disabled=page<=1;next.disabled=page>=data.pages;
     pager.replaceChildren(prev,node("span","",page+" / "+data.pages),next);
     pager.hidden=data.pages<=1;
    }catch(err){
     if(ticket===id)list.replaceChildren(node("p","submission-error",err.message),button("重试","button btn sm",()=>load(number)));
    }finally{
     if(ticket===id){list.inert=false;list.setAttribute("aria-busy","false")}
    }
   }
   return load(1);
  }
  const tools=$("directory-tools"),add=$("directory-add"),manage=$("directory-manage"),mine=$("directory-mine");
  function sync(){
   tools.hidden=!api.isOnline()||previewMode;
   manage.hidden=!canPublish();
   mine.hidden=!api.getUser();
  }
  add.addEventListener("click",()=>{
   const open=()=>{sync();editLink()};
   if(!api.getUser()){window.cabinRequireLogin(add,open);return}
   open();
  });
  manage.addEventListener("click",editGroups);
  mine.addEventListener("click",()=>{
   const dialog=node("dialog","directory-dialog"),body=node("div","directory-history");
   const close=button("关闭","button btn sm",()=>dialog.close());
   dialog.setAttribute("aria-label","我的网址投稿");
   dialog.addEventListener("close",()=>dialog.remove(),{once:true});
   dialog.append(body,close);
   document.body.append(dialog);
   dialog.showModal();
   history(body);
  });
  window.addEventListener("cabin-session",sync);
  new MutationObserver(sync).observe(document.documentElement,{attributes:true,attributeFilter:["data-role"]});
  sync();
  return {apply,history};
 }
 api.directory=setupWebDirectory();
 function resourceCard(p){
  var card=node("article","category-resource"), heading=node("h2"), name=link(p.name,route(p.id),"text-link");
  heading.append(badge(p),name,cabinPolicyBadges(document,p));
  card.append(heading,node("p","",p.summary||p.tagline||p.purpose),resourceDownload(p,T.home_download_button,"button btn"));
  return card;
 }
 function renderGuide(){
  var p=activeResource, query=$("guide-search").value.trim().toLowerCase(), category=categoryIndex.get(p.category)||{id:p.category,name:categoryTabs[p.category]};
  renderBreadcrumb($("guide-breadcrumb"),category,p);
  var version=currentVersion(p);
  $("resource-title").replaceChildren(badge(p),node("span","",p.name));$("resource-summary").textContent=p.summary||p.tagline||p.purpose;$("resource-version").textContent=version==="待补充"?T.guide_missing_version:"v"+version;
  $("guide-search").placeholder=T.guide_search.replace("{name}",p.name);$("clear-search").hidden=!query;
  $('guide').dataset.product=p.id;
  let hero=$('guide').querySelector('.case-hero-buttons');
  if(!hero){hero=node('div','case-hero-buttons');$('resource-summary').after(hero)}
  hero.replaceChildren(resourceDownload(p,'下载 '+p.name+' ↓','button btn primary'),link('浏览 '+p.guides.length+' 个案例',route(p.id),'case-jump'));
  hero.lastChild.addEventListener('click',e=>{
   if(e.ctrlKey||e.metaKey||e.button!==0||activeMode==='downloads')return;
   e.preventDefault();
   if(query){$('guide-search').value='';renderGuide()}
   $('resource-features')?.scrollIntoView({behavior:'smooth'});
  });
  var article=$("guide-content");article.replaceChildren();$("article-toc").replaceChildren();
  function append(s,title){article.appendChild(s);if(s.id)$("article-toc").appendChild(link(title||s.querySelector("h2").textContent,"#"+s.id))}
  function appendDownloads(){
   append(downloadCard(p));
   if(D.products.some(function(product){return product.id===p.id})&&p.versions.length){
    append(versionsSection);
    versionsSection.hidden=false;
    renderVersions(p);
   }
  }
  if(activeMode==='downloads'&&!query){
   appendDownloads();
   const start=section(T.guide_start,'resource-start');
   start.append(link('浏览全部案例 →',route(p.id),'text-link'));append(start);
  }else{
   const matches=p.guides.map((g,i)=>({g,i})).filter(({g})=>!query||[g.title,g.summary,g.note,...g.steps,...exampleFor(p,g)].join(' ').toLowerCase().includes(query));
   const title=query?'找到 '+matches.length+' 个案例':T.guide_features;
   const sectionEl=section(title,query?'guide-matches':'resource-features');
   const grid=node('div','case-grid');
   matches.forEach(({g,i})=>grid.append(caseTile(p,g,i)));
   if(!matches.length)grid.append(node('p','empty-state',T.guide_no_results));
   sectionEl.append(grid);append(sectionEl);
   if(!query){
    const about=section('认识 '+p.name,'resource-overview');
    about.append(node('p','intro-text',p.purpose));
    if(p.author||p.license)about.append(node('p','article-note',[p.author,p.license].filter(Boolean).join(' · ')));
    append(about);appendDownloads();
   }
   if(activeMode==='feature'&&!query)showCase(p,activeFeature);
  }
  sidebarLinks.forEach(function(a){var selected=a.dataset.route===route(p.id,activeMode,activeFeature);a.classList.toggle("active",selected);if(selected)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current")});
  var entry=document.querySelector('.sidebar-resource[data-resource="'+p.id+'"]');if(entry){entry.open=true;entry.closest(".sidebar-category").open=true;if(activeMode==="feature")entry.querySelector(".sidebar-functions").open=true}
 }
 $("guide-search").addEventListener("input",renderGuide);$("clear-search").addEventListener("click",function(){$("guide-search").value="";renderGuide();$("guide-search").focus()});
 $("print-guide").addEventListener("click",function(){window.print()});
 window.addEventListener('beforeprint',()=>{
  const host=$('guide-content'),copy=node('div','case-print');
  host.querySelector('.case-print')?.remove();
  for(const g of activeResource?.guides||[]){
   copy.append(node('h3','',g.title),node('p','',g.summary));
   g.steps.forEach((step,i)=>copy.append(node('p','',(i+1)+'. '+step)));
   if(g.note)copy.append(node('p','',g.note));
  }
  host.append(copy);
 });
 window.addEventListener('afterprint',()=>$('guide-content').querySelector('.case-print')?.remove());
 var printDetails=[];
 window.addEventListener("beforeprint",function(){printDetails=Array.from($("guide-content").querySelectorAll("details")).filter(function(d){return !d.open});printDetails.forEach(function(d){d.open=true})});
 window.addEventListener("afterprint",function(){printDetails.forEach(function(d){d.open=false});printDetails=[]});
 document.querySelector(".skip").addEventListener("click",function(e){e.preventDefault();$("main").setAttribute("tabindex","-1");$("main").focus();$("main").scrollIntoView({block:"start"})});
 var sectionAnchors=["resource-overview","resource-downloads","resource-features","resource-start","resource-feature","guide-matches"];
 var welcomeAnchors={updates:"welcome-updates",map:"welcome-map",theatre:"welcome-theatre",downloads:"welcome-downloads",resources:"welcome-downloads"};
 function welcomeAnchor(hash){
  var section=hash.startsWith("welcome/")?hash.slice("welcome/".length):hash;
  return Object.hasOwn(welcomeAnchors,section)?$(welcomeAnchors[section]):null;
 }
 function navigationTab(page,category){return category?navigationCategoryKey(category):page}
 function syncNavigation(page,category){
  var activeTab=navigationTab(page,category);
  nav.querySelectorAll("[data-page]").forEach(function(a){
   var active=a.dataset.page===activeTab;
   a.classList.toggle("active",active);
   if(active)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current");
  });
  sidebarPages.forEach(function(a,id){
   if(id===activeTab)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current");
  });
  sidebarCategories.forEach(function(entry,id){
   if(page!=="guide"){
    entry.group.open=page==="category"&&id===category;
    entry.group.querySelectorAll("details[open]").forEach(function(level){level.open=false});
   }
   if(id===category){
    entry.group.open=true;
    entry.link.setAttribute("aria-current",page==="guide"?"location":"page");
   }else entry.link.removeAttribute("aria-current");
  });
  syncRail();syncMainIndicator();
  revealActiveNav();
 }
 function revealActiveNav(){
  var selected=nav.querySelector(".active");
  if(selected&&nav.scrollWidth>nav.clientWidth){
   var item=selected.getBoundingClientRect(), strip=nav.getBoundingClientRect();
   if(item.left<strip.left)nav.scrollLeft+=item.left-strip.left-12;
   else if(item.right>strip.right)nav.scrollLeft+=item.right-strip.right+12;
  }
 }
 var navFrame=0, navSpeed=0, navTime=0;
 function scrollNavEdge(time){
  navFrame=0;
  var before=nav.scrollLeft, elapsed=navTime?Math.min(32,time-navTime):16;
  navTime=time;
  nav.scrollLeft+=Math.sign(navSpeed)*Math.max(1,Math.round(Math.abs(navSpeed)*elapsed));
  if(nav.scrollLeft!==before)navFrame=requestAnimationFrame(scrollNavEdge);
 }
 function stopNavEdge(){
  cancelAnimationFrame(navFrame);
  navFrame=navSpeed=navTime=0;
 }
 nav.addEventListener("pointermove",function(event){
  if(event.pointerType==="touch"||nav.scrollWidth<=nav.clientWidth){stopNavEdge();return}
  var bounds=nav.getBoundingClientRect(), zone=Math.min(46,bounds.width/4), left=event.clientX-bounds.left,
      edge=left<zone?left-zone:left>bounds.width-zone?left-(bounds.width-zone):0;
  if(!edge){stopNavEdge();return}
  navSpeed=Math.sign(edge)*(.16+.46*Math.min(1,Math.abs(edge)/zone));
  if(!navFrame){navTime=0;navFrame=requestAnimationFrame(scrollNavEdge)}
 });
 nav.addEventListener("pointerleave",stopNavEdge);
 nav.addEventListener("pointercancel",stopNavEdge);
 function resolveRoute(hash){
  var parts=cabinRouteParts(hash), page=parts[0];
  var categoryId=Object.hasOwn(categoryTabs,page)?page:page==="category"?parts[1]:null;
  var category=categoryIndex.has(categoryId)?categoryId:null;
  var pages=["feedback","upload","learning","team","links"];
  var resource=page==="guide"?resources.find(function(p){return p.id===parts[1]}):null;
  var projects=category==="tools"&&(page==="category"?parts[2]:parts[1])==="projects";
  var library=projects?"tools":category&&category!=="addins"&&category!=="learning"&&api.isOnline()?category:page==="learning"?"learning":null;
  var view=page==="admin"&&currentUser&&currentUser.is_admin?"admin":resource?"guide":library?"learning":pages.includes(page)?page:category?"category":"welcome";
  return {projects,parts:parts,view:view,category:resource?resource.category:category,resource:resource,library:library};
 }
 function renderRoute(hash,next){
  var oldPage=currentPage, parts=next.parts, category=next.category;
  currentPage=next.view;
  root.dataset.page=currentPage;
  root.toggleAttribute("data-projects",!!next.projects);
  delete root.dataset.initialRoute;
  delete root.dataset.initialTab;
  delete root.dataset.softReload;
  var welcome=currentPage==="welcome";
  document.querySelectorAll("[data-view]").forEach(function(n){n.hidden=n.dataset.view!==currentPage});
  if(welcome&&oldPage!=="welcome"){
   renderWelcomeDownloads();
   if(!previewMode)visitUI.show();
   homeMotion.refresh();
  }
  if(currentPage==="admin"&&adminUI)adminUI.show(parts[1]||"users",parts[2]);
  if(currentPage==="upload")uploadsUI.sync(currentUser,true,parts[1]);
  var libraryName=next.library&&next.library!=="learning"?categoryName(categoryIndex.get(next.library)):T.nav_learning;
  var libraryRoute=next.library&&next.library!=="learning"?categoryRoute(next.library):"#learning";
  var folder=parts[0]==="category"?parts[2]:parts[1];
  let lookup="";
  if(next.library==="learning"&&folder==="find"){
   folder="";
   try{lookup=decodeURIComponent(parts[2]||"").slice(0,160)}catch{}
  }
  learningUI.sync(currentUser,currentPage==="learning",next.library,next.library?(folder||""):"",libraryName,libraryRoute,lookup);
  if(currentPage==="guide"){
   activeResource=next.resource;activeMode=["overview","downloads","feature"].indexOf(parts[2])>=0?parts[2]:"overview";activeFeature=/^\d+$/.test(parts[3]||"")?Number(parts[3]):0;if(activeFeature>=activeResource.guides.length)activeFeature=0;
   selectedVersion=activeMode==="downloads"&&parts[3]==="versions"&&parts[4]?
    Math.max(0,activeResource.versions.findIndex(item=>item.version===parts[4])):0;
   $("guide-search").value="";renderGuide();
  }else sidebarLinks.forEach(function(a){a.classList.remove("active");a.removeAttribute("aria-current")});
  if(currentPage==="category")renderCategory(category);
  syncNavigation(currentPage,category);
  var pageTitles={welcome:T.nav_welcome,feedback:T.nav_feedback,upload:T.nav_upload,learning:next.projects?"项目集成管理（内测中）":libraryName,team:T.nav_team,links:T.nav_links,admin:T.admin_page};
  document.title=(currentPage==="guide"?activeResource.name+" · "+T.nav_guide:currentPage==="category"?$("category-heading").textContent:pageTitles[currentPage])+" · "+D.site.title;
  closeSidebar();if(downloads)downloads.close();
  var anchor=welcome?welcomeAnchor(hash):null;
  if(currentPage==="category"&&category==="addins"&&parts[1]==="projects")anchor=$("products");
  if(currentPage==="guide"&&activeMode==="downloads"&&parts[3]==="versions")anchor=$("versions");
  if(currentPage==="team"&&["workflow","future"].includes(parts[1]))anchor=$(parts[1]);
  if(welcome)requestAnimationFrame(drawDemo);
  if(anchor)anchor.scrollIntoView({block:"start"});else window.scrollTo({top:0,behavior:"instant"});
 }
 function projectNotice(){
  const previous=document.querySelector("dialog#pm-access-notice");
  if(previous){
   if(!previous.open)previous.showModal();
   return;
  }
  const box=node("dialog","pm-dialog"),head=node("div","pm-dialog-head"),
        body=node("div","pm-dialog-body"),foot=node("div","pm-line pm-dialog-foot");
  box.id="pm-access-notice";
  box.setAttribute("aria-labelledby","pm-access-title");
  box.setAttribute("aria-describedby","pm-access-message");
  const title=node("h2","","项目集成管理（内测中）"),message=node("p","","此项目功能内测中，现仅对权限内用户开放。");
  title.id="pm-access-title";message.id="pm-access-message";
  head.append(title);body.append(message);
  foot.append(button("知道了","button primary",()=>box.close()));
  box.append(head,body,foot);document.body.append(box);
  box.addEventListener("close",()=>{if(!box.open)box.remove()});
  box.showModal();
 }
 function blockedProjectLink(href){
  if(currentUser?.can_use_projects===true||!resolveRoute(href.slice(1)).projects)return false;
  projectNotice();
  if(currentUser)window.dispatchEvent(new Event("cabin-auth-stale"));
  return true;
 }
 function showRoute(){
  var hash=location.hash.slice(1);
  closeSidebar();
  if(adminUI)adminUI.leaveRoute();
  const fromHome=returnTo?.home;
  const restore=fromHome&&returnTo.origin===location.hash?returnTo:null;
  if(fromHome ? location.hash!==returnTo.route : !hash.startsWith('guide/'+activeResource?.id+'/feature/'))returnTo=null;
  document.querySelectorAll("dialog[open]").forEach(function(dialog){
   if(dialog===viewer)clearCase();
   dialog.close()
  });
  if(currentPage&&sectionAnchors.includes(hash)){
   var target=$(hash);if(target)target.scrollIntoView({block:"start"});return;
  }
  var next=resolveRoute(hash);
  const blocked=next.projects&&currentUser?.can_use_projects!==true;
  if(blocked){
   hash="tools";history.replaceState(history.state,"","#tools");next=resolveRoute(hash);
  }
  var tab=navigationTab(next.view,next.category);
  var wasInitial=!currentPage&&(root.hasAttribute("data-initial-route")||root.hasAttribute("data-soft-reload"));
  // Several tabs share the learning view. Compare destinations, not DOM containers.
  var changed=!!currentPage&&tab!==currentTab, direction=1;
  if(changed){
   delete root.dataset.cabinArrival;
   var order=Array.from(nav.querySelectorAll("[data-page]"),a=>a.dataset.page);
   direction=order.indexOf(tab)<order.indexOf(currentTab)?-1:1;

  }
  currentTab=tab;
  // A long scroll reset plus an animation on the whole main layer can leave
  // Chromium hit-testing the shell instead of the visible cards or file rows.
  const deepScroll=window.scrollY>window.innerHeight;
  motion.cancel($("main"));
  motion.cancel($("resource-title"));
  motion.cancel(document.querySelector(".admin-main"));
  renderRoute(hash,next);
  if(blocked)projectNotice();
  if(restore&&currentPage==="welcome"){
   window.scrollTo({top:restore.top,behavior:"instant"});
   const focus=restore.trigger.isConnected?restore.trigger:
    Array.from($("welcome-download-list").querySelectorAll("a")).find(a=>a.dataset.route===restore.route);
   focus?.focus({preventScroll:true});
   return;
  }
  if(changed||wasInitial){
   const target=next.view==="guide"?$("resource-title"):next.view==="admin"?document.querySelector(".admin-main"):
    next.view==="learning"||deepScroll?null:$("main");
   if(target)motion.enter(target,changed?direction:0);
  }
 }
 window.addEventListener("hashchange",showRoute);
 function navigateLink(e){
  const a=e.target.closest('a[data-route]');
  if(!a||e.defaultPrevented||e.button>1||e.type==='auxclick'&&e.button!==1)return;
  const href=a.dataset.route;
  if(!href.startsWith('#'))return;
  e.preventDefault();
  if(blockedProjectLink(href))return;
  const section=a.closest('#article-toc')?href.slice(1):'';
  if(e.ctrlKey||e.metaKey||e.button===1||a.target==='_blank'){
   const target=new URL(location.href);
   if(section)target.searchParams.set('section',section);
   else target.hash=href;
   window.open(target.href,'_blank','noopener,noreferrer');
  }else if(section||href==='#main'){
   const dest=$(section||'main');
   if(dest){dest.scrollIntoView({block:'start'});if(!section){dest.tabIndex=-1;dest.focus({preventScroll:true})}}
  }else if(a.closest('#welcome-page')&&href.includes('/feature/')){
   returnTo={route:href,home:true,origin:location.hash,top:window.scrollY,trigger:a};
   location.hash=href;
  }else if(a.matches('.case-tile')){
   returnTo={route:href,top:window.scrollY,query:$('guide-search').value};
   location.hash=href;
  }else if(location.hash===href)showRoute();
  else location.hash=href;
 }
 document.addEventListener('click',navigateLink);
 document.addEventListener('auxclick',navigateLink);
 document.addEventListener('mousedown',e=>{if(e.button===1&&e.target.closest('a[data-route]'))e.preventDefault()});
 document.addEventListener('keydown',e=>{
  if(!e.repeat&&['Enter',' '].includes(e.key)&&e.target.matches('a[data-route]')){
   if(e.ctrlKey||e.metaKey)navigateLink(e);
   else{e.preventDefault();e.target.click()}
  }
 });

 var searchItems=[],openGuideFinder;
 if(categoryIndex.has("tools"))searchItems.push({kind:"资源",p:{id:"projects",category:"tools"},title:"项目集成管理（内测中）",detail:"A-1 · 任务导图与 AI 工作流",scope:"效率工具",keywords:"导图 并行 汇总 Agent DeepSeek",href:"#tools/projects"});
 resources.forEach(function(p){
  const category=categoryIndex.get(p.category);
  searchItems.push({kind:"资源",title:p.name,detail:p.summary||p.tagline,scope:category?categoryName(category):"",href:route(p.id),p});
  searchItems.push({kind:"下载",title:"下载 "+p.name,detail:p.filename||"安装包与网盘地址",scope:T.resource_download_address,href:route(p.id,"downloads"),p});
  p.guides.forEach((g,i)=>searchItems.push({kind:"指南",title:g.title,detail:g.summary,scope:p.name,keywords:g.steps.join(" ")+(g.note||""),href:route(p.id,"feature",i),p}));
 });
 {
 const searchBox=$("search-dialog"),finder=$("site-search"),results=$("search-results"),launch=$("search-open");
 const tabs=node("div","finder-tabs"),count=node("span","finder-count");
 let searchSelection=0,scope="全部",addinsOnly=false;
 tabs.setAttribute("role","group");tabs.setAttribute("aria-label","筛选搜索范围");count.setAttribute("role","status");
 const filters=["全部","资源","指南","下载"].map(text=>{
  const tab=button(text,"finder-filter",()=>{addinsOnly=false;scope=text;search();finder.focus({preventScroll:true})});
  tabs.append(tab);return tab;
 });
 tabs.append(count);results.before(tabs);
 const symbol=launch.querySelector("svg").cloneNode(true);
 symbol.setAttribute("aria-hidden","true");searchBox.querySelector(".palette-in>span").replaceWith(symbol);
 const clear=button("×","finder-clear",()=>{finder.value="";search();finder.focus()});
 clear.setAttribute("aria-label","清空搜索");finder.after(clear);
 finder.maxLength=100;launch.setAttribute("aria-haspopup","dialog");launch.setAttribute("aria-keyshortcuts","Control+k Meta+k");
 launch.title="搜索资源与指南 · Ctrl K";
 searchBox.querySelector(".palette-foot").prepend(node("span","finder-hint","资源与操作指南"));
 function selectSearch(index,move=true){
  const list=results.querySelectorAll("button");
  if(!list.length)return;
  searchSelection=(index+list.length)%list.length;
  list.forEach((b,i)=>{
   b.classList.toggle("active",i===searchSelection);
   if(i===searchSelection)b.setAttribute("aria-current","true");else b.removeAttribute("aria-current");
  });
  if(move)list[searchSelection].scrollIntoView({block:"nearest"});
 }
 function marked(parent,content,words){
  const label=String(content||"");
  let cursor=0;
  const lower=label.toLowerCase();
  while(cursor<label.length){
   let first=label.length,hit="";
   for(const word of words){
    const pos=lower.indexOf(word,cursor);
    if(pos!==-1&&pos<first){first=pos;hit=word}
   }
   parent.append(label.slice(cursor,first));
   if(!hit)break;
   cursor=first+hit.length;
   parent.append(node("mark","",label.slice(first,cursor)));
  }
 }
 function search(){
  const query=finder.value.trim().toLowerCase(),words=[...new Set(query.split(/\s+/).filter(Boolean))];
  const matches=[];
  for(const item of searchItems){
   if(addinsOnly&&!D.products.some(p=>p.id===item.p.id))continue;
   if(scope!=="全部"&&item.kind!==scope)continue;
   const title=item.title.toLowerCase(),body=[item.title,item.scope,item.detail,item.keywords].join(" ").toLowerCase();
   if(!words.every(word=>body.includes(word)))continue;
   const rank=query?(title===query?0:title.startsWith(query)?1:title.includes(query)?2:3):item.kind==="资源"?0:1;
   matches.push({item,rank});
  }
  matches.sort((a,b)=>a.rank-b.rank);
  filters.forEach(btn=>btn.setAttribute("aria-pressed",String(scope===btn.textContent)));
  count.textContent=matches.length+" 项";clear.hidden=!finder.value;
  results.replaceChildren();results.scrollTop=0;searchSelection=0;
  for(const {item:r} of matches){
   const b=button("","search-result",()=>{searchBox.close();if(blockedProjectLink(r.href))return;if(location.hash===r.href)showRoute();else location.hash=r.href});
   const text=node("span","result-content"),title=node("strong"),detail=node("span");
   marked(title,r.title,words);marked(detail,r.detail||r.scope,words);
   text.append(title,detail);
   b.append(badge(r.p),text,node("small","finder-scope",r.scope),node("span","result-arrow","↵"));
   b.onpointermove=e=>{if(e.pointerType!=="touch"&&!b.classList.contains("active"))selectSearch(Array.prototype.indexOf.call(results.children,b),false)};
   b.onfocus=()=>selectSearch(Array.prototype.indexOf.call(results.children,b),false);
   results.append(b);
  }
  if(!matches.length){
   const empty=node("div","finder-empty");
   empty.append(node("strong","","没有匹配项"),node("span","","试试其他关键词或搜索范围"),
    button("重置搜索","finder-filter",()=>{addinsOnly=false;scope="全部";finder.value="";search();finder.focus()}));
   results.append(empty);
  }else selectSearch(0,false);
 }
 function openSearch(guides=false){
  if(searchBox.open||document.querySelector("dialog[open]"))return;
  addinsOnly=guides;scope=guides?"指南":"全部";finder.value="";search();searchBox.showModal();finder.focus({preventScroll:true});
 }
 openGuideFinder=()=>openSearch(true);
 launch.addEventListener("click",()=>openSearch());
 $("search-close").addEventListener("click",()=>searchBox.close());
 finder.addEventListener("input",search);
 searchBox.addEventListener("click",function(e){if(e.target===this)this.close()});
 searchBox.addEventListener("keydown",e=>{
  if(e.isComposing)return;
  if(e.key==="Escape"){e.preventDefault();e.stopPropagation();searchBox.close()}
  if(e.key==="ArrowDown"||e.key==="ArrowUp"){
   e.preventDefault();finder.focus({preventScroll:true});selectSearch(searchSelection+(e.key==="ArrowDown"?1:-1));
  }
  if(e.key==="Enter"&&e.target===finder){e.preventDefault();results.querySelectorAll("button")[searchSelection]?.click()}
 });
 document.addEventListener("keydown",function(e){
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==="k"){
   e.preventDefault();if(searchBox.open)finder.focus();else openSearch();
  }
 });
 }
 // The home demo illustrates the add-ins' relationship; it does not access local documents.
 var defaultRevenue=Number($("demo-revenue").defaultValue),demoRevenue=defaultRevenue,traceEnabled=true,linkEnabled=true;
 function money(v){return v.toLocaleString("zh-CN",{maximumFractionDigits:0})}
 function updateDemo(value,source){var n=Number(value);if(!Number.isFinite(n)||value==="")return;demoRevenue=Math.round(Math.max(0,Math.min(99999,n)));var profit=demoRevenue-350,growth=(profit-180)/180*100;
  if(source!=="number")$("demo-revenue").value=demoRevenue;$("rev-range").value=demoRevenue;$("demo-b4").textContent=money(profit);
  if(linkEnabled){$("demo-doc-revenue").textContent=money(demoRevenue);$("demo-doc-profit").textContent=money(profit);$("demo-doc-growth").textContent=Math.abs(growth).toFixed(1)+"%";$("demo-direction").textContent=growth>=0?T.demo_growth:T.demo_decline;$("demo-status").textContent=T.demo_synced}else $("demo-status").textContent=T.demo_paused;
  requestAnimationFrame(drawDemo);
 }
 $("demo-revenue").addEventListener("input",function(){updateDemo(this.value,"number")});$("demo-revenue").addEventListener("change",function(){updateDemo(this.value||"0");this.value=demoRevenue});$("rev-range").addEventListener("input",function(){updateDemo(this.value)});
 $("demo-trace").addEventListener("click",function(){traceEnabled=!traceEnabled;this.setAttribute("aria-pressed",String(traceEnabled));drawDemo()});$("demo-link").addEventListener("click",function(){linkEnabled=!linkEnabled;this.setAttribute("aria-pressed",String(linkEnabled));updateDemo(demoRevenue)});
 function selectDemoCell(cost){
  $("demo-ref").textContent=cost?"B3":"B4";
  $("demo-formula").textContent=cost?"350":"=B2-B3";
  $("demo-b3").classList.toggle("sel",cost);
  $("demo-b4").classList.toggle("sel",!cost);
  drawDemo();
 }
 $("demo-b3").addEventListener("click",function(){selectDemoCell(true)});
 $("demo-b4").addEventListener("click",function(){selectDemoCell(false)});
 $("demo-reset").addEventListener("click",function(){
  traceEnabled=linkEnabled=true;
  $("demo-trace").setAttribute("aria-pressed","true");
  $("demo-link").setAttribute("aria-pressed","true");
  updateDemo(defaultRevenue);
  selectDemoCell(false);
 });
 // Play only the sample figures. Editing any sample control takes priority.
 function installDemoPlayback(){
  const demo=$("live-demo"),stage=$("demo-stage"),motion=matchMedia("(prefers-reduced-motion: reduce)");
  const toggle=node("button","chip demo-play");toggle.type="button";
  demo.querySelector(".stage-legend").append(toggle);
  const samples=[640,720,510,590,680,defaultRevenue];
  let playing=!motion.matches,inView=false,index=0,timer;
  function schedule(){
   clearInterval(timer);
   const running=playing&&inView&&!document.hidden&&!document.querySelector("dialog[open]");
   demo.classList.toggle("is-running",running);
   toggle.textContent=playing?"暂停演示":"播放演示";
   if(running)timer=setInterval(()=>{
    if(currentPage!=="welcome")return;
    updateDemo(samples[index++%samples.length]);
    if(!motion.matches)for(const item of stage.querySelectorAll(".linked,#demo-b4")){
     item.animate?.([{backgroundColor:"var(--excel-soft)"},{backgroundColor:"var(--word-soft)"},{offset:1}],{duration:950});
    }
   },4100);
  }
  function pause(e){
   if(playing&&e.target!==toggle&&e.target.closest("input,button,label")){playing=false;schedule()}
  }
  for(const event of ["focusin","pointerdown","input","click"])demo.addEventListener(event,pause,true);
  toggle.onclick=()=>{
   playing=!playing;
   if(playing&&!linkEnabled){
    linkEnabled=true;$("demo-link").setAttribute("aria-pressed","true");updateDemo(demoRevenue);
   }
   schedule();
  };
  if(window.IntersectionObserver)new IntersectionObserver(entries=>{
   inView=entries[0].isIntersecting;schedule();
  }).observe(stage);
  else inView=true;
  motion.addEventListener("change",()=>{if(motion.matches){playing=false;schedule()}});
  document.addEventListener("visibilitychange",schedule);
  new MutationObserver(schedule).observe(document.body,{subtree:true,attributes:true,attributeFilter:["open"]});
  schedule();
 }
 installDemoPlayback();

 function drawDemo(){
  if(currentPage!=="welcome")return;var stage=$("demo-stage"), bounds=stage.getBoundingClientRect();if(!bounds.width)return;var svg=$("demo-overlay");svg.setAttribute("viewBox","0 0 "+bounds.width+" "+bounds.height);
  function point(id,x,y){var r=$(id).getBoundingClientRect();return {x:r.left-bounds.left+r.width*x,y:r.top-bounds.top+r.height*y}}
  var a=point("demo-b2",.09,.5),b=point("demo-b3",.09,.5),c=point("demo-b4",.12,.5),start=point("demo-b4",.92,.9),end=point("demo-doc-profit",.5,.1);
  const sheet=stage.querySelector(".sheet").getBoundingClientRect(),doc=stage.querySelector(".doc").getBoundingClientRect();
  const gap=doc.left-bounds.left;
  const wide=gap>45;
  if(wide){
   start={x:gap*.38,y:sheet.bottom-bounds.top-4};
   end={x:gap+1,y:doc.top-bounds.top+doc.height*.46};
  }else{
   start={x:bounds.width*.31,y:sheet.bottom-bounds.top};
   end={x:bounds.width*.66,y:doc.top-bounds.top};
  }
  $("trace-lines").style.opacity=traceEnabled&&$("demo-ref").textContent==="B4"?"1":"0";$("link-lines").style.opacity=linkEnabled?"1":"0";
  $("trace-one").setAttribute("d","M"+a.x+","+a.y+" Q"+(a.x-25)+","+c.y+" "+c.x+","+c.y);$("trace-two").setAttribute("d","M"+b.x+","+b.y+" Q"+(b.x-15)+","+c.y+" "+c.x+","+c.y);
  [["trace-origin-one",a],["trace-origin-two",b],["link-start",start],["link-end",end]].forEach(function(item){$(item[0]).setAttribute("cx",item[1].x);$(item[0]).setAttribute("cy",item[1].y);$(item[0]).setAttribute("r",item[0].indexOf("link")===0?4:3)});
  $("trace-tip").setAttribute("d","M"+c.x+","+c.y+" l-8,-5 v10 z");$("doc-link").setAttribute("d","M"+start.x+","+start.y+(wide?
    " V"+(end.y-16)+" q0,16 16,16 H"+end.x:
    " C"+start.x+","+end.y+" "+end.x+","+start.y+" "+end.x+","+end.y));
 }
 if(window.ResizeObserver)new ResizeObserver(function(){requestAnimationFrame(drawDemo)}).observe($("demo-stage"));
 desktopSidebar.addEventListener("change",syncSidebarLayout);
 window.addEventListener("resize",function(){syncSidebarWidth();revealActiveNav();drawDemo()});

 resources.forEach(function(p){var option=node("option","",p.name);option.value=p.id;$("feedback-resource").appendChild(option)});
 function feedbackText(){
  var p=resources.find(function(r){return r.id===$("feedback-resource").value}),
      values={resource:p.name,version:currentVersion(p),kind:$("feedback-kind").value,
       environment:$("feedback-environment").value||T.feedback_empty_environment,
       message:$("feedback-message").value||T.feedback_empty_message};
  return T.feedback_template.replace(/\{(resource|version|kind|environment|message)\}/g,function(_,key){return values[key]});
 }
 $("feedback-form").addEventListener("input",function(){$("feedback-preview").textContent=feedbackText()});$("feedback-preview").textContent=feedbackText();
 function hasFeedback(){
  if($("feedback-message").value.trim())return true;
  notify(T.feedback_message_required);
  $("feedback-message").focus();
  return false;
 }
 $("feedback-form").addEventListener("submit",function(e){
  e.preventDefault();
  if(hasFeedback())location.href="mailto:"+D.feedback.emails[0]+"?subject="+encodeURIComponent(D.feedback.subject+" · "+$("feedback-kind").value)+"&body="+encodeURIComponent(feedbackText());
 });
 $("feedback-copy").addEventListener("click",function(){if(hasFeedback())copy(feedbackText(),T.feedback_copied)});
 D.feedback.emails.forEach(function(address,i){
  var card=node("article","mail"),info=node("div","mail-info"),actions=node("div","mail-actions"),
      mail=link(T.feedback_mail+" ↗",(D.feedback.webmail_urls||{})[address.split("@")[1]]||"mailto:"+address+"?subject="+encodeURIComponent(D.feedback.subject),"text-link button-quiet");
  mail.target="_blank";mail.rel="noopener noreferrer";
  info.append(node("span","mail-label",i===0?T.feedback_main_email:T.feedback_backup_email),node("strong","",address));
  actions.append(mail,button(T.copy_email,"copy-mail",function(){copy(address,T.copy_email_success)}));
  card.append(info,actions);
  $("feedback-emails").appendChild(card);
 });
 var standardTheme=root.dataset.standardTheme||root.dataset.theme, monoTheme=root.dataset.monoTheme||"dark", activePalette=root.dataset.palette||"blue";
 var paletteToggle=$("palette-toggle"),palettePanel=$("palette-panel"),paletteOptions=Array.from(palettePanel.querySelectorAll("input"));
 if(!paletteOptions.some(function(option){return option.value===activePalette}))activePalette="blue";
 function targetTheme(){return activePalette==="mono"?monoTheme:standardTheme}
 function syncTheme(){
  root.dataset.palette=activePalette;
  root.dataset.theme=targetTheme();
  paletteOptions.forEach(function(option){option.checked=option.value===activePalette});
  var dark=root.dataset.theme==="dark";
  $("theme-toggle").title=dark?T.theme_light:T.theme;
  $("theme-toggle").setAttribute("aria-label",dark?T.theme_light:T.theme);
  $("theme-toggle").setAttribute("aria-pressed",String(dark));
 }
 function commitThemeWithWave(originEl,afterSync){
  var palette=activePalette,dark=targetTheme()==="dark";
  var apply=function(){syncTheme();if(afterSync)afterSync(dark)};
  if(window.cabinGlassSweep&&typeof window.cabinGlassSweep.sweep==="function"){
   window.cabinGlassSweep.sweep({origin:originEl,palette:palette,dark:dark,change:apply});
  }else{
   apply();
  }
 }
 window.cabinToggleTheme=function(originEl,afterSync){
  var theme=targetTheme()==="dark"?"light":"dark",monochrome=activePalette==="mono";
  if(monochrome)monoTheme=theme;else standardTheme=theme;
  try{localStorage.setItem(monochrome?"xy-home-theme-mono":"xy-home-theme",theme)}catch(e){}
  commitThemeWithWave(originEl||$("theme-toggle"),afterSync);
 };
 $("theme-toggle").addEventListener("click",function(){
  window.cabinToggleTheme($("theme-toggle"));
 });
 function setPalette(identity,originEl){
  if(!paletteOptions.some(function(option){return option.value===identity}))identity="blue";
  activePalette=identity;
  if(originEl){
   commitThemeWithWave(originEl);
  }else{
   syncTheme();
  }
 }
 function closePalette(restoreFocus){
  palettePanel.hidden=true;
  paletteToggle.setAttribute("aria-expanded","false");
  if(restoreFocus)paletteToggle.focus({preventScroll:true});
 }
 setPalette(root.dataset.palette);
 paletteToggle.addEventListener("click",function(){
  if(!palettePanel.hidden){closePalette(false);return}
  closeSidebar();
  palettePanel.hidden=false;
  paletteToggle.setAttribute("aria-expanded","true");
  palettePanel.querySelector("input:checked").focus({preventScroll:true});
 });
 palettePanel.addEventListener("change",function(e){
  if(!paletteOptions.includes(e.target))return;
  var origin=e.target.closest(".theme-choice")||paletteToggle;
  setPalette(e.target.value,origin);
  try{localStorage.setItem("xy-home-palette",activePalette)}catch(e){}
 });
 document.addEventListener("click",function(e){
  if(!palettePanel.hidden&&!palettePanel.contains(e.target)&&!paletteToggle.contains(e.target))closePalette(false);
 });
 document.addEventListener("keydown",function(e){
  if(e.key==="Escape"&&!palettePanel.hidden){e.preventDefault();closePalette(true)}
 });
 function syncAccount(user){
  if(bootstrap?.guest&&!user)$("login-open").textContent="游客浏览 · 登录";
  currentUser=user;var isAdmin=!!(user&&user.is_admin);$("admin-nav").hidden=!isAdmin;document.documentElement.dataset.role=user?(isAdmin?"admin":"user"):"guest";uploadsUI.sync(user,currentPage==="upload",cabinRouteParts(location.hash.slice(1))[1]);learningUI.sync(user,currentPage==="learning");if(currentPage==="admin"&&!isAdmin)location.hash="#welcome"}
 adminUI=createCabinAdmin(D,document,window,api,notify,motion,icon,transfers,function(nextTracks,nextDefaults){
  if(Array.isArray(nextTracks))D.music_tracks=nextTracks;
  if(nextDefaults&&typeof nextDefaults==="object"){
   D.music_defaults=nextDefaults;
   try{localStorage.setItem('xy-music-revision',String(nextDefaults.revision))}catch{}
  }
  if(cabinAudio&&cabinAudio.syncCatalog)cabinAudio.syncCatalog(nextTracks,nextDefaults);
 },mountRail,railIcon,brand);
 installHomeTheatre();
 renderHomeMap();
 installHomeStats(renderHomeUpdates());
 installColumnResize();
 if(!previewMode&&api.isOnline())createCabinDaybook(api);
 var visitUI=createCabinVisits(document,api,T,stretchTabs);
 var uploadsUI=createCabinUploads(document,window,api,function(source){if(authUI)authUI.open("login",source)},categoryName,T,transfers);
 function downloadCatalogResource(id,name){
  var item=resources.find(function(resource){return resource.id===id});
  return item?resourceDownload(Object.assign({},item,{name:name}),T.learning_download,"text-link button-quiet"):null;
 }
 function updateCatalogResource(id,name){
  var index=resources.findIndex(function(item){return item.id===id});
  if(index<0)return;
  var item=resources[index],entry=Array.from(resourceTree.querySelectorAll(".sidebar-resource")).find(function(row){return row.dataset.resource===id});
  if(name){
   searchItems.forEach(function(result){
    if(result.p===item)result.title=result.title===item.name?name:result.title==="下载 "+item.name?"下载 "+name:result.title;
    if(result.p===item&&result.scope===item.name)result.scope=name;
   });
   item.name=name;
   if(entry)entry.querySelector(".sidebar-caption-text").textContent=name;
   return;
  }
  resources.splice(index,1);
  searchItems=searchItems.filter(function(result){return result.p!==item});
  if(entry){
   entry.remove();
   sidebarLinks=sidebarLinks.filter(function(link){return link.dataset.resource!==id});
   var category=sidebarCategories.get(item.category);
   category.group.querySelector(".category-count").textContent=String(category.group.querySelectorAll(".sidebar-resource,.pm-side-link").length);
   $("sidebar-count").textContent=String(--visibleResourceCount);
  }
 }
 var learningUI=createCabinLearning(document,window,api,function(source){if(authUI)authUI.open("login",source)},motion,T,downloadCatalogResource,updateCatalogResource,transfers,access);
 syncAccount(currentUser);
 var authUI=previewMode?null:createCabinAuth(D,document,window,function(){closeSidebar();downloads.close()},api,function(user){
  if(!user&&api.isOnline()){window.location.reload();return}
  if(bootstrap?.guest&&user){
   bootstrap.user=user;
   bootstrap.guest=false;
   if(!resumeLogin){
    try{sessionStorage.setItem("cabin-login-scroll",JSON.stringify([location.hash,scrollY]))}catch{}
    window.location.reload();return;
   }
   api.request("/api/bootstrap/").then(data=>{
    if(api.getUser()?.id!==data.user?.id)return;
    Object.assign(D.downloads,data.public.downloads);
    for(const item of [...data.public.products,...data.public.catalog]){
     if(!resources.some(r=>r.id===item.id))resources.push(item);
    }
   }).catch(()=>notify("资源目录暂未更新，请刷新后重试"));
   window.dispatchEvent(new Event("cabin-auth-stale"));
  }
  syncAccount(user);notify(user?"已登录："+user.username:"已退出登录");
 },motion);
 window.addEventListener("cabin-session",function(){
  if(bootstrap&&bootstrap.user&&!api.getUser()){window.location.reload();return}
  syncAccount(previewMode?null:api.getUser());if(authUI)authUI.sync();
 });
 var cabinAudio=createCabinAudio(D,document,window,api.readRecording,api.streamRecording);
 function activateAudio(event){
  const target=event.target;
  if(!event.isTrusted||event.repeat||event.ctrlKey||event.metaKey||event.altKey||event.isComposing||
     target.isContentEditable||target.closest?.('#audio-panel,#sound-toggle,input,textarea,select,[role="textbox"]'))return;
  if(event.type==='keydown'&&['Escape','Shift','Control','Meta','Alt','CapsLock'].includes(event.key))return;
  if(event.type==='pointerdown'||event.type==='pointerup'){
   const activationType=event.pointerType==='mouse'?'pointerdown':'pointerup';
   if(event.type!==activationType||!event.isPrimary||event.button!==0)return;
  }
  cabinAudio.interaction(event);
 }
 // Bookmark navigation has no activation in the new document. Use the first
 // activating event (mouse down, touch/pen up or key), before navigation handlers.
 for(const type of ['pointerdown','pointerup','keydown'])document.addEventListener(type,activateAudio,true);
 if(bootstrap){
  createCabinSession(document,window,api,()=>{adminUI.leaveRoute();learningUI.sync(null,false)},previewMode?null:defaults=>{
   cabinAudio.syncCatalog(null,defaults);
  },brand);
 }
 document.addEventListener("click",function(event){
  var target=event.target;
  if(!event.isTrusted||target.closest("#audio-panel")||target.closest("#sound-toggle"))return;
  if(!window.PointerEvent||event.detail===0)activateAudio(event);
  if(target.closest("button,a,summary"))cabinAudio.click();
 },true);
 function scrollProgress(){var max=document.documentElement.scrollHeight-innerHeight;$("reading-progress").style.width=(max>0?scrollY/max*100:0)+"%";$("back-top").hidden=scrollY<500}
 window.addEventListener("scroll",scrollProgress,{passive:true});$("back-top").addEventListener("click",function(){window.scrollTo({top:0})});
 if(previewMode)window.addEventListener('keydown',function(e){if(!e.defaultPrevented&&e.key==='Escape'&&!document.querySelector('dialog[open]'))window.parent.postMessage({type:'xycabin-preview-close'},location.origin)});
 const homeMotion=createCabinHomeMotion($("welcome-page"),document.querySelector(".top"),window);
 if(window.__cabinPendingVT&&window.__cabinWaveEnter&&window.cabinGlassSweep){
  const pendingVT=window.__cabinPendingVT,pendingPayload=window.__cabinWaveEnter;
  window.__cabinPendingVT=null;window.__cabinWaveEnter=null;
  window.cabinGlassSweep.attachNavigationTransition(pendingVT,pendingPayload);
 }else if(window.__cabinWaveEnter&&window.cabinGlassSweep){
  window.setTimeout(function(){
   if(window.__cabinWaveEnter&&window.cabinGlassSweep){
    const fallbackPayload=window.__cabinWaveEnter;
    window.__cabinWaveEnter=null;
    window.cabinGlassSweep.attachNavigationTransition(null,fallbackPayload);
   }
  },80);
 }
 if(root.hasAttribute("data-cabin-arrival")){
  document.querySelector(".welcome-preview").addEventListener("animationend",function finishArrival(event){
   if(event.animationName!=="cabin-arrive")return;
   delete root.dataset.cabinArrival;
   this.removeEventListener("animationend",finishArrival);
  });
 }
 showRoute();scrollProgress();
 try{
  const saved=JSON.parse(sessionStorage.getItem("cabin-login-scroll")||"null");
  sessionStorage.removeItem("cabin-login-scroll");
  if(saved&&saved[0]===location.hash&&currentUser){
   requestAnimationFrame(async()=>{await api.libraryReady;window.scrollTo({top:saved[1],behavior:"instant"})});
  }
 }catch{}
 var entryURL=new URL(location.href);
 if(entryURL.searchParams.has('section')){
  const section=entryURL.searchParams.get('section');
  entryURL.searchParams.delete('section');history.replaceState(history.state,'',entryURL.href);
  if(sectionAnchors.includes(section)||section==='versions')$(section)?.scrollIntoView({block:'start'});
 }
 if(entryURL.searchParams.get("login")==="download"){
  entryURL.searchParams.delete("login");
  history.replaceState(history.state,"",entryURL.href);
  if(!currentUser)allowDownload($("login-open"));
 }
})();

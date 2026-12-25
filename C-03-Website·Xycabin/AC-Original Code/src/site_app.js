(async function () {
 "use strict";
 var D=JSON.parse(document.getElementById("site-data").textContent), api=createCabinAPI(window), bootstrap=await api.bootstrap();
 if(bootstrap&&!bootstrap.user){window.location.reload();return}
 if(bootstrap)Object.keys(bootstrap.public).forEach(function(k){D[k]=bootstrap.public[k]});
 if(Array.isArray(D.music_tracks)){
  var builtinTracks=new Map(D.background.scenes.map(function(track){return [track.id,track]}));
  D.background.scenes=D.music_tracks.map(function(track){return Object.assign({},builtinTracks.get(track.id),track)});
 }
 var previewMode=new URLSearchParams(location.search).get('preview')==='sidebar',motion=createCabinMotion(document,window);if(previewMode){document.documentElement.dataset.preview='sidebar';D.background.autoplay=false;D.background.play_on_first_interaction=false}var T=D.text,currentUser=previewMode?null:api.getUser(),adminUI;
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
 function link(text,href,cls){var a=node("a",cls,text);a.href=href;return a}
 function route(id,mode,index){return "#guide/"+id+"/"+(mode||"overview")+(mode==="feature"?"/"+index:"")}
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
 document.querySelectorAll("[data-feedback]").forEach(function(n){n.textContent=D.feedback[n.dataset.feedback]||""});
 document.querySelectorAll("[data-site-icon]").forEach(function(n){
  var category=categoryIndex.get(n.dataset.categoryIcon);
  n.replaceChildren(icon((category&&category.icon)||n.dataset.siteIcon,n.textContent,n.matches(".sidebar-symbol,.nav-icon")));
 });
 var welcomeTitle=$("welcome-title"), headline=D.site.headline||[];
 if(welcomeTitle.textContent!==headline.join("")){
  welcomeTitle.replaceChildren(...headline.map(function(text,i){return node("span",i?"accent":"",text)}));
 }
 // The fixed light layer uses compositor transforms. Only the visible hero updates its curves.
 function installAtmosphere(){
  const reduced=matchMedia("(prefers-reduced-motion: reduce)");
  const field=node("div","cabin-aurora");
  field.setAttribute("aria-hidden","true");
  field.append(node("i"),node("i"),node("i"));
  document.body.prepend(field);
  const ns="http://www.w3.org/2000/svg",waves=document.createElementNS(ns,"svg");
  waves.setAttribute("viewBox","0 0 1440 520");waves.setAttribute("preserveAspectRatio","none");
  waves.setAttribute("class","welcome-contours");waves.setAttribute("aria-hidden","true");
  const lines=Array.from({length:26},(_,i)=>{
   const line=document.createElementNS(ns,"path");
   line.setAttribute("opacity",String(.16+.55*(1-i/25)));waves.append(line);
   return line;
  });
  $("welcome-view").prepend(waves);
  let x=.68,y=.32,tx=x,ty=y,force=0,hero=false,frame=0,stamp=0,elapsed=0,paused=false;
  function trace(phase,flex){
   const px=x*1440,py=y*520;
   const l=flex*(1-x),r=flex*x;
   for(let i=0;i<lines.length;i++){
    const t=i/(lines.length-1),shift=t*2.2;
    const rise=38*Math.sin(phase+shift),drift=36*Math.cos(.83*phase+shift);
    const center=422-79*t+rise*.66+flex*(py-350)*.12;
    lines[i].setAttribute("d","M-40 "+(404+134*t+rise)+
      " C"+(200+drift+l*44)+" "+(415+140*t+drift+l*(py-340)*.5)+
      " "+(440+rise+l*px*.12)+" "+(585-90*t+rise)+
      " "+(720+drift)+" "+center+
      " S"+(1310-drift-r*75)+" "+(210+256*t-drift+r*(py-240)*.55)+
      " 1480 "+(15+150*t+drift));
   }
  }
  function wake(){
   if(!frame&&!document.hidden&&!reduced.matches&&!paused)frame=requestAnimationFrame(draw);
  }
  function draw(now){
   frame=0;
   if(reduced.matches||document.hidden)return;
   const dt=now-stamp;
   if(dt<(force>.08?32:58)){wake();return}
   stamp=now;elapsed+=Math.min(dt,65);
   x+=(tx-x)*.16;y+=(ty-y)*.16;force*=.956;

   if(hero)trace(elapsed/3100,force);
   if(hero||force>.01)wake();
  }
  function update(){
   if(frame)cancelAnimationFrame(frame);
   frame=0;
   field.hidden=reduced.matches;
   if(reduced.matches)trace(0,0);else wake();
  }
  trace(0,0);
  if(window.IntersectionObserver)new IntersectionObserver(items=>{hero=items[0].isIntersecting;wake()}).observe(waves);
  document.addEventListener("pointermove",e=>{
   if(!hero||paused||reduced.matches||e.pointerType==="touch")return;
   tx=e.clientX/innerWidth;ty=e.clientY/innerHeight;force=1;wake();
  },{passive:true});
  document.addEventListener("visibilitychange",update);
  new MutationObserver(()=>{
   paused=!!document.querySelector("dialog[open]");
   field.classList.toggle("is-paused",paused);update();
  }).observe(document.body,{subtree:true,attributes:true,attributeFilter:["open"]});
  reduced.addEventListener("change",update);update();
 }
 installAtmosphere();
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

 // One resource index drives the sidebar, article pages, search, and feedback.
 var sidebarLinks=[], sidebarCategories=new Map(), sidebarPages=new Map(), currentTab=null;
 var hiddenNavigation=new Set(D.navigation_hidden||[]), resourceTree=$("resource-tree"), visibleResourceCount=0;
 function navigationCategoryKey(id){return Object.hasOwn(categoryTabs,id)?id:"category/"+id}
 var categoryNumber=0;
 function numberedLabel(text,index){
  var label=node("span","sidebar-caption"),number=node("span","sidebar-number num",String(index+1).padStart(2,"0"));
  number.setAttribute("aria-hidden","true");
  label.append(number,node("span","sidebar-caption-text",text));
  return label;
 }
 function addSidebarPage(tab){
  var page=tab.dataset.page;
  if(hiddenNavigation.has(page))return;
  var item=link("",tab.getAttribute("href"),"sidebar-page"), symbol=node("span","category-icon");
  symbol.append(tab.querySelector(".nav-icon").cloneNode(true));
  item.append(symbol,node("span","sidebar-caption-text",tab.querySelector("[data-text]").textContent));
  item.hidden=page==="admin";
  sidebarPages.set(page,item);
  resourceTree.append(item);
 }
 addSidebarPage(nav.querySelector('[data-page="welcome"]'));
 categories.forEach(function(category){
  if(hiddenNavigation.has(navigationCategoryKey(category.id)))return;
  var items=resources.filter(function(p){return p.category===category.id}), group=node("details","sidebar-category");
  visibleResourceCount+=items.length;
  var summary=node("summary","category-title"), categoryIcon=node("span","category-icon"),
      categoryLink=link("",categoryRoute(category.id),"category-link"), name=categoryName(category);
  categoryIcon.appendChild(icon(category.icon||category.id,category.icon,true));
  categoryLink.append(categoryIcon,numberedLabel(name,categoryNumber++),node("span","category-count",String(items.length)));
  summary.appendChild(categoryLink);
  if(items.length)summary.appendChild(node("span","chevron","›"));
  group.appendChild(summary);
  sidebarCategories.set(category.id,{group:group,link:categoryLink});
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
 document.querySelector('.welcome-secondary[href="#addins"]').hidden=!categoryIndex.has("addins");
 $("sidebar-count").textContent=String(visibleResourceCount);
 var root=document.documentElement,sidebar=$("resource-sidebar"),sidebarBody=$("sidebar-body"),sidebarToggle=$("sidebar-toggle"),desktopToggle=$("desktop-sidebar-toggle"),
     sidebarScrim=$("sidebar-scrim"),sidebarResizer=$("sidebar-resizer"),desktopSidebar=window.matchMedia("(min-width: 1081px)"),
     sidebarPrefs=saved("xy-sidebar-preferences",{}),sidebarWidth=Number.isFinite(sidebarPrefs.width)?sidebarPrefs.width:null,
     sidebarCollapsed=!previewMode,sidebarDrag=null;
 var sidebarMin=208,sidebarMax=420;
 function sidebarLimit(){return Math.min(sidebarMax,Math.floor(window.innerWidth*.4))}
 function clampSidebarWidth(width){return Math.max(sidebarMin,Math.min(sidebarLimit(),Math.round(width)))}
 function syncSidebarWidth(){
  var defaultWidth=parseFloat(getComputedStyle(root).getPropertyValue("--sidebar-width"))||248;
  var width=clampSidebarWidth(sidebarWidth===null?defaultWidth:sidebarWidth);
  root.style.setProperty("--sidebar-resized-width",width+"px");
  sidebarResizer.setAttribute("aria-valuemax",String(Math.max(sidebarMin,sidebarLimit())));
  sidebarResizer.setAttribute("aria-valuenow",String(width));
 }
 function saveSidebar(){store("xy-sidebar-preferences",{width:sidebarWidth})}
 function syncSidebarToggle(){
  function update(control,expanded,label){
   control.setAttribute("aria-expanded",String(expanded));control.setAttribute("aria-label",label);control.title=label;
  }
  var drawerOpen=root.classList.contains("sidebar-open");
  sidebarBody.inert=desktopSidebar.matches?sidebarCollapsed:!drawerOpen;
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
 desktopToggle.addEventListener("click",function(){setSidebarCollapsed(!sidebarCollapsed)});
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
   eyebrow.append(dot,"AUDITCABIN · MAKERS & ARCHITECTURE");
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
   "从零构建 AuditCabin 全栈体系与双 WPS 加载项核心架构，持续打磨自动化审计与办公流转。",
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
   var bioLine=node("p","team-dlg-bio",memberTaglines[index]||"参与 AuditCabin 界面设计与功能共建。");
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
  if(currentUser)return true;
  notify(T.download_login_required);
  if(authUI)authUI.open("login",source,T.download_login_required);
  return false;
 }
 var access=createCabinDownloadAccess(document,window,api,notify);
 var transfers=createCabinTransfers(document,window);
 downloads=createCabinDownloads(D,document,window,function(){return activeResource},notify,allowDownload,access);
 document.querySelector(".welcome-primary").addEventListener("click",function(event){
  if(!allowDownload(event.currentTarget))event.preventDefault();
 });
 function resourceDownload(resource,label,style,overrides){
  var control=button(label,style||"button btn primary",function(event){downloads.open(resource,event.currentTarget,overrides)});
  control.setAttribute("aria-haspopup","dialog");
  return control;
 }
 function renderWelcomeDownloads(){
  var groups=Object.entries(categoryTabs);
  var entries=Array.isArray(D.welcome_downloads)?D.welcome_downloads:resources.map(function(p){
   return {resource_slug:p.id,category:p.category};
  });
  var list=$("welcome-download-list");
  list.replaceChildren();
  groups.forEach(function(group){
   var items=entries.filter(function(entry){return entry.category===group[0]});
   if(!items.length)return;
   var column=node("section","welcome-download-group");
   column.appendChild(node("h3","",group[1]));
   items.forEach(function(entry){
    var p=resources.find(function(resource){return resource.id===entry.resource_slug}),
        name=entry.name||(p&&p.name),summary=entry.summary||(p&&(p.summary||p.tagline)),
        card=node("article","welcome-download-card"),title=node("div","welcome-card-title");
    if(p)title.appendChild(badge(p));
    var heading=node("h4");heading.append(name," ",cabinPolicyBadges(document,entry));
    title.appendChild(heading);
    card.append(title,node("p","",summary));
    var actions=node("div","welcome-card-actions"), channels={};
    if(entry.download_url)channels.default=entry.download_url;
    if(entry.baidu_download_url)channels.baidu=entry.baidu_download_url;
    var control=resourceDownload(Object.assign({},p,{name:name}),T.home_download_button,null,channels);
    control.setAttribute("aria-label","下载 "+name);
    actions.appendChild(control);
    if(p)actions.appendChild(link("使用指南",route(p.id),"text-link button-quiet"));
    card.appendChild(actions);column.appendChild(card);
   });
   list.appendChild(column);
  });
  if(!list.children.length)list.appendChild(node("p","empty-state",T.home_no_downloads));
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
  var s=section(T.resource_download_address,"resource-downloads"), card=node("div","resource-download-card"), info=node("div"),
      extension=p.uploaded&&p.filename.match(/\.([^.]+)$/),
      format=p.uploaded?(extension?T.guide_uploaded_format.replace("{format}",extension[1].toUpperCase()):T.guide_uploaded_file):
       p.category==="skills"?T.guide_skill_format:p.category==="tools"?T.guide_tools_format:T.guide_addin_format;
  info.append(node("strong","",p.category==="addins"&&!p.uploaded?p.name+T.guide_installer_suffix:p.filename||p.name),node("p","",format));
  card.append(badge(p),info);
  card.appendChild(resourceDownload(p,T.download_options_title+" ↓"));
  s.appendChild(card);
  var note=p.uploaded?T.guide_download_uploaded_note:p.category==="addins"?T.guide_download_addin_note:
   p.category==="skills"?T.guide_download_skill_note:T.guide_download_tools_note;
  s.appendChild(node("p","article-note",note));
  return s;
 }
 function featureCard(p,g,i,open){
  var details=node("details","guide-feature");details.open=!!open;var summary=node("summary","guide-feature-title");summary.append(node("span","guide-number num",String(i+1).padStart(2,"0")),node("span","",g.title),node("span","chevron","›"));details.appendChild(summary);
  var body=node("div","guide-feature-body");body.appendChild(node("p","guide-summary",g.summary));var progress=node("div","check-progress"), count=node("span"), bar=node("span","check-meter"), fill=node("i");bar.appendChild(fill);progress.append(count,bar);body.appendChild(progress);
  var key="xy-guide-ticks:"+p.id+":"+p.version+":"+i, state=saved(key,[]);if(!Array.isArray(state))state=[];
  var list=node("ol","checklist");function update(){var done=list.querySelectorAll("input:checked").length;count.textContent=done+" / "+g.steps.length+" 步已完成";fill.style.width=(done/g.steps.length*100)+"%"}
  g.steps.forEach(function(text,j){var li=node("li"),label=node("label"),check=node("input");check.type="checkbox";check.checked=state.indexOf(j)>=0;label.append(check,node("span","",text));li.appendChild(label);list.appendChild(li);check.addEventListener("change",function(){state=Array.from(list.querySelectorAll("input")).map(function(c,k){return c.checked?k:-1}).filter(function(k){return k>=0});store(key,state);update()})});body.appendChild(list);update();
  if(g.note){var note=node("div","note");note.append(node("strong","",T.guide_note),node("p","",g.note));body.appendChild(note)}
  var tutorial=node("section","guide-tutorial"), media=g.tutorials||[];
  tutorial.append(node("h3","",T.tutorial_title));
  if(media.length){
   var gallery=node("div","site-media");
   if(p.download_protected&&api.isOnline()){
    var unlock=button("查看教程素材","button btn",function(event){
     access.authorize("resource",p.id,p.name,event.currentTarget,function(){
      renderMedia(gallery,media);unlock.remove();
     });
    });
    tutorial.append(unlock,gallery);
   }else{
    renderMedia(gallery,media);tutorial.append(gallery);
   }
   details.addEventListener("toggle",function(){
    if(!details.open)gallery.querySelectorAll("video").forEach(function(video){video.pause()});
   });
  }else tutorial.append(node("p","guide-tutorial-empty",T.tutorial_empty));
  body.append(tutorial);
  details.appendChild(body);return details;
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
  cards.forEach(function(p){list.append(resourceCard(p))});
  if(!items.length)list.appendChild(node("p","empty-state",T.guide_no_resources));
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
   "chatgpt.com":">_", "antigravity.google":"A"
  };
  var filters=[button("全部","directory-tab",function(){choose(-1)})];
  groups.forEach(function(group,index){
   filters.push(button(group.name,"directory-tab",function(){choose(index)}));
  });
  tabs.append(...filters);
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
     var mark=node("span","directory-symbol",symbols[host]||Array.from(entry.name)[0]);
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
 }
 setupWebDirectory();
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
  if(query){
   var matched=p.guides.map(function(g,i){return {g:g,i:i}}).filter(function(item){return [item.g.title,item.g.summary,item.g.note].concat(item.g.steps).join(" ").toLowerCase().indexOf(query)>=0});var result=section("找到 "+matched.length+" 个相关功能","guide-matches");matched.forEach(function(item){result.appendChild(featureCard(p,item.g,item.i,true))});if(!matched.length)result.appendChild(node("p","empty-state",T.guide_no_results));append(result,T.guide_search_results);motion.enter(result);
  }else if(activeMode==="downloads"){
   appendDownloads();var s=section(T.guide_start,"resource-start");s.append(node("p","",p.guides[0].summary),link("阅读："+p.guides[0].title+" →",route(p.id,"feature",0),"text-link button-quiet"));append(s);
  }else if(activeMode==="feature"){
   var g=p.guides[activeFeature], feature=section(g.title,"resource-feature");feature.classList.add("feature-reader");feature.appendChild(featureCard(p,g,activeFeature,true));
   var controls=node("nav","feature-page-controls");controls.setAttribute("aria-label",T.guide_feature_controls);
   function adjacentButton(offset,symbol){var index=activeFeature+offset,target=p.guides[index],label=offset<0?T.guide_previous_feature:T.guide_next_feature,control=button(symbol,"feature-nav-button",function(){location.hash=route(p.id,"feature",index)});control.disabled=!target;control.setAttribute("aria-label",target?label+"："+target.title:offset<0?T.guide_first_feature:T.guide_last_feature);control.title=target?label+"："+target.title:offset<0?T.guide_first_feature:T.guide_last_feature;return control}
   controls.append(adjacentButton(-1,"<"),adjacentButton(1,">"));feature.appendChild(controls);append(feature,g.title);
  }else{
   var intro=section("认识 "+p.name,"resource-overview");intro.appendChild(node("p","intro-text",p.purpose));if(p.author){var meta=node("div","resource-meta");meta.append(node("span","","提供者 · "+p.author),node("span","",p.license));intro.appendChild(meta)}append(intro);
   appendDownloads();
   var features=section(T.guide_features,"resource-features");
   features.appendChild(node("p","article-note",T.guide_intro_hint));
   var cards=p.guides.map(function(g,i){return featureCard(p,g,i,false)});
   if(cards.length>1){
    var bulk=button(T.guide_expand_all,"button guide-bulk-control",function(){
     var open=!cards.every(function(card){return card.open});
     cards.forEach(function(card){card.open=open});
     syncBulkControl();
    });
    function syncBulkControl(){bulk.textContent=cards.every(function(card){return card.open})?T.guide_collapse_all:T.guide_expand_all}
    cards.forEach(function(card){card.addEventListener("toggle",syncBulkControl)});
    features.appendChild(bulk);
   }
   features.append.apply(features,cards);
   append(features);
  }
  sidebarLinks.forEach(function(a){var selected=a.getAttribute("href")===route(p.id,activeMode,activeFeature);a.classList.toggle("active",selected);if(selected)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current")});
  var entry=document.querySelector('.sidebar-resource[data-resource="'+p.id+'"]');if(entry){entry.open=true;entry.closest(".sidebar-category").open=true;if(activeMode==="feature")entry.querySelector(".sidebar-functions").open=true}
 }
 $("guide-search").addEventListener("input",renderGuide);$("clear-search").addEventListener("click",function(){$("guide-search").value="";renderGuide();$("guide-search").focus()});
 $("print-guide").addEventListener("click",function(){window.print()});
 var printDetails=[];
 window.addEventListener("beforeprint",function(){printDetails=Array.from($("guide-content").querySelectorAll("details")).filter(function(d){return !d.open});printDetails.forEach(function(d){d.open=true})});
 window.addEventListener("afterprint",function(){printDetails.forEach(function(d){d.open=false});printDetails=[]});
 document.querySelector(".skip").addEventListener("click",function(e){e.preventDefault();$("main").setAttribute("tabindex","-1");$("main").focus();$("main").scrollIntoView({block:"start"})});
 var sectionAnchors=["resource-overview","resource-downloads","resource-features","resource-start","resource-feature","guide-matches"];
 var welcomeAnchors={downloads:"welcome-downloads",resources:"welcome-downloads"};
 function welcomeAnchor(hash){
  var section=hash.startsWith("welcome/")?hash.slice("welcome/".length):hash;
  return Object.hasOwn(welcomeAnchors,section)?$(welcomeAnchors[section]):null;
 }
 function navigationTab(page,category){return category?(Object.hasOwn(categoryTabs,category)?category:null):page}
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
  syncMainIndicator();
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
  var library=category&&category!=="addins"&&category!=="learning"&&api.isOnline()?category:page==="learning"?"learning":null;
  var view=page==="admin"&&currentUser&&currentUser.is_admin?"admin":resource?"guide":library?"learning":pages.includes(page)?page:category?"category":"welcome";
  return {parts:parts,view:view,category:resource?resource.category:category,resource:resource,library:library};
 }
 function renderRoute(hash,next){
  var oldPage=currentPage, parts=next.parts, category=next.category;
  currentPage=next.view;
  root.dataset.page=currentPage;
  delete root.dataset.initialRoute;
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
  learningUI.sync(currentUser,currentPage==="learning",next.library,next.library?(folder||""):"",libraryName,libraryRoute);
  if(currentPage==="guide"){
   activeResource=next.resource;activeMode=["overview","downloads","feature"].indexOf(parts[2])>=0?parts[2]:"overview";activeFeature=/^\d+$/.test(parts[3]||"")?Number(parts[3]):0;if(activeFeature>=activeResource.guides.length)activeFeature=0;selectedVersion=0;$("guide-search").value="";renderGuide();
  }else sidebarLinks.forEach(function(a){a.classList.remove("active");a.removeAttribute("aria-current")});
  if(currentPage==="category")renderCategory(category);
  syncNavigation(currentPage,category);
  var pageTitles={welcome:T.nav_welcome,feedback:T.nav_feedback,upload:T.nav_upload,learning:libraryName,team:T.nav_team,links:T.nav_links,admin:T.admin_page};
  document.title=(currentPage==="guide"?activeResource.name+" · "+T.nav_guide:currentPage==="category"?$("category-heading").textContent:pageTitles[currentPage])+" · "+D.site.title;
  closeSidebar();if(downloads)downloads.close();
  var anchor=welcome?welcomeAnchor(hash):null;
  if(currentPage==="category"&&category==="addins"&&parts[1]==="projects")anchor=$("products");
  if(currentPage==="guide"&&activeMode==="downloads"&&parts[3]==="versions")anchor=$("versions");
  if(currentPage==="team"&&["workflow","future"].includes(parts[1]))anchor=$(parts[1]);
  if(welcome)requestAnimationFrame(drawDemo);
  if(anchor)anchor.scrollIntoView({block:"start"});else window.scrollTo({top:0,behavior:"instant"});
 }
 function showRoute(){
  var hash=location.hash.slice(1);
  closeSidebar();
  if(adminUI)adminUI.leaveRoute();
  document.querySelectorAll("dialog[open]").forEach(function(dialog){dialog.close()});
  if(currentPage&&sectionAnchors.includes(hash)){
   var target=$(hash);if(target)target.scrollIntoView({block:"start"});return;
  }
  var next=resolveRoute(hash),tab=navigationTab(next.view,next.category)||next.category;
  // Several tabs share the learning view. Compare destinations, not DOM containers.
  var changed=!!currentPage&&tab!==currentTab, direction=1;
  if(changed){
   delete root.dataset.cabinArrival;
   var order=Array.from(nav.querySelectorAll("[data-page]"),a=>a.dataset.page);
   direction=order.indexOf(tab)<order.indexOf(currentTab)?-1:1;
   if(!previewMode){
    // Render the new content at its final width. Keep the resize animation for manual toggles.
    setSidebarCollapsed(true,false);
   }
  }
  currentTab=tab;
  motion.cancel($("main"));
  motion.cancel(document.querySelector(".admin-main"));
  renderRoute(hash,next);
  if(changed)motion.enter(next.view==="admin"?document.querySelector(".admin-main"):$("main"),direction);
 }
 window.addEventListener("hashchange",showRoute);
 document.addEventListener("click",function(e){var a=e.target.closest("a[href]"),page=location.hash.slice(1).split("/")[0];if(a&&a.getAttribute("href")===location.hash&&(Object.hasOwn(categoryTabs,page)||["home","guide","category","feedback","admin","welcome","upload","learning","team"].includes(page))){e.preventDefault();showRoute()}});
 // Article anchors do not replace the resource route, so copying a URL retains its context.
 $("article-toc").addEventListener("click",function(e){var a=e.target.closest("a");if(a){e.preventDefault();var s=$(a.hash.slice(1));if(s)s.scrollIntoView({block:"start"})}});

 var searchItems=[];
 resources.forEach(function(p){
  const category=categoryIndex.get(p.category);
  searchItems.push({kind:"资源",title:p.name,detail:p.summary||p.tagline,scope:category?categoryName(category):"",href:route(p.id),p});
  searchItems.push({kind:"下载",title:"下载 "+p.name,detail:p.filename||"安装包与网盘地址",scope:T.resource_download_address,href:route(p.id,"downloads"),p});
  p.guides.forEach((g,i)=>searchItems.push({kind:"指南",title:g.title,detail:g.summary,scope:p.name,keywords:g.steps.join(" ")+(g.note||""),href:route(p.id,"feature",i),p}));
 });
 {
 const searchBox=$("search-dialog"),finder=$("site-search"),results=$("search-results"),launch=$("search-open");
 const tabs=node("div","finder-tabs"),count=node("span","finder-count");
 let searchSelection=0,scope="全部";
 tabs.setAttribute("role","group");tabs.setAttribute("aria-label","筛选搜索范围");count.setAttribute("role","status");
 const filters=["全部","资源","指南","下载"].map(text=>{
  const tab=button(text,"finder-filter",()=>{scope=text;search();finder.focus({preventScroll:true})});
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
   const b=button("","search-result",()=>{searchBox.close();if(location.hash===r.href)showRoute();else location.hash=r.href});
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
    button("重置搜索","finder-filter",()=>{scope="全部";finder.value="";search();finder.focus()}));
   results.append(empty);
  }else selectSearch(0,false);
 }
 function openSearch(){
  if(searchBox.open||document.querySelector("dialog[open]"))return;
  scope="全部";finder.value="";search();searchBox.showModal();finder.focus({preventScroll:true});
 }
 launch.addEventListener("click",openSearch);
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
 var standardTheme=root.dataset.standardTheme||root.dataset.theme, monoTheme=root.dataset.monoTheme||"dark";
 function syncTheme(){
  root.dataset.theme=root.dataset.palette==="mono"?monoTheme:standardTheme;
  var dark=root.dataset.theme==="dark";
  $("theme-toggle").title=dark?T.theme_light:T.theme;
  $("theme-toggle").setAttribute("aria-label",dark?T.theme_light:T.theme);
  $("theme-toggle").setAttribute("aria-pressed",String(dark));
 }
 $("theme-toggle").addEventListener("click",function(){
  var theme=root.dataset.theme==="dark"?"light":"dark", monochrome=root.dataset.palette==="mono";
  if(monochrome)monoTheme=theme;else standardTheme=theme;
  try{localStorage.setItem(monochrome?"xy-home-theme-mono":"xy-home-theme",theme)}catch(e){}
  syncTheme();
 });
 var paletteToggle=$("palette-toggle"),palettePanel=$("palette-panel"),paletteOptions=Array.from(palettePanel.querySelectorAll("input"));
 function setPalette(identity){
  if(!paletteOptions.some(function(option){return option.value===identity}))identity="blue";
  root.dataset.palette=identity;
  paletteOptions.forEach(function(option){option.checked=option.value===identity});
  syncTheme();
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
  setPalette(e.target.value);
  try{localStorage.setItem("xy-home-palette",root.dataset.palette)}catch(e){}
 });
 document.addEventListener("click",function(e){
  if(!palettePanel.hidden&&!palettePanel.contains(e.target)&&!paletteToggle.contains(e.target))closePalette(false);
 });
 document.addEventListener("keydown",function(e){
  if(e.key==="Escape"&&!palettePanel.hidden){e.preventDefault();closePalette(true)}
 });
 function syncAccount(user){currentUser=user;var isAdmin=!!(user&&user.is_admin);$("admin-nav").hidden=!isAdmin;if(sidebarPages.has("admin"))sidebarPages.get("admin").hidden=!isAdmin;document.documentElement.dataset.role=user?(isAdmin?"admin":"user"):"guest";uploadsUI.sync(user,currentPage==="upload",cabinRouteParts(location.hash.slice(1))[1]);learningUI.sync(user,currentPage==="learning");if(currentPage==="admin"&&!isAdmin)location.hash="#welcome"}
 adminUI=createCabinAdmin(D,document,window,api,notify,motion,icon,transfers);
 if(currentUser&&api.isOnline())createCabinDaybook(api);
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
   category.group.querySelector(".category-count").textContent=String(category.group.querySelectorAll(".sidebar-resource").length);
   $("sidebar-count").textContent=String(--visibleResourceCount);
  }
 }
 var learningUI=createCabinLearning(document,window,api,function(source){if(authUI)authUI.open("login",source)},motion,T,downloadCatalogResource,updateCatalogResource,transfers,access);
 syncAccount(currentUser);
 var authUI=previewMode?null:createCabinAuth(D,document,window,function(){closeSidebar();downloads.close()},api,function(user){
  if(!user&&api.isOnline()){window.location.reload();return}
  syncAccount(user);notify(user?"已登录："+user.username:"已退出登录");
 },motion);
 window.addEventListener("cabin-session",function(){
  if(bootstrap&&bootstrap.user&&!api.getUser()){window.location.reload();return}
  syncAccount(previewMode?null:api.getUser());if(authUI)authUI.sync();
 });
 var cabinAudio=createCabinAudio(D,document,window,api.readRecording);
 document.addEventListener("click",function(event){var target=event.target;if(!target.closest("#audio-panel")&&!target.closest("#sound-toggle")){cabinAudio.interaction(event);if(target.closest("button,a,summary"))cabinAudio.click()}},true);
 function scrollProgress(){var max=document.documentElement.scrollHeight-innerHeight;$("reading-progress").style.width=(max>0?scrollY/max*100:0)+"%";$("back-top").hidden=scrollY<500}
 window.addEventListener("scroll",scrollProgress,{passive:true});$("back-top").addEventListener("click",function(){window.scrollTo({top:0})});
 if(previewMode)window.addEventListener('keydown',function(e){if(!e.defaultPrevented&&e.key==='Escape'&&!document.querySelector('dialog[open]'))window.parent.postMessage({type:'xycabin-preview-close'},location.origin)});
 const homeMotion=createCabinHomeMotion($("welcome-page"),document.querySelector(".top"),window);
 if(root.hasAttribute("data-cabin-arrival")){
  document.querySelector(".welcome-preview").addEventListener("animationend",function finishArrival(event){
   if(event.animationName!=="cabin-arrive")return;
   delete root.dataset.cabinArrival;
   this.removeEventListener("animationend",finishArrival);
  });
 }
 showRoute();scrollProgress();
 var entryURL=new URL(location.href);
 if(entryURL.searchParams.get("login")==="download"){
  entryURL.searchParams.delete("login");
  history.replaceState(history.state,"",entryURL.href);
  if(!currentUser)allowDownload($("login-open"));
 }
})();

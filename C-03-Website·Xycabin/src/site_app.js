(async function () {
 "use strict";
 var D=JSON.parse(document.getElementById("site-data").textContent), api=createCabinAPI(window), bootstrap=await api.bootstrap();
 if(bootstrap&&!bootstrap.user){window.location.reload();return}
 if(bootstrap)Object.keys(bootstrap.public).forEach(function(k){D[k]=bootstrap.public[k]});
 var previewMode=new URLSearchParams(location.search).get('preview')==='sidebar',motion=createCabinMotion(document,window);if(previewMode){document.documentElement.dataset.preview='sidebar';D.background.autoplay=false;D.background.play_on_first_interaction=false}var T=D.text,currentUser=previewMode?null:api.getUser(),adminUI;
 var $=function(id){return document.getElementById(id)}, resources=D.products.map(function(p){return Object.assign({category:"addins",summary:p.tagline},p)}).concat(D.catalog||[]);
 var categories=D.categories&&D.categories.length?D.categories:[{id:"addins",name:"WPS 加载项",icon:"▦",caption:"表格与文档的好搭档"},{id:"skills",name:"Skill 文件",icon:"✧",caption:"给 AI 的专业工作方法"},{id:"tools",name:"效率工具",icon:"⚡",caption:"让重复操作少一点"}];
 var categoryIndex=new Map(categories.map(function(category){return [category.id,category]})),
     categoryTabs={addins:T.nav_addins,skills:T.nav_skills,tools:T.nav_tools},
     nav=document.querySelector(".top .nav");
 var activeResource=resources[0], activeMode="overview", activeFeature=0, currentPage="", selectedProduct="word", selectedVersion=0, downloads, toastTimer;
 function node(tag,cls,text){var n=document.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n}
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
 (D.site.headline||[]).forEach(function(text,i){$("welcome-title").appendChild(node("span",i?"accent":"",text))});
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
 var sidebarLinks=[], sidebarCategories=new Map();
 var categoryNumber=0;
 function numberedLabel(text,index){
  var label=node("span","sidebar-caption"),number=node("span","sidebar-number num",String(index+1).padStart(2,"0"));
  number.setAttribute("aria-hidden","true");
  label.append(number,node("span","sidebar-caption-text",text));
  return label;
 }
 categories.forEach(function(category){
  var items=resources.filter(function(p){return p.category===category.id}), group=node("details","sidebar-category");
  if(!items.length&&!Object.hasOwn(categoryTabs,category.id))return;
  group.open=true;
  var summary=node("summary","category-title"), categoryIcon=node("span","category-icon"),
      categoryLink=link("",categoryRoute(category.id),"category-link"), name=categoryName(category);
  categoryIcon.appendChild(icon(category.icon||category.id,category.icon,true));
  categoryLink.append(categoryIcon,numberedLabel(name,categoryNumber++),node("span","category-count",String(items.length)));
  summary.append(categoryLink,node("span","chevron","›"));group.appendChild(summary);
  sidebarCategories.set(category.id,{group:group,link:categoryLink});
  items.forEach(function(p,resourceIndex){
   var entry=node("details","sidebar-resource");entry.dataset.resource=p.id;entry.open=p.id==="word";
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
  });$("resource-tree").appendChild(group);
 });
 $("sidebar-count").textContent=String(resources.length);
 var root=document.documentElement,sidebar=$("resource-sidebar"),sidebarBody=$("sidebar-body"),sidebarToggle=$("sidebar-toggle"),desktopToggle=$("desktop-sidebar-toggle"),
     sidebarScrim=$("sidebar-scrim"),sidebarResizer=$("sidebar-resizer"),desktopSidebar=window.matchMedia("(min-width: 1081px)"),
     sidebarPrefs=saved("xy-sidebar-preferences",{}),sidebarWidth=Number.isFinite(sidebarPrefs.width)?sidebarPrefs.width:null,
     sidebarCollapsed=sidebarPrefs.collapsed===true,sidebarDrag=null;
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
 function saveSidebar(){store("xy-sidebar-preferences",{width:sidebarWidth,collapsed:sidebarCollapsed})}
 function syncSidebarToggle(){
  function update(control,expanded,label){
   control.setAttribute("aria-expanded",String(expanded));control.setAttribute("aria-label",label);control.title=label;
  }
  var drawerOpen=root.classList.contains("sidebar-open");
  sidebarBody.inert=desktopSidebar.matches?sidebarCollapsed:!drawerOpen;
  update(sidebarToggle,drawerOpen,drawerOpen?T.sidebar_collapse:T.sidebar_open);
  update(desktopToggle,!sidebarCollapsed,sidebarCollapsed?T.sidebar_expand:T.sidebar_collapse);
 }
 function closeSidebar(){root.classList.remove("sidebar-open");sidebarScrim.hidden=true;syncSidebarToggle()}
 function syncSidebarLayout(){syncSidebarWidth();closeSidebar()}
 root.classList.toggle("sidebar-collapsed",sidebarCollapsed);
 syncSidebarLayout();
 desktopToggle.addEventListener("click",function(){
  root.classList.add("sidebar-interacted");
  sidebarCollapsed=!sidebarCollapsed;root.classList.toggle("sidebar-collapsed",sidebarCollapsed);
  saveSidebar();
  syncSidebarToggle();
 });
 sidebarToggle.addEventListener("click",function(){
  sidebarScrim.hidden=!root.classList.toggle("sidebar-open");
  syncSidebarToggle();
 });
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

 function renderHeroStats(){
  $("hero-stats").replaceChildren();D.products.forEach(function(p){var s=node("div");s.append(node("strong","num",p.version),node("span","",p.name+T.hero_current_version));$("hero-stats").appendChild(s)});
  var count=node("div");count.append(node("strong","num",String(D.products.reduce(function(n,p){return n+p.guides.length},0))),node("span","",T.hero_guide_count));$("hero-stats").appendChild(count);
 }
 renderHeroStats();
 D.products.forEach(function(p){
  var card=node("article","product "+p.id), head=node("div","product-top");head.append(badge(p),node("span","host",p.host),node("span","ver num","v"+p.version));card.appendChild(head);
  card.append(node("h3","",p.name),node("p","tagline",p.tagline),node("p","purpose",p.purpose));
  var features=node("div","features");
  p.features.forEach(function(f,index){
   var i=(p.feature_guides||[])[index],item=link("",Number.isInteger(i)?route(p.id,"feature",i):route(p.id),"feature"),
       arrow=node("span","feature-arrow","↗");
   arrow.setAttribute("aria-hidden","true");
   item.append(node("span","feature-label",f),arrow);
   features.appendChild(item);
  });
  card.appendChild(features);
  card.appendChild(link(T.learn_product+" ↗",route(p.id),"product-link"));$("product-cards").appendChild(card);
 });
 var roster=$("team-members");
 (D.team_members||[]).forEach(function(member){
  var card=node("article","team-member"), portrait=node("div","team-portrait");
  if(member.photo){
   var photo=node("img");photo.src=member.photo;photo.alt="";photo.width=80;photo.height=80;photo.loading="lazy";
   portrait.append(photo);
  }
  portrait.setAttribute("aria-hidden","true");
  var signature=node("blockquote","team-signature",member.signature||"—");
  signature.setAttribute("aria-label",T.team_signature);
  var details=node("dl","team-details");
  [["team_responsibility","responsibility"],["team_school","school"]].forEach(function(field){
   details.append(node("dt","",T[field[0]]),node("dd","",member[field[1]]||"—"));
  });
  card.append(portrait,node("h2","",member.name),signature,details);
  roster.append(card);
 });
 D.workflow.forEach(function(s,i){var item=node("article","step");item.append(node("span","step-no num",String(i+1).padStart(2,"0")),node("h3","",s.title),node("p","",s.text));$("workflow-steps").appendChild(item)});
 D.future.forEach(function(s,i){var item=node("article","plan");item.append(node("span","plan-no num","0"+(i+1)),node("h3","",s.title),node("p","",s.text));$("future-items").appendChild(item)});
 $("footer-versions").textContent=D.products.map(function(p){return p.name+" "+p.version}).join(" / ");

 var versionsSection=$("versions");
 function renderVersions(product,animate){
  $("version-lanes").replaceChildren();
  var lane=node("div","lane "+product.id), title=node("div","lane-top");title.append(badge(product),node("strong","",product.name),node("span","",product.versions.length+T.version_iterations));lane.appendChild(title);
  var track=node("div","version-track");track.setAttribute("role","group");track.setAttribute("aria-label",product.name+" 历史版本");
  function chooseVersion(index){
   selectedVersion=index;renderVersions(product,true);
   var current=$("version-lanes").querySelectorAll(".version-node")[index];
   current.focus({preventScroll:true});
   current.scrollIntoView({block:"nearest",inline:"nearest"});
  }
  product.versions.forEach(function(v,i){var b=button("", "version-node",function(){chooseVersion(i)});b.setAttribute("aria-pressed",String(i===selectedVersion));b.append(node("span","version-point"),node("strong","num",v.version),node("small","",i===0?T.version_current:T.version_history));b.classList.toggle("active",i===selectedVersion);b.addEventListener("keydown",function(e){if(e.key==="ArrowRight"||e.key==="ArrowLeft"){e.preventDefault();chooseVersion((i+(e.key==="ArrowRight"?1:-1)+product.versions.length)%product.versions.length)}});track.appendChild(b)});lane.appendChild(track);$("version-lanes").appendChild(lane);
  var v=product.versions[selectedVersion], box=node("div","release-body");box.append(node("div","eyebrow",selectedVersion===0?"LATEST RELEASE":"RELEASE NOTES"),node("h3","num",product.name+" · "+v.version));var list=node("ol","release-list");v.summary.split(/；(?=\d+\.\s)/).forEach(function(s){list.appendChild(node("li","",s.replace(/^\d+\.\s*/,"")))});box.appendChild(list);$("timeline").replaceChildren(box);
  if(animate)motion.enter(box);
 }
 function allowDownload(source){
  if(currentUser)return true;
  notify(T.download_login_required);
  if(authUI)authUI.open("login",source,T.download_login_required);
  return false;
 }
 downloads=createCabinDownloads(D,document,window,function(){return selectedProduct},notify,allowDownload);
 document.querySelector(".welcome-primary").addEventListener("click",function(event){
  if(!allowDownload(event.currentTarget))event.preventDefault();
 });
 function downloadInstaller(identity,source){
  selectedProduct=identity;downloads.render();downloads.confirm(source);
 }
 function resourceDownload(href,label,style){
  style=style||"button btn primary";
  if(!href)return button(label,style,function(event){if(allowDownload(event.currentTarget))notify(T.download_unconfigured)});
  var control=link(label,href,style);
  control.target="_blank";control.rel="noopener noreferrer";
  control.addEventListener("click",function(event){if(!allowDownload(event.currentTarget))event.preventDefault()});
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
    title.appendChild(node("h4","",name));
    card.append(title,node("p","",summary));
    var actions=node("div","welcome-card-actions"),control;
    if(!entry.download_url&&p&&(p.id==="word"||p.id==="excel")){
     control=button(T.home_download_button,"button btn primary",function(event){downloadInstaller(p.id,event.currentTarget)});
    }else{
     control=resourceDownload(entry.download_url||(p?p.download_url:""),T.home_download_button);
    }
    control.setAttribute("aria-label","下载 "+name);
    actions.appendChild(control);
    if(p)actions.appendChild(link("使用指南",route(p.id),"text-link"));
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
  if(p.id==="word"||p.id==="excel"){
   card.appendChild(button("选择下载方式 ↗","button btn primary installer-download-button",function(event){downloadInstaller(p.id,event.currentTarget)}));s.appendChild(card);
   var channels=node("div","download-channels");[["baidu",T.download_baidu],["quark",T.download_quark]].forEach(function(c){var url=(D.downloads[p.id]||{})[c[0]];if(url)channels.appendChild(resourceDownload(url,c[1]+" ↗","text-link"))});s.appendChild(channels);
   s.appendChild(node("p","article-note",T.guide_download_addin_note));
  }else{
   var href=p.download_url,
       label="下载 "+(p.category==="skills"?"Skill":"工具")+" ↓";
   s.appendChild(card);
   card.appendChild(resourceDownload(href,label));
   if(!href)return s;
   var address=node("p","download-address");address.append(node("span","","下载地址："),resourceDownload(href,href,"text-link"));s.appendChild(address);
   s.appendChild(node("p","article-note",p.uploaded?T.guide_download_uploaded_note:p.category==="skills"?T.guide_download_skill_note:T.guide_download_tools_note));
  }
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
   renderMedia(gallery,media);
   tutorial.append(gallery);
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
  renderBreadcrumb($("category-breadcrumb"),category);
  $("category-heading").replaceChildren(icon(category.icon||id),node("span","",categoryName(category)));
  $("category-caption").textContent=category.caption||"";
  $("category-caption").hidden=!category.caption;
  list.replaceChildren();
  items.filter(function(p){return !showProjects||!D.products.some(function(project){return project.id===p.id})}).forEach(function(p){
   var card=node("article","category-resource"), heading=node("h2"), name=link(p.name,route(p.id),"text-link");
   heading.append(badge(p),name);
   card.append(heading,node("p","",p.summary||p.tagline||p.purpose),link(T.resource_download_address,route(p.id,"downloads"),"text-link"));
   list.appendChild(card);
  });
  if(!items.length)list.appendChild(node("p","empty-state",T.guide_no_resources));
  renderMedia($("category-media"),pageMedia[id]||[],T.media_title);
 }
 function renderGuide(){
  var p=activeResource, query=$("guide-search").value.trim().toLowerCase(), category=categoryIndex.get(p.category)||{id:p.category,name:categoryTabs[p.category]};
  renderBreadcrumb($("guide-breadcrumb"),category,p);
  $("resource-title").replaceChildren(badge(p),node("span","",p.name));$("resource-summary").textContent=p.summary||p.tagline||p.purpose;$("resource-version").textContent=p.version==="待补充"?T.guide_missing_version:"v"+p.version;
  $("guide-search").placeholder=T.guide_search.replace("{name}",p.name);$("clear-search").hidden=!query;
  var article=$("guide-content");article.replaceChildren();$("article-toc").replaceChildren();
  function append(s,title){article.appendChild(s);if(s.id)$("article-toc").appendChild(link(title||s.querySelector("h2").textContent,"#"+s.id))}
  function appendDownloads(){
   append(downloadCard(p));
   if(D.products.some(function(product){return product.id===p.id})&&p.versions.length){
    selectedProduct=p.id;
    append(versionsSection);
    versionsSection.hidden=false;
    renderVersions(p);
    downloads.render();
   }
  }
  if(query){
   var matched=p.guides.map(function(g,i){return {g:g,i:i}}).filter(function(item){return [item.g.title,item.g.summary,item.g.note].concat(item.g.steps).join(" ").toLowerCase().indexOf(query)>=0});var result=section("找到 "+matched.length+" 个相关功能","guide-matches");matched.forEach(function(item){result.appendChild(featureCard(p,item.g,item.i,true))});if(!matched.length)result.appendChild(node("p","empty-state",T.guide_no_results));append(result,T.guide_search_results);motion.enter(result);
  }else if(activeMode==="downloads"){
   appendDownloads();var s=section(T.guide_start,"resource-start");s.append(node("p","",p.guides[0].summary),link("阅读："+p.guides[0].title+" →",route(p.id,"feature",0),"text-link"));append(s);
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
 var movedSections={products:"addins/projects",versions:"guide/word/downloads/versions",workflow:"team/workflow",future:"team/future"};
 function welcomeAnchor(hash){
  var section=hash.startsWith("welcome/")?hash.slice("welcome/".length):hash;
  return Object.hasOwn(welcomeAnchors,section)?$(welcomeAnchors[section]):null;
 }
 function syncNavigation(page,category){
  var activeTab=category?(Object.hasOwn(categoryTabs,category)?category:null):page;
  nav.querySelectorAll("[data-page]").forEach(function(a){
   var active=a.dataset.page===activeTab;
   a.classList.toggle("active",active);
   if(active)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current");
  });
  sidebarCategories.forEach(function(entry,id){
   if(id===category){
    entry.group.open=true;
    entry.link.setAttribute("aria-current",page==="category"?"page":"location");
   }else entry.link.removeAttribute("aria-current");
  });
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
 function renderRoute(){
  var hash=location.hash.slice(1), oldPage=currentPage;
  if(sectionAnchors.indexOf(hash)>=0){var target=$(hash);if(target)target.scrollIntoView({block:"start"});return}
  var legacy=hash.startsWith("welcome/")?hash.slice("welcome/".length):hash,
      parts=(Object.hasOwn(movedSections,legacy)?movedSections[legacy]:hash).split("/");
  var page=parts[0]==="guide"&&!parts[1]?"addins":parts[0],
      category=Object.hasOwn(categoryTabs,page)?page:page==="category"&&categoryIndex.has(parts[1])?parts[1]:null;
  var pages=["guide","feedback","upload","learning","team"];
  currentPage=page==="admin"&&currentUser&&currentUser.is_admin?"admin":pages.includes(page)?page:category?"category":"welcome";
  var welcome=currentPage==="welcome";
  document.querySelectorAll("[data-view]").forEach(function(n){n.hidden=n.dataset.view!==currentPage});
  if(welcome&&oldPage!=="welcome")renderWelcomeDownloads();
  if(currentPage==="admin"&&adminUI)adminUI.show(parts[1]||"users",parts[2]);
  if(currentPage==="upload")uploadsUI.sync(currentUser,true);
  learningUI.sync(currentUser,currentPage==="learning",currentPage==="learning"?(parts[1]||""):"");
  if(currentPage==="guide"){
   activeResource=resources.find(function(p){return p.id===parts[1]})||resources[0];category=activeResource.category;activeMode=["overview","downloads","feature"].indexOf(parts[2])>=0?parts[2]:"overview";activeFeature=/^\d+$/.test(parts[3]||"")?Number(parts[3]):0;if(activeFeature>=activeResource.guides.length)activeFeature=0;selectedVersion=0;$("guide-search").value="";renderGuide();
  }else sidebarLinks.forEach(function(a){a.classList.remove("active");a.removeAttribute("aria-current")});
  if(currentPage==="category")renderCategory(category);
  syncNavigation(currentPage,category);
  var pageTitles={welcome:T.nav_welcome,feedback:T.nav_feedback,upload:T.nav_upload,learning:T.nav_learning,team:T.nav_team,admin:T.admin_page};
  document.title=(currentPage==="guide"?activeResource.name+" · "+T.nav_guide:currentPage==="category"?$("category-heading").textContent:pageTitles[currentPage])+" · "+D.site.title;
  closeSidebar();if(downloads)downloads.close();
  var anchor=welcome?welcomeAnchor(hash):null;
  if(currentPage==="category"&&category==="addins"&&parts[1]==="projects")anchor=$("products");
  if(currentPage==="guide"&&activeMode==="downloads"&&parts[3]==="versions")anchor=$("versions");
  if(currentPage==="team"&&["workflow","future"].includes(parts[1]))anchor=$(parts[1]);
  if(welcome)requestAnimationFrame(drawDemo);
  if(oldPage!==currentPage||!document.documentElement.dataset.page)document.documentElement.dataset.page=currentPage;
  if(anchor)anchor.scrollIntoView({block:"start"});else window.scrollTo({top:0,behavior:"instant"});
 }
 var firstRoute=true;
 function showRoute(){
  var hash=location.hash.slice(1),main=$("main");
  if(firstRoute){firstRoute=false;renderRoute();if(currentPage!=="admin")motion.enter(main);return}
  if(sectionAnchors.indexOf(hash)>=0){renderRoute();return}
  if(currentPage==="welcome"&&(hash==="welcome"||hash==="home"||hash==="top"||welcomeAnchor(hash))){motion.cancel(main);renderRoute();return}
  if(currentPage==="admin"&&(hash==="admin"||hash.startsWith("admin/"))){motion.cancel(main);renderRoute();return}
  motion.change(main,renderRoute);
 }
 window.addEventListener("hashchange",showRoute);
 document.addEventListener("click",function(e){var a=e.target.closest("a[href]"),page=location.hash.slice(1).split("/")[0];if(a&&a.getAttribute("href")===location.hash&&(Object.hasOwn(categoryTabs,page)||["home","guide","category","feedback","admin","welcome","upload","learning","team"].includes(page))){e.preventDefault();showRoute()}});
 // Article anchors do not replace the resource route, so copying a URL retains its context.
 $("article-toc").addEventListener("click",function(e){var a=e.target.closest("a");if(a){e.preventDefault();var s=$(a.hash.slice(1));if(s)s.scrollIntoView({block:"start"})}});

 var searchItems=[];resources.forEach(function(p){var category=categoryIndex.get(p.category);searchItems.push({title:p.name,detail:p.summary||p.tagline,scope:category?categoryName(category):"",href:route(p.id),p:p});searchItems.push({title:"下载 "+p.name,detail:p.filename||"安装包与网盘地址",scope:T.resource_download_address,href:route(p.id,"downloads"),p:p});p.guides.forEach(function(g,i){searchItems.push({title:g.title,detail:g.summary,scope:p.name,keywords:g.steps.join(" ")+g.note,href:route(p.id,"feature",i),p:p})})});
 var searchSelection=0;
 function selectSearch(index){var list=$("search-results").querySelectorAll("button");if(!list.length)return;searchSelection=(index+list.length)%list.length;list.forEach(function(b,i){b.classList.toggle("active",i===searchSelection)});list[searchSelection].scrollIntoView({block:"nearest"})}
 function search(){var query=$("site-search").value.trim().toLowerCase(), words=query.split(/\s+/).filter(Boolean), matches=searchItems.filter(function(r){var content=[r.title,r.detail,r.scope,r.keywords].join(" ").toLowerCase();return words.every(function(w){return content.indexOf(w)>=0})}).slice(0,30);$("search-results").replaceChildren();searchSelection=0;
  $("search-results").appendChild(node("div","search-label",query?"找到 "+matches.length+" 条结果":"资源与操作指南"));matches.forEach(function(r){var b=button("","search-result",function(){$("search-dialog").close();if(location.hash===r.href)showRoute();else location.hash=r.href});var text=node("span","result-content");text.append(node("small","",r.scope),node("strong","",r.title),node("span","",r.detail));b.append(badge(r.p),text,node("span","result-arrow","↵"));$("search-results").appendChild(b)});if(!matches.length)$("search-results").appendChild(node("p","empty-state","没有找到结果，试试“追踪”“PPT”或“下载”。"));selectSearch(0);
 }
 function openSearch(){$("search-dialog").showModal();$("site-search").value="";search();$("site-search").focus()}
 $("search-open").addEventListener("click",openSearch);$("search-close").addEventListener("click",function(){$("search-dialog").close()});$("site-search").addEventListener("input",function(){search();motion.enter($("search-results"))});
 $("search-dialog").addEventListener("click",function(e){if(e.target===this)this.close()});
 $("search-dialog").addEventListener("keydown",function(e){
  if(e.key==="Escape"){e.preventDefault();e.stopPropagation();this.close()}
 });
 document.addEventListener("keydown",function(e){if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==="k"){e.preventDefault();if(!$("search-dialog").open)openSearch()}else if($("search-dialog").open){if(e.key==="ArrowDown"||e.key==="ArrowUp"){e.preventDefault();selectSearch(searchSelection+(e.key==="ArrowDown"?1:-1))}else if(e.key==="Enter"&&e.target===$("site-search")){e.preventDefault();var b=$("search-results").querySelectorAll("button")[searchSelection];if(b)b.click()}}});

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
 function drawDemo(){
  if(currentPage!=="welcome")return;var stage=$("demo-stage"), bounds=stage.getBoundingClientRect();if(!bounds.width)return;var svg=$("demo-overlay");svg.setAttribute("viewBox","0 0 "+bounds.width+" "+bounds.height);
  function point(id,x,y){var r=$(id).getBoundingClientRect();return {x:r.left-bounds.left+r.width*x,y:r.top-bounds.top+r.height*y}}
  var a=point("demo-b2",.09,.5),b=point("demo-b3",.09,.5),c=point("demo-b4",.12,.5),start=point("demo-b4",.92,.9),end=point("demo-doc-profit",.5,.1);
  $("trace-lines").style.opacity=traceEnabled&&$("demo-ref").textContent==="B4"?"1":"0";$("link-lines").style.opacity=linkEnabled?"1":"0";
  $("trace-one").setAttribute("d","M"+a.x+","+a.y+" Q"+(a.x-25)+","+c.y+" "+c.x+","+c.y);$("trace-two").setAttribute("d","M"+b.x+","+b.y+" Q"+(b.x-15)+","+c.y+" "+c.x+","+c.y);
  [["trace-origin-one",a],["trace-origin-two",b],["link-start",start],["link-end",end]].forEach(function(item){$(item[0]).setAttribute("cx",item[1].x);$(item[0]).setAttribute("cy",item[1].y);$(item[0]).setAttribute("r",item[0].indexOf("link")===0?4:3)});
  $("trace-tip").setAttribute("d","M"+c.x+","+c.y+" l-8,-5 v10 z");$("doc-link").setAttribute("d","M"+start.x+","+start.y+" C"+start.x+","+(start.y+55)+" "+end.x+","+(end.y-60)+" "+end.x+","+end.y);
 }
 if(window.ResizeObserver)new ResizeObserver(function(){requestAnimationFrame(drawDemo)}).observe($("demo-stage"));
 desktopSidebar.addEventListener("change",syncSidebarLayout);
 window.addEventListener("resize",function(){syncSidebarWidth();revealActiveNav();drawDemo()});

 resources.forEach(function(p){var option=node("option","",p.name);option.value=p.id;$("feedback-resource").appendChild(option)});
 function feedbackText(){
  var p=resources.find(function(r){return r.id===$("feedback-resource").value}),
      values={resource:p.name,version:p.version,kind:$("feedback-kind").value,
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
      mail=link(T.feedback_mail+" ↗",(D.feedback.webmail_urls||{})[address.split("@")[1]]||"mailto:"+address+"?subject="+encodeURIComponent(D.feedback.subject),"text-link");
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
  $("theme-toggle").replaceChildren(icon("theme",dark?"☀":"☾"));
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
 function syncAccount(user){currentUser=user;$("admin-nav").hidden=!(user&&user.is_admin);document.documentElement.dataset.role=user?(user.is_admin?"admin":"user"):"guest";uploadsUI.sync(user,currentPage==="upload");learningUI.sync(user,currentPage==="learning");if(currentPage==="admin"&&!(user&&user.is_admin))location.hash="#welcome"}
 adminUI=createCabinAdmin(D,document,window,api,notify,motion,icon);
 var uploadsUI=createCabinUploads(document,window,api,function(source){if(authUI)authUI.open("login",source)},categoryName,T);
 var learningUI=createCabinLearning(document,window,api,function(source){if(authUI)authUI.open("login",source)},motion,T);
 syncAccount(currentUser);
 var authUI=previewMode?null:createCabinAuth(D,document,window,function(){closeSidebar();downloads.close()},api,function(user){
  if(!user&&api.isOnline()){window.location.reload();return}
  syncAccount(user);notify(user?"已登录："+user.username:"已退出登录");
 },motion);
 window.addEventListener("cabin-session",function(){
  if(bootstrap&&bootstrap.user&&!api.getUser()){window.location.reload();return}
  syncAccount(previewMode?null:api.getUser());if(authUI)authUI.sync();
 });
 var cabinAudio=createCabinAudio(D,document,window);
 document.addEventListener("click",function(event){var target=event.target;if(!target.closest("#audio-panel")&&!target.closest("#sound-toggle")){cabinAudio.interaction(event);if(target.closest("button,a,summary"))cabinAudio.click()}},true);
 function scrollProgress(){var max=document.documentElement.scrollHeight-innerHeight;$("reading-progress").style.width=(max>0?scrollY/max*100:0)+"%";$("back-top").hidden=scrollY<500}
 window.addEventListener("scroll",scrollProgress,{passive:true});$("back-top").addEventListener("click",function(){window.scrollTo({top:0})});
 if(previewMode)window.addEventListener('keydown',function(e){if(!e.defaultPrevented&&e.key==='Escape'&&!document.querySelector('dialog[open]'))window.parent.postMessage({type:'xycabin-preview-close'},location.origin)});
 showRoute();scrollProgress();
 var entryURL=new URL(location.href);
 if(entryURL.searchParams.get("login")==="download"){
  entryURL.searchParams.delete("login");
  history.replaceState(history.state,"",entryURL.href);
  if(!currentUser)allowDownload($("login-open"));
 }
})();

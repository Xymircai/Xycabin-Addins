// Mounted only in the signed-in daybook. All data and motion stay inside this dialog.
function openCabinFortune(api, dialog, body, today) {
 "use strict";
 const titles=["今日","本周","本月","人生"], lifeURL="/api/daybook/life/";
 const $=(q,el=body)=>el.querySelector(q);
 const esc=value=>String(value).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;").replaceAll("'","&#39;");
 const btn=(key,label,cls="",extra="")=>`<button type="button" class="${cls}" data-do="${esc(key)}" ${extra}>${label}</button>`;
 const art='<svg aria-hidden="true" viewBox="0 0 380 116" xmlns="http://www.w3.org/2000/svg"><circle cx="280" cy="33" r="31" fill="#ffe4bb" opacity=".12"/><circle cx="280" cy="33" r="21" fill="#ffe8bd"/><g fill="#fff5cf"><circle cx="143" cy="31" r="1"/><circle cx="223" cy="39" r="1.3"/><circle cx="170" cy="52" r="1.2"/><circle cx="341" cy="23" r="1"/><circle cx="316" cy="39" r="1.2"/><path d="m200 12 1.6 5 5 1.5-5 1.4-1.6 5-1.4-5-5-1.4 5-1.5ZM364 38l1 3 3 1-3 1-1 3-1-3-3-1 3-1Z"/></g><path d="M0 86 105 42 145 65 200 37 240 62 256 54 275 65 319 48 380 63V110H0Z" fill="#726599"/><path d="m30 87 110-19 41-14 49 21 35-11 25 7 56-16 34 10v45H0Z" fill="#484378"/><path d="M0 77H380V116H0Z" fill="#534b84"/><path d="M248 81h62m-46 5h38m-54 5h44m-30 6h34m-19 8h34" stroke="#f6ccaa" opacity=".7" fill="none" stroke-linecap="round" stroke-width="1.5"/><path d="m0 83 180 2q37 14 94 23l49-25 57-3v36H0Z" fill="#262952"/><g fill="#1d2247"><path d="M298 87v-19l26-20 25 20v19Zm-6-19 32-25 32 25ZM335 53V42h6v17Z"/><path d="m370 26-12 31h6l-13 18h15v15h6V75h13l-10-18h5ZM282 49l-6 16h3l-6 12h8v8h3v-8h8l-7-12h4Z"/></g><g fill="#ffda92"><path d="M303 69h12v10h-12Zm18 0h7v16h-7Zm12 0h10v10h-10Zm-12-13h6v6h-6Z"/></g><path d="M309 68v12m29-12v12M301 74h15m16 0h12" stroke="#724b65"/><path d="m324 86-31 13 14 1-39 16h19l32-17-14-2 23-11Z" fill="#bd91a1"/></svg>';
 const banner=(line,title)=>`<div class="day-banner ft-sky">${art}<small>${esc(line)}</small><b>${esc(title)}</b></div>`;
 let tab=0,seq=0,screen,period,point,seal=-1,stamp="",catalog,route=null,page=0,archive=false,compare=null;
 let draft={mode:"normal",wishes:[],note:""},creating=false,selected=null,waiting=false;
 const token=()=>Array.from(crypto.getRandomValues(new Uint8Array(16)),v=>v.toString(16).padStart(2,"0")).join("");
 const stampNow=()=>new Date().toDateString()+"/"+new Date().getTimezoneOffset();
 const zone=()=>-new Date().getTimezoneOffset();
 const clock=new AbortController();
 const nav=titles.map((title,i)=>btn("tab:"+i,title,"",`role="tab" id="ft-t${i}" aria-controls="ft-pane"`)).join("");
 $("#day-title",dialog).textContent="今日小站 · 运势";
 body.innerHTML=`<div class="ft-tabs" role="tablist" aria-label="运势周期">${nav}</div><div class="ft-status" role="status"></div><div id="ft-pane" role="tabpanel"></div><div class="ft-foot">✧　趣味参考　·　故事由你的选择书写</div>`;
 const pane=$("#ft-pane"),status=$(".ft-status"),tabs=$(".ft-tabs");
 const live=()=>dialog.open&&body.isConnected;
 const message=text=>{status.textContent=text};
 function cleanup(){
  clock.abort();clearInterval(check);
  ++seq;
 }
 const check=setInterval(refresh,30000);
 dialog.addEventListener("close",cleanup,{once:true});
 document.addEventListener("visibilitychange",refresh,{signal:clock.signal});
 function refresh(){
  if(!live()||document.hidden||waiting)return;
  if(tab===3){
   if(arguments.length&&!creating&&!compare&&!archive&&selected===null)loadLife(route?.id);
  }else if((stampNow()!==stamp||arguments.length&&tab!==0)&&!$("form",pane))switchTab(tab);
 }
 function focusKey(key){
  const element=$('[data-do="'+key+'"]');
  if(element)element.focus({preventScroll:true});
 }
 function replace(html,focus){
  const prior=document.activeElement?.dataset.do;
  screen.innerHTML=html;
  if(focus||prior)focusKey(focus||prior);
 }
 async function load(work,done,retry){
  const ticket=++seq;
  waiting=true;message("正在读取…");pane.setAttribute("aria-busy","true");
  try{
   const v=await work();
   if(ticket!==seq||!live())return;
   message(""); done(v);
  }catch(e){
   if(ticket!==seq||!live())return;
   message((retry?"尚未同步 · ":"")+e.message+" ");
   const again=document.createElement("button");
   again.type="button";again.textContent="重试";again.onclick=retry||(()=>switchTab(tab));status.append(again);
   if(tab===3){
    const back=document.createElement("button");back.type="button";back.textContent="返回档案馆";
    back.onclick=()=>switchTab(3);status.append(back);
   }
  }finally{
   if(ticket===seq){waiting=false;pane.removeAttribute("aria-busy")}
  }
 }
 function switchTab(next,settings){
  const dir=next<tab?-1:1;
  ++seq;tab=next;waiting=false;message("");stamp=stampNow();seal=-1;
  pane.removeAttribute("aria-busy");
  pane.setAttribute("aria-labelledby","ft-t"+tab);
  tabs.style.setProperty("--ft-tab",tab);
  Array.from(tabs.children).forEach((b,i)=>{b.tabIndex=i===tab?0:-1;b.setAttribute("aria-selected",String(i===tab))});
  screen=document.createElement("div");screen.className="ft-in";screen.style.setProperty("--ft-dir",dir);
  pane.replaceChildren(screen);pane.scrollTop=0;
  if(tab===0)today(screen,settings);
  else if(tab===3){page=0;archive=false;creating=false;compare=null;selected=null;route=null;loadLife()}
  else loadPeriod();
 }
 tabs.onkeydown=e=>{
  const n={ArrowLeft:(tab+3)%4,ArrowRight:(tab+1)%4,Home:0,End:3}[e.key];
  if(n!==undefined){e.preventDefault();switchTab(n);tabs.children[n].focus()}
 };
 function loadPeriod(personal){
  const name=tab===1?"week":"month";
  const url="/api/daybook/period/?period="+name+"&offset="+zone();
  const options=personal===undefined?{}:{method:"POST",data:{personal}};
  load(()=>api.request(url,options),v=>{
   period=v;point=v.current;seal=-1;renderPeriod();
  },personal===undefined?null:()=>loadPeriod(personal));
 }
 function renderPeriod(){
  const p=period,pts=p.points,c=pts[point],s=p.signs[seal];
  const xy=pts.map((v,i)=>[(i+.5)*100/pts.length,100-(v.score-55)*2]);
  const path=xy.map(pt=>pt.join(",")).join(" ");
  const graph=`<div class="ft-graph"><svg viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true"><defs><linearGradient id="ft-glow" x2="0" y2="1"><stop stop-color="currentColor" stop-opacity=".32"/><stop offset="1" stop-color="currentColor" stop-opacity="0"/></linearGradient></defs>
    <polygon points="${xy[0][0]},100 ${path} ${xy[xy.length-1][0]},100" fill="url(#ft-glow)"/>
    <polyline points="${path}" vector-effect="non-scaling-stroke" stroke="currentColor" stroke-width="2.5" stroke-linejoin="round" fill="none"/></svg>
    ${pts.map((v,i)=>btn("point:"+i,`<span style="top:${xy[i][1]*82/119}%">${v.score}</span><b>${esc(v.label)}</b>`,"",`aria-pressed="${point===i}"`)).join("")}</div>`;
  const signs=p.signs.map((v,i)=>btn("seal:"+i,`<span aria-hidden="true">${["✦","◇","♡","◎","❋","✧"][i]}</span>${esc(v.name)}签`,"",`aria-pressed="${i===seal}"`)).join("");
  const on=p.personal;
  replace(banner(p.start+" — "+p.end+"　·　"+(on?"个人解读":"通用解读"),p.title)+
   `<div class="ft-grid"><section class="ft-focus"><div class="ft-row"><h3>${titles[tab]}运势</h3><em>✦ ${tab===1?"幸运日":"高光时段"} · ${esc(p.best)}</em></div><p>${esc(p.intro)}</p>${graph}
    <div class="ft-tip" aria-live="polite"><strong>${esc(c.label)}　${c.start.slice(5)}${c.start!==c.end?" ～ "+c.end.slice(5):""}</strong><p>${esc(c.action)}</p></div></section>
    <aside class="ft-aside"><h3>${titles[tab]}主题签</h3><div class="ft-signs">${signs}</div>
    <div class="ft-tip ${s?"ft-flip":""}" aria-live="polite">${s?`<strong>${esc(s.name)} · ${esc(s.title)}</strong><p>${esc(s.text)}</p>`:"翻开一张主题签，看看这段时间的小提示。"}</div></aside></div>
    <div class="ft-row ft-consent"><div><b>周运和月运个性化</b><small>${on?"已使用账号内的生日或八字，关闭后恢复通用解读。":"开启后使用已保存的生日或八字。随时可关闭，不影响人生故事。"}</small></div>
    ${btn("personal",on?"关闭个性化":p.configured?"开启个性化":"先填写资料","",`aria-pressed="${on}"`)}</div>`);
 }
 function loadLife(id){
  load(async()=>{
   const list=await api.request(lifeURL+"?page="+page);
   const key=id||(!archive&&!creating&&list.routes[0]?.id);
   const current=key?await api.request(lifeURL+"?id="+key):null;
   return {list,current};
  },v=>{
   catalog=v.list;page=catalog.page;route=v.current;
   if(!route&&!archive)creating=true;
   renderLife();
  });
 }
 function submit(data,del=false){
  if(!del&&!data.token)data.token=token();
  load(()=>api.request(lifeURL,{method:del?"DELETE":"POST",data}),v=>{
   selected=null;compare=null;creating=false;page=0;
   if(del){archive=true;route=null;loadLife();return}
   if(data.op==="start")draft={mode:"normal",wishes:[],note:""};
   archive=false;route=v;
   const siblings=catalog.routes.filter(r=>r.id!==v.id);
   catalog={...catalog,count:catalog.count+Number(siblings.length===catalog.routes.length&&
     (data.op==="start"||data.index<v.count-1||data.id!==v.id)),routes:[v,...siblings].slice(0,6)};
   renderLife("next");
   // Keep the route sidebar current without blocking the next choice.
   const version=seq;
   api.request(lifeURL).then(list=>{
    if(live()&&version===seq&&!creating&&!archive&&!compare){
     catalog=list;const old=$(".ft-shelf");
     if(old)old.innerHTML=shelf();
    }
   }).catch(()=>{});
  },()=>submit(data,del));
 }
 function form(){
  const modes=Object.entries(catalog.modes).map(([key,[title,n,minutes]])=>btn("mode:"+key,
    `<b>${esc(title)}</b><small>${n} 次 · ${minutes} 分钟</small>`,"",`aria-pressed="${draft.mode===key}"`)).join("");
  const wishes=catalog.wishes.map((name,i)=>{
   const rank=draft.wishes.indexOf(i);
   return btn("wish:"+i,(rank<0?"＋ ":rank+1+" · ")+esc(name),"",`aria-pressed="${rank>=0}"`);
  }).join("");
  const order=draft.wishes.map((w,i)=>`<div class="ft-rank"><b>${i+1}　${esc(catalog.wishes[w])}</b>${btn("up:"+i,"↑","",`aria-label="上移${esc(catalog.wishes[w])}" ${i?"":"disabled"}`)}${btn("down:"+i,"↓","",`aria-label="下移${esc(catalog.wishes[w])}" ${i===draft.wishes.length-1?"disabled":""}`)}</div>`).join("");
  return banner("人生旅程　 /　写下开篇","这一次，想怎样生活？")+`<div class="ft-modes">${modes}</div>
   <div class="ft-grid"><section class="ft-focus"><div class="ft-row"><h3>挑选心愿</h3><small>可多选，再点取消</small></div><div class="ft-wishes">${wishes}</div>
    <label for="ft-note">给未来的自己 <small>选填 · 最多 300 字</small></label>
    <textarea id="ft-note" rows="3" maxlength="300" placeholder="愿我走过很多地方，也总有时间回家吃饭。">${esc(draft.note)}</textarea>
    <small>寄语仅保存在个人档案和未来来信中，不参与剧情判断。</small></section>
    <aside class="ft-aside"><h3>我的心愿顺序</h3><p>排在前面的心愿，会让你更早遇见相关机会。最终走向由你决定。</p>
    <div>${order||'<small>先选一个喜欢的方向</small>'}</div>
    ${btn("start","开启"+esc(catalog.modes[draft.mode][0])+"　→","ft-primary",order?"":"disabled")}
    ${btn("archive","平行人生档案馆 · "+catalog.count)}</aside></div>`;
 }
 function name(r){return r.title||r.track+" · "+r.count+"/"+r.total}
 function shelf(){
  const cards=catalog.routes.map(r=>btn("view:"+r.id,`<b>${esc(name(r))}</b><small>${esc(catalog.modes[r.mode][0])}　${new Date(r.updated).toLocaleString("zh-CN")}</small>`,"ft-entry",`aria-pressed="${r.id===route?.id}"`));
  return `<div class="ft-row"><h3>平行人生档案馆</h3><small>${catalog.count} 段</small></div>
   ${(archive?cards:cards.slice(0,3)).join("")||"<p>这里将收藏你走过的路。</p>"}
   ${archive?`<div class="ft-row">${btn("prev","上一页","",page?"":"disabled")}${page+1} / ${Math.max(1,Math.ceil(catalog.count/6))}${btn("more","下一页","",catalog.count>(page+1)*6?"":"disabled")}</div>`:btn("archive","全部路线与对比　→")}
   ${btn("new","＋ 开启新人生")}`;
 }
 function history(r,from=0,review=false){
  return r.steps.slice(from).map((v,i)=>`<div class="ft-past"><div><small>${from+i+1} · ${esc(v.title)}</small><b>${esc(v.picked)}</b></div>${review?btn("rewind:"+(from+i),"回看"):""}</div>`).join("");
 }
 function metrics(r){
  return `<div class="ft-scores">${r.scores.map((v,i)=>`<div><small>${esc(catalog.traits[i])}</small> <b>${v}</b><div class="ft-bar"><i style="width:${100*v/Math.max(1,r.count*2)}%"></i></div></div>`).join("")}</div>`;
 }
 function compareView(){
  const n=route.steps.findIndex((v,i)=>v.key!==compare.steps[i]?.key||v.picked!==compare.steps[i]?.picked);
  const first=n<0?Math.min(route.count,compare.count):n;
  const columns=[route,compare].map((r,k)=>`<section class="ft-aside"><small>路线 ${k?"乙":"甲"}　${esc(catalog.modes[r.mode][0])}</small>
   <h3>${esc(name(r))}</h3><p>${esc(r.wishes.map(i=>catalog.wishes[i]).join(" · "))}</p>
   <p>${esc(r.end?.text||"仍在旅途中")}</p>${metrics(r)}
   ${btn("view:"+r.id,"进入这条路线")}${history(r,first)}</section>`).join("");
  return banner("平行人生 · 对比",route.count===compare.count&&n<0?"相同的选择":"第 "+(first+1)+" 次选择，路从这里分开")+
   btn("archive","← 返回档案馆")+`<div class="ft-grid ft-compare">${columns}</div>`;
 }
 function archiveView(){
  return banner("人生 · 私人档案","曾经走过的路")+
   `<div class="ft-grid ft-archive"><section class="ft-aside ft-shelf">${shelf()}${catalog.count?btn("clear","清空所有人生记录","ft-delete"):""}</section>
   <section class="ft-focus">${route?`<small>已选 · ${esc(catalog.modes[route.mode][0])}</small><h3>${esc(name(route))}</h3>
   <p>在列表里选择另一条路线进行对比，或继续这段旅程。</p>${btn("view:"+route.id,"继续查看已选路线","ft-primary")}${btn("unselect","取消选择")}`:
   `<h3>比较两段人生</h3><p>点击路线可回看、续玩或删除。进入任一路线后，点击「选一段人生对比」，再挑选另一条路线。</p>`}</section></div>`;
 }
 function walk(){
  const r=route, rewind=selected!==null,step=rewind?r.steps[selected]:r.now,index=rewind?selected:r.count;
  const done=!step;
  let scene;
  if(done){
   scene=`<h3>来自未来的你</h3><div class="ft-letter">${r.note?`<small>当初写下的寄语</small><blockquote>${esc(r.note)}</blockquote>`:""}
    <p>${esc(r.end.letter)}</p><div>—— 未来的我</div></div>${btn("new","再活一次","ft-primary")}`;
  }else{
   const choices=step.options.map((text,i)=>btn("pick:"+i,`<span>${esc(text)}${step.choice===i?" · 原选择":""}</span><i>↗</i>`,"ft-option")).join("");
   scene=`<div class="ft-row"><h3>${esc(step.title)}</h3><small>${rewind?"回看 · ":""}第 ${index+1} / ${r.total} 步</small></div>
    <div class="ft-bar"><i style="width:${100*(index+1)/r.total}%"></i></div>
    ${step.callback?`<div class="ft-tip">${esc(step.callback)}</div>`:""}
    <p class="ft-story">${esc(step.text)}</p>${choices}
    ${rewind?`<small>改选后会另存一条路线，原来的故事仍在。</small>${btn("resume","返回当前进度")}`:""}`;
  }
  return banner(catalog.modes[r.mode][0]+"　·　"+(done?"结局":step.chapter+" / "+step.track),done?r.end.title:r.track)+
   `<div class="ft-grid"><section class="ft-focus">${scene}
   <div class="ft-row"><small>✓ 已同步　·　${r.count} 次选择</small>${r.count&&!rewind?btn("rewind:"+(r.count-1),"↶ 回到上一步"):""}</div>
   </section><aside class="ft-aside"><small>我的心愿 · 优先顺序</small><b>${esc(r.wishes.map(i=>catalog.wishes[i]).join(" › "))}</b>
    ${metrics(r)}<div class="ft-shelf">${shelf()}</div></aside></div>
    <section class="ft-history"><div class="ft-row"><h3>旅程足迹</h3>${catalog.count>1?btn("pair","选一段人生对比"):""}</div>
    ${!done&&r.note?`<blockquote>${esc(r.note)}</blockquote>`:""}
    ${history(r,0,true)}${btn("delete","删除这条路线","ft-delete")}</section>`;
 }
 function renderLife(move){
  replace(creating?form():compare?compareView():archive?archiveView():walk());
  if(move){
   pane.scrollTop=0;
   if(!creating&&!archive&&!compare){
    const el=$(".ft-focus");
    el.tabIndex=-1;el.focus({preventScroll:true});
    if(el.animate&&!matchMedia("(prefers-reduced-motion:reduce)").matches)el.animate([{opacity:.35,transform:"translateX("+(move==="back"?-9:9)+"px)"},{opacity:1,transform:"none"}],{duration:220,easing:"ease-out"});
   }
  }
 }
 function list(clear=true){
  creating=false;archive=true;compare=null;selected=null;
  if(clear)route=null;
  pane.scrollTop=0;
  load(()=>api.request(lifeURL+"?page="+page),v=>{catalog=v;page=v.page;renderLife()});
 }
 body.addEventListener("input",e=>{if(e.target.id==="ft-note")draft.note=e.target.value});
 body.addEventListener("click",e=>{
  const button=e.target.closest("[data-do]");
  if(!button||button.disabled||!live())return;
  const [key,arg]=button.dataset.do.split(":"),i=Number(arg);
  if(key==="tab"){if(i!==tab)switchTab(i);return}
  if(waiting||e.detail>1&&["pick","start"].includes(key))return;
  if(tab===1||tab===2){
   if(key==="personal"){
    if(!period.configured){
     const back=tab;
     switchTab(0,{saved:()=>switchTab(back)});
    }else loadPeriod(!period.personal);
   }else if(key==="point"){point=i;renderPeriod()}
   else if(key==="seal"){seal=seal===i?-1:i;renderPeriod()}
   return;
  }
  if(tab!==3)return;
  const w=draft.wishes;
  if(key==="mode")draft.mode=arg;
  else if(key==="wish"){
   if(w.includes(i))w.splice(w.indexOf(i),1);else w.push(i);
  }else if(key==="up"||key==="down"){
   const j=i+(key==="up"?-1:1);[w[i],w[j]]=[w[j],w[i]];
  }else if(key==="start"){submit({op:"start",...draft,wishes:[...w]});return}
  else if(key==="new"){creating=true;archive=false;compare=null;selected=null;route=null;pane.scrollTop=0}
  else if(key==="archive"||key==="pair"){page=0;list(key!=="pair");return}
  else if(key==="unselect")route=null;
  else if(key==="prev"||key==="more"){page+=key==="prev"?-1:1;list(false);return}
  else if(key==="view"){
   if(archive&&route&&route.id!==arg){
    load(()=>api.request(lifeURL+"?id="+arg),r=>{compare=r;archive=false;renderLife("next")});
   }else{
    compare=null;selected=null;archive=false;pane.scrollTop=0;loadLife(arg);
   }
   return;
  }else if(key==="pick"){
   if(selected!==null&&route.steps[selected].choice===i){selected=null;renderLife("back");return}
   submit({op:"choose",id:route.id,index:selected??route.count,pick:i});return;
  }else if(key==="rewind"||key==="resume"){
   selected=key==="rewind"?i:null;renderLife("back");return;
  }else if(key==="delete"||key==="clear"){
   const all=key==="clear";
   if(confirm(all?"清空本账号全部人生路线、寄语和来信？此操作无法撤销。":"删除当前路线及其寄语和来信？其他路线仍会保留。"))submit(all?{all:true}:{id:route.id},true);
   return;
  }else return;
  renderLife();
 });
 switchTab(0);
}

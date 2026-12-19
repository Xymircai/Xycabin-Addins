function cabinVisitFilter(doc,T,initial,onFilter,searchAccounts) {
 "use strict";
 function label(text,control,accessibleOnly){
  var wrapper=doc.createElement("label"),caption=doc.createElement("span");
  caption.textContent=text;
  if(accessibleOnly)caption.className="sr";
  wrapper.append(caption,control);return wrapper;
 }
 var form=doc.createElement("form"),period=doc.createElement("select"),dates=doc.createElement("div"),
     start=doc.createElement("input"),end=doc.createElement("input"),submit=doc.createElement("button"),
     account=searchAccounts?doc.createElement("input"):null;
 var choices=[["day",T.visits_day],["week",T.visits_week],["month",T.visits_month],
              ["year",T.visits_year],["custom",T.visits_custom]];
 if(initial==="all")choices.unshift(["all",T.visits_all]);
 choices.forEach(function(item){
  var option=doc.createElement("option");
  option.value=item[0];option.textContent=item[1];period.append(option);
 });
 period.value=initial;
 form.className="visit-filter";
 dates.className="visit-filter-dates";
 start.type=end.type="date";
 start.required=end.required=true;
 submit.type="submit";submit.className="button";submit.textContent=account?T.visits_search:T.visits_apply;
 dates.append(label(T.visits_start,start),label(T.visits_end,end));
 form.append(label(T.visits_period,period,searchAccounts),dates);
 if(account){
  account.type="search";account.maxLength=150;account.autocomplete="off";
  account.placeholder=T.visits_account_hint;
  form.append(label(T.visits_account,account,true));
 }
 form.append(submit);
 var accountQuery="";
 function query(){
  var data=new URLSearchParams();
  if(period.value!=="all")data.set("period",period.value);
  if(period.value==="custom"){data.set("start",start.value);data.set("end",end.value)}
  if(accountQuery)data.set("account",accountQuery);
  return data;
 }
 function report(){
  var custom=period.value==="custom";
  dates.hidden=!custom;
  start.disabled=end.disabled=!custom;
  submit.hidden=!custom&&!account;
  if(!custom)onFilter();
 }
 period.addEventListener("change",report);
 form.addEventListener("submit",function(event){
  event.preventDefault();
  accountQuery=account?account.value.trim():"";
  onFilter();
 });
 dates.hidden=initial!=="custom";
 start.disabled=end.disabled=dates.hidden;
 submit.hidden=dates.hidden&&!account;
 return {element:form,query:query,setDates:function(from,to){
  if(!start.value)start.value=from;
  if(!end.value)end.value=to;
 }};
}

function createCabinVisits(doc,api,T){
 "use strict";
 var section=doc.getElementById("welcome-visits"),loaded=false,sequence=0;
 if(!section)return {show:function(){}};
 function node(tag,cls,text){
  var item=doc.createElement(tag);item.className=cls||"";
  if(text!==undefined)item.textContent=text;
  return item;
 }
 var heading=doc.getElementById("welcome-visits-heading"),status=doc.getElementById("welcome-visits-status"),
     result=doc.getElementById("welcome-visits-result"),filter=cabinVisitFilter(doc,T,"day",load);
 heading.after(filter.element);
 function drawLine(points,unit){
  var chart=node("div","visit-chart"),axis=node("div","visit-count-axis"),plot=node("div","visit-plot"),
      time=node("div","visit-time-axis"),hint=node("p","visit-selection",unit+" · "+T.visits_select_point),
      marker=node("span","visit-marker"),tooltip=node("div","visit-tooltip"),
      tooltipDate=node("span"),tooltipCount=node("strong"),last=points.length-1;
  var max=Math.max(1,...points.map(function(point){return point.count})),fraction=max/4,
      magnitude=10**Math.floor(Math.log10(fraction)),
      step=Math.max(1,[1,2,5,10].find(function(value){return value*magnitude>=fraction})*magnitude),
      ceiling=step*4;
  for(var tick=4;tick>=0;tick--)axis.append(node("span","num",(tick*step).toLocaleString("zh-CN")));
  axis.setAttribute("aria-hidden","true");time.setAttribute("aria-hidden","true");
  function x(index){return last?index/last:.5}
  function y(point){return 1-point.count/ceiling}
  function svg(tag,attributes){
   var element=doc.createElementNS("http://www.w3.org/2000/svg",tag);
   Object.entries(attributes).forEach(function(pair){element.setAttribute(pair[0],pair[1])});
   return element;
  }
  var art=svg("svg",{viewBox:"0 0 1000 200",preserveAspectRatio:"none","aria-hidden":"true"}),
      line=points.map(function(point,index){return (index?"L":"M")+(1000*x(index))+" "+(200*y(point))}).join(" ");
  art.append(svg("path",{class:"visit-area",d:line+" L "+1000*x(last)+" 200 L "+1000*x(0)+" 200 Z"}),
             svg("path",{class:"visit-line",d:line,"vector-effect":"non-scaling-stroke"}));

  var slots=new Map();
  [0,.5,1,.25,.75].forEach(function(position,slot){
   var index=Math.round(last*position);
   if(!slots.has(index))slots.set(index,slot);
  });
  slots.forEach(function(slot,index){
   var label=points[index].label,text=label.length===10?label.slice(5):label,
       value=node("span","visit-axis-label num",text);
   value.style.left=100*x(index)+"%";
   if(slot>2)value.classList.add("visit-axis-minor");
   if(last&&index===0)value.classList.add("visit-axis-start");
   if(last&&index===last)value.classList.add("visit-axis-end");
   time.append(value);
  });
  var selected=last;
  points.forEach(function(point,index){if(point.count)selected=index});
  function select(index,reveal){
   selected=Math.max(0,Math.min(last,index));
   var point=points[selected],horizontal=x(selected),count=point.count.toLocaleString("zh-CN")+" "+T.visits_unique;
   plot.style.setProperty("--visit-x",100*horizontal+"%");
   plot.style.setProperty("--visit-y",100*y(point)+"%");
   plot.classList.toggle("visit-tip-left",horizontal>=.5);
   plot.classList.toggle("visit-inspecting",reveal);
   plot.setAttribute("aria-valuenow",String(selected));
   plot.setAttribute("aria-valuetext",point.label+" · "+count);
   tooltipDate.textContent=point.label;tooltipCount.textContent=count;
  }
  function pointer(event){
   var rect=plot.getBoundingClientRect();
   if(rect.width)select(Math.round(last*(event.clientX-rect.left)/rect.width),true);
  }
  hint.id="welcome-visits-chart-hint";
  plot.tabIndex=0;
  plot.setAttribute("role","slider");
  plot.setAttribute("aria-label",T.visits_title+" · "+unit);
  plot.setAttribute("aria-describedby",hint.id);
  plot.setAttribute("aria-valuemin","0");
  plot.setAttribute("aria-valuemax",String(last));
  tooltip.setAttribute("aria-hidden","true");
  tooltip.append(tooltipDate,tooltipCount);
  plot.append(art,node("span","visit-crosshair"),marker,tooltip);
  plot.addEventListener("pointermove",function(event){if(event.pointerType!=="touch")pointer(event)});
  plot.addEventListener("pointerup",pointer);
  plot.addEventListener("pointerleave",function(event){
   if(event.pointerType!=="touch"&&!plot.matches(":focus-visible"))plot.classList.remove("visit-inspecting");
  });
  plot.addEventListener("focus",function(){select(selected,true)});
  plot.addEventListener("blur",function(){plot.classList.remove("visit-inspecting")});
  plot.addEventListener("keydown",function(event){
   var targets={ArrowLeft:selected-1,ArrowDown:selected-1,ArrowRight:selected+1,ArrowUp:selected+1,Home:0,End:last};
   if(event.key==="Escape")plot.classList.remove("visit-inspecting");
   if(Object.hasOwn(targets,event.key)){event.preventDefault();select(targets[event.key],true)}
  });
  select(selected,false);
  chart.append(axis,plot,time);
  return [chart,hint];
 }
 function render(data){
  var rollup=node("div","visit-rollup"),number=node("strong","num",data.total.toLocaleString("zh-CN"));
  rollup.append(number,node("span","",T.visits_unique),node("span","visit-date-span",data.start+" — "+data.end));
  var unit={hour:T.visits_hour,day:T.visits_date,week:T.visits_week_unit,month:T.visits_month_unit}[data.unit];
  result.replaceChildren(rollup);
  if(data.points.length)result.append(...drawLine(data.points,unit));
  if(!data.total)result.append(node("p","visit-empty",T.visits_empty));
 }
 async function load(){
  var ticket=++sequence;
  status.textContent=T.visits_loading;
  try{
   var data=await api.request("/api/visits/summary/?"+filter.query());
   if(ticket!==sequence)return;
   filter.setDates(data.start,data.end);
   render(data);status.textContent="";
  }catch(error){if(ticket===sequence)status.textContent=error.message}
 }
 return {show:function(){
  if(!api.isOnline()||!api.getUser())return;
  section.hidden=false;
  if(!loaded){loaded=true;load()}
 }};
}

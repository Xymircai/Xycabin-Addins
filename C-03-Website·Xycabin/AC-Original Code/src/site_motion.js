// Shared, interruptible page transitions; the system's reduced-motion setting wins.
function createCabinMotion(doc,win){
 "use strict";
 var states=new WeakMap();
 function reduced(){return win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches}
 function state(el){var s=states.get(el);if(!s){s={ticket:0,animation:null};states.set(el,s)}return s}
 function enter(el,direction){
  if(!el||doc.hidden||reduced()||!el.animate)return;
  var s=state(el),ticket=++s.ticket;
  if(s.animation)s.animation.cancel();
  var offset=direction?'translateX('+direction*12+'px)':'translateY(5px)';
  var animation=el.animate([{opacity:0,transform:offset},{opacity:1,transform:'none'}],
   {duration:direction?210:240,easing:'cubic-bezier(.2,.7,.2,1)'});
  s.animation=animation;
  animation.finished.then(function(){if(ticket===s.ticket)s.animation=null},function(){});
 }
 function change(el,render,direction){
  if(!el||doc.hidden||reduced()||!el.animate){if(el)cancel(el);render();return Promise.resolve()}
  var s=state(el),ticket=++s.ticket,style=win.getComputedStyle(el),start={opacity:style.opacity},end={opacity:0};
  if(direction){start.transform=style.transform||'none';end.transform='translateX('+(-direction*8)+'px)'}
  if(s.animation)s.animation.cancel();
  var duration=direction?110:100;
  var animation=el.animate([start,end],{duration:duration,easing:'ease-out',fill:'forwards'});
  s.animation=animation;
  var timer,settle;
  function resumeWhenHidden(){if(doc.hidden)settle()}
  var fallback=new Promise(function(resolve){
   settle=resolve;
   timer=win.setTimeout(resolve,duration+150);
  });
  doc.addEventListener?.('visibilitychange',resumeWhenHidden);
  return Promise.race([animation.finished,fallback]).then(function(){
   if(ticket!==s.ticket)return;
   try{render()}finally{animation.cancel();s.animation=null;enter(el,direction)}
  },function(){}).finally(function(){
   win.clearTimeout(timer);
   doc.removeEventListener?.('visibilitychange',resumeWhenHidden);
  });
 }
 function cancel(el){
  var s=states.get(el);
  if(!s||!s.animation)return;
  ++s.ticket;
  s.animation.cancel();
  s.animation=null;
 }
 return {enter:enter,change:change,cancel:cancel};
}

function createCabinHomeMotion(page,header,win){
 "use strict";
 const intro='#welcome-title > span,.welcome-intro > p,.welcome-actions,#hero-stats';
 const demoPanel='.welcome-preview';
 const targets=[
  intro,demoPanel,'.welcome-media .site-media-item',
  '#welcome-downloads .sec-head','.welcome-download-group > h3','.welcome-download-card',
  '#welcome-visits-heading','.visit-filter','#welcome-visits-result'
 ].join(',');
 const reduced=win.matchMedia('(prefers-reduced-motion: reduce)');
 let elements=[],frame=0;

 function paint(){
  frame=0;
  if(page.hidden||reduced.matches)return;
  const viewport=win.innerHeight,edge=header.getBoundingClientRect().bottom;
  const boxes=elements.map(element=>element.getBoundingClientRect());
  let arrivals=0;
  elements.forEach(function(element,index){
   const box=boxes[index],dataset=element.dataset;
   if(!box.height)return;
   const demo=element.matches(demoPanel),topSection=demo||element.matches(intro);
   const entryInset=demo?Math.min(box.height*.58,viewport*.5):Math.min(80,box.height/2,viewport/8);
   // Wait for the element to be off screen before arming its next entrance.
   if(!dataset.welcomeMotion||box.top>=viewport+40){
    dataset.welcomeMotion=box.top>=viewport?'waiting':'visible';
   }
   if(topSection&&box.bottom<=edge)dataset.welcomeMotion='above';
   if(['waiting','peek','above'].includes(dataset.welcomeMotion)&&box.top<=viewport-entryInset&&box.bottom>edge){
    element.style.setProperty('--welcome-motion-delay',Math.min(arrivals++,topSection?5:3)*65+'ms');
    dataset.welcomeMotion='arriving';
   }else if(demo&&dataset.welcomeMotion==='waiting'&&box.top<viewport){
    dataset.welcomeMotion='peek';
   }
   const fadeDistance=Math.min(box.height,144);
   const opacity=Math.min(1,Math.max(0,(box.bottom-edge)/fadeDistance));
   const previous=element.style.getPropertyValue('--welcome-motion-opacity');
   const next=opacity<1?opacity.toFixed(3):'';
   if(previous!==next)element.style.setProperty('--welcome-motion-opacity',next);
  });
 }
 function schedule(){
  if(!frame&&!page.hidden&&!reduced.matches)frame=win.requestAnimationFrame(paint);
 }
 function refresh(){
  elements=Array.from(page.querySelectorAll(targets));
  if(!reduced.matches){
   page.querySelectorAll(intro+','+demoPanel).forEach(function(element){
    element.dataset.welcomeMotion='waiting';
   });
  }
  schedule();
 }
 reduced.addEventListener('change',function(){
  elements.forEach(function(element){delete element.dataset.welcomeMotion});
  schedule();
 });
 win.addEventListener('scroll',schedule,{passive:true});
 win.addEventListener('resize',schedule);
 if(win.ResizeObserver)new win.ResizeObserver(schedule).observe(page);
 return {refresh:refresh};
}

// Shared, interruptible page transitions; the system's reduced-motion setting wins.
function createCabinMotion(doc,win){
 "use strict";
 var running=new WeakMap();
 function reduced(){return win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches}
 function cancel(el){
  var animation=running.get(el);
  if(animation){running.delete(el);animation.cancel()}
 }
 function enter(el,direction){
  cancel(el);
  if(!el||doc.hidden||reduced()||!el.animate)return;
  var isTableGroup=el.tagName==='TBODY'||el.tagName==='THEAD'||el.tagName==='TFOOT';
  var offset=direction?'translateX('+direction*11+'px)':'translateY(5px)';
  var frames=isTableGroup
   ?[{opacity:0},{opacity:1}]
   :[{opacity:direction ? .42 : 0,transform:offset},{opacity:1,transform:'none'}];
  var animation=el.animate(frames,
   {duration:direction?230:240,easing:'cubic-bezier(.2,.75,.24,1)'});
  running.set(el,animation);
  function release(){if(running.get(el)===animation)running.delete(el)}
  animation.finished.then(release,release);
 }
 function change(el,render,direction){
  // Commit synchronously. A stalled or cancelled transition never owns the next render.
  render();
  enter(el,direction);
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
  // First-screen motion belongs to login or tab navigation. Re-arm only on scroll.
  elements.forEach(function(element){
   delete element.dataset.welcomeMotion;
   element.style.removeProperty('--welcome-motion-opacity');
  });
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

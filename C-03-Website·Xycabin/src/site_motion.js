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

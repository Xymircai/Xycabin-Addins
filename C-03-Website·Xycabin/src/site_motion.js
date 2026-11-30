// Shared, interruptible page transitions; the system's reduced-motion setting wins.
function createCabinMotion(doc,win){
 "use strict";
 var states=new WeakMap();
 function reduced(){return win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches}
 function state(el){var s=states.get(el);if(!s){s={ticket:0,animation:null};states.set(el,s)}return s}
 function enter(el){if(!el||reduced()||!el.animate)return;var s=state(el),ticket=++s.ticket;if(s.animation)s.animation.cancel();var animation=el.animate([{opacity:0,transform:'translateY(5px)'},{opacity:1,transform:'translateY(0)'}],{duration:240,easing:'cubic-bezier(.2,.7,.2,1)'});s.animation=animation;animation.finished.then(function(){if(ticket===s.ticket)s.animation=null},function(){})}
 function change(el,render){
  if(!el||reduced()||!el.animate){render();return Promise.resolve()}
  var s=state(el),ticket=++s.ticket,opacity=win.getComputedStyle(el).opacity;if(s.animation)s.animation.cancel();
  var animation=el.animate([{opacity:opacity},{opacity:0}],{duration:100,easing:'ease-out',fill:'forwards'});s.animation=animation;
  return animation.finished.then(function(){if(ticket!==s.ticket)return;try{render()}finally{animation.cancel();s.animation=null;enter(el)}},function(){});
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

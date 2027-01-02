// Shared, interruptible page transitions, WebGL2 distortion wave sweep,
// liquid-glass slide-to-confirm, and 3D cylinder date/time reel.
// Distortion wave math & WebGL2 shaders adapted from Distortion Waves 0.1.0
// (MIT, Jakub Antalik) and LiquidGlass-Vue (MIT); reduced-motion always wins.
// gate:member-start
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
  if(el.tagName==='TBODY'||el.tagName==='THEAD'||el.tagName==='TFOOT')return;
  var offset=direction?'translateX('+direction*11+'px)':'translateY(5px)';
  var animation=el.animate([{opacity:direction ? .42 : 0,transform:offset},{opacity:1,transform:'none'}],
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
  '.sec-head','.welcome-download-card',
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
// gate:member-end

// Shared physics helpers for LiquidGlass slider & 3D cylinder date/time reels.
function cabinStepSpring(state,target,cfg,dt){
 "use strict";
 const omega=cfg.omega,zeta=cfg.zeta;
 const x=state.x-target,v=state.v;
 let nx,nv;
 if(zeta<1){
  const wd=omega*Math.sqrt(1-zeta*zeta);
  const decay=Math.exp(-zeta*omega*dt);
  const c=Math.cos(wd*dt),s=Math.sin(wd*dt);
  const b=(v+zeta*omega*x)/wd;
  nx=target+decay*(x*c+b*s);
  nv=decay*((b*wd-zeta*omega*x)*c-(x*wd+zeta*omega*b)*s);
 }else if(zeta>1){
  const r=omega*Math.sqrt(zeta*zeta-1);
  const r1=-zeta*omega+r,r2=-zeta*omega-r;
  const c1=(v-r2*x)/(r1-r2),c2=x-c1;
  const e1=Math.exp(r1*dt),e2=Math.exp(r2*dt);
  nx=target+c1*e1+c2*e2;
  nv=c1*r1*e1+c2*r2*e2;
 }else{
  const decay=Math.exp(-omega*dt);
  const b=v+omega*x;
  nx=target+decay*(x+b*dt);
  nv=decay*(v-omega*b*dt);
 }
 state.x=nx;state.v=nv;
 if(Math.abs(nx-target)<0.0015&&Math.abs(nv)<0.008){
  state.x=target;state.v=0;return false;
 }
 return true;
}

function cabinRubberBand(d,limit,resistance){
 "use strict";
 const a=Math.abs(d);
 return Math.sign(d)*(limit*(1-1/(1+(a*resistance)/Math.max(limit,1e-4))));
}

// gate:member-start
// Shared WebGL2 Distortion Wave transition engine (palette-adaptive, interruptible).
function createCabinGlassSweep(doc,win){
 "use strict";
 const COVER_ZONE=60,LUMPS=7,PHONE=402*874;
 const clamp=(v,a,b)=>Math.min(Math.max(v,a),b);
 const smooth=(a,b,x)=>{const t=clamp((x-a)/Math.max(b-a,1e-6),0,1);return t*t*(3-2*t)};

 function bezierEase(x1,y1,x2,y2){
  const bez=(s,a,c)=>{const r=1-s;return 3*r*r*s*a+3*r*s*s*c+s*s*s};
  return x=>{
   if(x<=0)return 0;if(x>=1)return 1;
   let lo=0,hi=1;
   for(let i=0;i<22;i++){const m=(lo+hi)/2;if(bez(m,x1,x2)<x)lo=m;else hi=m}
   return bez((lo+hi)/2,y1,y2);
  };
 }
 const FRONT_EASE=bezierEase(0.22,1,0.36,1);
 const RIM_EASE=bezierEase(0.42,0,0.58,1);

 function oklab(c){
  const lin=v=>{const x=v/255;return x<=0.04045?x/12.92:Math.pow((x+0.055)/1.055,2.4)};
  const r=lin(c[0]),g=lin(c[1]),b=lin(c[2]);
  const l=Math.cbrt(0.4122214708*r+0.5363325363*g+0.0514459929*b);
  const m=Math.cbrt(0.2119034982*r+0.6806995451*g+0.1073969566*b);
  const s=Math.cbrt(0.0883024619*r+0.2817188376*g+0.6299787005*b);
  return [
   0.2104542553*l+0.793617785*m-0.0040720468*s,
   1.9779984951*l-2.428592205*m+0.4505937099*s,
   0.0259040371*l+0.7827717662*m-0.808675766*s
  ];
 }

 const PALETTES_DARK={
  blue:{colors:[[52,124,255],[118,196,255],[36,92,226],[140,224,250],[78,148,255],[146,174,255],[30,186,238]],ahead:[162,228,255],behind:[36,82,218]},
  warm:{colors:[[232,108,74],[248,158,108],[194,76,52],[255,196,138],[236,126,90],[214,98,112],[246,172,102]],ahead:[255,212,158],behind:[168,58,42]},
  green:{colors:[[46,178,128],[118,224,168],[28,142,102],[162,240,192],[62,194,142],[102,214,174],[38,166,112]],ahead:[178,248,202],behind:[22,118,86]},
  purple:{colors:[[148,104,228],[204,168,255],[114,76,188],[224,192,255],[164,122,242],[192,140,248],[132,108,224]],ahead:[232,204,255],behind:[96,62,164]},
  lagoon:{colors:[[18,176,204],[110,226,240],[0,136,168],[156,244,250],[46,196,220],[92,214,234],[14,162,188]],ahead:[174,248,252],behind:[0,108,138]},
  honey:{colors:[[236,164,46],[255,208,106],[196,124,22],[255,230,152],[246,182,70],[252,196,98],[214,142,32]],ahead:[255,236,168],behind:[164,98,14]},
  rose:{colors:[[224,84,138],[255,158,194],[182,54,108],[255,194,218],[238,108,160],[248,136,184],[204,70,124]],ahead:[255,204,224],behind:[156,42,92]},
  mono:{colors:[[240,242,248],[200,206,218],[255,255,255],[170,176,192],[226,230,238],[192,198,210],[246,248,252]],ahead:[255,255,255],behind:[156,162,178]}
 };
 const PALETTES_LIGHT={
  blue:{colors:[[40,106,236],[64,148,246],[26,76,204],[12,148,216],[52,118,232],[86,128,240],[18,158,224]],ahead:[64,148,246],behind:[28,74,204]},
  warm:{colors:[[196,78,52],[222,114,72],[165,61,42],[214,132,68],[188,88,60],[178,68,84],[206,118,56]],ahead:[222,114,72],behind:[146,50,36]},
  green:{colors:[[34,132,96],[48,158,112],[25,99,77],[64,174,118],[28,120,88],[56,166,126],[38,144,94]],ahead:[48,158,112],behind:[22,88,68]},
  purple:{colors:[[112,76,178],[144,104,212],[92,62,152],[158,116,220],[126,88,194],[138,94,204],[102,74,172]],ahead:[144,104,212],behind:[82,54,140]},
  lagoon:{colors:[[0,118,148],[22,156,182],[0,96,122],[34,172,192],[12,136,164],[28,148,176],[0,108,134]],ahead:[22,156,182],behind:[0,86,112]},
  honey:{colors:[[176,108,16],[204,138,28],[148,84,10],[214,156,42],[188,120,22],[196,132,34],[160,96,12]],ahead:[204,138,28],behind:[136,76,8]},
  rose:{colors:[[176,52,102],[212,84,134],[148,40,84],[220,104,150],[188,64,114],[202,76,126],[162,46,92]],ahead:[212,84,134],behind:[134,34,76]},
  mono:{colors:[[148,152,162],[118,124,134],[172,176,186],[104,108,118],[138,142,152],[162,166,176],[126,130,140]],ahead:[172,176,186],behind:[98,102,112]}
 };

 function styleFor(paletteName,isLight,k){
  const key=PALETTES_DARK[paletteName]?paletteName:'blue';
  const s={
   anticipation:0,travel:1.68,linger:0,rimFade:1.2,
   hairlineLinger:0.22,hairlineFade:1.12,
   swell:11,lead:88,tail:196,strength:0.92,
   rimWidth:16,rimUnevenness:1,rimStrength:0.82,rimSoftness:215,
   cornerRadius:0,rimPulse:0.65,
   hairlineWidth:1.9/Math.sqrt(k),hairlineOpacity:0.95,hairlineWhite:0.96,
   particleCount:44,particleSize:2.3/Math.sqrt(k),particleLife:1.5,
   particleSpread:0.74,
   palette:isLight?PALETTES_LIGHT[key]:PALETTES_DARK[key]
  };
  if(isLight){
   s.strength*=0.72;s.rimStrength*=0.7;
   s.hairlineOpacity=key==='mono'?0:s.hairlineOpacity*0.66;
  }
  return s;
 }

 function totalDuration(s){
  return Math.max(s.travel*0.66,s.linger+s.rimFade,s.linger+s.hairlineLinger+s.hairlineFade,s.particleLife);
 }

 function computeFront(progress,src,w,h,s,out){
  const dur=totalDuration(s),t=clamp(progress,0,1)*dur;
  const x=clamp(t/s.travel,0,1),moved=FRONT_EASE(x);
  const midX=src.x+src.w/2,midY=src.y+src.h/2;
  const startR=Math.min(src.w,src.h)/2;
  let reach=0;
  for(let i=0;i<4;i++){
   const dx=(i&1?w:0)-midX,dy=(i&2?h:0)-midY;
   reach=Math.max(reach,Math.hypot(dx,dy));
  }
  const crossed=reach+s.swell+COVER_ZONE;
  const settling=1-smooth(0.2,0.58,x);
  const radius=startR+(crossed+96-startR)*moved;
  const clearStart=startR-s.rimSoftness,clearEnd=reach+s.rimSoftness+s.swell;
  out.ox=midX;out.oy=midY;out.radius=radius;out.moved=moved;out.time=t;
  out.swell=s.swell*smooth(0,0.3,moved);
  out.glow=smooth(0,0.06,x)*settling;
  out.clearRadius=clearStart+(clearEnd-clearStart)*RIM_EASE((t-s.linger)/Math.max(s.rimFade,0.01));
  out.hairClearRadius=clearStart+(clearEnd-clearStart)*RIM_EASE((t-s.linger-s.hairlineLinger)/Math.max(s.hairlineFade,0.01));
  out.rim=s.rimStrength*smooth(0,0.1,x)*(1-smooth(0.88,1,t/dur));
  out.flying=t;out.hasCleared=radius>crossed;out.hold=startR;
  return out;
 }

 const lumpBuf=new Float32Array(LUMPS*3);
 const lumpHash=(i,a,b)=>{const v=Math.sin(i*a+b)*43758.5453;return v-Math.floor(v)};
 function computeLumps(time,w,h,pulse){
  const perim=2*(w+h);
  for(let i=0;i<LUMPS;i++){
   const a=lumpHash(i,12.9898,1.3),b=lumpHash(i,78.233,4.1),c=lumpHash(i,39.425,2.7);
   lumpBuf[i*3]=(perim*(i+0.35*a))/LUMPS+time*(-22+44*b)*(1+2*pulse);
   lumpBuf[i*3+1]=(perim/LUMPS)*(0.2+0.25*c);
   lumpBuf[i*3+2]=(0.2+2.6*b)*(1+(0.25+0.3*pulse)*Math.sin(time*(1.1+1.2*a)*(1+pulse)+i*2.4));
  }
  return lumpBuf;
 }

 function makeParticles(s){
  const out=[];
  for(let k=0;k<s.particleCount;k++){
   const i=k+1,sc=step=>(i*step)%1,small=sc(0.5497004779);
   out.push({
    heading:sc(0.7548776662)*2*Math.PI,
    pace:0.35+0.72*Math.sqrt(sc(0.8191725134)),
    drift:15+50*sc(0.6710436067),
    sway:3+11*sc(0.4142135624),
    swayRate:2.5+3.5*sc(0.7320508076),
    twinkleRate:8+12*sc(0.2360679775),
    phase:sc(0.6180339887)*2*Math.PI,
    life:s.particleLife*(0.4+0.6*sc(0.6457513111)),
    size:s.particleSize*(0.6+0.4*small*small),
    brightness:0.35+0.65*sc(0.6055512755)
   });
  }
  return out;
 }

 const VERT='#version 300 es\nin vec2 aPos;\nvoid main(){gl_Position=vec4(aPos,0.0,1.0);}\n';
 const MAIN_FRAG=`#version 300 es
precision highp float;
uniform vec2 uSize;
uniform vec2 uPx;
uniform float uF[12];
uniform vec3 uPal[7];
uniform vec3 uAhead;
uniform vec3 uBehind;
uniform float uLead;
uniform float uTail;
uniform float uStrength;
uniform float uRimWidth;
uniform float uRimSoftness;
uniform float uUneven;
uniform float uPulse;
uniform float uHairW;
uniform float uHairO;
uniform float uHairWhite;
uniform float uLight;
uniform vec3 uLumps[${LUMPS}];
out vec4 outColor;
const float PI=3.14159265;
float edgeSDF(vec2 p,vec2 halfSize){
 vec2 q=abs(p)-halfSize;
 return length(max(q,0.0))+min(max(q.x,q.y),0.0);
}
vec2 perimeterAt(vec2 p,vec2 halfSize){
 float ex=halfSize.x,ey=halfSize.y,P=4.0*(ex+ey);
 bool sideHit=(halfSize.x-abs(p.x))<(halfSize.y-abs(p.y));
 if(sideHit)return vec2(p.x>=0.0?ex+(p.y+ey):3.0*ex+2.0*ey+(ey-p.y),P);
 return vec2(p.y<0.0?(p.x>=0.0?p.x:P+p.x):ex+2.0*ey+(ex-p.x),P);
}
float rimThickness(float s,float P){
 float t=0.08;
 for(int i=0;i<${LUMPS};i++){
  float ds=s-uLumps[i].x;
  ds-=P*floor(ds/P+0.5);
  float k=ds/uLumps[i].y;
  t+=uLumps[i].z*exp(-k*k);
 }
 return t/1.0498;
}
float dither(vec2 p){return fract(52.9829189*fract(dot(p,vec2(0.06711056,0.00583715))))-0.5;}
vec3 paletteAt(float u){
 float x=fract(u)*7.0;
 int i=min(int(x),6);
 int j=i==6?0:i+1;
 float m=fract(x);m=m*m*(3.0-2.0*m);
 return mix(uPal[i],uPal[j],m);
}
vec3 oklabToSRGB(vec3 c){
 float l=c.x+0.3963377774*c.y+0.2158037573*c.z;
 float m=c.x-0.1055613458*c.y-0.0638541728*c.z;
 float s=c.x-0.0894841775*c.y-1.2914855480*c.z;
 l=l*l*l;m=m*m*m;s=s*s*s;
 vec3 lin=clamp(vec3(
  4.0767416621*l-3.3077115913*m+0.2309699292*s,
  -1.2684380046*l+2.6097574011*m-0.3413193965*s,
  -0.0041960863*l-0.7034186147*m+1.7076147010*s
 ),0.0,1.0);
 return mix(12.92*lin,1.055*pow(lin,vec3(1.0/2.4))-0.055,step(vec3(0.0031308),lin));
}
void main(){
 vec2 p=vec2(gl_FragCoord.x,uPx.y-gl_FragCoord.y)*(uSize.x/uPx.x);
 vec2 raw=p-vec2(uF[0],uF[1]);
 float radius=uF[2],time=uF[3],swell=uF[4],glow=uF[5],rim=uF[6],clearR=uF[7],hairClearR=uF[8],hold=uF[9];
 float r=max(length(raw),1e-3);
 float turn=atan(raw.y,raw.x);
 float bend=0.62*sin(2.0*turn+time*1.1)+0.38*sin(3.0*turn-time*1.5+1.7);
 float d=(r-radius)+swell*bend;
 float held=hold<=0.0?1.0:smoothstep(hold*0.85,hold*1.65,r);
 vec2 c=p-uSize*0.5;
 float inset=max(-edgeSDF(c,uSize*0.5),0.0);
 bool nearEdge=rim>0.0&&inset<max(uRimWidth*2.2*(1.0+1.9*uUneven),uHairW*0.5+0.75);
 if(glow<=0.0&&!nearEdge){outColor=vec4(0.0);return;}
 float lobes=0.5+0.5*sin(2.0*turn+time*1.4)*cos(turn-time*0.7+1.2);
 float bandA=0.0;
 if(glow>0.0&&d<uLead){
  if(d>=0.0){
   float k=1.0-d/uLead;
   bandA=k*k*k*(k*(k*6.0-15.0)+10.0);
  }else{
   bandA=pow(1.0-clamp(-d/(uTail*mix(0.6,1.3,lobes)),0.0,1.0),2.3);
  }
  // Specular refractive glass crest highlight right along the leading edge.
  float crest=exp(-pow(abs((d+6.0)/16.0),2.0))*0.28;
  bandA=clamp((bandA+crest)*glow*uStrength*mix(0.62,1.0,exp(-inset/140.0))*held,0.0,1.0);
 }
 float aroundA=atan(c.y/uSize.y,c.x/uSize.x);
 float rimA=0.0,hairA=0.0,shimmer=0.5;
 if(nearEdge){
  vec2 edge=perimeterAt(c,uSize*0.5);
  float thickness=max(1.0+(rimThickness(edge.x,edge.y)-1.0)*uUneven,0.04);
  float hk=inset/(uRimWidth*thickness);
  float hug=exp(-hk*hk);
  float reached=1.0-smoothstep(-uLead*0.7,uLead*0.5,d);
  float kept=smoothstep(-uRimSoftness,uRimSoftness,d+(radius-clearR));
  shimmer=0.5+0.5*sin(time*3.4-edge.x/edge.y*4.0*PI);
  rimA=hug*reached*kept*rim*mix(1.0,0.7+0.3*shimmer,uPulse);
  if(uHairW>0.0){
   float line=1.0-smoothstep(uHairW*0.5,uHairW*0.5+0.75,inset);
   float hairKept=smoothstep(-uRimSoftness,uRimSoftness,d+(radius-hairClearR));
   hairA=line*reached*hairKept*rim*uHairO*mix(0.5,1.0,smoothstep(0.1,1.5,thickness))*mix(1.0,0.55+0.45*shimmer,uPulse);
  }
 }
 float a=1.0-(1.0-bandA)*(1.0-rimA);
 float total=1.0-(1.0-a)*(1.0-hairA);
 if(total<=0.0005){outColor=vec4(0.0);return;}
 float flow=0.62+turn/(2.0*PI)+time*0.13+d*0.0015;
 vec3 lab=paletteAt(flow);
 lab=mix(lab,uAhead,0.5*exp(-pow(abs((d-28.0)/48.0),2.0)));
 lab=mix(lab,uBehind,0.5*exp(-pow(abs((d+80.0)/70.0),2.0)));
 lab.yz*=1.32;
 lab=mix(lab,vec3(0.99,0.0,0.0),0.72*(1.0-uLight)*exp(-pow(abs((d+8.0)/24.0),2.0)));
 vec3 rimLab=paletteAt(aroundA/(2.0*PI)+time*(0.12+0.25*uPulse)+inset*0.0012);
 rimLab.yz*=1.1;
 lab=mix(lab,rimLab,rimA/(rimA+bandA+1e-4));
 vec3 rgb=oklabToSRGB(lab);
 if(hairA>0.0){
  vec3 hair=mix(oklabToSRGB(rimLab),mix(vec3(1.0),vec3(0.05),uLight),uHairWhite*(0.5+0.5*shimmer));
  rgb=(rgb*a*(1.0-hairA)+hair*hairA)/total;
 }
 float noise=dither(gl_FragCoord.xy)*2.0/255.0;
 float over=clamp(total+noise,0.0,1.0);
 outColor=vec4(clamp(rgb+noise,0.0,1.0)*over,over);
}`;
 const DOT_VERT=`#version 300 es
in vec3 aDot;
uniform vec2 uSize;
uniform float uPoint;
out float vA;
void main(){
 vec2 clip=vec2(aDot.x/uSize.x*2.0-1.0,1.0-aDot.y/uSize.y*2.0);
 gl_Position=vec4(clip,0.0,1.0);
 gl_PointSize=uPoint;
 vA=aDot.z;
}`;
 const DOT_FRAG=`#version 300 es
precision highp float;
in float vA;
uniform float uScale;
uniform float uPoint;
uniform float uLight;
out vec4 outColor;
void main(){
 float a=fract(vA);
 float size=floor(vA)/10.0;
 float r=length(gl_PointCoord-0.5)*uPoint;
 float edge=size*uScale*0.5;
 float cov=clamp(edge-r+0.5,0.0,1.0);
 outColor=vec4(mix(vec3(1.0),vec3(0.06),uLight)*a*cov,a*cov);
}`;

 let glHost=null;
 function ensureGL(){
  if(glHost&&!glHost.gl.isContextLost())return glHost;
  try{
   const canvas=doc.createElement('canvas');
   canvas.className='cabin-sweep-canvas';
   canvas.setAttribute('aria-hidden','true');
   try{canvas.setAttribute('popover','manual')}catch(_){}
   const gl=canvas.getContext('webgl2',{antialias:false,premultipliedAlpha:true,alpha:true,depth:false,stencil:false,preserveDrawingBuffer:false});
   if(!gl)return null;
   function build(vs,fs){
    const p=gl.createProgram();
    for(const [t,src] of [[gl.VERTEX_SHADER,vs],[gl.FRAGMENT_SHADER,fs]]){
     const sh=gl.createShader(t);gl.shaderSource(sh,src);gl.compileShader(sh);
     if(!gl.getShaderParameter(sh,gl.COMPILE_STATUS)){gl.deleteShader(sh);gl.deleteProgram(p);return null}
     gl.attachShader(p,sh);gl.deleteShader(sh);
    }
    gl.bindAttribLocation(p,0,'aPos');gl.bindAttribLocation(p,0,'aDot');
    gl.linkProgram(p);
    if(!gl.getProgramParameter(p,gl.LINK_STATUS)){gl.deleteProgram(p);return null}
    const cache=Object.create(null);
    return {p,loc:n=>(n in cache?cache[n]:cache[n]=gl.getUniformLocation(p,n))};
   }
   const main=build(VERT,MAIN_FRAG),dot=build(DOT_VERT,DOT_FRAG);
   if(!main||!dot)return null;
   const quad=gl.createBuffer();
   gl.bindBuffer(gl.ARRAY_BUFFER,quad);
   gl.bufferData(gl.ARRAY_BUFFER,new Float32Array([-1,-1,1,-1,-1,1,1,1]),gl.STATIC_DRAW);
   const dots=gl.createBuffer();
   glHost={canvas,gl,main,dot,quad,dots,field:new Float32Array(12),pal:new Float32Array(21),ahead:new Float32Array(3),behind:new Float32Array(3),dotsBuf:new Float32Array(192),dotsCap:0};
   return glHost;
  }catch(_){return null}
 }

 let cutStyle=null;
 function setCut(clip){
  if(!cutStyle){
   cutStyle=doc.createElement('style');
   cutStyle.id='cabin-sweep-cut';
   (doc.head||doc.documentElement).appendChild(cutStyle);
  }
  cutStyle.textContent=clip?'html[data-sweep]::view-transition-old(root),html[data-cabin-wave-enter]::view-transition-old(root){clip-path:'+clip+';}':'';
 }

 function showOverlay(el){
  if(!el.isConnected)(doc.body||doc.documentElement).appendChild(el);
  if(typeof el.showPopover==='function'){try{if(!el.matches(':popover-open'))el.showPopover()}catch(_){}}
 }
 function hideOverlay(el){
  if(!el)return;
  if(typeof el.hidePopover==='function'){try{if(el.matches(':popover-open'))el.hidePopover()}catch(_){}}
  el.remove();
 }

 function originRect(origin,W,H){
  if(!origin)return {x:W/2-28,y:H/2-28,w:56,h:56};
  if(typeof origin.getBoundingClientRect==='function'){
   const r=origin.getBoundingClientRect();
   if(r.width>0||r.height>0)return {x:r.left,y:r.top,w:Math.max(r.width,24),h:Math.max(r.height,24)};
  }
  if(typeof origin.x==='number'&&typeof origin.y==='number'){
   const w=Math.max(origin.w||48,24),h=Math.max(origin.h||48,24);
   return {x:origin.x-w/2,y:origin.y-h/2,w,h};
  }
  return {x:W/2-28,y:H/2-28,w:56,h:56};
 }

 function polygonCut(front,k,W,H){
  const l=front.radius-COVER_ZONE*0.2;
  if(l<=0)return '';
  const x0=(-0.02*W).toFixed(1)+'px',x1=(1.02*W).toFixed(1)+'px';
  const y0=(-0.02*H).toFixed(1)+'px',y1=(1.02*H).toFixed(1)+'px';
  const pts=[x0+' '+y0,x1+' '+y0,x1+' '+y1,x0+' '+y1,x0+' '+y0];
  const steps=56;
  for(let i=0;i<=steps;i++){
   const a=(i/steps)*Math.PI*2;
   const bend=0.62*Math.sin(2*a+front.time*1.1)+0.38*Math.sin(3*a-front.time*1.5+1.7);
   const r=Math.max(0,l-front.swell*bend)*k;
   pts.push((front.ox*k+Math.cos(a)*r).toFixed(1)+'px '+(front.oy*k+Math.sin(a)*r).toFixed(1)+'px');
  }
  return 'polygon(evenodd,'+pts.join(',')+')';
 }

 let active=null;
 function cancelActive(){
  if(!active)return;
  const cur=active;active=null;
  cur.cancel();
 }

 function reduced(){return !!(win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches)}

 function playWave(opts){
  const W=win.innerWidth||1280,H=win.innerHeight||720;
  const dpr=Math.min(win.devicePixelRatio||1,2);
  const k=clamp(Math.sqrt((W*H)/PHONE),0.65,2.1);
  const vw=W/k,vh=H/k;
  const rect=originRect(opts.origin,W,H);
  const src={x:rect.x/k,y:rect.y/k,w:rect.w/k,h:rect.h/k};
  const palette=opts.palette||doc.documentElement.dataset.palette||'blue';
  const isLight=opts.dark===undefined?doc.documentElement.dataset.theme!=='dark':!opts.dark;
  const style=styleFor(palette,isLight,k);
  const dur=totalDuration(style)*1000;
  const parts=makeParticles(style);
  const host=ensureGL();
  const root=doc.documentElement;
  let cssRing=null,vt=opts.existingTransition||null,raf=0,ended=false,t0=0;
  const front={ox:0,oy:0,radius:0,moved:0,time:0,swell:0,glow:0,clearRadius:0,hairClearRadius:0,rim:0,flying:0,hasCleared:false,hold:0};

  if(host){
   const pw=Math.max(1,Math.round(W*dpr)),ph=Math.max(1,Math.round(H*dpr));
   if(host.canvas.width!==pw)host.canvas.width=pw;
   if(host.canvas.height!==ph)host.canvas.height=ph;
   host.canvas.style.width=W+'px';host.canvas.style.height=H+'px';
   for(let i=0;i<7;i++)host.pal.set(oklab(style.palette.colors[i]),i*3);
   host.ahead.set(oklab(style.palette.ahead));
   host.behind.set(oklab(style.palette.behind));
   showOverlay(host.canvas);
  }else{
   cssRing=doc.createElement('div');
   cssRing.className='cabin-sweep-fallback';
   cssRing.setAttribute('aria-hidden','true');
   const c=style.palette.colors[0];
   cssRing.style.setProperty('--sweep-x',(rect.x+rect.w/2)+'px');
   cssRing.style.setProperty('--sweep-y',(rect.y+rect.h/2)+'px');
   cssRing.style.setProperty('--sweep-rgb',c[0]+' '+c[1]+' '+c[2]);
   try{cssRing.setAttribute('popover','manual')}catch(_){}
   showOverlay(cssRing);
  }

  function cleanup(){
   if(ended)return;
   ended=true;
   if(raf)win.cancelAnimationFrame(raf);
   raf=0;
   setCut('');
   root.removeAttribute('data-sweep');
   root.removeAttribute('data-cabin-wave-enter');
   if(host){
    const gl=host.gl;
    if(!gl.isContextLost()){
     gl.bindFramebuffer(gl.FRAMEBUFFER,null);
     gl.viewport(0,0,host.canvas.width,host.canvas.height);
     gl.clearColor(0,0,0,0);gl.clear(gl.COLOR_BUFFER_BIT);
    }
    hideOverlay(host.canvas);
   }
   hideOverlay(cssRing);
   const ref=vt;vt=null;
   if(ref&&typeof ref.skipTransition==='function'){try{ref.skipTransition()}catch(_){}}
   if(active&&active.cleanup===cleanup)active=null;
  }

  const ctrl={cancel:cleanup,cleanup};
  active=ctrl;
  root.setAttribute('data-sweep',opts.navigation?'navigation':'theme');

  function drawFrame(now){
   if(ended)return;
   if(!t0)t0=now-(opts.offsetMs||0);
   const progress=clamp((now-t0)/dur,0,1);
   computeFront(progress,src,vw,vh,style,front);
   if(vt){
    if(front.hasCleared){
     const ref=vt;vt=null;
     setCut('');
     if(typeof ref.skipTransition==='function'){try{ref.skipTransition()}catch(_){}}
    }else{
     const clip=polygonCut(front,k,W,H);
     if(clip)setCut(clip);
    }
   }
   if(host&&!host.gl.isContextLost()){
    const gl=host.gl,m=host.main,pw=host.canvas.width,ph=host.canvas.height;
    gl.bindFramebuffer(gl.FRAMEBUFFER,null);
    gl.viewport(0,0,pw,ph);
    gl.disable(gl.BLEND);
    gl.useProgram(m.p);
    const f=host.field;
    f[0]=front.ox;f[1]=front.oy;f[2]=front.radius;f[3]=front.time;
    f[4]=front.swell;f[5]=front.glow;f[6]=front.rim;f[7]=front.clearRadius;
    f[8]=front.hairClearRadius;f[9]=front.hold;f[10]=0;f[11]=0;
    gl.uniform2f(m.loc('uSize'),vw,vh);
    gl.uniform2f(m.loc('uPx'),pw,ph);
    gl.uniform1fv(m.loc('uF'),f);
    gl.uniform3fv(m.loc('uPal'),host.pal);
    gl.uniform3fv(m.loc('uAhead'),host.ahead);
    gl.uniform3fv(m.loc('uBehind'),host.behind);
    gl.uniform1f(m.loc('uLead'),style.lead);
    gl.uniform1f(m.loc('uTail'),style.tail);
    gl.uniform1f(m.loc('uStrength'),style.strength);
    gl.uniform1f(m.loc('uRimWidth'),style.rimWidth);
    gl.uniform1f(m.loc('uRimSoftness'),style.rimSoftness);
    gl.uniform1f(m.loc('uUneven'),style.rimUnevenness);
    gl.uniform1f(m.loc('uPulse'),style.rimPulse);
    gl.uniform1f(m.loc('uHairW'),style.hairlineWidth);
    gl.uniform1f(m.loc('uHairO'),style.hairlineOpacity);
    gl.uniform1f(m.loc('uHairWhite'),style.hairlineWhite);
    gl.uniform1f(m.loc('uLight'),isLight?1:0);
    gl.uniform3fv(m.loc('uLumps'),computeLumps(front.time,vw,vh,style.rimPulse));
    gl.bindBuffer(gl.ARRAY_BUFFER,host.quad);
    gl.enableVertexAttribArray(0);
    gl.vertexAttribPointer(0,2,gl.FLOAT,false,0,0);
    gl.drawArrays(gl.TRIANGLE_STRIP,0,4);

    let count=0;
    const edge=Math.min(src.w,src.h)/2,spread=style.particleSpread;
    for(let i=0;i<parts.length;i++){
     const pt=parts[i];
     const burn=1-smooth(pt.life*0.55,pt.life,front.flying);
     if(burn<=0.01)continue;
     const tw=0.5+0.5*Math.sin(front.time*pt.twinkleRate+pt.phase);
     const a=clamp(burn*pt.brightness*(0.7+0.3*tw),0,0.995);
     const sw=pt.sway*Math.sin(pt.swayRate*front.flying+pt.phase)*Math.min(front.flying/0.25,1);
     const dist=edge+((front.radius-edge)*pt.pace+pt.drift*front.flying)*spread;
     const dx=Math.cos(pt.heading),dy=Math.sin(pt.heading);
     const px=front.ox+dx*dist-dy*sw,py=front.oy+dy*dist+dx*sw;
     if(px<-12||px>vw+12||py<-12||py>vh+12)continue;
     host.dotsBuf[count*3]=px;host.dotsBuf[count*3+1]=py;
     host.dotsBuf[count*3+2]=Math.round(pt.size*10)+a;
     count++;
    }
    if(count>0){
     const dp=host.dot,scale=pw/vw;
     gl.enable(gl.BLEND);gl.blendFunc(gl.ONE,gl.ONE_MINUS_SRC_ALPHA);
     gl.useProgram(dp.p);
     gl.uniform2f(dp.loc('uSize'),vw,vh);
     gl.uniform1f(dp.loc('uScale'),scale);
     gl.uniform1f(dp.loc('uLight'),isLight?1:0);
     gl.uniform1f(dp.loc('uPoint'),Math.ceil((style.particleSize+1)*scale)+2);
     gl.bindBuffer(gl.ARRAY_BUFFER,host.dots);
     if(host.dotsCap<count*3){
      gl.bufferData(gl.ARRAY_BUFFER,host.dotsBuf.byteLength,gl.DYNAMIC_DRAW);
      host.dotsCap=host.dotsBuf.length;
     }
     gl.bufferSubData(gl.ARRAY_BUFFER,0,host.dotsBuf,0,count*3);
     gl.enableVertexAttribArray(0);gl.vertexAttribPointer(0,3,gl.FLOAT,false,0,0);
     gl.drawArrays(gl.POINTS,0,count);
     gl.disable(gl.BLEND);
    }
   }else if(cssRing){
    const rPx=Math.max(12,front.radius*k);
    cssRing.style.setProperty('--sweep-r',rPx.toFixed(1)+'px');
    cssRing.style.setProperty('--sweep-o',Math.max(0,front.glow).toFixed(3));
   }
   if(progress>=1){cleanup();return}
   raf=win.requestAnimationFrame(drawFrame);
  }

  if(vt&&vt.ready&&typeof vt.ready.then==='function'){
   vt.finished&&vt.finished.catch(()=>{}).then(()=>{if(!ended&&front.hasCleared)setCut('')});
   vt.ready.then(()=>{if(!ended)raf=win.requestAnimationFrame(drawFrame)},()=>{if(!ended){vt=null;raf=win.requestAnimationFrame(drawFrame)}});
  }else{
   raf=win.requestAnimationFrame(drawFrame);
  }
  return ctrl;
 }

 function sweep(opts){
  cancelActive();
  const apply=typeof opts.change==='function'?opts.change:()=>{};
  if(reduced()||doc.hidden){apply();return false}
  const canVt=typeof doc.startViewTransition==='function'&&(win.innerWidth||1)*(win.innerHeight||1)*Math.pow(win.devicePixelRatio||1,2)<=16e6;
  if(canVt){
   // Mount the wave overlay BEFORE startViewTransition so it lives in its own top-level VT group.
   const host=ensureGL();
   if(host){
    const W=win.innerWidth||1280,H=win.innerHeight||720,dpr=Math.min(win.devicePixelRatio||1,2);
    host.canvas.width=Math.max(1,Math.round(W*dpr));host.canvas.height=Math.max(1,Math.round(H*dpr));
    host.canvas.style.width=W+'px';host.canvas.style.height=H+'px';
    const gl=host.gl;
    if(!gl.isContextLost()){gl.viewport(0,0,host.canvas.width,host.canvas.height);gl.clearColor(0,0,0,0);gl.clear(gl.COLOR_BUFFER_BIT)}
    showOverlay(host.canvas);
   }
   let vt=null;
   try{
    doc.documentElement.setAttribute('data-sweep',opts.navigation?'navigation':'theme');
    vt=doc.startViewTransition(()=>{apply()});
   }catch(_){
    doc.documentElement.removeAttribute('data-sweep');
    apply();
    playWave(opts);
    return true;
   }
   playWave(Object.assign({},opts,{existingTransition:vt}));
   return true;
  }
  apply();
  playWave(opts);
  return true;
 }

 function attachNavigationTransition(vt,payload){
  cancelActive();
  if(reduced()||doc.hidden){
   doc.documentElement.removeAttribute('data-cabin-wave-enter');
   if(vt&&typeof vt.skipTransition==='function'){try{vt.skipTransition()}catch(_){}}
   return false;
  }
  playWave({
   origin:payload,
   palette:payload&&payload.palette,
   dark:payload&&typeof payload.dark==='boolean'?payload.dark:undefined,
   navigation:true,
   existingTransition:vt||null,
   offsetMs:vt?0:Math.min(260,Math.max(0,Date.now()-(payload&&payload.t||Date.now())))
  });
  return true;
 }

 return {sweep,attachNavigationTransition,cancel:cancelActive};
}
// gate:member-end

// LiquidGlass Slide-to-Confirm control (ports GlassSlideToConfirm spring physics & pullPage).
function createCabinGlassSlider(doc,win,opts){
 "use strict";
 const labelText=opts.label||'滑动进入 FinAxis';
 const pendingText=opts.pendingLabel||'正在进入…';
 const successText=opts.successLabel||'正在进入…';
 const threshold=opts.threshold||0.88;
 const pullTarget=opts.pullTarget||null;
 const reduced=()=>!!(win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches);

 const wrap=doc.createElement('div');
 wrap.className='glass-slide';
 wrap.dataset.state='idle';
 wrap.dataset.glassValue='0';

 const range=doc.createElement('input');
 range.type='range';range.min='0';range.max='100';range.step='1';range.value='0';
 range.className='glass-slide-range';
 range.setAttribute('aria-label',labelText);

 const track=doc.createElement('span');track.className='glass-slide-track';track.setAttribute('aria-hidden','true');
 const fill=doc.createElement('span');fill.className='glass-slide-fill';
 const label=doc.createElement('span');label.className='glass-slide-label';
 const labelBase=doc.createElement('span');labelBase.className='glass-slide-label-text';labelBase.textContent=labelText;
 const labelSheen=doc.createElement('span');labelSheen.className='glass-slide-label-sheen';labelSheen.textContent=labelText;
 label.append(labelBase,labelSheen);
 const statusEl=doc.createElement('span');statusEl.className='glass-slide-status';statusEl.textContent=pendingText;
 track.append(fill,label,statusEl);

 const thumb=doc.createElement('span');thumb.className='glass-slide-thumb';thumb.setAttribute('aria-hidden','true');
 const disc=doc.createElement('span');disc.className='glass-slide-disc';
 const svgNS='http://www.w3.org/2000/svg';
 const svg=doc.createElementNS(svgNS,'svg');
 svg.setAttribute('viewBox','0 0 24 24');svg.setAttribute('fill','none');
 svg.setAttribute('stroke','currentColor');svg.setAttribute('stroke-width','2.3');
 svg.setAttribute('stroke-linecap','round');svg.setAttribute('stroke-linejoin','round');
 const markPathEl=doc.createElementNS(svgNS,'path');
 const CHEVRON=[9.5,5.5,16,12,9.5,18.5],CHECK=[4.5,12.75,10.5,18.75,19.5,5.25];
 function setMark(k){
  const p=CHEVRON.map((a,i)=>(a+(CHECK[i]-a)*k).toFixed(2));
  markPathEl.setAttribute('d','M'+p[0]+' '+p[1]+'L'+p[2]+' '+p[3]+'L'+p[4]+' '+p[5]);
 }
 setMark(0);svg.appendChild(markPathEl);
 thumb.append(disc,svg);

 const liveRegion=doc.createElement('span');
 liveRegion.className='sr';liveRegion.setAttribute('role','status');
 wrap.append(range,track,thumb,liveRegion);

 const pos={x:0,v:0},tail={x:0,v:0},morph={x:0,v:0},pop={x:0,v:0};
 let travel=1,dragging=false,pointerId=-1,startX=0,startPos=0,samples=[];
 let locked=false,touched=false,raf=0,lastT=0,destroyed=false,nudgeTimer=0;

 function measure(){
  const r=wrap.getBoundingClientRect();
  const th=thumb.getBoundingClientRect().width||46;
  travel=Math.max(1,(r.width||280)-th-8);
 }

 function applyPull(p){
  if(!pullTarget||reduced())return;
  const g=Math.pow(Math.max(0,Math.min(1,p)),2.2);
  if(g<0.002){
   pullTarget.style.removeProperty('--glass-pull');
   pullTarget.style.removeProperty('transform');
   return;
  }
  const scale=(1-0.022*g).toFixed(4);
  const shift=(3.5*g).toFixed(2);
  pullTarget.style.setProperty('--glass-pull',g.toFixed(3));
  pullTarget.style.transform='translate3d(0,'+shift+'px,0) scale('+scale+')';
 }

 function draw(){
  const p=Math.max(0,Math.min(1,pos.x/travel));
  const moving=dragging||Math.abs(pos.v)>2||pos.x>1;
  wrap.dataset.glassValue=String(Math.round(p*100));
  range.value=wrap.dataset.glassValue;
  range.setAttribute('aria-valuenow',wrap.dataset.glassValue);
  wrap.classList.toggle('is-moving',moving);
  wrap.classList.toggle('is-dragging',dragging);

  const speed=Math.min(1,Math.abs(pos.v)/1100);
  let sx=1+0.18*speed+0.12*pop.x;
  let sy=1-0.10*speed+0.12*pop.x;
  let tx=pos.x;
  if(tx<0){
   const sq=Math.min(0.2,Math.abs(tx)/44*0.2);
   sx*=1-sq;sy*=1+sq*0.6;tx=tx*0.28;
  }else if(tx>travel){
   tx=travel+cabinRubberBand(tx-travel,12,0.55);
  }
  thumb.style.transform='translate3d('+tx.toFixed(2)+'px,0,0) scale('+sx.toFixed(4)+','+sy.toFixed(4)+')';
  const fillPx=Math.max(0,Math.min(travel+50,Math.max(pos.x,tail.x)+48));
  fill.style.width=fillPx.toFixed(1)+'px';
  fill.style.opacity=Math.min(1,Math.max(0,(pos.x+tail.x)/24)).toFixed(3);
  label.style.opacity=locked?'0':Math.max(0,1-p*1.45).toFixed(3);
  statusEl.style.opacity=locked?'1':'0';
  setMark(Math.max(0,Math.min(1,morph.x)));
  applyPull(locked?1:p);
 }

 function tick(now){
  raf=0;
  if(destroyed)return;
  const dt=Math.min(0.05,Math.max(0.001,(now-lastT)/1000));
  lastT=now;
  let busy=false;
  if(!dragging){
   const target=locked?travel:0;
   const spring=locked?{omega:19,zeta:0.95}:{omega:21,zeta:0.78};
   if(cabinStepSpring(pos,target,spring,dt))busy=true;
  }
  if(cabinStepSpring(tail,pos.x,{omega:17,zeta:0.82},dt))busy=true;
  if(cabinStepSpring(morph,locked?1:0,{omega:20,zeta:1},dt))busy=true;
  if(cabinStepSpring(pop,0,{omega:24,zeta:0.62},dt))busy=true;
  draw();
  if(busy||dragging)wake();
 }

 function wake(){
  if(raf||destroyed)return;
  lastT=win.performance?win.performance.now():Date.now();
  raf=win.requestAnimationFrame(tick);
 }

 function confirm(){
  if(locked||destroyed)return;
  locked=true;touched=true;dragging=false;
  wrap.dataset.state='pending';
  wrap.classList.add('is-confirmed');
  statusEl.textContent=pendingText;
  liveRegion.textContent=pendingText;
  range.disabled=true;
  if(reduced()){
   pos.x=tail.x=travel;morph.x=1;pop.x=0;draw();
  }else{
   pop.v=3.4;wake();
  }
  Promise.resolve().then(()=>opts.onConfirm&&opts.onConfirm(wrap)).then(()=>{
   if(!destroyed){
    wrap.dataset.state='success';
    statusEl.textContent=successText;
   }
  }).catch(()=>{
   if(destroyed)return;
   locked=false;range.disabled=false;
   wrap.dataset.state='idle';wrap.classList.remove('is-confirmed');
   liveRegion.textContent='';
   wake();
  });
 }

 wrap.addEventListener('pointerdown',e=>{
  if(locked||destroyed||e.button!==0)return;
  measure();touched=true;dragging=true;pointerId=e.pointerId;
  startX=e.clientX;startPos=pos.x;
  samples=[{t:win.performance?win.performance.now():Date.now(),x:e.clientX}];
  try{wrap.setPointerCapture(e.pointerId)}catch(_){}
  e.preventDefault();
  range.focus({preventScroll:true});
  draw();wake();
 });
 wrap.addEventListener('pointermove',e=>{
  if(!dragging||e.pointerId!==pointerId)return;
  const now=win.performance?win.performance.now():Date.now();
  samples.push({t:now,x:e.clientX});
  if(samples.length>8)samples.shift();
  const raw=startPos+(e.clientX-startX);
  pos.x=raw<0?cabinRubberBand(raw,10,0.45):raw>travel?travel+cabinRubberBand(raw-travel,14,0.45):raw;
  if(samples.length>=2){
   const a=samples[samples.length-2],b=samples[samples.length-1];
   const dt=Math.max(1,b.t-a.t);
   pos.v=(b.x-a.x)/(dt/1000);
  }
  draw();
  if(pos.x>=travel*0.97)confirm();
 });
 function endDrag(e){
  if(!dragging||e.pointerId!==pointerId)return;
  dragging=false;pointerId=-1;
  const now=win.performance?win.performance.now():Date.now();
  const recent=samples.filter(s=>now-s.t<85);
  let speed=0;
  if(recent.length>=2){
   const first=recent[0],end=recent[recent.length-1];
   const span=end.t-first.t;
   if(span>4)speed=(end.x-first.x)/span;
  }
  const ratio=pos.x/travel;
  if(ratio>=threshold||(ratio>=0.5&&speed>=0.55)){
   confirm();
  }else{
   wake();
  }
 }
 wrap.addEventListener('pointerup',endDrag);
 wrap.addEventListener('pointercancel',endDrag);

 range.addEventListener('keydown',e=>{
  if(locked||destroyed)return;
  if(e.key==='Enter'||e.key===' '||e.key==='End'){
   e.preventDefault();measure();confirm();
  }else if(e.key==='ArrowRight'){
   e.preventDefault();measure();touched=true;
   pos.x=Math.min(travel,pos.x+travel*0.35);
   if(pos.x>=travel*threshold)confirm();else{draw();wake()}
  }
 });

 nudgeTimer=win.setInterval(()=>{
  if(destroyed||locked||touched||dragging||reduced()||doc.hidden)return;
  measure();pos.v=260;wake();
 },4200);

 win.requestAnimationFrame(()=>{if(!destroyed){measure();draw()}});

 return {
  element:wrap,
  focus(){range.focus({preventScroll:true})},
  getRect(){return wrap.getBoundingClientRect()},
  destroy(){
   destroyed=true;
   if(raf)win.cancelAnimationFrame(raf);
   if(nudgeTimer)win.clearInterval(nudgeTimer);
   applyPull(0);
  }
 };
}

// LiquidGlass 3D Cylinder Date/Time Reel (ports GlassDateReel geometry, drag, flick & wheel physics).
function createCabinDateReel(doc,win,opts){
 "use strict";
 const DATE_REEL={
  row:36,angle:(20*Math.PI)/180,radius:3.1,depth:4,fade:1.5,
  drag:40,friction:3,
  spring:{omega:17.5,zeta:1.04},set:{omega:12.75,zeta:1.04},
  stretch:{limit:3,resistance:0.5},
  wheel:58,wheelSpring:{omega:52.5,zeta:1.18},
  stagger:0.065,intro:5
 };
 const SIDE=4,NODES=SIDE*2+1,HEIGHT=Math.round(2*DATE_REEL.radius*DATE_REEL.row);
 const minYear=opts.minYear||1900;
 const pad2=v=>String(v).padStart(2,'0');
 const mod=(a,n)=>((a%n)+n)%n;
 const daysIn=(y,m)=>new Date(Date.UTC(y,m,0)).getUTCDate();
 const todayParts=()=>{const d=new Date();return {y:d.getFullYear(),m:d.getMonth()+1,d:d.getDate()}};
 const reduced=()=>!!(win.matchMedia&&win.matchMedia('(prefers-reduced-motion: reduce)').matches);

 let committed={birthday:'',time:''};
 let includeTime=opts.includeTimeDefault!==false;
 let draft={y:2000,m:1,d:1,h:12,min:0};
 let open=false,raf=0,lastT=0,destroyed=false;
 const reels=new Map();

 const root=doc.createElement('div');
 root.className='glass-reel-field';

 const trigger=doc.createElement('button');
 trigger.type='button';
 trigger.className='glass-reel-trigger';
 trigger.setAttribute('aria-expanded','false');
 if(opts.triggerId)trigger.id=opts.triggerId;
 const trigIcon=doc.createElement('span');trigIcon.className='glass-reel-trig-icon';trigIcon.setAttribute('aria-hidden','true');
 trigIcon.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="17" rx="3"/><path d="M8 2v4M16 2v4M3 10h18"/><circle cx="15.5" cy="15.5" r="2.5"/></svg>';
 const trigText=doc.createElement('span');trigText.className='glass-reel-trig-text';
 const trigArrow=doc.createElement('span');trigArrow.className='glass-reel-trig-arrow';trigArrow.setAttribute('aria-hidden','true');
 trigArrow.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>';
 trigger.append(trigIcon,trigText,trigArrow);

 const drawer=doc.createElement('div');
 drawer.className='glass-reel-drawer';
 drawer.hidden=true;

 const drawerInner=doc.createElement('div');
 drawerInner.className='glass-reel-drawer-inner';

 const topBar=doc.createElement('div');
 topBar.className='glass-reel-head';
 const timeToggleLabel=doc.createElement('label');
 timeToggleLabel.className='glass-reel-time-opt';
 const timeCheck=doc.createElement('input');
 timeCheck.type='checkbox';timeCheck.checked=includeTime;
 const timeCheckText=doc.createElement('span');
 timeCheckText.textContent='填写出生时间（北京时间）';
 timeToggleLabel.append(timeCheck,timeCheckText);
 const preview=doc.createElement('span');
 preview.className='glass-reel-preview';
 topBar.append(timeToggleLabel,preview);

 const stage=doc.createElement('div');
 stage.className='glass-reel-stage';
 stage.style.height=HEIGHT+'px';

 const lensBar=doc.createElement('div');
 lensBar.className='glass-reel-lens-bar';
 lensBar.setAttribute('aria-hidden','true');
 lensBar.style.top=(HEIGHT/2-DATE_REEL.row/2)+'px';
 lensBar.style.height=DATE_REEL.row+'px';
 stage.appendChild(lensBar);

 const footer=doc.createElement('div');
 footer.className='glass-reel-foot';
 const clearBtn=doc.createElement('button');
 clearBtn.type='button';clearBtn.className='glass-reel-btn glass-reel-clear';clearBtn.textContent='清空';
 const confirmBtn=doc.createElement('button');
 confirmBtn.type='button';confirmBtn.className='glass-reel-btn glass-reel-confirm';confirmBtn.textContent='确定';
 footer.append(clearBtn,confirmBtn);

 drawerInner.append(topBar,stage,footer);
 drawer.appendChild(drawerInner);
 root.append(trigger,drawer);

 const specs={
  year:()=>{const maxY=todayParts().y;return {type:'year',min:minYear,count:Math.max(1,maxY-minYear+1),step:1,cyclic:false,label:v=>v+'年'}},
  month:()=>({type:'month',min:1,count:12,step:1,cyclic:true,label:v=>v+'月'}),
  day:()=>({type:'day',min:1,count:daysIn(draft.y,draft.m),step:1,cyclic:true,label:v=>pad2(v)+'日'}),
  hour:()=>({type:'hour',min:0,count:24,step:1,cyclic:true,label:v=>pad2(v)+'时'}),
  minute:()=>({type:'minute',min:0,count:12,step:5,cyclic:true,label:v=>pad2(v)+'分'})
 };
 const colOrder=['year','month','day','hour','minute'];
 const colLabels={year:'出生年份',month:'出生月份',day:'出生日期',hour:'出生小时',minute:'出生分钟'};
 const idxOf=(sp,v)=>Math.round((v-sp.min)/sp.step);
 const valAt=(sp,i)=>sp.min+(sp.cyclic?mod(i,sp.count):Math.max(0,Math.min(sp.count-1,i)))*sp.step;

 function updateTrigger(){
  if(committed.birthday){
   trigText.textContent=committed.time?committed.birthday+' · '+committed.time:committed.birthday;
   trigger.classList.add('has-value');
  }else{
   trigText.textContent=opts.placeholder||'选填 · 点击选择公历生日与时间';
   trigger.classList.remove('has-value');
  }
 }
 function updatePreview(){
  preview.textContent=draft.y+'年'+pad2(draft.m)+'月'+pad2(draft.d)+'日'+(includeTime?' '+pad2(draft.h)+':'+pad2(draft.min):'');
 }
 function draftField(type){
  return type==='year'?draft.y:type==='month'?draft.m:type==='day'?draft.d:type==='hour'?draft.h:draft.min;
 }
 function setDraftField(type,val){
  if(type==='year')draft.y=val;
  else if(type==='month')draft.m=val;
  else if(type==='day')draft.d=val;
  else if(type==='hour')draft.h=val;
  else draft.min=val;
 }

 function drawReel(r){
  const R=DATE_REEL.radius*DATE_REEL.row,D=DATE_REEL.depth*R;
  const base=Math.round(r.pos);
  for(let k=-SIDE;k<=SIDE;k++){
   const i=base+k,slot=mod(i,NODES),off=i-r.pos,theta=off*DATE_REEL.angle;
   const inside=r.spec.cyclic||(i>=0&&i<r.spec.count);
   const text=inside?r.spec.label(valAt(r.spec,i)):'';
   const vis=Math.abs(theta)<Math.PI/2-1e-3;
   const cos=Math.cos(theta),p=D/(D+R*(1-cos));
   const tf=vis?'translate3d(0,'+(R*Math.sin(theta)).toFixed(2)+'px,0) scale('+p.toFixed(4)+','+(p*cos).toFixed(4)+')':'scale(0)';
   const op=vis?Math.pow(cos,DATE_REEL.fade).toFixed(3):'0';
   const dn=r.drum[slot],ln=r.lens[slot];
   if(dn){if(dn.textContent!==text)dn.textContent=text;dn.style.transform=tf;dn.style.opacity=op}
   if(ln){if(ln.textContent!==text)ln.textContent=text;ln.style.transform=tf;ln.style.opacity=vis?'1':'0'}
  }
 }

 function wake(){
  if(raf||destroyed)return;
  lastT=win.performance?win.performance.now():Date.now();
  raf=win.requestAnimationFrame(frame);
 }

 function land(r,at){
  const i=Math.round(at);
  return r.spec.cyclic?i:Math.max(0,Math.min(r.spec.count-1,i));
 }

 function settle(r,target,pace,wait,commit){
  r.target=target;r.pace=pace||DATE_REEL.spring;r.wait=reduced()?0:(wait||0);
  r.commit=!!commit;r.motion='spring';r.spring.x=r.pos;
  wake();
 }

 function clampDateDraft(){
  const maxD=daysIn(draft.y,draft.m);
  if(draft.d>maxD)draft.d=maxD;
  const now=todayParts();
  if(draft.y>now.y)draft.y=now.y;
  if(draft.y===now.y){
   if(draft.m>now.m){draft.m=now.m;draft.d=Math.min(draft.d,now.d)}
   else if(draft.m===now.m&&draft.d>now.d){draft.d=now.d}
  }
  const dayReel=reels.get('day');
  if(dayReel){
   const nextCount=daysIn(draft.y,draft.m);
   if(dayReel.spec.count!==nextCount){
    dayReel.spec=specs.day();
   }
  }
  ['year','month','day'].forEach(t=>{
   const r=reels.get(t);if(!r||r.motion==='drag')return;
   const want=idxOf(r.spec,draftField(t));
   const cur=r.spec.cyclic?mod(Math.round(r.target),r.spec.count):r.target;
   if(want!==cur){
    let to=want;
    if(r.spec.cyclic){let d=mod(want-cur,r.spec.count);if(d>r.spec.count/2)d-=r.spec.count;to=r.target+d}
    settle(r,to,DATE_REEL.set,0,false);
   }
   r.col.setAttribute('aria-valuenow',String(draftField(t)));
   r.col.setAttribute('aria-valuetext',r.spec.label(draftField(t)));
  });
  updatePreview();
 }

 function rest(r){
  r.motion='rest';r.spring.v=0;
  if(r.spec.cyclic){
   const w=mod(r.target,r.spec.count);
   r.pos+=w-r.target;r.target=w;
  }
  r.spring.x=r.pos;
  if(r.commit){
   r.commit=false;
   const v=valAt(r.spec,r.target);
   setDraftField(r.spec.type,v);
   r.col.setAttribute('aria-valuenow',String(v));
   r.col.setAttribute('aria-valuetext',r.spec.label(v));
   clampDateDraft();
  }
  return false;
 }

 function stepReel(r,dt){
  if(r.motion==='rest'||r.motion==='drag')return false;
  if(r.wait>0){r.wait-=dt;return true}
  if(reduced()&&r.motion!=='wheel'){r.pos=r.target;return rest(r)}
  if(r.motion==='glide'){
   const left=(r.target-r.pos)*Math.exp(-r.rate*dt);
   r.pos=r.target-left;r.spring.v=r.rate*left;
   if(Math.abs(left)<0.002){r.pos=r.target;return rest(r)}
   return true;
  }
  if(r.motion==='wheel'){
   r.wheelIdle+=dt;
   const idle=r.wheelIdle>0.14;
   if(idle)r.wheelTarget=land(r,r.wheelTarget);
   const mv=!reduced()&&cabinStepSpring(r.spring,r.wheelTarget,DATE_REEL.wheelSpring,dt);
   r.pos=reduced()?land(r,r.wheelTarget):r.spring.x;
   if(!mv&&idle){r.target=r.wheelTarget;return rest(r)}
   return true;
  }
  const mv=cabinStepSpring(r.spring,r.target,r.pace,dt);
  r.pos=r.spring.x;
  return mv||!rest(r);
 }

 function frame(now){
  raf=0;if(destroyed)return;
  const dt=Math.min(0.05,Math.max(0,(now-lastT)/1000));
  lastT=now;
  let moving=false;
  reels.forEach(r=>{if(stepReel(r,dt))moving=true;drawReel(r)});
  if(moving)wake();
 }

 colOrder.forEach(type=>{
  const spec=specs[type]();
  const col=doc.createElement('div');
  col.className='glass-reel-col';
  col.dataset.reel=type;
  col.tabIndex=0;
  col.setAttribute('role','spinbutton');
  col.setAttribute('aria-label',colLabels[type]);
  col.style.height=HEIGHT+'px';

  const drum=doc.createElement('span');drum.className='glass-reel-drum';drum.setAttribute('aria-hidden','true');
  const lens=doc.createElement('span');lens.className='glass-reel-lens';lens.setAttribute('aria-hidden','true');
  lens.style.top=(HEIGHT/2-DATE_REEL.row/2)+'px';lens.style.height=DATE_REEL.row+'px';

  const drumNodes=[],lensNodes=[];
  for(let i=0;i<NODES;i++){
   const dn=doc.createElement('span');dn.className='glass-reel-item';
   dn.style.height=DATE_REEL.row+'px';dn.style.marginTop=(-DATE_REEL.row/2)+'px';dn.style.lineHeight=DATE_REEL.row+'px';
   drum.appendChild(dn);drumNodes.push(dn);
   const ln=doc.createElement('span');ln.className='glass-reel-item';
   ln.style.height=DATE_REEL.row+'px';ln.style.marginTop=(-DATE_REEL.row/2)+'px';ln.style.lineHeight=DATE_REEL.row+'px';
   lens.appendChild(ln);lensNodes.push(ln);
  }
  col.append(drum,lens);stage.appendChild(col);

  const at=idxOf(spec,draftField(type));
  const reel={
   spec,col,drum:drumNodes,lens:lensNodes,
   pos:at,target:at,motion:'rest',spring:{x:at,v:0},pace:DATE_REEL.spring,
   rate:DATE_REEL.friction,wait:0,commit:false,wheelTarget:at,wheelIdle:0,drag:null
  };
  reels.set(type,reel);

  col.addEventListener('wheel',e=>{
   e.preventDefault();
   const dy=e.deltaMode===1?e.deltaY*16:e.deltaMode===2?e.deltaY*col.clientHeight:e.deltaY;
   if(reel.motion!=='wheel'){reel.wheelTarget=reel.motion==='rest'?reel.target:reel.pos;reel.spring.x=reel.pos}
   reel.motion='wheel';reel.commit=true;reel.wait=0;reel.wheelIdle=0;
   reel.wheelTarget+=dy/DATE_REEL.wheel;
   if(!reel.spec.cyclic)reel.wheelTarget=Math.max(0,Math.min(reel.spec.count-1,reel.wheelTarget));
   wake();
  },{passive:false});

  col.addEventListener('pointerdown',e=>{
   if(e.button!==0)return;
   e.preventDefault();
   col.focus({preventScroll:true});
   try{col.setPointerCapture(e.pointerId)}catch(_){}
   reel.motion='drag';reel.wait=0;
   reel.drag={y0:e.clientY,pos0:reel.pos,samples:[{t:win.performance?win.performance.now():Date.now(),y:e.clientY}],moved:0,id:e.pointerId};
   col.classList.add('is-dragging');
  });
  col.addEventListener('pointermove',e=>{
   const d=reel.drag;if(!d||d.id!==e.pointerId)return;
   d.moved=Math.max(d.moved,Math.abs(e.clientY-d.y0));
   d.samples.push({t:win.performance?win.performance.now():Date.now(),y:e.clientY});
   if(d.samples.length>8)d.samples.shift();
   const raw=d.pos0-(e.clientY-d.y0)/DATE_REEL.drag;
   const last=reel.spec.count-1;
   reel.pos=reel.spec.cyclic?raw:raw<0?-cabinRubberBand(-raw,DATE_REEL.stretch.limit,DATE_REEL.stretch.resistance):raw>last?last+cabinRubberBand(raw-last,DATE_REEL.stretch.limit,DATE_REEL.stretch.resistance):raw;
   drawReel(reel);
  });
  function up(e){
   const d=reel.drag;if(!d||d.id!==e.pointerId)return;
   reel.drag=null;col.classList.remove('is-dragging');
   if(d.moved<4&&e.type==='pointerup'){
    const box=col.getBoundingClientRect(),R=DATE_REEL.radius*DATE_REEL.row;
    const y=Math.max(-1,Math.min(1,(e.clientY-(box.top+box.height/2))/R));
    settle(reel,land(reel,reel.pos+Math.asin(y)/DATE_REEL.angle),DATE_REEL.spring,0,true);
    return;
   }
   const now=win.performance?win.performance.now():Date.now();
   const rec=d.samples.filter(s=>now-s.t<65);
   const span=rec.length>=2?(rec[rec.length-1].t-rec[0].t)/1000:0;
   const v=span>0.004?-((rec[rec.length-1].y-rec[0].y)/DATE_REEL.drag)/span:0;
   reel.spring.v=v;
   const past=!reel.spec.cyclic&&(reel.pos<0||reel.pos>reel.spec.count-1);
   if(!past&&Math.abs(v)>0.5){
    const target=land(reel,reel.pos+v/DATE_REEL.friction);
    const rate=v/(target-reel.pos);
    if(rate>1&&rate<8){
     reel.target=target;reel.rate=rate;reel.motion='glide';reel.commit=true;reel.wait=0;wake();return;
    }
    settle(reel,target,DATE_REEL.spring,0,true);reel.spring.v=v;return;
   }
   settle(reel,land(reel,reel.pos),DATE_REEL.spring,0,true);
  }
  col.addEventListener('pointerup',up);col.addEventListener('pointercancel',up);
  col.addEventListener('keydown',e=>{
   const step={ArrowUp:-1,ArrowDown:1,PageUp:-5,PageDown:5}[e.key];
   let to=null;
   if(e.key==='Home'&&!reel.spec.cyclic)to=0;
   else if(e.key==='End'&&!reel.spec.cyclic)to=reel.spec.count-1;
   else if(step!==undefined)to=land(reel,reel.target+step);
   if(to===null)return;
   e.preventDefault();
   settle(reel,to,DATE_REEL.spring,0,true);
  });
 });

 function syncTimeColumns(){
  stage.classList.toggle('is-date-only',!includeTime);
  reels.get('hour').col.hidden=!includeTime;
  reels.get('minute').col.hidden=!includeTime;
  updatePreview();
 }

 function syncDraftToReels(playIntro){
  let order=0;
  colOrder.forEach(type=>{
   const r=reels.get(type);
   r.spec=specs[type]();
   const to=idxOf(r.spec,draftField(type));
   r.target=to;
   if(playIntro&&!reduced()){
    let from=to-DATE_REEL.intro-order;
    if(!r.spec.cyclic&&from<0)from=Math.min(r.spec.count-1,to+DATE_REEL.intro+order);
    r.pos=from;r.spring.x=from;r.spring.v=0;
    r.motion='glide';r.rate=DATE_REEL.friction;r.wait=order*DATE_REEL.stagger+0.04;r.commit=false;
   }else{
    r.pos=to;r.spring.x=to;r.spring.v=0;r.motion='rest';
   }
   r.col.setAttribute('aria-valuenow',String(draftField(type)));
   r.col.setAttribute('aria-valuetext',r.spec.label(draftField(type)));
   drawReel(r);
   order++;
  });
  if(playIntro&&!reduced())wake();
 }

 function loadDraftFromCommitted(){
  if(committed.birthday&&/^\d{4}-\d{2}-\d{2}$/.test(committed.birthday)){
   const p=committed.birthday.split('-').map(Number);
   draft.y=p[0];draft.m=p[1];draft.d=p[2];
   if(committed.time&&/^\d{2}:\d{2}$/.test(committed.time)){
    const tp=committed.time.split(':').map(Number);
    draft.h=tp[0];
    draft.min=Math.min(55,Math.round(tp[1]/5)*5);
    includeTime=true;
   }else{
    draft.h=12;draft.min=0;
    includeTime=false;
   }
  }else{
   draft={y:2000,m:1,d:1,h:12,min:0};
   includeTime=opts.includeTimeDefault!==false;
  }
  timeCheck.checked=includeTime;
  clampDateDraft();
  syncTimeColumns();
 }

 function setOpen(next){
  if(open===next)return;
  open=next;
  trigger.setAttribute('aria-expanded',String(open));
  root.classList.toggle('is-open',open);
  if(open){
   drawer.hidden=false;
   loadDraftFromCommitted();
   syncDraftToReels(true);
   if(typeof win.requestAnimationFrame==='function'&&typeof drawer.scrollIntoView==='function'){
    win.requestAnimationFrame(()=>{try{drawer.scrollIntoView({behavior:reduced()?'auto':'smooth',block:'nearest'})}catch(_){}});
   }
  }else{
   drawer.hidden=true;
  }
 }

 trigger.addEventListener('click',()=>setOpen(!open));
 timeCheck.addEventListener('change',()=>{includeTime=timeCheck.checked;syncTimeColumns()});
 confirmBtn.addEventListener('click',()=>{
  // Snap any still-gliding reel before committing.
  reels.forEach(r=>{
   if(r.motion!=='rest'){
    const target=land(r,r.motion==='wheel'?r.wheelTarget:r.target);
    r.pos=r.target=r.spring.x=target;r.motion='rest';
    setDraftField(r.spec.type,valAt(r.spec,target));
   }
  });
  clampDateDraft();
  committed={
   birthday:String(draft.y).padStart(4,'0')+'-'+pad2(draft.m)+'-'+pad2(draft.d),
   time:includeTime?pad2(draft.h)+':'+pad2(draft.min):''
  };
  updateTrigger();
  setOpen(false);
  if(opts.onChange)opts.onChange(committed);
 });
 clearBtn.addEventListener('click',()=>{
  committed={birthday:'',time:''};
  updateTrigger();
  setOpen(false);
  if(opts.onChange)opts.onChange(committed);
 });

 function setValue(birthday,time,silent){
  committed={birthday:birthday||'',time:birthday&&time?time:''};
  updateTrigger();
  if(open){loadDraftFromCommitted();syncDraftToReels(false)}
  if(!silent&&opts.onChange)opts.onChange(committed);
 }

 if(opts.initialDate)setValue(opts.initialDate,opts.initialTime||'',true);
 else updateTrigger();

 return {
  element:root,
  trigger,
  getValue(){return {birthday:committed.birthday,time:committed.time}},
  setValue,
  reset(){setOpen(false);setValue('','',true)},
  close(){setOpen(false)},
  destroy(){destroyed=true;if(raf)win.cancelAnimationFrame(raf)}
 };
}

// gate:member-start
if(typeof window!=='undefined'&&typeof document!=='undefined'){
 window.cabinGlassSweep=createCabinGlassSweep(document,window);
}
// gate:member-end

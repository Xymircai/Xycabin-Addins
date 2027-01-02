(async function () {
 "use strict";
 var configuration = JSON.parse(document.getElementById("gate-data").textContent);
 var api = createCabinAPI(window);
 var session = await api.bootstrap();
 if (session && session.user) {
  window.location.reload();
  return;
 }
 if (session) Object.assign(configuration, session.public);
 if (configuration.site?.brand_icon) {
  cabinBrandFavicon(configuration.site.brand_icon);
  cabinBrandChannel(cabinBrandFavicon);
 }
 document.querySelectorAll("[data-text]").forEach(function (element) {
  element.textContent = configuration.text[element.dataset.text] || "";
 });
 var auth = createCabinAuth(configuration, document, window, null, api, async function (user, ctx) {
  if (!user) return;
  var dialog = (ctx && ctx.dialog) || document.getElementById("auth-dialog");
  var panel = (ctx && ctx.panel) || document.getElementById("login-panel");
  var submitBtn = (ctx && ctx.submit) || document.getElementById("login-submit");
  var reduced = !!(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);
  var makeSlider = typeof window.createCabinGlassSlider === "function" ? window.createCabinGlassSlider :
   (typeof createCabinGlassSlider === "function" ? createCabinGlassSlider : null);

  function enterURL() {
   if (typeof URL !== "function") return null;
   try {
    var next = new URL(window.location.href);
    next.searchParams.delete("auth");
    next.searchParams.set("cabin_enter", "1");
    next.hash = "#welcome";
    return next.href;
   } catch (_) { return null; }
  }
  function navigateToHome() {
   var target = enterURL();
   if (target && window.location && typeof window.location.replace === "function") {
    window.location.replace(target);
   } else {
    window.location.reload();
   }
  }

  // Fallback path when slider module is absent (e.g. headless minimal probe).
  if (!makeSlider || !submitBtn || !panel || !submitBtn.parentElement) {
   dialog.inert = true;
   if (dialog.animate && !document.hidden && !reduced) {
    var timer;
    try {
     var exit = dialog.animate([{opacity:1,transform:"none"},{opacity:0,transform:"scale(.975)"}],
      {duration:155,easing:"cubic-bezier(.4,0,.8,.5)",fill:"forwards"});
     await Promise.race([exit.finished, new Promise(resolve => {timer = setTimeout(resolve, 210)})]);
    } catch (_) {}
    finally { clearTimeout(timer); }
    try { sessionStorage.setItem("xy-cabin-arrival", String(Date.now())); } catch (_) {}
   }
   window.location.reload();
   return;
  }

  // Silently warm authenticated HTML and bundle assets while the user slides.
  var warm = Promise.resolve();
  if (typeof window.fetch === "function") {
   var warmUrl = (window.location && window.location.pathname ? window.location.pathname : "/") + (window.location && window.location.search ? window.location.search : "");
   warm = window.fetch(warmUrl, { credentials: "same-origin" }).then(function (resp) {
    return resp && resp.ok ? resp.text() : "";
   }).then(function (html) {
    if (!html) return;
    var urls = [];
    html.replace(/(?:href|src)="(\/media\/site-code\/[^"]+)"/g, function (_, u) {
     if (urls.indexOf(u) < 0) urls.push(u);
    });
    return Promise.all(urls.slice(0, 3).map(function (u) {
     return window.fetch(u, { credentials: "same-origin" }).catch(function () {});
    }));
   }).catch(function () {});
  }

  dialog.classList.add("is-slide-ready");
  if (panel.querySelectorAll) {
   panel.querySelectorAll("input,button,select,textarea").forEach(function (control) {
    control.disabled = true;
   });
  }
  var guestBtn = document.getElementById("guest-enter");
  if (guestBtn) guestBtn.hidden = true;
  var forgotBtn = document.getElementById("auth-forgot");
  if (forgotBtn) forgotBtn.hidden = true;
  if (dialog.querySelectorAll) {
   dialog.querySelectorAll(".auth-switch").forEach(function (node) { node.hidden = true; });
  }
  var disclaimer = document.getElementById("auth-disclaimer");
  if (disclaimer) disclaimer.textContent = "身份验证已通过，向右滑动进入 FinAxis。";

  var slot = document.createElement("div");
  slot.className = "glass-slide-slot";
  var slider = makeSlider(document, window, {
   label: "滑动进入 FinAxis",
   pendingLabel: "正在进入…",
   successLabel: "正在进入…",
   pullTarget: dialog,
   onConfirm: async function (sliderEl) {
    var box = sliderEl && sliderEl.getBoundingClientRect ? sliderEl.getBoundingClientRect() : null;
    var root = document.documentElement;
    var palette = (root && root.dataset && root.dataset.palette) || "blue";
    var dark = !!(root && root.dataset && root.dataset.theme === "dark");
    var isReduced = !!(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);
    if (!isReduced && !document.hidden) {
     var cx = box && box.width ? box.left + box.width / 2 : (window.innerWidth || 1280) / 2;
     var cy = box && box.height ? box.top + box.height / 2 : (window.innerHeight || 720) / 2;
     var payload = { x: cx, y: cy, w: box ? box.width : 280, h: box ? box.height : 54, palette: palette, dark: dark, t: Date.now() };
     try {
      sessionStorage.removeItem("xy-cabin-arrival");
      sessionStorage.setItem("xy-cabin-wave-enter", JSON.stringify(payload));
     } catch (_) {}
     if (document.head && typeof document.createElement === "function") {
      var vt = document.createElement("style");
      vt.id = "cabin-vt-nav";
      vt.textContent = "@view-transition{navigation:auto}";
      document.head.appendChild(vt);
     }
     var minPop = new Promise(function (resolve) { setTimeout(resolve, 140); });
     var maxWarm = new Promise(function (resolve) { setTimeout(resolve, 260); });
     await Promise.all([minPop, Promise.race([warm, maxWarm])]);
     if (!("onpagereveal" in window) && window.cabinGlassSweep) {
      window.cabinGlassSweep.sweep({ origin: sliderEl, palette: palette, dark: dark, navigation: true, change: function () {} });
      await new Promise(function (resolve) { setTimeout(resolve, 220); });
     }
    } else {
     try {
      sessionStorage.removeItem("xy-cabin-arrival");
      sessionStorage.removeItem("xy-cabin-wave-enter");
     } catch (_) {}
    }
    navigateToHome();
   }
  });
  slot.appendChild(slider.element);
  submitBtn.hidden = true;
  if (typeof submitBtn.after === "function") submitBtn.after(slot);
  else submitBtn.parentElement.appendChild(slot);
  slider.focus();
  return "slide";
 }, null, true);
 const guest=document.getElementById("guest-enter");
 guest.hidden=false;
 guest.addEventListener?.("click",async()=>{
  guest.disabled=true;
  try{
   await api.request("/api/guest/",{method:"POST",data:{}});
   window.location.reload();
  }catch(error){
   guest.disabled=false;
   const status=document.getElementById("login-status");
   status.textContent=error.message;
   status.hidden=false;
  }
 });
 const requested = new URLSearchParams(window.location.search).get("auth");
 auth.open(requested==="register"||requested==="reset" ? requested : "login");
 if(typeof cabinAtmosphere==="function")cabinAtmosphere(true);
})();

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
 document.querySelectorAll("[data-text]").forEach(function (element) {
  element.textContent = configuration.text[element.dataset.text] || "";
 });
 var auth = createCabinAuth(configuration, document, window, null, api, async function (user) {
  if (!user) return;
  var dialog = document.getElementById("auth-dialog");
  dialog.inert = true;
  // Only a successful sign-in can arm the next page. Never wait on a suspended animation.
  if (dialog.animate && !document.hidden && !matchMedia("(prefers-reduced-motion: reduce)").matches) {
   var timer;
   try {
    var exit = dialog.animate([{opacity:1,transform:"none"},{opacity:0,transform:"scale(.975)"}],
     {duration:155,easing:"cubic-bezier(.4,0,.8,.5)",fill:"forwards"});
    await Promise.race([exit.finished, new Promise(resolve => {timer = setTimeout(resolve, 210)})]);
   } catch (_) { /* A cancelled animation must not cancel sign-in. */ }
   finally { clearTimeout(timer); }
   try { sessionStorage.setItem("xy-cabin-arrival", String(Date.now())); } catch (_) {}
  }
  window.location.reload();
 }, null, true);
 auth.open("login");
})();

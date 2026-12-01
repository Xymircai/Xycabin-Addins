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
 var auth = createCabinAuth(configuration, document, window, null, api, function (user) {
  if (user) window.location.reload();
 }, null, true);
 auth.open("login");
})();

/* Picks the look before the page draws: "retro" (1980s game style, the default)
   or "brand" (taproom-screen branding). ?theme=retro or ?theme=brand switches
   and remembers the choice on this device. Loaded in <head>, not deferred.  */
(function () {
  var p = new URLSearchParams(location.search).get("theme"), t;
  try { if (p) localStorage.setItem("hgb.theme", JSON.stringify(p)); t = p || JSON.parse(localStorage.getItem("hgb.theme") || '"retro"'); }
  catch (e) { t = p || "retro"; }
  if (t !== "brand") t = "retro";
  document.documentElement.setAttribute("data-theme", t);
  window.HGB_THEME = t;
  if (!window.HGB_OWN_CSS) document.write('<link rel="stylesheet" href="css/' + t + '.css?v=20261129-14">');   // the tablet page styles itself
})();

// @ts-check
// theme-early.js — motyw i pomijanie intro ustawiane przed pierwszym malowaniem (anty-FOUC),
// ładowany w <head> bez defer.
// Klucz „excel-workbench-theme”: "light" | "dark" | brak = Systemowy (śledzi
// prefers-color-scheme; nasłuch na żywo robi ui-controls.js → initTheme()).
// Klucz „swb-intro-at-v1”: czas ostatniego odegrania intro / zejścia w tło — powrót < 12 h
// pomija nakładkę #heroSplash przed pierwszym malowaniem (bez mignięcia).
(function () {
  /** @type {string | null} */
  var pref = null;
  try { pref = localStorage.getItem("excel-workbench-theme"); } catch (e) { /* tryb prywatny */ }
  var dark = pref === "dark" || (pref !== "light" && !!(window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches));
  document.documentElement.setAttribute("data-theme", dark ? "dark" : "light");

  var skipIntro = false;
  try {
    if (sessionStorage.getItem("introPlayed")) skipIntro = true;
  } catch (e) { /* pamięć zablokowana */ }
  if (!skipIntro) {
    try {
      if (localStorage.getItem("introPlayed") === "true") {
        skipIntro = true;
      } else {
        var rawAt = localStorage.getItem("swb-intro-at-v1");
        var at = rawAt ? Number(rawAt) : 0;
        var now = Date.now();
        if (at > 0 && Number.isFinite(at) && now - at < 12 * 60 * 60 * 1000 && at <= now + 60000) {
          skipIntro = true;
        }
      }
    } catch (e) { /* tryb prywatny / brak pamięci */ }
  }
  if (skipIntro) document.documentElement.setAttribute("data-skip-intro", "1");
})();

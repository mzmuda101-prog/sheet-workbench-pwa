// intro-playwright.js — film powitalny nie może przytrzymać gotowej aplikacji, gdy sam się zatnie
// (słaby internet, zapchany procesor, przeglądarka bez kodeka). Intro zakrywa całą stronę, więc bez limitu
// człowiek patrzył na czarny ekran do 15 s, a okno hasła leżało pod spodem.
//   node scripts/intro-playwright.js     ENGINE=webkit …
const pw = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LIMIT_MS = 8000; // aplikacja puszcza po 4 s od swojego startu; reszta to zapas na wolny serwer

(async () => {
  const browser = await pw[ENGINE].launch();
  let bad = 0;
  for (const [name, stall] of /** @type {[string, "play" | "file"][]} */ ([["film się wczytał, ale nie gra", "play"], ["pliku filmu nie da się pobrać do końca", "file"]])) {
    const context = await browser.newContext({ viewport: { width: 390, height: 844 }, serviceWorkers: "block" });
    const page = await context.newPage();
    if (stall === "file") await page.route("**/*.mp4", () => {}); // żądanie bez odpowiedzi; strona nie dostaje też „load”
    else await page.addInitScript(() => { HTMLMediaElement.prototype.play = () => new Promise(() => {}); addEventListener("ended", (e) => e.stopImmediatePropagation(), true); });
    await page.goto(APP_URL, { waitUntil: "domcontentloaded" });
    const t0 = Date.now();
    const covered = await page.evaluate(() => document.elementFromPoint(195, 400)?.closest("#heroSplash") !== null);
    await page.waitForFunction(() => !document.elementFromPoint(195, 400)?.closest("#heroSplash"), null, { timeout: LIMIT_MS }).catch(() => {});
    const free = await page.evaluate(() => !document.elementFromPoint(195, 400)?.closest("#heroSplash"));
    const ok = covered && free;
    if (!ok) bad++;
    console.log(`${ok ? "ok" : "✗ "} ${name}: intro zakrywa start (${covered}) i puszcza po ${Date.now() - t0} ms (${free})`);
    await context.close();
  }
  // pełna albo zablokowana pamięć przeglądarki: intro i tak ma zniknąć do końca, bez błędu strony
  for (const [name, method] of /** @type {[string, "setItem" | "getItem"][]} */ ([["pełna", "setItem"], ["zablokowana", "getItem"]])) {
    const page = await (await browser.newContext({ serviceWorkers: "block" })).newPage();
    /** @type {string[]} */ const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.addInitScript((m) => {
      const real = /** @type {any} */ (Storage.prototype[m]);
      Storage.prototype[m] = /** @type {any} */ (function (/** @type {Storage} */ ...a) { if (this === sessionStorage) throw new DOMException(m, m === "setItem" ? "QuotaExceededError" : "SecurityError"); return real.apply(this, a); });
    }, method);
    await page.goto(APP_URL, { waitUntil: "domcontentloaded" });
    await page.waitForFunction(() => !document.body.classList.contains("splashing") && getComputedStyle(/** @type {Element} */ (document.getElementById("heroSplash"))).display === "none", null, { timeout: LIMIT_MS }).catch(() => {});
    const left = await page.evaluate(() => document.body.classList.contains("splashing") || getComputedStyle(/** @type {Element} */ (document.getElementById("heroSplash"))).display !== "none");
    const ok = !left && !errors.length;
    if (!ok) bad++;
    console.log(`${ok ? "ok" : "✗ "} ${name} pamięć przeglądarki: intro znika do końca i bez błędu ${JSON.stringify({ left, errors })}`);
  }
  await browser.close();
  console.log(bad ? `✗ intro (${ENGINE})` : `✅ intro (${ENGINE})`);
  process.exit(bad ? 1 : 0);
})().catch((e) => { console.error(`✗ intro (${ENGINE}):`, e.message); process.exit(1); });

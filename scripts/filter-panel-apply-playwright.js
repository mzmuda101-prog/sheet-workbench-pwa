// filter-panel-apply-playwright.js — panel Filtry: „Filtruj” pod ręką i Enter filtruje
// (testerzy AI 2026-12-11, docs/AUDYT-TESTERZY.md nr 5).
//
// Błąd: na telefonie tekst wpisany w panelu Filtry nie filtrował — przycisk „Filtruj” leżał na
// samym dole długiego panelu (pod filtrami dat i inteligentnymi), a Enter w polu („Szukaj” na
// klawiaturze iPhone'a, enterkeyhint=search) nic nie robił. Po zamknięciu panelu tabela była pełna.
// Bez position:sticky (rozjeżdżał trafianie palcem na iOS, app.css) — stopka wychodzi z przewijanej
// części panelu do stałego dołu, gdy otwarty jest panel Filtry.
//
// Co musi być prawdą (telefon 390×844 i komputer 1280×860):
//   1. po otwarciu panelu Filtry „Filtruj” jest na ekranie i trafialny (bez przewijania),
//   2. Enter w polu „Szukaj” panelu filtruje wiersze,
//   3. panel Sortowanie nie pokazuje stopki filtrów (wraca na swoje miejsce).

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function open(browser, viewport, extra = {}) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport, ...extra });
  await context.addInitScript(() => {
    if (!sessionStorage.getItem("__fpa")) { sessionStorage.setItem("__fpa", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true"); }
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
  await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await sleep(600);
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  return { context, page, errors };
}

const reachable = (page, sel) => page.evaluate((s) => {
  const el = document.querySelector(s);
  if (!el) return { ok: false, why: "brak" };
  const r = el.getBoundingClientRect();
  const x = r.left + r.width / 2, y = r.top + r.height / 2;
  const hit = document.elementFromPoint(x, y);
  return { ok: r.width > 0 && y > 0 && y < innerHeight && !!hit && (hit === el || el.contains(hit)), y: Math.round(y), vh: innerHeight, hit: hit && (hit.id || String(hit.className).slice(0, 40)) };
}, sel);

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };

  for (const [label, viewport, extra] of [["telefon", { width: 390, height: 844 }, { hasTouch: true, isMobile: ENGINE === "chromium" }], ["komputer", { width: 1280, height: 860 }, {}]]) {
    const { context, page, errors } = await open(browser, viewport, extra);
    await page.evaluate(() => /** @type {HTMLElement} */ (document.querySelector('.rb-rail-btn[data-rb-rail="filters"]')).click());
    await sleep(500);
    const r1 = await reachable(page, "#applyFilterBtn");
    ok(`1. ${label}: „Filtruj” na ekranie bez przewijania`, r1.ok, r1);

    const before = await page.evaluate(() => viewRows.length);
    const word = await page.evaluate(() => {
      for (let c = 0; c < currentHeaders.length; c++) { const v = String(getDisplayValue(baseRows[0], c) || ""); if (/[a-ząćęłńóśźż]{3}/i.test(v)) return v; }
      return "";
    });
    await page.focus("#searchQuery");
    await page.fill("#searchQuery", word);
    await page.press("#searchQuery", "Enter");
    await sleep(500);
    const after = await page.evaluate(() => ({ n: viewRows.length, committed: filtersCommitted }));
    ok(`2. ${label}: Enter w polu panelu filtruje („${word}”)`, after.committed && after.n > 0 && after.n < before, { before, ...after });

    const sortBtn = await page.$('.rb-rail-btn[data-rb-rail="sort"]');
    if (sortBtn) {
      await page.evaluate(() => document.querySelector('.rb-rail-btn[data-rb-rail="sort"]').click());
      await sleep(400);
      const foot = await page.evaluate(() => { const el = document.getElementById("applyFilterBtn"); const r = el.getBoundingClientRect(); return r.height > 0 && getComputedStyle(el).visibility !== "hidden"; });
      ok(`3. ${label}: panel Sortowanie bez stopki filtrów`, !foot, foot);
    }
    if (errors.length) fails.push(`${label}: ${errors.join(" | ")}`);
    await context.close();
  }

  await browser.close();
  if (fails.length) { console.log(`❌ filter-panel-apply (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ filter-panel-apply (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });

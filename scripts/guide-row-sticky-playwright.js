// guide-row-sticky-playwright.js — litery kolumn (A, B, C…) zostają u góry także BEZ zamrożenia
// (testerzy AI 2026-12-11, docs/AUDYT-TESTERZY.md nr 6). W Excelu litery są zawsze widoczne;
// u nas znikały po przewinięciu, gdy plik nie miał zamrożonych wierszy (wtedy nie wiadomo,
// jaka to kolumna). Wiersz nagłówka danych dalej przykleja się tylko z „Zablokuj nagłówek”.
//
// Co musi być prawdą (telefon 390 px i komputer), nagłówek odblokowany, tabela przewinięta o 600 px:
//   1. rząd liter jest u góry tabeli (top = top kontenera) i widać w nim „A”,
//   2. wiersz nagłówka danych NIE jest przyklejony (odjechał w górę),
//   3. z „Zablokuj nagłówek” oba rzędy są u góry, nagłówek danych pod literami.

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };

  for (const [label, viewport, extra] of [["telefon", { width: 390, height: 844 }, { hasTouch: true, isMobile: ENGINE === "chromium" }], ["komputer", { width: 1280, height: 860 }, {}]]) {
    const context = await browser.newContext({ serviceWorkers: "block", viewport, ...extra });
    await context.addInitScript(() => { localStorage.clear(); localStorage.setItem("introPlayed", "true"); });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
    await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await sleep(600);
    const geo = () => page.evaluate(() => {
      const wrap = document.getElementById("tableWrap").getBoundingClientRect().top;
      const guide = document.querySelector("#dataTable thead .guide-row th:nth-child(2)");
      const header = document.querySelector("#dataTable thead .header-row th:nth-child(2)");
      return { wrap: Math.round(wrap), guide: Math.round(guide.getBoundingClientRect().top), letter: guide.textContent.trim(), header: Math.round(header.getBoundingClientRect().top), guideH: Math.round(guide.getBoundingClientRect().height) };
    });
    const setFreeze = (on) => page.evaluate((v) => { freezeHeadersEl.checked = v; applyFreezeHeaders(); }, on);
    const scrollTo = (y) => page.evaluate(async (y) => { const w = document.getElementById("tableWrap"); w.scrollTop = y; await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); }, y);

    await setFreeze(false);
    await scrollTo(600);
    await sleep(300);
    const g1 = await geo();
    ok(`1. ${label}: litery u góry po przewinięciu`, Math.abs(g1.guide - g1.wrap) <= 2 && g1.letter === "A", g1);
    ok(`2. ${label}: nagłówek danych odjechał (bez blokady)`, g1.header < g1.wrap, g1);

    // 4. numery wierszy zostają po lewej przy przewijaniu w bok (też bez blokady kolumn)
    await page.evaluate(() => { freezeFirstColEl.checked = false; applyFreezeFirstColumn(); });
    await sleep(200);
    await page.evaluate(async () => { const w = document.getElementById("tableWrap"); w.scrollLeft = 400; await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); });
    await sleep(300);
    const g4 = await page.evaluate(() => {
      const wrap = document.getElementById("tableWrap").getBoundingClientRect().left;
      const tr = [...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].find((x) => x.getBoundingClientRect().top > document.getElementById("tableWrap").getBoundingClientRect().top + 60);
      const head = tr && tr.querySelector("td.row-head");
      const corner = document.querySelector("#dataTable thead .guide-row .corner-cell");
      const hit = head ? document.elementFromPoint(head.getBoundingClientRect().left + 5, head.getBoundingClientRect().top + 5) : null;
      return { wrap: Math.round(wrap), head: head ? Math.round(head.getBoundingClientRect().left) : null, num: head ? head.textContent.trim() : null, corner: corner ? Math.round(corner.getBoundingClientRect().left) : null, onTop: !!hit && (hit === head || head.contains(hit)) };
    });
    ok(`4. ${label}: numery wierszy po lewej po przewinięciu w bok`, g4.head != null && Math.abs(g4.head - g4.wrap) <= 2 && /^\d+$/.test(g4.num || "") && g4.onTop, g4);
    ok(`4. ${label}: narożnik też zostaje`, g4.corner != null && Math.abs(g4.corner - g4.wrap) <= 2, g4);
    await page.evaluate(() => { document.getElementById("tableWrap").scrollLeft = 0; freezeFirstColEl.checked = true; applyFreezeFirstColumn(); });

    await setFreeze(true);
    await scrollTo(0);
    await scrollTo(600);
    await sleep(300);
    const g3 = await geo();
    ok(`3. ${label}: z blokadą litery u góry, nagłówek danych pod nimi`, Math.abs(g3.guide - g3.wrap) <= 2 && Math.abs(g3.header - (g3.guide + g3.guideH)) <= 2, g3);

    if (errors.length) fails.push(`${label}: ${errors.join(" | ")}`);
    await context.close();
  }

  await browser.close();
  if (fails.length) { console.log(`❌ guide-row-sticky (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ guide-row-sticky (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });

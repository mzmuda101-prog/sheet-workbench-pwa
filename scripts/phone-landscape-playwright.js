// phone-landscape-playwright.js — telefon poziomo (844×390, sam dotyk), docs/AUDYT-TESTERZY.md nr 7.
// Wcześniej: tabela miała minimum 420 px (ekran > 768 px szerokości), więc pasek dolny z kartami
// arkuszy wypadał pod ekran; panel boczny startował otwarty jako stały; wstążka była przypięta.
//
// Co musi być prawdą (plik z kilkoma arkuszami):
//   1. pasek dolny mieści się na ekranie, przycisk listy arkuszy (na dotyku zamiast kart) da się stuknąć,
//   2. panel boczny na starcie zamknięty,
//   3. po przewinięciu tabeli rząd poleceń wstążki się chowa, a tabela zajmuje zwolnione miejsce
//      (pasek dolny dalej przy dolnej krawędzi, nie ~50 px wyżej).

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 844, height: 390 }, hasTouch: true, isMobile: ENGINE === "chromium" });
  await context.addInitScript(() => { localStorage.clear(); localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); try { ensureXlsxLibs && ensureXlsxLibs(false); } catch (_) {} });
  await page.setInputFiles("#fileInput", path.join(__dirname, "stress-test-workbench.xlsx"));
  await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 1, null, { timeout: 20000 });
  await page.evaluate(() => loadBtn.click());
  await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 20000 });
  await sleep(800);

  const geo = () => page.evaluate(() => {
    const foot = document.getElementById("tableFoot").getBoundingClientRect();
    // na dotyku karty arkuszy zastępuje przycisk listy arkuszy na dolnym pasku
    const btn = document.getElementById("heroSheetBtn");
    const br = btn?.getBoundingClientRect();
    const hit = br ? document.elementFromPoint(br.left + br.width / 2, br.top + br.height / 2) : null;
    return {
      ih: innerHeight, footBottom: Math.round(foot.bottom),
      sheetsBtn: !!btn?.closest("#tableFoot") && br.height > 0 && br.bottom <= innerHeight + 1 && !!hit && btn.contains(hit),
      sidebarOpen: document.documentElement.classList.contains("sidebar-open") || document.querySelector(".sidebar-open") != null,
      tucked: document.body.classList.contains("rb-tucked"), rbOn: document.body.classList.contains("rb-on"),
      docScroll: document.documentElement.scrollHeight - innerHeight,
    };
  });
  const g1 = await geo();
  ok("0. wstążka włączona", g1.rbOn, g1);
  ok("1. pasek dolny na ekranie", g1.footBottom <= g1.ih && g1.docScroll <= 8, g1);
  ok("1. przycisk arkuszy na dolnym pasku widać i da się go stuknąć", g1.sheetsBtn, g1);
  ok("2. panel boczny na starcie zamknięty", !g1.sidebarOpen, g1);

  await page.evaluate(async () => {
    const w = document.getElementById("tableWrap");
    for (let y = 40; y <= 600; y += 40) { w.scrollTop = y; await new Promise((r) => setTimeout(r, 25)); }
  });
  await sleep(900);
  const g2 = await geo();
  ok("3. po przewinięciu wstążka schowana", g2.tucked, g2);
  ok("3. tabela zajęła miejsce (pasek dolny przy dolnej krawędzi)", g2.footBottom <= g2.ih && g2.ih - g2.footBottom <= 24, g2);

  if (errors.length) fails.push(`błędy strony: ${errors.join(" | ")}`);
  await context.close();
  await browser.close();
  if (fails.length) { console.log(`❌ phone-landscape (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ phone-landscape (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });

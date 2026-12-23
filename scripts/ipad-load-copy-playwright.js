// ipad-load-copy-playwright.js — iPad pionowo (820×1180): po wczytaniu pliku panel boczny nie
// zasłania tabeli, a „Kopiuj” / „Wytnij” bez komórki mówi, co zrobić (testerzy AI 2026-12-11,
// docs/AUDYT-TESTERZY.md nr 15 i uwaga planistki: „panel boczny zakrywa pół siatki”).
//
// Co musi być prawdą:
//   1. po wczytaniu pliku panel-nakładka jest zamknięty,
//   2. „Kopiuj” bez aktywnej komórki → dymek „Najpierw kliknij komórkę…” (dawniej cisza),
//   3. to samo dla „Wytnij”,
//   4. po stuknięciu komórki „Kopiuj” kopiuje (dymek „Skopiowano…”).

const playwright = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const fails = [];
  const ok = (n, c, got) => { console.log(`${c ? "ok  " : "BŁĄD"} ${n}`); if (!c) fails.push(`${n} — ${JSON.stringify(got)}`); };
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 820, height: 1180 }, hasTouch: true, isMobile: ENGINE === "chromium" });
  await context.addInitScript(() => { localStorage.clear(); localStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => {
    window.__t = [];
    const orig = window.toast;
    window.toast = (m, ty, o) => { window.__t.push(String(m)); return orig(m, ty, o); };
  });
  // plik jak z systemu (bez stuknięcia obok panelu, które zamyka nakładkę)
  await page.setInputFiles("#fileInput", require("path").join(__dirname, "fixtures", "virt-merges.xlsx"));
  await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
  await sleep(800);

  const open = await page.evaluate(() => ({ open: document.documentElement.classList.contains("sidebar-open"), drawer: sidebarIsDrawer() }));
  ok("1. po wczytaniu panel-nakładka zamknięty", open.drawer && !open.open, open);

  await page.evaluate(() => { focusedCellState = null; selectedCellState = null; window.__t = []; });
  const tapAct = async (act) => {
    const box = await page.locator(`button[data-rb-act="${act}"]:visible`).first().boundingBox();
    await page.touchscreen.tap(box.x + box.width / 2, box.y + box.height / 2);
    await sleep(400);
  };
  await tapAct("copy");
  const t2 = await page.evaluate(() => window.__t.slice());
  ok("2. Kopiuj bez komórki → „Najpierw kliknij komórkę…”", t2.some((m) => /Najpierw kliknij komórkę/.test(m)), t2);
  await page.evaluate(() => { window.__t = []; });
  await tapAct("cut");
  const t3 = await page.evaluate(() => window.__t.slice());
  ok("3. Wytnij bez komórki → „Najpierw kliknij komórkę…”", t3.some((m) => /Najpierw kliknij komórkę/.test(m)), t3);

  const td = await page.locator('#dataTable tbody tr[data-row-key] td[data-col-index="1"]').nth(2).boundingBox();
  await page.touchscreen.tap(td.x + td.width / 2, td.y + td.height / 2);
  await sleep(300);
  await page.evaluate(() => { window.__t = []; });
  await tapAct("copy");
  const t4 = await page.evaluate(() => [window.__t.slice(), !!(internalClipboard && internalClipboard.tsv)]);
  ok("4. po stuknięciu komórki Kopiuj kopiuje", t4[1] && t4[0].some((m) => /Skopiowano/.test(m)), t4);

  if (errors.length) fails.push(errors.join(" | "));
  await browser.close();
  if (fails.length) { console.log(`❌ ipad-load-copy (${ENGINE}): ${fails.length} błędów`); fails.forEach((f) => console.log("  ✗", f)); process.exit(1); }
  console.log(`✅ ipad-load-copy (${ENGINE}): wszystko przeszło`);
}

run().catch((e) => { console.error(e); process.exit(1); });

// touch-tap-options-playwright.js — stuknięcie PALCEM w pozycję listy pod polem tekstowym działa.
//
// Błąd z testerów AI (2026-12-11, docs/AUDYT-TESTERZY.md nr 1): pozycje miały
// `pointerdown → preventDefault()` (żeby fokus został w polu). W WebKit to przy dotyku kasuje
// też `click`, więc stuknięcie nic nie robiło (w Chromium działało, testy klikały myszą).
// Teraz fokus trzyma `mousedown → preventDefault()`, a stuknięcie dochodzi.
//
// Co musi być prawdą (telefon 390 px, hasTouch, page.touchscreen.tap):
//   1. Wpisywanie: stuknięcie w kandydata „Anna Nowak” przechodzi do pól wiersza,
//   2. Wpisywanie: stuknięcie w „Kolejka: 2 pozycje” otwiera kolejkę,
//   3. szybkie szukanie: stuknięcie w token „@notatka:” wstawia go, fokus zostaje w polu.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const { makeEntryFixture } = require("./entry-fixture");
const path = require("path");
const fs = require("fs");
const os = require("os");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function tapEl(page, selector) {
  const box = await page.locator(selector).first().boundingBox();
  if (!box) throw new Error(`brak elementu ${selector}`);
  await page.touchscreen.tap(box.x + box.width / 2, box.y + box.height / 2);
  await sleep(300);
}

async function run() {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "swb-touch-tap-"));
  const FILE = path.join(tmp, "entry.xlsx");
  makeEntryFixture(FILE);
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext({
    serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: ENGINE !== "firefox",
  });
  await context.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    if (!sessionStorage.getItem("ttInit")) { localStorage.removeItem("excel-workbench-entry"); sessionStorage.setItem("ttInit", "1"); }
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  const failures = [];
  const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}`); if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.setInputFiles("#fileInput", FILE);
  await page.waitForFunction(() => currentHeaderRow === 1 && !!document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 20000 });
  await page.evaluate(() => { sheetEditUi.setMode("edit"); });
  await sleep(300);

  // 1.
  await page.evaluate(() => document.getElementById("entryBtn").click());
  await sleep(300);
  await page.fill("#enTargetInput", "anna");
  await sleep(200);
  await tapEl(page, "#enCandidates [data-en-row]");
  const s1 = await page.evaluate(() => window.__entry.state());
  ok("1. stuknięcie w kandydata otwiera pola wiersza", s1.step === 2, s1.step);

  // 2.
  await page.evaluate(() => { window.__entry.close(); window.__entry.ui.step = 1; window.__entry.open(); });
  await sleep(300);
  await page.fill("#enTargetInput", "Jan Kowalski, Anna Nowak");
  await sleep(200);
  await tapEl(page, "#enCandidates [data-en-queue]");
  const s2 = await page.evaluate(() => window.__entry.state());
  ok("2. stuknięcie w „Kolejka” otwiera kolejkę", s2.step === "queue", s2.step);
  await page.evaluate(() => window.__entry.close());

  // 3. (plik z notatką — token @notatka podpowiada się tylko, gdy arkusz ma notatki)
  await page.setInputFiles("#fileInput", path.join(__dirname, "fixtures", "openpyxl-features.xlsx"));
  await page.waitForFunction(() => document.getElementById("fileNameText")?.textContent?.includes("openpyxl"), null, { timeout: 20000 });
  await sleep(600);
  await page.evaluate(() => { const q = document.getElementById("quickSearch"); q.value = ""; q.focus(); });
  await page.keyboard.type("@n", { delay: 20 });
  await sleep(400);
  await tapEl(page, "#qsLiveResults .qs-token-item");
  const v3 = await page.inputValue("#quickSearch");
  const f3 = await page.evaluate(() => document.activeElement?.id);
  ok("3. stuknięcie w token wstawia go, fokus zostaje", /^@notatka/.test(v3) && f3 === "quickSearch", { v3, f3 });

  ok("bez błędów JS", errors.length === 0, errors);
  await browser.close();
  fs.rmSync(tmp, { recursive: true, force: true });
  if (failures.length) {
    console.error(`\n❌ touch-tap-options (${ENGINE}):\n  ${failures.join("\n  ")}`);
    process.exit(1);
  }
  console.log(`\n✅ touch-tap-options (${ENGINE})`);
}

run().catch((e) => { console.error(e); process.exit(1); });

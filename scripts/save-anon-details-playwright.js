// save-anon-details-playwright.js — drobiazgi zapisu i anonimizacji, w których coś dzieje się w trakcie czekania:
// jedno pytanie o nazwę przy podwójnym „Zapisz” (Safari), zasłona w czasie liczenia formuł, „Ostatnio otwierane” po szybkiej
// zmianie pliku, okno anonimizacji przy otwarciu innego pliku.
//   node scripts/save-anon-details-playwright.js     ENGINE=webkit …

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `drobiazgi zapisu i anonimizacji (${ENGINE})`;
const fails = [];
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 110000).unref();

const book = (rows) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Dane");
  return XLSX.write(wb, { type: "base64", bookType: "xlsx" });
};
const A = book([["Imię i nazwisko", "Kwota"], ["Jan Kowalski", 1], ["Anna Nowak", 1]]);
const B = book([["Towar", "Kwota"], ["Krzesło", 2], ["Stół", 2]]);

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } })).newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(({ A, B }) => {
    document.getElementById("heroSplash")?.remove();
    HTMLAnchorElement.prototype.click = function () { T.down++; };
    window.T = {
      down: 0,
      open: (/** @type {string} */ name) => { setDirtyState(false); return window.handleFile(new File([Uint8Array.from(atob(name[0] === "A" ? A : B), (x) => x.charCodeAt(0))], name)); },
      edit: (/** @type {number} */ v) => { workbook.Sheets.Dane.B2 = { t: "n", v }; recordPendingEdit("Dane", "B2", { t: "n", v }); setDirtyState(true); },
      until: async (/** @type {() => any} */ f) => { for (let i = 0; i < 400; i++) { if (await f()) return; await new Promise((r) => setTimeout(r, 25)); } throw new Error(`nie doczekano: ${f}`); },
    };
  }, { A, B });
  const open = async (name) => { await page.evaluate(async (n) => { await ensureXlsxLibs(true); await T.open(n); openDefaultSheet(); }, name); await page.waitForFunction(() => currentDisplayModel); await settled(page); };

  // ── jedno pytanie o nazwę ──
  if (ENGINE === "webkit") {
    await open("A.xlsx");
    await page.evaluate(() => { const ask = promptSaveAsName; T.asked = 0; window.promptSaveAsName = (...a) => { T.asked++; return ask(...a); }; });
    const modal = page.locator("#saveAsModal:not(.hidden)");
    for (const [how, first] of [["⌘S i ⌘S", () => page.keyboard.press("Meta+s")], ["„Zapisz” z pytania o niezapisane zmiany i ⌘S", () => page.evaluate(() => { window.__saving = appSaveBeforeLeaving(); })]]) {
      await page.evaluate(() => { T.asked = T.down = 0; T.edit(5); });
      await first(); await modal.waitFor();
      await page.keyboard.press("Meta+s");
      await page.press("#saveAsNameInput", "Enter");
      await page.waitForFunction(() => T.down > 0 && !saveLast || T.asked > 1);
      ok(`${how}: jedno pytanie o nazwę i jeden plik`, await page.evaluate(() => [T.asked, T.down, document.getElementById("saveAsModal").classList.contains("hidden")]), [1, 1, true]);
      await page.evaluate(() => closeSaveAsModal(null));
    }
  }

  // ── formuły liczą się w tle, a zapis na nie czeka: tabeli nie da się kliknąć od pierwszej chwili ──
  await open("A.xlsx");
  ok("zapis czeka na formuły: zasłona z napisem jest od razu, a po zapisie znika", await page.evaluate(async () => {
    const overlay = /** @type {HTMLElement} */ (document.getElementById("loadingOverlay"));
    let done = () => {};
    fcWasmInFlight = new Promise((r) => { done = () => { fcWasmInFlight = null; r(); }; });
    const saving = downloadWorkbook("a.xlsx", "xlsx");
    const t0 = performance.now(); // krócej niż zwykła zwłoka zasłony (90 ms), liczone zegarem przeglądarki: zegary o tym samym czasie idą po kolei
    await new Promise((r) => setTimeout(r, 1));
    const covered = !!document.elementFromPoint(500, 400)?.closest("#loadingOverlay");
    const out = [covered || `bez zasłony po ${Math.round(performance.now() - t0)} ms`, document.getElementById("loadingText")?.textContent];
    done(); await saving;
    return [...out, overlay.classList.contains("hidden")];
  }), [true, "Zapisywanie pliku...", true]);

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

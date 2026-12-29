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

  // ── „Ostatnio otwierane”: zapisany plik ma na liście zapisaną treść, także gdy otwarty jest już następny ──
  const recent = () => page.evaluate(async () => {
    const recs = await swbRecent._list();
    return Promise.all(recs.map(async (r) => {
      const bytes = await new Promise((res) => { const q = indexedDB.open("swb-recent"); q.onsuccess = () => { const g = q.result.transaction("bytes").objectStore("bytes").get(r.id); g.onsuccess = () => { q.result.close(); res(g.result); }; }; });
      return [r.name, XLSX.read(bytes, { type: "array" }).Sheets.Dane.B2.v];
    }));
  });
  const listed = async (want) => { await page.waitForFunction(async (n) => (await swbRecent._list()).some((r) => r.name === n), want).catch(() => {}); };
  await page.evaluate(async () => { // koniec zapisu czeka, aż test go puści
    window.__write = writeBytesToHandle;
    window.writeBytesToHandle = () => new Promise((r) => { T.finish = r; });
    T.handle = (/** @type {string} */ name) => ({ name, queryPermission: async () => "granted" });
    const put = IDBObjectStore.prototype.put; // udawanego uchwytu nie da się zapisać w bazie; prawdziwy się da
    IDBObjectStore.prototype.put = function (/** @type {any} */ v, ...k) { return put.call(this, v?.handle ? { ...v, handle: null } : v, ...k); };
  });
  await open("A lista.xlsx"); await listed("A lista.xlsx");
  await page.evaluate(async () => { T.edit(777); currentFileHandle = saveInPlaceConfirmedHandle = T.handle("A lista.xlsx"); window.__saving = saveWorkbook(); await T.until(() => T.finish); });
  await open("B lista.xlsx"); await listed("B lista.xlsx");
  await page.evaluate(async () => { T.finish(); await window.__saving; await T.until(async () => (await swbRecent._list()).find((r) => r.name === "A lista.xlsx").key.split("|")[1] !== String(0)); await new Promise((r) => setTimeout(r, 300)); });
  ok("zapis A skończony po otwarciu B: A ma zapisaną treść, B swoją i jest u góry", (await recent()).filter(([n]) => /lista/.test(n)), [["B lista.xlsx", 2], ["A lista.xlsx", 777]]);
  // zapis tuż po otwarciu, zanim plik w ogóle trafi na listę
  await page.evaluate(async () => {
    const bytes = File.prototype.arrayBuffer; let reads = 0;
    File.prototype.arrayBuffer = async function () { const b = await bytes.call(this); if (++reads === 2) await new Promise((r) => { T.record = r; }); return b; };
    await T.open("A szybki.xlsx"); openDefaultSheet(); await T.until(() => T.record);
    File.prototype.arrayBuffer = bytes;
    T.edit(888); currentFileHandle = saveInPlaceConfirmedHandle = T.handle("A szybki.xlsx");
    window.writeBytesToHandle = async () => {};
    await saveWorkbook(); await T.open("B szybki.xlsx");
    T.record();
  });
  await listed("A szybki.xlsx"); await listed("B szybki.xlsx");
  await page.waitForTimeout(400); // dopisanie zapisanej wersji do gotowego już wpisu
  ok("zapis A przed wpisaniem go na listę, potem szybko B: A ma zapisaną treść", (await recent()).filter(([n]) => /szybki/.test(n)).sort(), [["A szybki.xlsx", 888], ["B szybki.xlsx", 2]]);
  await page.evaluate(() => { window.writeBytesToHandle = window.__write; });

  // ── inny plik przy otwartym oknie anonimizacji: plan poprzedniego nie może trafić do nowego ──
  const scanned = () => page.evaluate(async () => { swbAnon.open({ scope: "file" }); document.getElementById("anonScanBtn")?.click(); await T.until(() => swbAnon.state.plan?.changes.length); swbAnon.state.output = "inplace"; });
  const inB = () => page.evaluate(async () => { document.getElementById("anonRunBtn")?.click(); await new Promise((r) => setTimeout(r, 100)); return [!!document.getElementById("anonRunBtn")?.offsetParent, swbAnon.state.plan, workbook.Sheets.Dane.A2.v, Object.values(pendingEdits).flatMap((x) => Object.keys(x)), hasUnsavedChanges]; });
  const clean = [false, null, "Krzesło", [], false];
  await open("A.xlsx"); await scanned(); await open("B.xlsx");
  ok("inny plik przy gotowym planie: nie ma czego uruchomić, plik bez zmian", await inB(), clean);
  await open("A.xlsx");
  await page.evaluate(async () => { // skan jeszcze trwa
    swbAnon.open({ scope: "file" });
    const real = performance.now, timeout = window.setTimeout; let far = 0;
    /** @type {(() => void) | null} */
    let goOn = null;
    performance.now = () => (far += 100); // skan oddaje sterowanie po pierwszej komórce i czeka, aż go puścimy
    window.setTimeout = /** @type {any} */ ((/** @type {any} */ f, /** @type {number} */ ms) => { if (ms === 0 && !goOn) { goOn = f; return 0; } return timeout(f, ms); });
    document.getElementById("anonScanBtn")?.click();
    performance.now = real; window.setTimeout = timeout;
    if (!goOn) throw new Error("skan się nie zatrzymał");
    await T.open("B.xlsx"); openDefaultSheet(); /** @type {any} */ (goOn)(); await new Promise((r) => setTimeout(r, 300));
  });
  await settled(page);
  ok("inny plik w trakcie skanowania: spóźniony skan nie tworzy planu", await inB(), clean);
  await open("A.xlsx");
  ok("okno przywracania z klucza też się zamyka", await page.evaluate(async () => { swbAnon.openRestore(); await T.open("B.xlsx"); return document.getElementById("anonRestoreModal")?.classList.contains("hidden"); }), true);
  // ten sam plik wczytany od nowa po operacji na wierszach to nie jest inny plik
  await open("A.xlsx"); await scanned();
  ok("ten sam plik po wstawieniu wiersza: okno i plan zostają", await page.evaluate(async () => { await swbRowOpsUi.run("ins", "row", "before"); await T.until(() => !swbSheetOpsUi.isBusy()); return document.getElementById("anonModal")?.classList.contains("hidden") || !swbAnon.state.plan; }), false);
  await page.evaluate(() => swbAnon.close());

  // ── okno otwarte na nowo przy pytaniu przed kopią: nagłówki dalej są nagłówkami, a nie wyciekiem ──
  const headed = book([["Kowalski", "Kwota"], ["Jan Kowalski", 1], ["Anna Nowak", 1]]);
  ok("kopia, okno otwarte na nowo w trakcie pytania: nagłówek „do sprawdzenia”, bez wycieku", await page.evaluate(async (b64) => {
    setDirtyState(false); await window.handleFile(new File([Uint8Array.from(atob(b64), (x) => x.charCodeAt(0))], "A.xlsx")); openDefaultSheet(); await T.until(() => currentDisplayModel);
    window.saveFile = null;
    if (canFSA) window.showSaveFilePicker = async () => ({ name: "kopia.xlsx", createWritable: async () => ({ write: async () => {}, close: async () => {} }) });
    swbAnon.open({ scope: "file" }); document.getElementById("anonScanBtn")?.click(); await T.until(() => swbAnon.state.plan?.changes.length);
    swbAnon.state.output = "copy"; swbAnon.lastReport = null;
    const ask = swbConfirmPlainCopy;
    window.swbConfirmPlainCopy = async () => { swbAnon.close(); swbAnon.open({ scope: "file" }); return true; };
    document.getElementById("anonRunBtn")?.click();
    await T.until(() => swbAnon.lastReport);
    window.swbConfirmPlainCopy = ask; swbAnon.close();
    return [swbAnon.lastReport?.leaks.flatMap((/** @type {any} */ e) => e.items.map((/** @type {any} */ i) => i.term)), swbAnon.lastReport?.structural.length > 0];
  }, headed), [[], true]);
  ok("przywracanie z klucza bez otwartego pliku: komunikat zamiast błędu", await page.evaluate(() => {
    const wb = workbook; workbook = null;
    try { return swbAnon.restoreFromKey({ changes: [{ sheet: "Dane", r: 1, c: 0, before: "a", after: "b" }] }).map((/** @type {HTMLElement} */ n) => n.textContent); } catch (e) { return e.name; } finally { workbook = wb; }
  }), ["Najpierw otwórz plik."]);

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

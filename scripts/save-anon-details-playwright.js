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
const PEOPLE = book([["Imię i nazwisko", "Kwota"], ["Ewa Zielińska", 3], ["Piotr Wójcik", 3]]);
const NOTES = book([["Imię i nazwisko", "Uwagi"], ["Jan Kowalski", "wczoraj rozmawiałem z panią Teresą o zmianie terminu"], ["Anna Nowak", "prosi o telefon w sprawie nowej umowy do piątku"]]);
const B = book([["Towar", "Kwota"], ["Krzesło", 2], ["Stół", 2]]);

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } })).newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(({ A, B, PEOPLE, NOTES }) => {
    document.getElementById("heroSplash")?.remove();
    HTMLAnchorElement.prototype.click = function () { T.down++; };
    window.T = {
      down: 0,
      pick: () => { setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows[0]), 0); },
      open: (/** @type {string} */ name) => { setDirtyState(false); return window.handleFile(new File([Uint8Array.from(atob(name === "B osoby.xlsx" ? PEOPLE : name === "A uwagi.xlsx" ? NOTES : name[0] === "A" ? A : B), (x) => x.charCodeAt(0))], name)); },
      edit: (/** @type {number} */ v) => { workbook.Sheets.Dane.B2 = { t: "n", v }; recordPendingEdit("Dane", "B2", { t: "n", v }); setDirtyState(true); },
      until: async (/** @type {() => any} */ f) => { for (let i = 0; i < 400; i++) { if (await f()) return; await new Promise((r) => setTimeout(r, 25)); } throw new Error(`nie doczekano: ${f}`); },
    };
  }, { A, B, PEOPLE, NOTES });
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
    await page.evaluate(() => { T.asked = T.down = 0; T.edit(6); });
    await page.keyboard.press("Meta+s"); await modal.waitFor();
    await page.press("#saveAsNameInput", "Escape");
    await page.waitForFunction(() => !saveLast);
    await page.keyboard.press("Meta+s"); await modal.waitFor();
    await page.press("#saveAsNameInput", "Enter");
    await page.waitForFunction(() => T.down > 0 && !saveLast);
    ok("Anuluj, potem znowu ⌘S: pyta drugi raz i zapisuje", await page.evaluate(() => [T.asked, T.down]), [2, 1]);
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
  await page.evaluate(async () => {
    const key = async () => (await swbRecent._list()).find((r) => r.name === "A lista.xlsx").key;
    const old = await key();
    T.finish(); await window.__saving; await T.until(async () => (await key()) !== old);
  });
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
    await T.open("B.xlsx"); openDefaultSheet();
    const status = /** @type {HTMLElement} */ (document.querySelector("#anonModal .anon-status"));
    T.statusB = [status.textContent]; status.textContent = "napis B";
    /** @type {any} */ (goOn)(); await new Promise((r) => setTimeout(r, 300));
    T.statusB.push(status.textContent);
  });
  ok("spóźniony skan nie rusza napisu w oknie nowego pliku", await page.evaluate(() => T.statusB), ["", "napis B"]);
  await settled(page);
  ok("inny plik w trakcie skanowania: spóźniony skan nie tworzy planu", await inB(), clean);
  await open("A.xlsx");
  ok("okno przywracania z klucza też się zamyka", await page.evaluate(async () => { swbAnon.openRestore(); await T.open("B.xlsx"); return document.getElementById("anonRestoreModal")?.classList.contains("hidden"); }), true);
  // ten sam plik wczytany od nowa po operacji na wierszach: okno zostaje, ale adresy z planu są już nieaktualne
  const col = () => page.evaluate(() => ["A2", "A3", "A4"].map((a) => workbook.Sheets.Dane[a]?.v ?? null));
  const runIt = () => page.evaluate(async () => { document.getElementById("anonRunBtn")?.click(); await new Promise((r) => setTimeout(r, 100)); });
  const state = () => page.evaluate(() => [!document.getElementById("anonModal")?.classList.contains("hidden"), !!swbAnon.state.plan]);
  await open("A.xlsx"); await scanned();
  await page.evaluate(async () => { T.pick(); await swbRowOpsUi.run("ins", "row", "before"); await T.until(() => !swbSheetOpsUi.isBusy()); });
  ok("ten sam plik po wstawieniu wiersza: okno zostaje, plan znika", [await state(), await col()], [[true, false], [null, "Jan Kowalski", "Anna Nowak"]]);
  await scanned();
  await page.keyboard.press("ControlOrMeta+z");
  await page.waitForFunction(() => workbook.Sheets.Dane.A2?.v === "Jan Kowalski" && !swbSheetOpsUi.isBusy());
  ok("⌘Z cofa wstawiony wiersz przy otwartym oknie: plan znika", await state(), [true, false]);
  await runIt();
  ok("⌘Z, potem „Anonimizuj”: nic nie trafia pod stare adresy", await col(), ["Jan Kowalski", "Anna Nowak", null]);
  await scanned(); await runIt();
  ok("po ponownym „Skanuj” obie osoby zamienione na swoich miejscach", (await col()).map((v) => v && /Kowalski|Nowak/.test(v) ? "nazwisko" : !!v), [true, true, false]);
  // Cofnij zwykłego wpisu: komórka pusta przy skanowaniu ma znowu nazwisko, a planu to nie obejmuje
  await open("A.xlsx");
  await page.evaluate(() => { swbAnon.close(); T.pick(); giveGridDomFocus(); });
  await page.keyboard.press("Delete");
  await page.waitForFunction(() => !workbook.Sheets.Dane.A2?.v);
  await scanned();
  await page.keyboard.press("ControlOrMeta+z");
  await page.waitForFunction(() => workbook.Sheets.Dane.A2?.v === "Jan Kowalski");
  await runIt();
  ok("⌘Z przywraca nazwisko po skanowaniu: zamiast zmian prośba o nowy skan", [await state(), await col()], [[true, false], ["Jan Kowalski", "Anna Nowak", null]]);
  // kopia: wiersz przesuwa się, gdy okno pyta przed zapisem
  await scanned();
  ok("wstawiony wiersz w trakcie pytania przed kopią: kopia nie powstaje", await page.evaluate(async () => {
    const ask = swbConfirmPlainCopy, build = window.buildPatchedXlsx; let built = 0;
    swbAnon.state.output = "copy";
    window.buildPatchedXlsx = (...a) => { built++; return build(...a); };
    let asked = false;
    window.swbConfirmPlainCopy = async () => { T.pick(); await swbRowOpsUi.run("ins", "row", "before"); await T.until(() => !swbSheetOpsUi.isBusy()); built = 0; asked = true; return true; };
    document.getElementById("anonRunBtn")?.click();
    await T.until(() => asked); await new Promise((r) => setTimeout(r, 200));
    window.swbConfirmPlainCopy = ask; window.buildPatchedXlsx = build;
    return [built, swbAnon.state.plan];
  }), [0, null]);

  // ── zadania z pliku A kończą się, gdy w oknie jest już plik B ──
  const people = "B osoby.xlsx";
  const scanB = async () => { await open(people); await page.evaluate(async () => { document.getElementById("anonScanBtn")?.click(); await T.until(() => swbAnon.state.plan?.changes.length); }); };
  await open("A.xlsx"); await scanned();
  await page.evaluate(async () => { // zapis klucza czeka, aż test go puści
    const enc = SwbAnonTools.encryptReverseKey;
    SwbAnonTools.encryptReverseKey = async (...a) => { await new Promise((r) => { T.key = r; }); SwbAnonTools.encryptReverseKey = enc; T.keyDone = true; return enc(...a); };
    Object.assign(swbAnon.state, { output: "inplace", keyOn: true, keyPass: "haslo-testowe", keyPass2: "haslo-testowe" });
    if (canFSA) window.showSaveFilePicker = async (/** @type {any} */ o) => ({ name: o.suggestedName, createWritable: async () => ({ write: async () => {}, close: async () => { T.keyName = o.suggestedName; } }) });
    else { const c = HTMLAnchorElement.prototype.click; HTMLAnchorElement.prototype.click = function () { T.keyName = this.download; return c.call(this); }; }
    document.getElementById("anonRunBtn")?.click(); await T.until(() => T.key);
  });
  await scanB();
  ok("klucz pliku A zapisany po zeskanowaniu B: plan B zostaje, raportu A nie ma", await page.evaluate(async () => {
    const plan = swbAnon.state.plan;
    T.key(); await T.until(() => T.keyName); await new Promise((r) => setTimeout(r, 200));
    swbAnon.state.keyOn = false;
    return [swbAnon.state.plan === plan, !!document.getElementById("anonReport"), /^A/.test(T.keyName), workbook.Sheets.Dane.A2.v];
  }), [true, false, true, "Ewa Zielińska"]);
  await open("A.xlsx"); await scanned();
  await page.evaluate(async () => { // zapis kopii czeka na dysk, a w Safari (samo pobranie) na zapis klucza
    const st = swbAnon.state; st.output = "copy"; swbAnon.lastReport = null; T.disk = null;
    if (!canFSA) { st.keyOn = true; SwbAnonTools.encryptReverseKey = () => new Promise((r) => { T.disk = () => r("{}"); }); }
    else window.showSaveFilePicker = async () => ({ name: "A kopia.xlsx", createWritable: async () => ({ write: async () => {}, close: () => new Promise((r) => { T.disk = r; }) }) });
    document.getElementById("anonRunBtn")?.click(); await T.until(() => T.disk);
  });
  await scanB();
  ok("kopia pliku A zapisana po zeskanowaniu B: plan i napis B zostają, zamiast raportu dymek z nazwą kopii", await page.evaluate(async () => {
    const plan = swbAnon.state.plan, status = /** @type {HTMLElement} */ (document.querySelector("#anonModal .anon-status"));
    status.textContent = "napis B"; T.disk(); await T.until(() => swbAnon.lastReport); await new Promise((r) => setTimeout(r, 100));
    swbAnon.state.keyOn = false;
    return [swbAnon.state.plan === plan, status.textContent, !!document.getElementById("anonReport"), /Zapisano: A [^.]*\.xlsx/.test(document.body.textContent || "")];
  }), [true, "napis B", false, true]);
  ok("inny plik w trakcie składania kopii: kopia się zatrzymuje", await page.evaluate(async () => {
    const build = window.buildPatchedXlsx;
    window.buildPatchedXlsx = async (...a) => { const b = await build(...a); await T.open("A.xlsx"); return b; };
    try { return await swbAnon.buildCopyBytes({ changes: [], session: null }, {}, true).then(() => "kopia", (e) => e.name); } finally { window.buildPatchedXlsx = build; }
  }), "AbortError");

  // AI szuka nazwisk w pliku A, a w oknie jest już B
  await page.evaluate(() => {
    T.ai = []; LocalAI.ensure = async () => true;
    LocalAI.json = (/** @type {any} */ o) => new Promise((r) => { T.ai.push({ signal: o.signal, answer: () => r({ value: { znalezione: [{ nr: 1, typ: "osoba", tekst: "Teresą" }] } }) }); });
  });
  const aiState = () => page.evaluate(() => { const s = swbAnon.state; return [s.aiTerms.size, s.aiMsg, s.seed, s.aiBusy, s.cmdResult, document.querySelector("#anonModal .anon-status")?.textContent]; });
  const aiA = async () => { await open("A uwagi.xlsx"); await scanned(); await page.evaluate(async () => { T.ai = []; document.getElementById("anonAiRun")?.click(); await T.until(() => T.ai.length); }); };
  await aiA(); await open(people);
  ok("AI w toku, inny plik: AI przerwane, stan czysty", [await page.evaluate(() => T.ai[0].signal.aborted), await aiState()], [true, [0, "", null, false, null, ""]]);
  await scanB();
  ok("spóźniona odpowiedź AI z pliku A: nic nie zmienia w B", [await page.evaluate(async () => { const plan = swbAnon.state.plan; T.ai[0].answer(); await new Promise((r) => setTimeout(r, 100)); return swbAnon.state.plan === plan; }), (await aiState()).slice(0, 2)], [true, [0, ""]]);
  await aiA();
  const foundA = await page.evaluate(async () => { T.ai[0].answer(); await T.until(() => !swbAnon.state.aiBusy); return [swbAnon.state.aiTerms.size, !!swbAnon.state.aiMsg]; });
  await open(people);
  ok("AI skończone w A, inny plik: propozycje i komunikat znikają", [foundA, await aiState()], [[1, true], [0, "", null, false, null, ""]]);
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

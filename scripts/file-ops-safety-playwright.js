// file-ops-safety-playwright.js — wstawianie wiersza, Cofnij i inne operacje wczytują plik od nowa. Nieudane wczytanie nic nie zmienia,
// w trakcie nie da się pisać, inny plik czeka na swoją kolej, anonimizacja dalej czyści ślady, „niezapisane” mówi prawdę.
//   node scripts/file-ops-safety-playwright.js     ENGINE=webkit …     PART=blad | pisanie | inny-plik | anonim | czyszczenie | niezapisane | zapis | podmiana | podmiana-haslo

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const PART = process.env.PART || "";
const part = (name) => !PART || PART === name;
const LABEL = `wczytywanie pliku od nowa (${ENGINE}${PART ? `, ${PART}` : ""})`;
const fails = [];
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got).slice(0, 400)}, ma być: ${JSON.stringify(want).slice(0, 400)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 110000).unref();

const book = (sheets, props) => {
  const wb = XLSX.utils.book_new();
  for (const [name, ws] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, ws, name);
  if (props) wb.Props = props;
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
};
const grid = (rows, base = 5) => {
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga"], ...Array.from({ length: rows }, (_, i) => [i + 1, "ABC"[i % 3], base, base + i])]);
  ws.F2 = { t: "n", f: "SUM(C2:C9)", v: base * 8 };
  ws["!ref"] = `A1:F${rows + 1}`;
  return ws;
};
const PEOPLE = ["Jan Kowalski", "Anna Nowak", "Piotr Zieliński"];
const peopleBook = async () => {
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Imię i nazwisko", "Kwota"], ...PEOPLE.map((p, i) => [i + 1, p, 100 * (i + 1)])]);
  ws.C2.c = [{ a: "Jan Kowalski", t: "Zadzwonić: Anna Nowak" }];
  const zip = await JSZip.loadAsync(book({ Klienci: ws, Inne: grid(5) }, { Author: "Jan Kowalski", LastAuthor: "Anna Nowak", Title: "Umowa Jan Kowalski" }));
  const path = "xl/worksheets/sheet1.xml";
  const xml = await zip.file(path).async("string");
  zip.file(path, xml.replace(/(<\/sheetData>(?:<mergeCells[\s\S]*?<\/mergeCells>)?)/, "$1<headerFooter><oddHeader>&amp;CLista: Jan Kowalski</oddHeader></headerFooter>"));
  return zip.generateAsync({ type: "nodebuffer" });
};

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } })).newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await autoAnswerAppDialogs(page);
  await page.goto(APP_URL);
  await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    window.fxText = () => /** @type {any} */ (document.getElementById("formulaInput")).value;
    window.T = {
      pick(ref) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      file: (b64, name) => new File([Uint8Array.from(atob(b64), (x) => x.charCodeAt(0))], name),
      cells: () => Object.fromEntries(workbook.SheetNames.map((n) => [n, Object.fromEntries(Object.entries(workbook.Sheets[n]).filter(([k, c]) => k[0] !== "!" && c.v != null && c.v !== "").map(([k, c]) => [k, c.f ? `=${c.f}|${c.v}` : String(c.v)]).sort())])),
      // wszystko, co ma zostać nietknięte po nieudanym wczytaniu
      all: () => ({
        cells: T.cells(), shown: baseRows.map((r) => [r.rowIndex0, ...r.display]), edits: Object.fromEntries(Object.entries(JSON.parse(JSON.stringify(pendingEdits))).filter(([, e]) => Object.keys(e).length)), layout: JSON.parse(JSON.stringify(pendingLayout)), size: originalFileBytes.length,
        undo: undoStack.map((s) => [!!s.file, s.changes.map((c) => c.cellRef), s.workbook === workbook]), redo: redoStack.map((s) => [!!s.file, s.changes.map((c) => c.cellRef), s.workbook === workbook]),
        name: currentFileName, sheet: currentSheetName, options: [...sheetSelect.options].map((o) => o.value), dirty: hasUnsavedChanges, headerRow: currentHeaderRow, query: searchQueryEl.value, view: viewRows.length,
        cf: currentCFRules ? currentCFRules.size : 0, dv: dvRulesBySheet ? dvRulesBySheet.size : 0,
      }),
      // jedno nieudane wczytanie: przed podmianą skoroszytu, tuż po niej albo dopiero przy wczytywaniu arkusza
      fired: 0,
      fail(where) {
        const once = (name) => { const f = window[name]; window[name] = (...a) => { window[name] = f; T.fired += 1; void a; throw new Error("Out of memory"); }; };
        once({ odczyt: "readWorkbookFile", reguły: "buildDataValidations", podmiana: "collectWorkbookStats", poprawki: "swbChangedShift", arkusz: "buildRowsAsync" }[where]);
      },
    };
  });
  const idle = async () => { await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy() && currentDisplayModel); await settled(page); };
  const load = async (name, buffer) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await idle();
    await page.evaluate(() => sheetEditUi.setMode("edit"));
  };
  const pick = (ref) => page.evaluate((r) => T.pick(r), ref);
  const type = async (ref, text) => { await pick(ref); await page.keyboard.type(text); await page.keyboard.press("Enter"); await idle(); };
  const op = async (kind, axis, ref) => { await pick(ref); await page.evaluate(([k, a]) => swbRowOpsUi.run(k, a, "before"), [kind, axis]); await idle(); };
  const undo = async () => { await page.evaluate(() => { undoLast(); }); await idle(); };
  const redo = async () => { await page.evaluate(() => { redoLast(); }); await idle(); };
  const fail = async (where, run) => { const n = await page.evaluate((w) => { T.fail(w); return T.fired; }, where); await run(); if (await page.evaluate(() => T.fired) !== n + 1) throw new Error(`błąd (${where}) nie wypadł`); };
  const all = () => page.evaluate(() => T.all());
  const diff = (a, b) => Object.keys(a).filter((k) => JSON.stringify(a[k]) !== JSON.stringify(b[k]));
  // to, co trafiłoby do zapisanego pliku
  const saved = async () => Buffer.from(await page.evaluate(async () => { const u8 = new Uint8Array(await buildOutputBytes("xlsx")); let out = ""; for (let i = 0; i < u8.length; i += 8192) out += String.fromCharCode(...u8.subarray(i, i + 8192)); return btoa(out); }), "base64");
  // wolne wczytywanie, jak przy pliku 7 MB: `ms` przed każdym kolejnym odczytem pliku
  const slow = (ms) => page.evaluate((n) => { window.__read = window.__read || readWorkbookFile; window.readWorkbookFile = async (...a) => { await new Promise((r) => setTimeout(r, n)); return window.__read(...a); }; }, ms);
  const two = () => book({ Dane: grid(20), Drugi: grid(8, 3) });

  // ── nieudane wczytanie ──
  if (part("blad")) {
    for (const where of ["odczyt", "reguły", "podmiana", "poprawki", "arkusz"]) {
      await load("awaria.xlsx", two());
      const start = await page.evaluate(() => T.cells());
      await type("C6", "100"); await type("C9", "200");
      const before = await page.evaluate(() => T.cells());
      await op("ins", "row", "B4"); await type("C4", "9");
      await undo();
      const inserted = await all();
      await fail(where, () => undo());
      ok(`Cofnij, błąd (${where}): nic się nie zmieniło`, diff(inserted, await all()), []);
      await undo();
      ok(`Cofnij, błąd (${where}): następne Cofnij cofa wstawienie`, await page.evaluate(() => T.cells()), before);
      const undone = await all();
      await fail(where, () => redo());
      ok(`Ponów, błąd (${where}): nic się nie zmieniło`, diff(undone, await all()), []);
      await redo();
      ok(`Ponów, błąd (${where}): następne Ponów wstawia wiersz`, await page.evaluate(() => T.cells()), inserted.cells);
      await fail(where, () => op("del", "row", "B7"));
      ok(`usunięcie wiersza, błąd (${where}): nic się nie zmieniło`, diff(inserted, await all()), []);
      for (let i = 0; i < 3; i++) await undo();
      ok(`po błędach (${where}) Cofnij do początku oddaje plik`, [await page.evaluate(() => T.cells()), await page.evaluate(() => Object.values(pendingEdits).flatMap((x) => Object.keys(x)))], [start, []]);
    }
    // zapis zaraz po nieudanej operacji: w pliku te same wyniki formuł (także rozlana lista z pliku) co przed nią
    const sheets = book({ Dane: grid(20) });
    const zip = await JSZip.loadAsync(sheets);
    const s1 = await zip.file("xl/worksheets/sheet1.xml").async("string");
    zip.file("xl/worksheets/sheet1.xml", s1.replace(/(<row r="2"[\s\S]*?)<\/row>/, '$1<c r="H2" t="str"><f t="array" ref="H2:H4">_xlfn.UNIQUE(B2:B21)</f><v>A</v></c></row>').replace(/(<row r="3"[\s\S]*?)<\/row>/, '$1<c r="H3" t="str"><v>B</v></c></row>').replace(/(<row r="4"[\s\S]*?)<\/row>/, '$1<c r="H4" t="str"><v>C</v></c></row>').replace('ref="A1:F21"', 'ref="A1:H21"'));
    const spilled = await zip.generateAsync({ type: "nodebuffer" });
    const results = (js) => page.evaluate(async (code) => {
      if (code) { T.pick("B12"); T.fail(code); const n = T.fired; await swbRowOpsUi.run("ins", "row", "before"); if (T.fired !== n + 1) throw new Error("błąd nie wypadł"); }
      const z = await JSZip.loadAsync(await buildOutputBytes("xlsx"));
      const ws = XLSX.read(await z.generateAsync({ type: "uint8array" })).Sheets.Dane;
      return ["F2", "H2", "H3", "H4", "H5"].map((k) => ws[k]?.v ?? null);
    }, js);
    for (const where of ["podmiana", "arkusz"]) {
      await load("wyniki.xlsx", spilled);
      await type("C6", "100"); await type("B7", "D");
      ok(`zapis przed błędem (${where}): wyniki z ekranu`, await results(""), [135, "A", "B", "C", "D"]);
      ok(`zapis tuż po błędzie (${where}): te same wyniki`, await results(where), [135, "A", "B", "C", "D"]);
      await idle();
    }
    // zapisany stan nie robi się „niezapisany” od nieudanego Cofnij, a filtr zostaje
    await load("awaria.xlsx", two());
    await op("ins", "row", "B4");
    await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
    await page.waitForFunction(() => viewRows.length < baseRows.length); await idle();
    await page.evaluate(() => { swbStructureDirty = false; setDirtyState(false); });
    for (const where of ["odczyt", "arkusz"]) {
      const s = await all();
      await fail(where, () => undo());
      ok(`błąd (${where}) po zapisie i przy filtrze: nic się nie zmieniło`, diff(s, await all()), []);
    }
  }

  const anonymize = async () => {
    await page.evaluate(() => swbAnon.open({ scope: "file" }));
    await page.click("#anonScanBtn");
    await page.waitForFunction(() => swbAnon.state.plan && swbAnon.state.plan.changes.length > 0);
    await page.evaluate(() => { /** @type {any} */ (document.querySelector('#anonModal input[name="anonOut"][value="inplace"]')).click(); });
    await page.click("#anonRunBtn");
    await page.waitForFunction(() => swbAnonPendingCleanup);
    await page.evaluate(() => swbAnon.close());
    await idle();
  };

  // ── anonimizacja „w otwartym pliku”, potem operacja, która wczytuje plik od nowa ──
  if (part("anonim")) {
    await page.evaluate(() => { window.__appDialogText = "Nowa nazwa"; });
    // części zapisanego pliku, w których zostało imię lub nazwisko z oryginału
    const leaks = async () => {
      const zip = await JSZip.loadAsync(await saved());
      const found = [];
      for (const n of Object.keys(zip.files)) if (!zip.files[n].dir && /Kowalski|Nowak|Zieliński/.test(await zip.file(n).async("string"))) found.push(n);
      return found;
    };
    const run = (js) => async () => { await page.evaluate(`(async () => { await ${js}; })()`); await idle(); };
    const people = await peopleBook();
    await load("osoby.xlsx", people);
    ok("plik testowy ma nazwiska w notatkach, właściwościach i nagłówku wydruku", (await leaks()).filter((n) => /comments|docProps\/core|worksheets\/sheet1/.test(n)).length, 3);
    await anonymize();
    ok("sama anonimizacja: zapis bez nazwisk", await leaks(), []);
    const after = {
      "wstawienie wiersza": () => op("ins", "row", "A3"), "usunięcie wiersza": () => op("del", "row", "A3"),
      "wstawienie kolumny": () => op("ins", "col", "A3"), "usunięcie kolumny": () => op("del", "col", "A3"),
      "nowy arkusz": run("swbSheetOpsUi.addSheet()"), "zmiana nazwy arkusza": run("swbSheetOpsUi.renameSheet('Inne')"),
      "usunięcie arkusza": run("swbSheetOpsUi.deleteSheet('Inne')"), "arkusz startowy": run("swbSheetOpsUi.setStartSheet('Inne')"),
      "Formatuj jako tabelę": run("swbSheetOpsUi.formatAsTable()"),
    };
    for (const [name, act] of Object.entries(after)) {
      await load("osoby.xlsx", people);
      await anonymize();
      await page.evaluate(() => { window.__wb = workbook; });
      await act();
      ok(`anonimizacja + ${name}: plik wczytał się od nowa`, await page.evaluate(() => workbook !== window.__wb), true);
      ok(`anonimizacja + ${name}: zapis bez nazwisk`, await leaks(), []);
      ok(`anonimizacja + ${name}: szkic pamięta o czyszczeniu`, await page.evaluate(() => !!swbAnon.draftState()), true);
      if (await page.evaluate(() => undoStack.length)) { await undo(); ok(`anonimizacja + ${name} + Cofnij: zapis bez nazwisk`, await leaks(), []); }
    }
    await load("osoby.xlsx", people);
    await op("ins", "row", "A3"); await anonymize();
    ok("wstawienie + anonimizacja: zapis bez nazwisk", await leaks(), []);
    await undo(); await undo();
    ok("Cofnij ×2: oryginał wraca", await page.evaluate(() => [workbook.Sheets.Klienci.B2.v, swbAnon.draftState()]), ["Jan Kowalski", null]);
    await redo(); await redo();
    ok("Ponów ×2: znów bez nazwisk", [await page.evaluate(() => /Kowalski/.test(workbook.Sheets.Klienci.B2.v)), await leaks()], [false, []]);
    // okno anonimizacji zamknięte i otwarte na nowo, zanim kopia się złoży: kopia i tak powstaje
    await load("osoby.xlsx", people);
    ok("okno otwarte na nowo w trakcie składania kopii: kopia bez nazwisk", await page.evaluate(async () => {
      const st = swbAnon.state;
      swbAnon.open({ scope: "file" });
      st.scan = await swbAnon.scan();
      const build = swbAnon.buildCopyBytes(swbAnon.buildPlan()).then((o) => o.report.leaks.length, (e) => e.message);
      swbAnon.close(); swbAnon.open();
      const left = await build;
      swbAnon.close();
      return left;
    }), 0);
    // inny plik: czyszczenie poprzedniego go nie dotyczy
    await load("osoby 2.xlsx", people);
    ok("następny plik zapisuje się bez zmian", (await leaks()).length > 0, true);
  }

  // ── czyszczenie śladów po anonimizacji się nie udaje: zapis staje i pyta, a „nie” zostawia plik na dysku w spokoju ──
  if (part("czyszczenie")) {
    const people = await peopleBook();
    const dlg = page.locator(".app-dialog", { hasText: "Nie udało się wyczyścić śladów po anonimizacji" });
    const button = (name) => dlg.getByRole("button", { name, exact: true });
    const setup = async () => { // udawany dysk: wybór miejsca opróżnia plik tak jak Chrome; odczyt „zepsute” włącza błąd czyszczenia
      await page.evaluate(() => {
        window.__appDialogMode = "off";
        const clean = swbAnonCleanZip;
        window.swbAnonCleanZip = async (...a) => { if (D.broken) throw new Error("czyszczenie"); return clean(...a); };
        const text = async (u8) => { const z = await JSZip.loadAsync(u8); let s = ""; for (const n of Object.keys(z.files)) if (!z.files[n].dir) s += await z.file(n).async("string"); return s; };
        window.D = {
          broken: true, disk: "stara treść", picks: 0, down: [], failWrite: false,
          handle: { name: "osoby.xlsx", queryPermission: async () => "granted", requestPermission: async () => "granted",
            createWritable: async () => { if (D.failWrite) throw new Error("dysk"); let b; return { write: async (x) => { b = x; }, close: async () => { D.disk = new Uint8Array(await b.arrayBuffer()); } }; } },
          // co leży na dysku: stara treść, pusto albo plik z nazwiskami / bez nich
          look: async (x) => (typeof x === "string" ? x : /Kowalski|Nowak/.test(await text(x)) ? "z nazwiskami" : "bez nazwisk"),
        };
        if (canFSA) window.showSaveFilePicker = async () => { D.picks++; D.disk = ""; return D.handle; };
        const url = URL.createObjectURL.bind(URL);
        URL.createObjectURL = (b) => { D.down.push(b); return url(b); };
      });
    };
    const reset = (x = {}) => page.evaluate((o) => { Object.assign(D, { broken: true, disk: "stara treść", picks: 0, down: [], failWrite: false }, o); setDirtyState(true); }, x);
    const state = async () => page.evaluate(async () => ({ disk: await D.look(D.disk), picks: D.picks, down: await Promise.all(D.down.map(async (b) => D.look(new Uint8Array(await b.arrayBuffer())))), dirty: hasUnsavedChanges, mark: statusEl.classList.contains("unsaved"), cleanup: !!swbAnon.draftState() }));
    const untouched = { disk: "stara treść", picks: 0, down: [], dirty: true, mark: true, cleanup: true };
    const start = (fn) => page.evaluate((f) => { window.__save = window[f](); }, fn);
    const finish = () => page.evaluate(() => window.__save.then(() => "ok", (e) => `błąd: ${e}`));
    const name = async () => { await page.locator("#saveAsModal:not(.hidden)").waitFor(); await page.press("#saveAsNameInput", "Enter"); };
    const fsa = await page.evaluate(() => canFSA);
    const inPlace = () => page.evaluate(() => { currentFileHandle = D.handle; saveInPlaceConfirmedHandle = D.handle; });

    await load("osoby.xlsx", people);
    await setup();
    await anonymize();
    // drogi zapisu: w miejscu (uchwyt pliku), Zapisz jako z wyborem miejsca (Chromium), pobranie (iPhone, iPad)
    const ways = fsa ? { "Zapisz": ["saveWorkbook", inPlace], "Zapisz jako": ["saveWorkbookAs", async () => {}] } : { "Zapisz": ["saveWorkbook", inPlace], "Zapisz jako (pobranie)": ["saveWorkbookAs", async () => {}, name] };
    const noes = { "Nie zapisuj": () => button("Nie zapisuj").click(), Enter: () => page.keyboard.press("Enter"), Esc: () => page.keyboard.press("Escape"), "krzyżyk": () => dlg.locator(".modal-close").click(), "kliknięcie obok": () => page.mouse.click(5, 5) };
    for (const [way, [fn, before, after]] of Object.entries(ways)) {
      for (const [no, act] of Object.entries(noes)) {
        await reset(); await before();
        await start(fn); if (after) await after();
        await dlg.waitFor();
        if (no === "Enter") await page.waitForFunction(() => document.activeElement?.closest(".app-dialog") && document.activeElement.textContent === "Nie zapisuj");
        await act();
        ok(`${way}, ${no}: plik nietknięty, dalej niezapisane`, [await finish(), await state(), await dlg.count()], ["ok", untouched, 0]);
      }
      await reset(); await before();
      await start(fn); if (after) await after();
      await button("Zapisz mimo to").click();
      const out = [await finish(), await state()];
      ok(`${way}, Zapisz mimo to: plik zapisany`, out, ["ok", { ...untouched, ...(after ? { down: ["z nazwiskami"] } : { disk: "z nazwiskami", picks: fn === "saveWorkbookAs" ? 1 : 0 }), dirty: false, mark: false }]);
      await reset({ broken: false }); await before();
      await start(fn); if (after) await after();
      ok(`${way}, czyszczenie znów działa: bez pytania i bez nazwisk`, [await finish(), await state(), await dlg.count()], ["ok", { ...untouched, ...(after ? { down: ["bez nazwisk"] } : { disk: "bez nazwisk", picks: fn === "saveWorkbookAs" ? 1 : 0 }), dirty: false, mark: false }, 0]);
      await page.evaluate(() => { currentFileHandle = null; });
    }
    // zapis w miejscu zawodzi po „Zapisz mimo to”: kopia do pobrania bez drugiego pytania
    await reset({ failWrite: true }); await inPlace();
    await start("saveWorkbook"); await button("Zapisz mimo to").click();
    ok("błąd dysku po „Zapisz mimo to”: jedno pytanie, potem kopia", [await finish(), await state()], ["ok", { ...untouched, down: ["z nazwiskami"], dirty: false, mark: false }]);
    if (fsa) { // długie składanie: przeglądarka otworzy wybór miejsca dopiero po świeżym kliknięciu
      await page.evaluate(() => { currentFileHandle = null; Object.defineProperty(navigator, "userActivation", { configurable: true, value: { isActive: false } }); });
      await reset({ broken: false }); await start("saveWorkbookAs");
      await page.locator(".app-dialog", { hasText: "Plik jest gotowy" }).getByRole("button", { name: "Wybierz miejsce" }).click();
      ok("Zapisz jako po długim składaniu: prosi o kliknięcie i zapisuje", [await finish(), (await state()).disk], ["ok", "bez nazwisk"]);
    }
    if (fsa) { // makra: pytanie przed wyborem miejsca, bo sam wybór opróżnia istniejący plik
      const macros = page.locator(".app-dialog", { hasText: "może utracić makra" });
      await page.evaluate(() => { delete navigator.userActivation; currentFileHandle = null; currentFileName = "osoby.xlsm"; });
      await reset({ broken: false }); await start("saveWorkbookAs"); await macros.getByRole("button", { name: "Anuluj" }).click();
      ok(".xlsm, Zapisz jako, Anuluj: miejsca nikt nie wybierał, plik nietknięty", [await finish(), await state()], ["ok", untouched]);
      await reset(); await start("saveWorkbookAs"); await macros.getByRole("button", { name: "Zapisz", exact: true }).click(); await button("Nie zapisuj").click();
      ok(".xlsm po anonimizacji, Nie zapisuj: plik nietknięty", [await finish(), await state()], ["ok", untouched]);
      await reset({ broken: false }); await start("saveWorkbookAs"); await macros.getByRole("button", { name: "Zapisz", exact: true }).click();
      ok(".xlsm, Zapisz jako, Zapisz: jedno pytanie i zapis", [await finish(), (await state()).disk, (await state()).picks, await macros.count()], ["ok", "bez nazwisk", 1, 0]);
      await page.evaluate(() => { currentFileName = "osoby.xlsx"; });
    }
    // szkic powstaje bez pytania, a po przywróceniu zapis dalej czyści (i dalej pyta, gdy się nie da)
    await page.evaluate(() => { currentFileHandle = null; });
    await type("C3", "555");
    const id = await page.evaluate(async () => { await swbDrafts.saveImmediately(); await swbDrafts._flush(); return swbDrafts._id(); });
    ok("szkic: bez pytania", await dlg.count(), 0);
    await page.evaluate(() => { hasUnsavedChanges = false; });
    await page.reload();
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await setup();
    await page.evaluate((x) => swbDrafts.restore(x), id);
    await page.waitForFunction(() => currentDisplayModel && swbAnon.draftState());
    await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true");
    await reset(); await inPlace();
    await start("saveWorkbook"); await button("Nie zapisuj").click();
    ok("szkic przywrócony: dalej pyta, plik nietknięty", [await finish(), await state()], ["ok", untouched]);
    // pliku bez anonimizacji to nie dotyczy
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name: "zwykły.xlsx", mimeType: "application/octet-stream", buffer: people });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.body.getAttribute("aria-busy") !== "true");
    await reset(); await inPlace(); await start("saveWorkbook");
    ok("plik bez anonimizacji: zapis jak dotąd", [await finish(), await state(), await dlg.count()], ["ok", { ...untouched, disk: "z nazwiskami", dirty: false, mark: false, cleanup: false }, 0]);
  }

  // ── pisanie w trakcie wczytywania: nic nie znika po cichu i nic nie trafia do cudzej komórki ──
  if (part("pisanie")) {
    const busy = () => page.waitForFunction(() => swbSheetOpsUi.isBusy() && document.body.getAttribute("aria-busy") === "true" && !document.getElementById("loadingOverlay").classList.contains("hidden"));
    const toasts = () => page.evaluate(() => [...document.querySelectorAll(".toast")].some((x) => x.textContent.includes(t("fileBusyBlocked"))));
    await load("wolny.xlsx", two());
    await type("C6", "100");
    await slow(1500);
    for (const [name, run] of [["wstawianie", () => page.evaluate(() => { swbRowOpsUi.run("ins", "row", "before"); })], ["Cofnij", () => page.evaluate(() => { undoLast(); })], ["Ponów", () => page.evaluate(() => { redoLast(); })]]) {
      await pick("B4");
      const before = await all();
      await run();
      await busy();
      await page.keyboard.type("777"); await page.keyboard.press("Enter");
      await page.keyboard.press("Delete");
      await page.focus("#formulaInput"); await page.keyboard.type("888"); await page.keyboard.press("Enter");
      ok(`${name}, pisanie w trakcie: komunikat, bez pola do pisania`, [await toasts(), await page.evaluate(() => !!activeCellEditor), await page.evaluate(() => swbSheetOpsUi.isBusy())], [true, false, true]);
      ok(`${name}, pisanie w trakcie: stary arkusz bez zmian`, diff(before, await all()).filter((k) => !["undo", "redo", "dirty"].includes(k)), []);
      await idle();
      ok(`${name}, pisanie w trakcie: nic obcego w pliku`, await page.evaluate(() => /777|888/.test(JSON.stringify([T.cells(), pendingEdits, fxText()]))), false);
    }
    // schowek odpowiada dopiero wtedy, gdy ktoś zdążył już kliknąć Cofnij
    await pick("B12");
    await page.evaluate(() => { window.readClipboardTsv = () => new Promise((r) => setTimeout(() => r({ text: "555", source: "os" }), 400)); pasteClipboardToSelection(); undoLast(); });
    await page.waitForTimeout(700);
    ok("wklejenie w trakcie Cofnij: komunikat zamiast wklejenia, które zaraz by zniknęło", [await toasts(), await page.evaluate(() => [swbSheetOpsUi.isBusy(), /555/.test(JSON.stringify(T.cells()))])], [true, [true, false]]);
    await idle();
    ok("wklejenie w trakcie Cofnij: nic nie wpadło", await page.evaluate(() => /555/.test(JSON.stringify([T.cells(), pendingEdits]))), false);
    await type("B5", "po wczytaniu");
    ok("po wczytaniu można pisać od razu", await page.evaluate(() => workbook.Sheets.Dane.B5.v), "po wczytaniu");
    // zaczęty wpis, a potem operacja: wpis zapisuje się przed nią i idzie za swoim wierszem
    await slow(0);
    await load("wolny.xlsx", two());
    await pick("B6"); await page.keyboard.type("zaczęty");
    await page.evaluate(() => { swbRowOpsUi.run("ins", "row", "before"); }); await idle();
    ok("wpis zaczęty przed wstawieniem: jest w swoim wierszu", await page.evaluate(() => [workbook.Sheets.Dane.B6?.v ?? null, workbook.Sheets.Dane.B7.v, workbook.Sheets.Dane.A7.v]), [null, "zaczęty", 5]);
    await pick("B9"); await page.keyboard.type("drugi");
    await undo();
    ok("wpis zaczęty przed Cofnij: Cofnij cofa jego, a nie wiersze", await page.evaluate(() => [workbook.Sheets.Dane.B9.v, workbook.Sheets.Dane.B7.v, redoStack.length]), ["A", "zaczęty", 1]);
  }

  // ── inny plik otwarty w trakcie operacji albo Cofnij: dostaje swoją treść i pustą historię ──
  if (part("inny-plik")) {
    const other = book({ Obcy: grid(6, 7), Dane: grid(4, 8) });
    const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const look = () => page.evaluate(() => ({ name: currentFileName, sheet: currentSheetName, cells: T.cells(), bytes: originalFileBytes.length, edits: Object.values(pendingEdits).flatMap((x) => Object.keys(x)), undo: undoStack.filter((s) => s.workbook === workbook).length, redo: redoStack.filter((s) => s.workbook === workbook).length, dirty: hasUnsavedChanges, id: swbFileId }));
    const arrived = async (name) => { await page.waitForFunction((n) => currentFileName === n && currentSheetName === "Obcy", name); await idle(); await page.waitForTimeout(300); };
    await load("wzór.xlsx", other);
    const clean = await look();
    const want = (name, id) => ({ ...clean, name, id });
    const during = {
      "wstawianie wiersza": () => page.evaluate(() => { T.pick("B4"); swbRowOpsUi.run("ins", "row", "before"); }),
      "Cofnij": () => page.evaluate(() => { undoLast(); }),
      "Ponów": () => page.evaluate(() => { redoLast(); }),
      "Formatuj jako tabelę": () => page.evaluate(() => { swbSheetOpsUi.formatAsTable(); }),
      "arkusz startowy": () => page.evaluate(() => { swbSheetOpsUi.setStartSheet("Drugi"); }),
    };
    let n = 0;
    for (const [what, run] of Object.entries(during)) {
      await slow(0);
      await load("stary.xlsx", two());
      await type("C6", "100");
      if (what === "Cofnij" || what === "Ponów") await op("ins", "row", "B4");
      if (what === "Ponów") await undo();
      const id = await page.evaluate(() => swbFileId);
      await slow(700);
      const name = `nowy ${++n}.xlsx`;
      await run();
      await page.setInputFiles("#fileInput", { name, mimeType: mime, buffer: other });
      await arrived(name);
      ok(`inny plik w trakcie (${what}): sama jego treść i pusta historia`, diff(want(name, id + 1), await look()), []);
      await undo();
      ok(`inny plik w trakcie (${what}): Cofnij niczego w nim nie rusza`, diff(want(name, id + 1), await look()), []);
    }
    // odwrotnie: nowy plik już się wczytuje, a ktoś próbuje jeszcze działać na starym
    for (const [what, run] of [["Cofnij", during.Cofnij], ["wstawianie wiersza", during["wstawianie wiersza"]], ["pisanie", async () => { await pick("B6"); await page.keyboard.type("777"); await page.keyboard.press("Enter"); }]]) {
      await slow(0);
      await load("stary.xlsx", two());
      await op("ins", "row", "B4");
      const id = await page.evaluate(() => swbFileId);
      await page.evaluate(() => setDirtyState(false));
      await slow(900);
      const name = `nowy ${++n}.xlsx`;
      await page.setInputFiles("#fileInput", { name, mimeType: mime, buffer: other });
      await page.waitForTimeout(250);
      await run();
      await arrived(name);
      ok(`${what} w trakcie otwierania innego pliku: nowy plik nietknięty`, diff(want(name, id + 1), await look()), []);
    }
  }

  // ── „Zapisz jako” zwykłego pliku: najpierw składanie, potem wybór miejsca; długie składanie widać ──
  if (part("zapis")) {
    const fsa = await page.evaluate(() => canFSA);
    const setup = () => page.evaluate(() => {
      window.S = { log: [], dialogs: 0, broken: false, down: 0 };
      const build = window.__build = window.__build || buildOutputBytes;
      const overlay = document.getElementById("loadingOverlay");
      window.buildOutputBytes = async (...a) => { S.log.push(overlay.classList.contains("hidden") ? "składanie" : `składanie: ${document.getElementById("loadingText").textContent}`); if (S.broken) throw new Error("Out of memory"); return build(...a); };
      if (canFSA) window.showSaveFilePicker = async () => { S.log.push("wybór"); return { name: "a.xlsx", createWritable: async () => ({ write: async () => { S.log.push("dysk"); }, close: async () => {} }) }; };
      HTMLAnchorElement.prototype.click = function () { S.down++; };
      new MutationObserver(() => { if (!overlay.classList.contains("hidden")) S.seen = true; if (document.querySelector(".app-dialog:not(.hidden)")) S.dialogs++; }).observe(document.body, { subtree: true, childList: true, attributes: true, attributeFilter: ["class"] });
      currentFileHandle = null;
    });
    const run = async (broken = false) => {
      await setup();
      await page.evaluate((b) => { S.broken = b; setDirtyState(true); window.__save = saveWorkbookAs(); }, broken);
      if (!fsa) { await page.locator("#saveAsModal:not(.hidden)").waitFor(); await page.press("#saveAsNameInput", "Enter"); }
      const end = await page.evaluate(() => window.__save.then(() => "ok", () => "błąd"));
      return { end, ...await page.evaluate(() => ({ log: S.log, dialogs: S.dialogs, seen: !!S.seen, dirty: hasUnsavedChanges, busy: document.body.getAttribute("aria-busy") })) };
    };
    const after = fsa ? ["wybór", "dysk"] : [];
    await load("maly.xlsx", two());
    ok("mały plik: składanie przed wyborem, bez okien i bez mignięcia", await run(), { end: "ok", log: ["składanie", ...after], dialogs: 0, seen: false, dirty: false, busy: null });
    if (fsa) {
      const bad = await run(true);
      ok("błąd składania: miejsca nikt nie wybiera, dalej niezapisane", [bad.log.includes("wybór"), bad.dirty, bad.busy, await page.evaluate(() => S.down)], [false, true, null, 0]);
    }
    const noise = Array.from({ length: 9000 }, (_, i) => Array.from({ length: 12 }, (_, j) => Math.sin(i * 12 + j) * 1e6));
    await load("duzy.xlsx", book({ Dane: XLSX.utils.aoa_to_sheet([Array.from({ length: 12 }, (_, j) => `K${j}`), ...noise]) }));
    ok("duży plik ma ponad 2 MB", await page.evaluate(() => originalFileBytes.length > 2e6), true);
    ok("duży plik: znak pracy widać, zanim składanie zajmie stronę, i gaśnie po zapisie", await run(), { end: "ok", log: ["składanie: Zapisywanie pliku...", ...after], dialogs: 0, seen: true, dirty: false, busy: null });
  }

  // ── w trakcie zapisu pliku A wczytuje się plik B (albo ktoś coś wpisuje), po kolei w każdym miejscu, w którym zapis czeka ──
  if (part("podmiana") || part("podmiana-haslo")) {
    const fsa = await page.evaluate(() => canFSA);
    const file = (tag) => { const ws = grid(8); ws.G1 = { t: "s", v: tag }; ws["!ref"] = "A1:G9"; return book({ Dane: ws }); };
    const [A, B] = [file("A"), file("B")].map((x) => x.toString("base64"));
    await page.evaluate(({ A, B }) => {
      const real = { buildOutputBytes, swbFormulaWhenIdle, buildPatchedXlsx, swbAnonCleanZip, appConfirm, crypt: swbOfficeCrypt.run };
      // pass: hasła plików A i B (null = plik jawny); noted: do którego wpisu listy „Ostatnio otwierane” trafia zapis (ids: numer otwarcia pliku → plik)
      const P = window.P = { at: "", act: null, disk: {}, down: [], pass: { A: null, B: null }, noted: [], ids: {} };
      // `at` = miejsce czekania; tam raz dzieje się `act`
      const wait = async (/** @type {string} */ at) => { if (P.at !== at) return; P.at = ""; P.hit = true; await P.act(); };
      window.buildOutputBytes = async (...a) => { await wait("znak pracy"); return real.buildOutputBytes(...a); };
      window.swbFormulaWhenIdle = async (...a) => { const r = await real.swbFormulaWhenIdle(...a); await wait("formuły"); return r; };
      window.buildPatchedXlsx = async (...a) => { const r = await real.buildPatchedXlsx(...a); await wait("składanie"); if (P.badPatch) throw new Error("patch"); return r; };
      window.swbAnonCleanZip = async (...a) => { const r = await real.swbAnonCleanZip(...a); await wait("czyszczenie"); return r; };
      window.appConfirm = async () => { await wait("pytanie"); return P.answer !== false; };
      swbOfficeCrypt.run = async (op, ...a) => { if (op !== "encrypt" || !P.live) return real.crypt(op, ...a); const r = await real.crypt(op, ...a); await wait("szyfrowanie"); if (P.badSeal) throw new Error("test"); return r; };
      swbRecent.noteSaved = async (name, data, handle, fileId) => { P.noted.push(`${name} w ${P.ids[fileId]}`); };
      const tagOf = async (/** @type {Blob} */ b) => { let u8 = new Uint8Array(await b.arrayBuffer()), lock = "";
        if (swbIsEncryptedOffice(u8)) for (const pw of ["hasło A", "hasło B"]) { const open = await real.crypt("decrypt", u8.slice(), pw).catch(() => null); if (open) { u8 = open; lock = `, ${pw}`; break; } }
        const s = XLSX.read(u8, { type: "array" }).Sheets.Dane; return `${s.G1?.v} C3=${s.C3?.v}${lock}`; };
      P.handle = (/** @type {string} */ name) => ({ name, queryPermission: async () => { await wait("zgoda"); return "granted"; }, requestPermission: async () => "granted",
        isSameEntry: async (/** @type {any} */ h) => h.name === name, getFile: async () => { await wait("odczyt oryginału"); throw new Error("brak zgody"); },
        createWritable: async () => { let b; await wait("otwarcie strumienia"); return { write: async (/** @type {Blob} */ x) => { b = x; await wait("pisanie"); }, abort: async () => {}, close: async () => { P.disk[name] = await tagOf(b); await wait("zamknięcie"); } }; } });
      if (canFSA) window.showSaveFilePicker = async () => { const h = P.handle("wybrany.xlsx"); P.disk["wybrany.xlsx"] = "pusty"; await wait("wybór miejsca"); return h; };
      const url = URL.createObjectURL.bind(URL);
      HTMLAnchorElement.prototype.click = function () {};
      URL.createObjectURL = (b) => { P.down.push(b); return url(b); };
      P.put = (/** @type {number} */ v) => { workbook.Sheets.Dane.C3 = { t: "n", v }; recordPendingEdit("Dane", "C3", { t: "n", v }); setDirtyState(true); };
      P.load = async (/** @type {string} */ n) => { setDirtyState(false); const pw = P.pass[n], live = P.live; P.live = false;
        const plain = T.file(n === "A" ? A : B, `${n}.xlsx`), file = pw === null ? plain : new File([await swbSeal(new Uint8Array(await plain.arrayBuffer()), pw)], `${n}.xlsx`);
        await handleFile(file, P.handle(`${n}.xlsx`), pw === null ? {} : { password: pw }); P.ids[swbFileId] = `${n}.xlsx`; P.live = live; P.put(n === "A" ? 111 : 222); };
      // jeden zapis; how: zapisz | jako | pobierz
      P.run = async (/** @type {string} */ how, /** @type {string} */ at, /** @type {string} */ act, /** @type {any} */ o = {}) => {
        await P.load("A");
        if (o.anon) swbAnon.restoreDraftState({ methods: {}, opts: {} });
        Object.assign(P, { at, hit: false, live: true, noted: [], badSeal: !!o.badSeal, answer: o.answer, disk: { "A.xlsx": "stary A", "B.xlsx": "stary B" }, down: [], badPatch: !!o.badPatch, act: act === "plik" ? () => P.load("B") : () => P.put(333) });
        if (how !== "zapisz") currentFileHandle = null;
        if (!o.ask) saveInPlaceConfirmedHandle = currentFileHandle;
        document.querySelectorAll(".toast").forEach((x) => x.remove());
        const p = how === "zapisz" ? saveWorkbook() : how === "jako" ? saveWorkbookAs() : downloadWorkbook("pobrany.xlsx", "xlsx");
        await p.catch((e) => { if (e.name !== "AbortError") throw e; });
        return { hit: P.hit, disk: P.disk, down: await Promise.all(P.down.map(tagOf)), open: currentFileName, handle: currentFileHandle?.name ?? null, dirty: hasUnsavedChanges,
          said: [...document.querySelectorAll(".toast")].some((x) => x.textContent.includes(t("saveFileChanged"))) };
      };
    }, { A, B });
    const run = (...a) => page.evaluate((x) => P.run(...x), a);
    const stopped = { hit: true, disk: { "A.xlsx": "stary A", "B.xlsx": "stary B" }, down: [], open: "B.xlsx", handle: "B.xlsx", dirty: true, said: true };
    const build = [["znak pracy"], ["formuły"], ["składanie"], ["składanie", { badPatch: true }], ["czyszczenie", { anon: true }]];
    const note = ([at, o]) => `${at}${o?.badPatch ? " (droga zapasowa)" : ""}`;
    if (part("podmiana")) {
    for (const x of [["pytanie", { ask: true }], ["zgoda"], ...build]) ok(`Zapisz, inny plik (${note(x)}): nic na dysku, B dalej niezapisany`, await run("zapisz", x[0], "plik", x[1]), stopped);
    for (const x of build) {
      ok(`pobieranie, inny plik (${note(x)}): nic nie pobrane`, await run("pobierz", x[0], "plik", x[1]), stopped);
      if (fsa) ok(`Zapisz jako, inny plik (${note(x)}): bez wyboru miejsca`, await run("jako", x[0], "plik", x[1]), stopped);
    }
    // plik A jest już złożony i idzie do swojego uchwytu, więc zapis kończy się normalnie
    for (const at of ["otwarcie strumienia", "pisanie", "zamknięcie"]) ok(`Zapisz, inny plik (${at}): A zapisany, B nietknięty i dalej niezapisany`, await run("zapisz", at, "plik"), { ...stopped, disk: { "A.xlsx": "A C3=111", "B.xlsx": "stary B" }, said: false });
    // wskazany plik Chrome już opróżnił, więc A do niego trafia, ale B nie dostaje jego uchwytu
    if (fsa) for (const at of ["wybór miejsca", "otwarcie strumienia", "pisanie", "zamknięcie"]) ok(`Zapisz jako, inny plik (${at}): A w wybranym miejscu, B z własnym uchwytem`, await run("jako", at, "plik"), { ...stopped, disk: { ...stopped.disk, "wybrany.xlsx": "A C3=111" }, said: false });
    // wpis w trakcie: przed składaniem trafia do pliku, później nie, więc „niezapisane” zostaje
    for (const [at, value, dirty] of [["znak pracy", 333, false], ["formuły", 333, false], ["składanie", 111, true], ["otwarcie strumienia", 111, true], ["pisanie", 111, true], ["zamknięcie", 111, true]]) {
      const r = await run("zapisz", at, "wpis");
      ok(`Zapisz, wpis w trakcie (${at})`, [r.hit, r.disk["A.xlsx"], r.dirty], [true, `A C3=${value}`, dirty]);
    }
    ok("drugi zapis w trakcie pierwszego: czeka w kolejce, a pierwszy nie gasi „niezapisane” za wpis, którego w nim nie ma", await page.evaluate(async () => {
      let second, first;
      await P.load("A");
      saveInPlaceConfirmedHandle = currentFileHandle;
      Object.assign(P, { at: "pisanie", act: async () => { P.put(333); P.at = "zgoda"; P.act = async () => { first = [P.disk["A.xlsx"], hasUnsavedChanges]; }; second = saveWorkbook(); } });
      await saveWorkbook(); await second;
      return [first, P.disk["A.xlsx"], hasUnsavedChanges];
    }), [["A C3=111", true], "A C3=333", false]);
    ok("zapis A czeka w kolejce, a otwiera się B: B nietknięty i dalej niezapisany", await page.evaluate(async () => {
      let second;
      await P.load("A");
      saveInPlaceConfirmedHandle = currentFileHandle;
      Object.assign(P, { disk: { "A.xlsx": "stary A", "B.xlsx": "stary B" }, at: "zamknięcie", act: async () => { P.put(333); second = saveWorkbook(); await P.load("B"); saveInPlaceConfirmedHandle = currentFileHandle; } });
      await saveWorkbook(); await second;
      return [P.disk, hasUnsavedChanges, [...document.querySelectorAll(".toast")].some((x) => x.textContent.includes(t("saveFileChanged")))];
    }), [{ "A.xlsx": "A C3=111", "B.xlsx": "stary B" }, true, true]);
    if (fsa) ok("drugie ⌘S przy otwartym wyborze miejsca: jedno okno, bez kopii do pobrania", await page.evaluate(async () => {
      let second;
      const pick = window.showSaveFilePicker;
      await P.load("A"); currentFileHandle = null;
      Object.assign(P, { at: "wybór miejsca", down: [], act: async () => { window.showSaveFilePicker = async () => { P.twice = true; throw new DOMException("zajęte", "NotAllowedError"); }; second = saveWorkbook(); } });
      await saveWorkbook(); await second;
      window.showSaveFilePicker = pick;
      return [!!P.twice, P.down.length, hasUnsavedChanges];
    }), [false, 0, false]);
    ok("lista „Ostatnio otwierane”: plik A zapisany po otwarciu B trafia do wpisu A, nie B", (await run("zapisz", "zamknięcie", "plik"), await page.evaluate(() => P.noted)), ["A.xlsx w A.xlsx"]);
    ok("…a zwykły zapis trafia do swojego wpisu", (await run("zapisz", "", "plik"), await page.evaluate(() => P.noted)), ["A.xlsx w A.xlsx"]);
    // kopia po anonimizacji: nie może powstać z drugiego, nietkniętego pliku
    ok("kopia bez nazwisk, inny plik w trakcie: zatrzymana", await page.evaluate(async () => {
      await P.load("A");
      Object.assign(P, { at: "formuły", act: () => P.load("B") });
      return swbAnon.buildCopyBytes({ changes: [], session: null }, {}, true).then(() => "kopia", (e) => e.name);
    }), "AbortError");
    }

    // ── to samo z hasłem: A nie może trafić do B ani jawnie, ani z cudzym hasłem ──
    if (part("podmiana-haslo")) for (const [label, pass] of [["A z hasłem, B jawny", { A: "hasło A", B: null }], ["A i B z różnymi hasłami", { A: "hasło A", B: "hasło B" }], ["A jawny, B z hasłem", { A: null, B: "hasło B" }]]) {
      await page.evaluate((p) => { P.pass = p; }, pass);
      const locked = !!pass.A, mine = `A C3=111${locked ? ", hasło A" : ""}`;
      const seal = locked ? [["szyfrowanie"], ["szyfrowanie", { badPatch: true }]] : [];
      const kept = async () => page.evaluate(() => swbFilePassword);
      for (const x of [["pytanie", { ask: true }], ["zgoda"], ["formuły"], ["składanie"], ...seal]) ok(`${label}; Zapisz, inny plik (${note(x)}): nic na dysku`, [await run("zapisz", x[0], "plik", x[1]), await kept()], [stopped, pass.B]);
      for (const x of [["formuły"], ["składanie"], ...seal]) {
        ok(`${label}; pobieranie, inny plik (${note(x)}): nic nie pobrane`, await run("pobierz", x[0], "plik", x[1]), stopped);
        if (fsa) ok(`${label}; Zapisz jako, inny plik (${note(x)}): bez wyboru miejsca`, await run("jako", x[0], "plik", x[1]), stopped);
      }
      for (const at of ["otwarcie strumienia", "pisanie", "zamknięcie"]) ok(`${label}; Zapisz, inny plik (${at}): A ze swoim hasłem, B nietknięty`, await run("zapisz", at, "plik"), { ...stopped, disk: { "A.xlsx": mine, "B.xlsx": "stary B" }, said: false });
      if (fsa) for (const at of ["wybór miejsca", "pisanie"]) ok(`${label}; Zapisz jako, inny plik (${at}): A w wybranym miejscu ze swoim hasłem`, await run("jako", at, "plik"), { ...stopped, disk: { ...stopped.disk, "wybrany.xlsx": mine }, said: false });
      // bez podmiany
      const same = { hit: false, disk: { "A.xlsx": mine, "B.xlsx": "stary B" }, down: [], open: "A.xlsx", handle: "A.xlsx", dirty: false, said: false };
      ok(`${label}; zwykły Zapisz`, await run("zapisz", "", "plik"), same);
      ok(`${label}; zwykłe pobranie`, await run("pobierz", "", "plik"), { ...same, disk: stopped.disk, down: [mine], handle: null });
      // zapis awaryjny (auto-odpowiedź „Zapisz jako kopię”): kopia ma hasło oryginału, a oryginał zostaje
      ok(`${label}; zapis awaryjny, kopia`, await run("zapisz", "", "plik", { badPatch: true }), fsa ? { ...same, disk: { ...stopped.disk, "wybrany.xlsx": mine }, handle: "wybrany.xlsx" } : { ...same, disk: stopped.disk, down: [mine] });
      if (fsa) ok(`${label}; zapis awaryjny, inny plik przy odczycie oryginału: bez wyboru miejsca`, await run("zapisz", "odczyt oryginału", "plik", { badPatch: true }), stopped);
      const nothing = { ...same, hit: true, disk: stopped.disk, dirty: true };
      ok(`${label}; Anuluj przy pytaniu`, await run("zapisz", "pytanie", "wpis", { ask: true, answer: false }), nothing);
      if (locked) {
        if (fsa) ok(`${label}; zapis awaryjny, nie da się zaszyfrować oryginału: nic na dysku ani w pobranych`, await page.evaluate(async () => {
          await P.load("A"); saveInPlaceConfirmedHandle = currentFileHandle;
          Object.assign(P, { disk: {}, down: [], badSeal: false, badPatch: true, live: true, at: "zgoda", act: async () => {
            originalFileBytes = originalFileBytes.slice(); // jak po wstawieniu wiersza: tych bajtów nikt jeszcze nie szyfrował
            P.at = "odczyt oryginału"; P.act = async () => { P.badSeal = true; };
          } });
          await saveWorkbook();
          Object.assign(P, { badSeal: false, badPatch: false });
          return [P.disk, P.down.length, hasUnsavedChanges];
        }), [{}, 0, true]);
        const r = await run("zapisz", "szyfrowanie", "wpis");
        ok(`${label}; wpis w trakcie szyfrowania: w pliku go nie ma, więc „niezapisane” zostaje`, [r.disk["A.xlsx"], r.dirty], [mine, true]);
        for (const [how, act] of [["zapisz", "wpis"], ["pobierz", "wpis"], ...(fsa ? [["jako", "wpis"]] : []), ["zapisz", "plik"], ["pobierz", "plik"]]) {
          const b = await run(how, "szyfrowanie", act, { badSeal: true });
          ok(`${label}; błąd szyfrowania (${how}${act === "plik" ? ", w trakcie otwarto B" : ""}): nic na dysku ani w pobranych`, [b.hit, b.disk, b.down, b.dirty], [true, stopped.disk, [], true]);
        }
      }
      // okno z hasłem B otwarte w trakcie zapisu A: do podania hasła otwarty jest dalej A
      if (pass.B) ok(`${label}; pytanie o hasło B w trakcie zapisu A, hasło podane po zapisie`, await page.evaluate(async () => {
        const ask = window.swbAskPassword;
        let answer, opening;
        const hold = new Promise((r) => { answer = r; });
        await P.load("B"); const bytes = originalFileBytes;
        await P.load("A"); saveInPlaceConfirmedHandle = currentFileHandle;
        const file = new File([await swbSeal(bytes, "hasło B")], "B.xlsx");
        window.swbAskPassword = async (_m, open) => { await hold; return { password: "hasło B", value: await open("hasło B") }; };
        Object.assign(P, { badSeal: false, disk: {}, at: "zgoda", act: async () => { opening = handleFile(file, P.handle("B.xlsx")); } });
        await saveWorkbook();
        const after = [P.disk["A.xlsx"], currentFileName, hasUnsavedChanges];
        answer(); await opening; window.swbAskPassword = ask;
        return [after, P.disk["B.xlsx"] ?? "nietknięty", currentFileName, swbFilePassword];
      }), [[mine, "A.xlsx", false], "nietknięty", "B.xlsx", "hasło B"]);
      ok(`${label}; kopia bez nazwisk, inny plik w trakcie: zatrzymana`, await page.evaluate(async () => {
        await P.load("A");
        Object.assign(P, { at: "formuły", act: () => P.load("B") });
        return swbAnon.buildCopyBytes({ changes: [], session: null }, {}, true).then(() => "kopia", (e) => e.name);
      }), "AbortError");
    }
  }

  // ── „niezapisane” i szkic pracy przy przechodzeniu między arkuszami ──
  if (part("niezapisane")) {
    const save = () => page.evaluate(() => downloadWorkbook("zapis.xlsx", "xlsx"));
    const sheet = async (name) => { await page.evaluate((n) => { sheetSelect.value = n; loadBtn.click(); }, name); await page.waitForFunction((n) => currentSheetName === n && currentDisplayModel, name); await idle(); };
    // [niezapisane, przycisk Zapisz to pokazuje, szkic leży w przeglądarce]
    const state = async () => { await page.waitForTimeout(1500); return page.evaluate(async () => { await swbDrafts._flush(); const all = await new Promise((res) => { const r = indexedDB.open("swb-drafts"); r.onsuccess = () => { const q = r.result.transaction([...r.result.objectStoreNames]).objectStore(DRAFT_STORE).getAll(); q.onsuccess = () => { r.result.close(); res(q.result); }; }; }); return [hasUnsavedChanges, statusEl.classList.contains("unsaved"), all.some((x) => x.id === swbDrafts._id())]; }); };
    await load("stan.xlsx", two());
    await type("C6", "100");
    ok("wpis: niezapisane, jest szkic", await state(), [true, true, true]);
    await sheet("Drugi");
    ok("wpis, inny arkusz: dalej niezapisane", await state(), [true, true, true]);
    // Cofnij w trakcie wolnego zapisu: szkic znika (zmian już nie ma), a po zapisie musi wrócić, bo na dysku jest wpis
    await load("wolny.xlsx", two());
    await type("C6", "100");
    await page.evaluate(() => {
      currentFileHandle = saveInPlaceConfirmedHandle = { name: "wolny.xlsx", queryPermission: async () => "granted", createWritable: async () => ({ write: () => new Promise((r) => { window.__go = r; }), close: async () => {} }) };
      window.__save = saveWorkbook();
    });
    await page.waitForFunction(() => window.__go);
    await undo(); await page.waitForTimeout(1500);
    await page.evaluate(() => { window.__go(); return window.__save; });
    ok("Cofnij w trakcie wolnego zapisu: niezapisane, jest szkic", await state(), [true, true, true]);
    await load("stan.xlsx", two());
    await type("C6", "100");
    await sheet("Drugi");
    await sheet("Dane"); await save();
    ok("zapis: czysto", await state(), [false, false, false]);
    await sheet("Drugi");
    ok("zapis, inny arkusz: dalej czysto", await state(), [false, false, false]);
    await sheet("Dane"); await undo();
    ok("zapis i Cofnij: niezapisane, jest szkic", await state(), [true, true, true]);
    await sheet("Drugi");
    ok("zapis, Cofnij, inny arkusz: dalej niezapisane, szkic został", await state(), [true, true, true]);
    await save(); await sheet("Dane");
    ok("drugi zapis: czysto", await state(), [false, false, false]);
    // „Zmienione wiersze: niezapisane” mówi o pliku na dysku, także gdy Cofnij oddaje stan sprzed zapisu
    const rows = () => page.evaluate(() => [...swbUnsavedRows("Dane")].map((r) => r + 1).sort((a, b) => a - b));
    await load("wiersze.xlsx", two());
    await type("C3", "100"); await op("ins", "row", "B6"); await type("C10", "7");
    ok("zmienione wiersze przed zapisem", await rows(), [3, 10]);
    await save();
    ok("zmienione wiersze po zapisie: żadne", await rows(), []);
    await undo(); await undo();
    ok("zapis, Cofnij wpisu i wstawienia: niezapisany tylko wiersz cofniętego wpisu", await rows(), [9]);
    await undo();
    ok("zapis, Cofnij do początku: także wiersz, którego zapisana zmiana zniknęła", await rows(), [3, 9]);
    await redo(); await redo(); await redo();
    ok("Ponów wszystkiego: wiersz wpisu sprzed wstawienia znów zgodny z plikiem", (await rows()).includes(3), false);
    // to samo na ekranie: filtr „niezapisane” idzie za Cofnij i Ponów
    await load("filtr.xlsx", two());
    const view = () => page.evaluate(() => [viewRows.map((r) => r.rowIndex0 + 1), [...swbUnsavedRows("Dane")].map((r) => r + 1)]);
    await type("C3", "100"); await save(); await undo();
    await page.evaluate(() => swbSetChangedOnly("unsaved")); await idle();
    ok("filtr „niezapisane”, zapis i Cofnij: cofnięty wiersz", await view(), [[3], [3]]);
    await redo();
    ok("filtr „niezapisane”, potem Ponów: żadnego wiersza", await view(), [[], []]);
    await undo();
    ok("filtr „niezapisane”, znów Cofnij: wiersz wraca", await view(), [[3], [3]]);
    await load("inny.xlsx", two());
    await type("C6", "100"); await undo();
    ok("bez zapisu Cofnij do stanu z pliku: szkic niepotrzebny", (await state())[2], false);
  }

  ok("bez błędów strony", errors.filter((x) => !x.endsWith("Out of memory")), []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

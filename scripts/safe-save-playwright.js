// safe-save-playwright.js — zapis awaryjny. Gdy obie drogi łatania ZIP zawiodą, zostaje XLSX.write, które gubi wykresy, obrazy
// i listy. Aplikacja musi wtedy zapytać, zanim ruszy oryginał: kopia, „Zapisz mimo to” albo „Anuluj”.
//   node scripts/safe-save-playwright.js     ENGINE=webkit …     MOBILE=1 …     SHOTS=katalog …

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `zapis awaryjny (${ENGINE}${MOBILE ? ", telefon" : ""})`;
const fails = [];
const ok = (name, got, want = true) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)?.slice(0, 300)}, ma być: ${JSON.stringify(want).slice(0, 300)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 110000).unref();

const book = async (rows) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Dane");
  const zip = await JSZip.loadAsync(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  zip.file("xl/drawings/obraz.xml", "<obraz/>"); // część, której XLSX.write nie zna: znak, że plik był łatany, a nie pisany od nowa
  return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
};

(async () => {
  const A = await book([["Nr", "Kwota"], [1, 10], [2, 20]]);
  const B = await book([["Inny", "Plik"], [7, 70]]);
  const browser = await pw[ENGINE].launch();
  const errors = [];

  const open = async (fsa) => {
    const page = await (await browser.newContext({
      serviceWorkers: "block", locale: "pl-PL", acceptDownloads: true,
      viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}),
    })).newPage();
    page.setDefaultTimeout(15000);
    page.on("pageerror", (e) => errors.push(e.message));
    await page.addInitScript((withFsa) => {
      localStorage.setItem("introPlayed", "true");
      if (!withFsa) { delete Window.prototype.showSaveFilePicker; delete window.showSaveFilePicker; return; }
      // Dysk w pamięci. Okno zapisu opróżnia wskazany plik od razu, tak jak Chrome.
      const D = window.D = { files: {}, opened: [], picks: [], next: null };
      // readOnly: uchwyt z okna otwierania ma sam odczyt, a uchwyt z okna zapisu także zapis
      D.handle = (name, picked) => ({
        kind: "file", name,
        queryPermission: async () => "granted", requestPermission: async () => "granted",
        isSameEntry: async (h) => h.name === name,
        getFile: async () => new File([D.files[name]], name),
        createWritable: async () => {
          if (D.failWrite || (D.readOnly && !picked)) throw new DOMException("brak zgody", "NotAllowedError");
          D.opened.push(name);
          const parts = [];
          return { write: async (x) => { parts.push(x); }, close: async () => { D.files[name] = new Uint8Array(await new Blob(parts).arrayBuffer()); } };
        },
      });
      window.showSaveFilePicker = async (o) => {
        D.picks.push(o.suggestedName);
        const name = D.next || o.suggestedName;
        D.next = null;
        const during = D.during;
        D.during = null;
        if (during) await during();
        if (name === "błąd") throw new DOMException("brak kliknięcia", "SecurityError");
        if (name === "anuluj") throw new DOMException("x", "AbortError");
        D.files[name] = new Uint8Array(0);
        return D.handle(name, true);
      };
    }, fsa);
    await page.goto(APP_URL);
    await page.evaluate(() => {
      document.getElementById("heroSplash")?.remove();
      window.T = {
        bytes: (b64) => Uint8Array.from(atob(b64), (x) => x.charCodeAt(0)),
        async load(b64, name, withHandle) {
          if (withHandle) D.files[name] = T.bytes(b64);
          await handleFile(new File([T.bytes(b64)], name), withHandle ? D.handle(name) : null);
          openDefaultSheet();
        },
        edit() { workbook.Sheets.Dane.B2 = { t: "n", v: 99, w: "99" }; pendingEdits.Dane = { B2: { t: "n", v: 99 } }; setDirtyState(true); },
        // obie drogi łatania padają, jak przy nietypowym pliku
        breakZip() { T.wasm = SWB_XLSX_WASM.patchXlsxAsync; T.zip = JSZip.loadAsync; SWB_XLSX_WASM.patchXlsxAsync = async () => { throw new Error("test"); }; JSZip.loadAsync = async () => { throw new Error("test"); }; },
        fixZip() { SWB_XLSX_WASM.patchXlsxAsync = T.wasm; JSZip.loadAsync = T.zip; },
        same: (name, b64) => { const a = D.files[name], b = T.bytes(b64); return a.length === b.length && a.every((x, i) => x === b[i]); },
        async look(bytes) { const z = await JSZip.loadAsync(bytes); return { b2: XLSX.read(bytes).Sheets.Dane.B2.v, obraz: !!z.file("xl/drawings/obraz.xml") }; },
        toast: () => [...document.querySelectorAll(".toast")].map((x) => x.textContent).join(" | "),
      };
    });
    return page;
  };
  const dialog = async (page) => {
    const d = page.locator(".app-dialog").last();
    await d.waitFor();
    return { title: await d.locator(".modal-title").textContent(), msg: await d.locator(".app-dialog-msg").textContent(), buttons: await d.locator(".app-dialog-actions button").allTextContents() };
  };
  const click = (page, label) => page.locator(".app-dialog").last().getByRole("button", { name: label, exact: true }).click();
  const save = async (page) => { // jak przycisk „Zapisz”, z odpowiedzią na zwykłe pytanie o nadpisanie
    await page.evaluate(() => { window.saving = saveWorkbook().then(() => { window.saving = null; }); });
    if (await page.evaluate(() => currentFileHandle !== saveInPlaceConfirmedHandle)) await click(page, "Nadpisz");
  };
  const finished = (page) => page.waitForFunction(() => !window.saving);
  const fresh = async (page) => { await page.evaluate(() => { D.opened = []; D.picks = []; setDirtyState(false); }); await page.evaluate(([b]) => T.load(b, "umowa.xlsx", true), [A]); await page.evaluate(() => T.edit()); };
  const shot = async (page, name) => { if (!process.env.SHOTS) return; await page.evaluate(() => Promise.all(document.getAnimations().map((a) => a.finished.catch(() => 0)))); await page.screenshot({ path: `${process.env.SHOTS}/zapis-${name}-${ENGINE}${MOBILE ? "-390" : ""}.png` }); };

  const page = await open(true);

  await fresh(page);
  await save(page); await finished(page);
  ok("zwykły zapis: bez pytania, reszta pliku zostaje", await page.evaluate(() => T.look(D.files["umowa.xlsx"])), { b2: 99, obraz: true });
  ok("zwykły zapis: zapisane", await page.evaluate(() => hasUnsavedChanges), false);

  await page.evaluate(() => T.breakZip());
  await fresh(page);
  await save(page);
  const d = await dialog(page);
  ok("awaria: okno z trzema wyjściami", d.buttons, ["Zapisz jako kopię", "Zapisz mimo to", "Anuluj"]);
  ok("awaria: okno nazywa plik i skutek", d.msg.includes("umowa.xlsx") && d.msg.includes("wykresy"));
  ok("awaria: oryginał nieruszony, nikt nie otworzył go do zapisu", await page.evaluate((b) => [T.same("umowa.xlsx", b), D.opened.length], A), [true, 0]);
  if (MOBILE) {
    const box = await page.locator(".app-dialog-lossy").evaluate((el) => {
      const r = el.querySelector(".app-dialog-box").getBoundingClientRect();
      return { fits: r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= innerHeight, small: [...el.querySelectorAll(".app-dialog-actions button")].filter((b) => b.offsetHeight < 36).length };
    });
    ok("telefon: okno mieści się, przyciski mają co najmniej 36 px", box, { fits: true, small: 0 });
  }
  await shot(page, "okno");
  await click(page, "Anuluj"); await finished(page);
  ok("Anuluj: oryginał nietknięty, zmiany dalej niezapisane", await page.evaluate((b) => [T.same("umowa.xlsx", b), D.opened.length, hasUnsavedChanges, workbook.Sheets.Dane.B2.v], A), [true, 0, true, 99]);

  await save(page); await dialog(page);
  await page.keyboard.press("Escape"); await finished(page);
  ok("Esc działa jak Anuluj", await page.evaluate((b) => [T.same("umowa.xlsx", b), hasUnsavedChanges], A), [true, true]);

  await page.evaluate(() => { window.saving = appResolveUnsaved().then((v) => { window.left = v; window.saving = null; }); });
  await click(page, "Zapisz"); await dialog(page); await click(page, "Anuluj"); await finished(page);
  ok("zamykanie ze zmianami: Anuluj zatrzymuje zamknięcie", await page.evaluate(() => [window.left, hasUnsavedChanges]), [false, true]);

  // kopia wskazana na oryginał, a za drugim razem pod nową nazwą
  await page.evaluate(() => { D.next = "umowa.xlsx"; });
  await save(page); await dialog(page); await click(page, "Zapisz jako kopię");
  await page.waitForFunction(() => D.opened.length === 1 && document.querySelector(".app-dialog-lossy"));
  ok("kopia na oryginale: odmowa, a treść oryginału wraca bajt w bajt", await page.evaluate((b) => [T.same("umowa.xlsx", b), hasUnsavedChanges, T.toast().includes("oryginalny plik")], A), [true, true, true]);
  await click(page, "Zapisz jako kopię"); await finished(page);
  ok("kopia: proponowana nazwa", await page.evaluate(() => D.picks), ["umowa_kopia.xlsx", "umowa_kopia.xlsx"]);
  ok("kopia: dane w kopii, oryginał nietknięty, zapisane", await page.evaluate(async (b) => [XLSX.read(D.files["umowa_kopia.xlsx"]).Sheets.Dane.B2.v, T.same("umowa.xlsx", b), hasUnsavedChanges], A), [99, true, false]);
  await page.evaluate(() => { T.edit(); workbook.Sheets.Dane.B2.v = 100; pendingEdits.Dane.B2.v = 100; });
  await save(page); await finished(page);
  ok("następne Zapisz idzie do kopii bez pytania", await page.evaluate(async (b) => [XLSX.read(D.files["umowa_kopia.xlsx"]).Sheets.Dane.B2.v, T.same("umowa.xlsx", b)], A), [100, true]);
  await page.evaluate(() => { T.edit(); D.next = "umowa.xlsx"; window.saving = saveWorkbookAs().then(() => { window.saving = null; }); });
  ok("Zapisz jako…: pytanie przed wyborem miejsca", [(await dialog(page)).buttons, await page.evaluate(() => D.picks.length)], [["Zapisz jako kopię", "Anuluj"], 2]);
  await click(page, "Zapisz jako kopię");
  await page.waitForFunction(() => D.picks.length === 3 && document.querySelector(".app-dialog-lossy"));
  ok("Zapisz jako… po zapisaniu kopii: oryginał dalej chroniony", await page.evaluate((b) => T.same("umowa.xlsx", b), A));
  await page.evaluate(() => { D.next = "anuluj"; });
  await click(page, "Zapisz jako kopię"); await finished(page);
  ok("zamknięte okno wyboru miejsca: nic nie zapisano", await page.evaluate(() => hasUnsavedChanges));

  await fresh(page);
  await save(page); await dialog(page); await click(page, "Zapisz mimo to"); await finished(page);
  ok("Zapisz mimo to: zapis w oryginale", await page.evaluate(async () => [XLSX.read(D.files["umowa.xlsx"]).Sheets.Dane.B2.v, hasUnsavedChanges, D.picks.length]), [99, false, 0]);

  // w czasie pytania otwiera się inny plik (np. z systemu)
  for (const answer of ["Zapisz mimo to", "Zapisz jako kopię"]) {
    await fresh(page);
    await save(page); await dialog(page);
    await page.evaluate(async (b) => { T.fixZip(); setDirtyState(false); await T.load(b, "drugi.xlsx", true); T.breakZip(); setDirtyState(true); }, B);
    await click(page, answer); await finished(page);
    ok(`inny plik w trakcie pytania, „${answer}”: nic nie zapisano`, await page.evaluate(([a, b]) => [T.same("umowa.xlsx", a), T.same("drugi.xlsx", b), D.opened.length, D.picks.length, currentFileName, hasUnsavedChanges], [A, B]), [true, true, 0, 0, "drugi.xlsx", true]);
  }

  // inny plik otwarty przy każdym innym pytaniu na drodze zapisu
  const other = () => page.evaluate(async (b) => { setDirtyState(false); await T.load(b, "drugi.xlsx", true); setDirtyState(true); }, B);
  const untouched = (name) => page.evaluate(([n, a, b]) => [T.same(n, a), T.same("drugi.xlsx", b), D.opened.length, D.picks.length, hasUnsavedChanges, T.toast().includes("nic nie zapisano")], [name, A, B]);
  const NOTHING = [true, true, 0, 0, true, true];
  const start = (fn) => page.evaluate((f) => { document.querySelectorAll(".toast").forEach((x) => x.remove()); window.saving = window[f]().then(() => { window.saving = null; }); }, fn);
  await page.evaluate(() => T.fixZip());
  await fresh(page);
  await start("saveWorkbook"); await dialog(page); await other(); await click(page, "Nadpisz"); await finished(page);
  ok("inny plik przy pytaniu o nadpisanie: oba pliki nietknięte, zapis przerwany", await untouched("umowa.xlsx"), NOTHING);

  const macro = async () => { await page.evaluate(() => { D.opened = []; D.picks = []; setDirtyState(false); }); await page.evaluate((b) => T.load(b, "makra.xlsm", true), A); await page.evaluate(() => { T.edit(); saveInPlaceConfirmedHandle = currentFileHandle; }); };
  for (const fn of ["saveWorkbook", "saveWorkbookAs"]) {
    await macro();
    await start(fn); await dialog(page); await other(); await click(page, "Zapisz"); await finished(page);
    ok(`inny plik przy pytaniu o makra (${fn}): nic nie zapisano`, await untouched("makra.xlsm"), NOTHING);
  }

  await fresh(page);
  await page.evaluate(() => Object.defineProperty(navigator, "userActivation", { configurable: true, value: { isActive: false } }));
  await start("saveWorkbookAs"); await dialog(page); await other(); await click(page, "Wybierz miejsce"); await finished(page);
  ok("inny plik przy „Plik jest gotowy”: okno wyboru się nie otwiera", await untouched("umowa.xlsx"), NOTHING);
  await page.evaluate(() => { delete navigator.userActivation; });

  // zapis padł, a w tym czasie otwarto inny plik: ratunkowa kopia nie może oznaczyć go jako zapisanego
  await fresh(page);
  await page.evaluate(() => { saveInPlaceConfirmedHandle = currentFileHandle; const h = currentFileHandle; h.createWritable = async () => { await new Promise((go) => { window.failNow = go; }); throw new Error("test"); }; });
  const rescue = page.waitForEvent("download");
  await start("saveWorkbook"); await page.waitForFunction(() => window.failNow); await other(); await page.evaluate(() => window.failNow());
  ok("nieudany zapis po otwarciu innego pliku: ratunkowa kopia ma nazwę pierwszego", (await rescue).suggestedFilename(), "umowa.xlsx");
  await finished(page);
  ok("nieudany zapis po otwarciu innego pliku: drugi dalej niezapisany", await page.evaluate(() => hasUnsavedChanges));

  // oryginał otwarty tylko do odczytu: treść przywraca uchwyt z okna zapisu
  await page.evaluate(() => { T.breakZip(); D.readOnly = true; });
  await fresh(page);
  await page.evaluate(() => { D.next = "umowa.xlsx"; });
  await start("saveWorkbookAs"); await dialog(page); await click(page, "Zapisz jako kopię");
  await page.waitForFunction(() => D.picks.length === 1 && document.querySelector(".app-dialog-lossy") && document.querySelector(".toast"));
  ok("oryginał tylko do odczytu wskazany jako kopia: treść wraca", await page.evaluate((b) => [T.same("umowa.xlsx", b), D.opened], A), [true, ["umowa.xlsx"]]);
  await click(page, "Anuluj"); await finished(page);
  await page.evaluate(() => { D.readOnly = false; });

  // przy wyborze miejsca otwiera się inny plik, a wskazany jest oryginał: treść wraca i nikt nie pyta już o pierwszy plik
  await fresh(page);
  await page.evaluate((b) => { D.next = "umowa.xlsx"; D.during = async () => { T.fixZip(); setDirtyState(false); await T.load(b, "drugi.xlsx", true); T.breakZip(); setDirtyState(true); }; }, B);
  await start("saveWorkbookAs"); await dialog(page); await click(page, "Zapisz jako kopię");
  await page.waitForFunction(() => D.opened.length === 1 && (!window.saving || document.querySelector(".app-dialog-lossy")));
  ok("oryginał wskazany po otwarciu innego pliku: treść wraca, bez pytania o stary plik", await page.evaluate(([a, b]) => [T.same("umowa.xlsx", a), T.same("drugi.xlsx", b), document.querySelectorAll(".app-dialog-lossy").length, hasUnsavedChanges], [A, B]), [true, true, 0, true]);
  if (await page.locator(".app-dialog-lossy").count()) await click(page, "Anuluj");
  await finished(page);

  // makra: kopia .xlsx składa się drugi raz, a wpis z tej chwili nie wchodzi do pliku, który trafia na dysk po „Zapisz mimo to”
  await macro();
  await page.evaluate(() => {
    D.next = "makra.xlsm";
    const idle = swbFormulaWhenIdle;
    let n = 0;
    window.swbFormulaWhenIdle = async (...a) => { const r = await idle(...a); if (++n === 2) { window.swbFormulaWhenIdle = idle; T.edit(); workbook.Sheets.Dane.B2.v = 500; pendingEdits.Dane.B2.v = 500; } return r; };
  });
  await start("saveWorkbook"); await click(page, "Zapisz"); await dialog(page); await click(page, "Zapisz jako kopię");
  await page.waitForFunction(() => D.opened.length === 1 && document.querySelector(".app-dialog-lossy"));
  await click(page, "Zapisz mimo to"); await finished(page);
  ok("wpis między dwoma składaniami, „Zapisz mimo to”: na dysku starszy stan, więc dalej niezapisane", await page.evaluate(() => [XLSX.read(D.files["makra.xlsm"]).Sheets.Dane.B2.v, hasUnsavedChanges]), [99, true]);

  // plik z makrami, a okno wyboru miejsca zawodzi: pobiera się kopia .xlsx, nie treść .xlsm
  await macro();
  await page.evaluate(() => { D.next = "błąd"; });
  await start("saveWorkbook"); await click(page, "Zapisz"); await dialog(page);
  const copy = page.waitForEvent("download");
  await click(page, "Zapisz jako kopię");
  const file = await copy;
  const inside = await JSZip.loadAsync(require("node:fs").readFileSync(await file.path()));
  ok("kopia pliku z makrami, okno wyboru zawodzi: pobrany prawdziwy .xlsx", [file.suggestedFilename(), (await inside.file("[Content_Types].xml").async("string")).includes("sheet.macroEnabled.main+xml")], ["makra_kopia.xlsx", false]);
  await finished(page);

  await page.evaluate(() => { currentLang = "en"; });
  await fresh(page);
  await page.evaluate(() => { saveInPlaceConfirmedHandle = currentFileHandle; });
  await save(page);
  ok("okno po angielsku", (await dialog(page)).buttons, ["Save as a copy", "Save anyway", "Cancel"]);
  await click(page, "Cancel"); await finished(page);
  await page.close();

  // bez dostępu do plików (iPhone, iPad, Safari, Firefox): zapis = pobranie
  const p2 = await open(false);
  const downloads = [];
  p2.on("download", (x) => downloads.push(x.suggestedFilename()));
  const saveAs = async () => {
    await p2.evaluate(() => { window.saving = saveWorkbookAs().then(() => { window.saving = null; }); });
    await p2.locator("#saveAsModal button[type=submit]").click();
  };
  // „Zapisz” w pytaniu przed otwarciem innego pliku czeka na nazwę, a potem otwiera ten plik
  const modal = p2.locator("#saveAsNameInput:focus");
  const swap = async (b, name) => {
    await p2.evaluate(([x, n]) => { window.opened = null; handleFile(new File([T.bytes(x)], n)).then((r) => { window.opened = [!!r, currentFileName, hasUnsavedChanges]; }); }, [b, name]);
    await click(p2, "Zapisz"); await modal.waitFor();
  };
  const opened = () => p2.waitForFunction(() => window.opened).then((h) => h.jsonValue());
  await p2.evaluate(async (b) => { await T.load(b, "umowa.xlsx", false); T.edit(); }, A);
  await swap(B, "drugi.xlsx");
  await p2.keyboard.press("Escape");
  ok("Zapisz przed otwarciem innego pliku, nazwa anulowana: zostaje stary plik i zmiany", [await opened(), downloads.length], [[false, "umowa.xlsx", true], 0]);
  const first = p2.waitForEvent("download");
  await swap(B, "drugi.xlsx");
  ok("Zapisz przed otwarciem innego pliku: bez podania nazwy nic się nie otwiera", await p2.evaluate(() => [window.opened, currentFileName]), [null, "umowa.xlsx"]);
  await p2.locator("#saveAsModal button[type=submit]").click();
  const swapped = await first;
  ok("Zapisz przed otwarciem innego pliku: pobrany pierwszy ze zmianą, otwarty drugi", [await opened(), swapped.suggestedFilename(), XLSX.read(require("node:fs").readFileSync(await swapped.path())).Sheets.Dane.B2.v], [[true, "drugi.xlsx", false], "umowa_edited.xlsx", 99]);
  await p2.evaluate(async (b) => { await T.load(b, "umowa.xlsx", false); T.edit(); }, A);
  await p2.evaluate(() => { window.saving = Promise.all([saveWorkbook(), saveWorkbook()]).then(() => { window.saving = null; }); });
  await modal.waitFor(); await p2.keyboard.press("Escape"); await finished(p2);
  ok("po anulowaniu kolejka działa, a podwójne Zapisz pyta o nazwę raz", await p2.locator("#saveAsModal:not(.hidden)").count(), 0);
  // odświeżenie strony zaraz po pobraniu mogłoby je przerwać, więc po „Zapisz” czeka na drugie kliknięcie
  await p2.evaluate(async (b) => { setDirtyState(false); await T.load(b, "umowa.xlsx", false); T.edit(); window.saving = confirmReloadWithUnsaved().then((r) => { window.reload = r; window.saving = null; }); }, A);
  await click(p2, "Zapisz"); await modal.waitFor(); await p2.locator("#saveAsModal button[type=submit]").click(); await finished(p2);
  ok("Zapisz przed odświeżeniem aplikacji: zapisane, strona się jeszcze nie odświeża", await p2.evaluate(() => [window.reload, hasUnsavedChanges]), [false, false]);
  downloads.length = 0;
  await p2.evaluate(async (b) => { await T.load(b, "umowa.xlsx", false); T.edit(); T.breakZip(); }, A);
  await saveAs();
  const e = await dialog(p2);
  ok("pobieranie: ostrzeżenie przed pobraniem", [e.buttons, e.msg.includes("wykresy"), e.msg.includes("„umowa.xlsx”") && e.msg.includes("„umowa_kopia.xlsx”"), downloads.length], [["Pobierz kopię", "Anuluj"], true, true, 0]);
  await shot(p2, "pobranie");
  await click(p2, "Anuluj"); await finished(p2);
  ok("pobieranie: Anuluj nic nie pobiera", [downloads.length, await p2.evaluate(() => hasUnsavedChanges)], [0, true]);
  await saveAs(); await dialog(p2);
  const got = p2.waitForEvent("download");
  await click(p2, "Pobierz kopię");
  ok("pobieranie: kopia ma nową nazwę", (await got).suggestedFilename(), "umowa_kopia.xlsx");
  await finished(p2);
  await p2.evaluate(async () => { await handleFile(new File(["a;b\n1;2\n"], "lista.csv")); openDefaultSheet(); setDirtyState(true); });
  const csv = p2.waitForEvent("download");
  await saveAs();
  ok("CSV nie ma czego stracić: bez ostrzeżenia", (await csv).suggestedFilename(), "lista_edited.xlsx");

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} niezgodności` : `✅ ${LABEL}`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e.message); process.exit(1); });

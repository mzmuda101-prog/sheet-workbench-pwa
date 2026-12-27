// analysis-truth-playwright.js — panele i sumy: liczą się tylko, gdy je widać, i pokazują prawdę.
//   node scripts/analysis-truth-playwright.js     ENGINE=webkit …
// Błąd nie jest zerem, sumy bez szumu po przecinku, „Sprzedaż rok” to kwoty, Sprawdzanie wartości nadąża za danymi,
// schowana szuflada nic nie liczy, nieudane rysowanie nie udaje aktualnego, panel w ręku nie wstrzymuje reszty.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `prawda w panelach (${ENGINE})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

function fixture() {
  const wb = XLSX.utils.book_new();
  const D = (m, d) => new Date(Date.UTC(2026, m - 1, d));
  const ws = XLSX.utils.aoa_to_sheet([
    ["Kat", "Kwota", "Sprzedaż rok", "Rok", "Data", "Dziel", "Zero", "Status"],
    ["A", 100.10001, 2100, 2026, D(1, 5), 4, 1, "tak"], ["B", 200.20002, 2200.5, 2026, D(1, 6), 4, 0, "nie"],
    ["A", 246.70001, 900, 2025, D(2, 7), 4, 2, "tak"], ["B", 0.1, 45000, 2025, D(2, 8), 4, 1, "byc moze"],
    ["A", 0, 1, 2024, D(3, 8), 4, 1, "tak"], ["B", 0, 1, 2024, D(3, 9), 4, 1, "nie"]], { cellDates: true, dateNF: "yyyy-mm-dd" });
  for (let r = 2; r <= 7; r++) ws[`B${r}`].z = "0.00"; // na ekranie dwa miejsca, w pliku więcej
  ws.F3 = { t: "e", v: 7, w: "#DIV/0!", f: "1/0" };
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kat", "Stawka"], ["A", 3], ["B", 7]]), "Inny");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await browser.newPage({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 860 } });
  page.setDefaultTimeout(20000);
  page.on("pageerror", (e) => ok("bez błędów na stronie", false, e.message));
  await page.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-derived-columns", JSON.stringify([
      { name: "Iloraz", expr: "[Kwota]/[Zero]" }, { name: "Dalej", expr: "[Iloraz]+1" }, { name: "Dziel1", expr: "[Dziel]+1" },
      { name: "Ratunek", expr: "JEŻELIBŁĄD([Iloraz];5)" }, { name: "Stawka", expr: 'WYSZUKAJ([Kat];"Inny";"Kat";"Stawka")' }]));
  });
  let offline = true; // pierwsze pobranie modułu ciężkich analiz się nie udaje
  await page.route("**/analysis-heavy.js*", (route) => (offline ? route.abort() : route.continue()));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  await page.setInputFiles("#fileInput", { name: "panele.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: fixture() });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    window.T = {
      col: (h) => currentHeaders.indexOf(h),
      type(ref, text) { const [key, c] = at(ref); writeCellFromInput(currentDisplayModel, getRowByKey(key), c, text); setDirtyState(true); renderActiveTable(); },
      select(a, b) { setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(a)); setSelectedCell(...at(b)); updateCellStats(); },
      column: (h) => baseRows.map((r) => getDisplayValue(r, T.col(h))),
      stat: (key) => document.querySelector(`#cellStatsBar [data-stat-key="${key}"] .cell-stat-value`)?.textContent.replace(/\s/g, "") ?? null,
      total: (h) => [...document.querySelectorAll("#cellStatsBar .cell-stat")].find((e) => e.firstChild.textContent === `Σ ${h}`)?.querySelector(".cell-stat-value").textContent.replace(/\s/g, "") ?? null,
      busy: (id) => document.getElementById(id).getAttribute("aria-busy") === "true",
      cards: () => Object.fromEntries([...document.querySelectorAll("#aggregationWorkbenchList .aggregation-item")].map((e) => [e.querySelector(".duration-person-title").textContent, e.querySelector(".duration-person-value").textContent])),
    };
  });
  const act = (fn, arg) => page.evaluate(fn, arg);
  const until = (fn, arg) => page.waitForFunction(fn, arg, { timeout: 8000 }).then(() => true, () => false);

  // ── błąd to nie zero ──
  const cols = await act(() => Object.fromEntries(["Iloraz", "Dalej", "Dziel1", "Ratunek"].map((h) => [h, T.column(h)[1]])));
  ok("błąd w kolumnie wyliczanej i w pliku przechodzi dalej jako błąd", cols.Iloraz === "#BŁĄD" && cols.Dalej === "#BŁĄD" && cols.Dziel1 === "#BŁĄD" && cols.Ratunek === "5", cols);
  await act(() => T.type("G3", "2"));
  ok("po poprawieniu danych błąd znika w całym łańcuchu", await act(() => T.column("Dalej")[1]) === "101,10001", await act(() => T.column("Dalej")));
  await act(() => T.type("G3", "0"));
  ok("po ponownym zepsuciu błąd wraca w całym łańcuchu", await act(() => T.column("Dalej")[1]) === "#BŁĄD", await act(() => T.column("Dalej")));
  await act(() => T.select("F2", "F5"));
  const sel = await act(() => [T.stat("sum"), T.stat("avg"), T.stat("min")]);
  ok("zaznaczenie z błędem: średnia i najmniejsza bez zera", sel.join() === "12,4,4", sel);

  // ── sumy ──
  await act(() => T.select("B2", "B5"));
  ok("suma zaznaczenia ma tyle miejsc, ile widać w komórkach", await act(() => T.stat("sum")) === "547,1", await act(() => T.stat("sum")));
  await act(() => { T.select("A2", "A2"); });
  await until(() => T.total("Kwota") !== null);
  const totals = await act(() => ({ kwota: T.total("Kwota"), sprzedaz: T.total("Sprzedaż rok"), rok: T.total("Rok") }));
  ok("suma kolumny bez szumu po przecinku", totals.kwota === "547,1", totals);
  ok("„Sprzedaż rok” z kwotami się sumuje, „Rok” z latami nie", totals.sprzedaz === "50202,5" && totals.rok === null, totals);

  // ── nieudane pobranie modułu, potem ponowne otwarcie ──
  await act(() => { setSidebarOpen(true); document.getElementById("panel-aggregation-workbench").open = true; });
  await page.waitForRequest(/analysis-heavy/).catch(() => {});
  ok("nieudane pobranie analizy: panel nie udaje gotowego", await until(() => ANALYSIS_PANELS.aggregation.dirty && T.busy("panel-aggregation-workbench")), await act(() => ANALYSIS_PANELS.aggregation));
  offline = false;
  await act(() => { document.getElementById("panel-aggregation-workbench").open = false; });
  await act(() => new Promise((r) => setTimeout(r)));
  await act(() => { document.getElementById("panel-aggregation-workbench").open = true; });
  ok("ponowne otwarcie panelu liczy go do końca", await until(() => document.querySelector("#aggregationWorkbenchList .aggregation-item") && !T.busy("panel-aggregation-workbench")));

  const agg = (h) => act((name) => { Object.assign(aggregationWorkbenchState, { groupBy: "Kat", groupBy2: "", groupBy3: "", measures: [`column:${T.col(name)}`], aggregation: "sum", sourceMode: "wide" }); renderAggregationWorkbench(); return T.cards(); }, h);
  ok("Agregacje: „Sprzedaż rok” to suma kwot, nie daty", JSON.stringify(await agg("Sprzedaż rok")) === JSON.stringify({ B: "47201,5", A: "3001" }), await agg("Sprzedaż rok"));
  const next = await agg("Dalej");
  ok("Agregacje: wiersz z błędem nie dokłada jedynki", next.B === "2,1", next);

  // ── fokus zostaje na tej samej karcie ──
  await agg("Kwota");
  await act(() => { document.querySelectorAll("#aggregationWorkbenchList .aggregation-card-match")[1].focus(); window.card = document.activeElement.closest(".aggregation-item").querySelector(".duration-person-title").textContent; T.type("B6", "1"); });
  ok("po odświeżeniu fokus zostaje na tej samej karcie", await until(() => !!document.activeElement.closest(".aggregation-item") && !T.busy("panel-aggregation-workbench") && ANALYSIS_PANELS.aggregation.seen === sheetDataStamp)
    && await act(() => document.activeElement.closest(".aggregation-item").querySelector(".duration-person-title").textContent === window.card), await act(() => [window.card, document.activeElement.outerHTML.slice(0, 200)]));
  await act(() => document.activeElement.blur());

  // ── Sprawdzanie wartości ──
  await act(() => {
    document.getElementById("panel-validation").open = true;
    validationColumnEl.value = String(T.col("Status"));
    validationSourceEl.value = "list";
    validationAllowedEl.value = "tak, nie";
    runValidation();
  });
  const said = () => act(() => ({ text: document.getElementById("validationSummary").textContent, bad: [...document.querySelectorAll("#validationResults .validation-bad-row")].map((e) => e.textContent) }));
  const first = await said();
  await act(() => { T.type("H2", "zle"); T.type("H5", "tak"); });
  ok("Sprawdzanie wartości: po wpisie wynik jest nowy", first.bad.join() === "byc moze1" && await until(() => document.querySelector("#validationResults .validation-bad-row")?.textContent === "zle1"), { first, now: await said() });
  await act(() => T.type("H2", "nie"));
  ok("Sprawdzanie wartości: poprawione dane = wszystko dobrze", await until(() => document.getElementById("validationSummary").classList.contains("ok") && !document.querySelector("#validationResults .validation-bad-row")), await said());

  // ── panel trzymany w ręku nie wstrzymuje pozostałych ──
  await act(() => { document.getElementById("panel-monthly-summary").open = true; });
  await until(() => ANALYSIS_PANELS.monthly.seen === sheetDataStamp);
  await act(() => { ANALYSIS_PANELS.validation.cost = 0; ANALYSIS_PANELS.monthly.cost = 5; document.getElementById("validationPanelTitle").scrollIntoView({ block: "center" }); });
  await page.waitForFunction(() => { const b = document.getElementById("validationPanelTitle").getBoundingClientRect(); const same = window.lastTop === b.top && b.width > 0; window.lastTop = b.top; return same; });
  const title = await page.locator("#validationPanelTitle").boundingBox();
  await page.mouse.move(title.x + 5, title.y + 5);
  await page.mouse.down();
  await act(() => T.type("B6", "2"));
  ok("wciśnięty przycisk nad jednym panelem: drugi i tak się odświeża", await until(() => document.getElementById("panel-validation").matches(":active") && ANALYSIS_PANELS.monthly.seen === sheetDataStamp), await act(() => [document.getElementById("panel-validation").matches(":active"), ANALYSIS_PANELS.monthly.seen, sheetDataStamp]));
  await page.mouse.move(title.x + 5, 2); // puszczenie obok, żeby nie zwinąć panelu
  await page.mouse.up();

  // ── nieudane rysowanie zostaje przygaszone do następnej próby ──
  await until(() => !Object.values(ANALYSIS_PANELS).some(analysisIsStale));
  await act(() => { const m = ANALYSIS_PANELS.monthly, fn = m.fn; m.fn = () => { m.fn = fn; deferAnalysis("monthly"); window.broke = true; throw new Error("próba"); }; T.type("B6", "3"); });
  ok("błąd rysowania: stare liczby zostają przygaszone", await until(() => window.broke && !staleTimer) && await act(() => T.busy("panel-monthly-summary")));
  await act(() => T.type("B6", "4"));
  ok("po następnej zmianie panel wraca do porządku", await until(() => !T.busy("panel-monthly-summary") && ANALYSIS_PANELS.monthly.seen === sheetDataStamp));

  // ── schowana szuflada ──
  await act(() => {
    setSidebarOpen(false);
    window.runs = [];
    for (const [key, m] of Object.entries(ANALYSIS_PANELS)) { const fn = m.fn; m.fn = () => { window.runs.push(key); fn(); }; }
    T.type("B6", "5");
  });
  await until(() => !staleTimer && !columnProfilesTimer);
  const hidden = await act(() => ({ runs: window.runs, open: document.getElementById("panel-aggregation-workbench").open }));
  ok("schowana szuflada: rozwinięte panele się nie liczą", hidden.open && hidden.runs.length === 0, hidden);
  await agg("Kwota");
  await act(() => setSidebarOpen(true));
  ok("po otwarciu szuflady panele mają świeże liczby", await until(() => T.cards().A === "351,8" && !T.busy("panel-aggregation-workbench") && !T.busy("panel-monthly-summary") && ANALYSIS_PANELS.monthly.seen === sheetDataStamp), await act(() => T.cards()));

  // ── eksport zaraz po zmianie źródła wyszukiwania ──
  const csv = await act(() => new Promise((done) => {
    window.rpDeliverFile = async (b) => { done(await b.text()); return "saved"; };
    workbook.Sheets.Inny.B2.v = 99; // tak zapisuje wynik formuły z tła w innym arkuszu
    bumpSheetDataStamp();
    runCsvExport();
  }));
  ok("eksport ma świeżą wartość wyszukaną w innym arkuszu", /^A.*[;,\t]99\r?$/m.test(csv), csv.slice(0, 400));

  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko dobrze`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e); process.exit(1); });

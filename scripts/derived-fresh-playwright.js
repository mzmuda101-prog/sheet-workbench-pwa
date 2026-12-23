// derived-fresh-playwright.js — kolumny wyliczane i panele analizy zgadzają się z tabelą po KAŻDEJ zmianie danych.
//   node scripts/derived-fresh-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
// Każdy krok: zmiana tak, jak robi ją aplikacja → kolumny wyliczane (od razu), Agregacje i Podsumowanie miesięczne
// (po chwili) dochodzą do liczb policzonych tu od nowa z komórek arkusza. Dopóki panel czeka, ma aria-busy.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `świeże wyliczenia (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

const D = (m, d) => new Date(Date.UTC(2026, m - 1, d));
function fixture() {
  const wb = XLSX.utils.book_new();
  const add = (name, rows, f = {}) => {
    const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true, dateNF: "yyyy-mm-dd" });
    Object.entries(f).forEach(([ref, [formula, v]]) => { ws[ref] = { t: "n", v, f: formula }; });
    XLSX.utils.book_append_sheet(wb, ws, name);
  };
  // bez formuł przy Kwocie: wynik formuły sam odświeża tabelę i ukrywałby błąd po zwykłym wpisie
  add("Dane", [["Kat", "Kwota", "Uwagi", "Tlo", "Data", "Data2"],
    ...[1, 10, 100, 1000, 10000, 100000].map((n, i) => ["AB"[i % 2], n, null, null, D(1 + Math.floor(i / 2), 5 + i), D(4 + Math.floor(i / 2), 5 + i)])]);
  // stawka dla A zależy od „Dane”: wyszukiwanie zmienia wynik, choć nikt nie dotknął innego arkusza
  add("Inny", [["Kat", "Stawka"], ["A", 0], ["B", 7]], { B2: ["Dane!D7+11", 11] });
  add("Raport", [["Razem", 500], [], ["Nr", "Osoba", "od", "do", "Osoba2", "od2", "do2"],
    [1, "Jan", D(1, 1), D(1, 11), "Jan", D(2, 1), D(2, 6)], [2, "Ewa", D(1, 1), D(1, 21), "Ewa", D(2, 1), D(2, 11)], [3, "Ola", D(1, 1), D(1, 31), "Ola", D(2, 1), D(2, 16)]]);
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await browser.newPage({ serviceWorkers: "block", locale: "pl-PL", acceptDownloads: true, viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 } });
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-derived-columns", JSON.stringify([
      { name: "Razy3", expr: "[Kwota]*3" }, { name: "Plus1", expr: "[Razy3]+1" }, { name: "Stawka", expr: 'WYSZUKAJ([Kat];"Inny";"Kat";"Stawka")' }]));
  });
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  await page.setInputFiles("#fileInput", { name: "wyliczane.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(fixture()) });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    const num = (s) => { const x = String(s ?? "").replace(/[\s\u00a0\u202f]/g, "").replace(",", "."); return x === "" || Number.isNaN(Number(x)) ? x : Number(x); };
    const col = (h) => currentHeaders.indexOf(h);
    const monthly = document.getElementById("monthlySummary");
    window.T = {
      col, num,
      pick(a, b = a) { setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(a)); if (b !== a) setSelectedCell(...at(b)); },
      type(ref, text) { const [key, c] = at(ref); writeCellFromInput(currentDisplayModel, getRowByKey(key), c, text); setDirtyState(true); renderActiveTable(); },
      // sam wpis, bez rysowania tabeli — jak po Enterze w komórce
      quiet(ref, text) { const [key, c] = at(ref); writeCellFromInput(currentDisplayModel, getRowByKey(key), c, text); setDirtyState(true); },
      // niezależne wyliczenie: prosto z komórek arkusza, tylko wiersze, które widać
      want() {
        const ws = workbook.Sheets.Dane, inny = workbook.Sheets.Inny;
        const cell = (s, r, c) => s[XLSX.utils.encode_cell({ r, c })]?.v;
        const head = {}; for (let c = 0; c < 12; c++) { const h = cell(ws, 0, c); if (h) head[h] = c; }
        const out = { cells: {}, agg: {}, months: {} };
        currentDisplayModel.rows.forEach(({ rowIndex0: r }) => {
          const kat = cell(ws, r, head.Kat), n = Number(cell(ws, r, head.Kwota) || 0), date = cell(ws, r, head.Data);
          const rate = [1, 2].map((q) => [cell(inny, q, 0), cell(inny, q, 1)]).find(([k]) => k === kat);
          out.cells[r + 1] = [n * 3, n * 3 + 1, rate ? rate[1] : "#N/D"];
          if (kat) out.agg[kat] = (out.agg[kat] || 0) + n * 3;
          if (date) { const m = monthKeyLabel(`${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`); out.months[m] = (out.months[m] || 0) + n * 3; }
        });
        return out;
      },
      // to, co widać: komórki <td> w tabeli, karty Agregacji i słupki miesięczne
      seen() {
        const out = { cells: {}, agg: {}, months: {} };
        const cols = ["Razy3", "Plus1", "Stawka"].map(col);
        currentDisplayModel.rows.forEach((row) => {
          const tr = document.querySelector(`#dataTable tr[data-row-key="wide:${row.rowIndex0}"]`);
          out.cells[row.rowIndex0 + 1] = cols.map((c) => {
            const shown = num(tr?.querySelector(`td[data-col-index="${c}"]`)?.textContent);
            const stored = row.values[c] == null && shown === "#N/D" ? "#N/D" : row.values[c]; // błąd zapisujemy jako pustą wartość
            return shown === stored ? shown : { shown, stored };
          });
        });
        document.querySelectorAll("#aggregationWorkbenchList .aggregation-item").forEach((e) => {
          const label = e.querySelector(".duration-person-title").textContent;
          if (/^[AB]$/.test(label)) out.agg[label] = num(e.querySelector(".duration-person-value").textContent);
        });
        monthly.querySelectorAll(".monthly-row").forEach((e) => {
          const v = num(e.querySelector(".monthly-value").textContent);
          if (v) out.months[e.querySelector(".monthly-label").textContent] = v;
        });
        return out;
      },
      busy: (id) => !!document.querySelector(`#${id}[aria-busy="true"], #${id} [aria-busy="true"]`),
      same: (a, b) => JSON.stringify(Object.entries(a).sort()) === JSON.stringify(Object.entries(b).sort()),
    };
  });
  await page.evaluate(() => {
    Object.assign(aggregationWorkbenchState, { groupBy: "Kat", groupBy2: "", groupBy3: "", measures: [`column:${T.col("Razy3")}`], aggregation: "sum", sourceMode: "wide" });
    Object.assign(monthlySummaryState, { dateCols: [T.col("Data")], metric: "sum", measureCols: [T.col("Razy3")] });
    setSidebarOpen(true); // schowana szuflada niczego nie liczy
    document.getElementById("panel-aggregation-workbench").open = true;
    document.getElementById("panel-monthly-summary").open = true;
    renderAggregationWorkbench(); renderMonthlySummary(); // mogły się policzyć w tle z ustawieniami domyślnymi
  });

  // total = suma Razy3 podana z góry, żeby niezależne wyliczenie samo nie mogło się pomylić po cichu
  const check = async (name, total) => {
    const got = await page.evaluate(async () => {
      const t0 = performance.now();
      const T = window.T;
      const lie = { agg: 0, months: 0 }; // jak długo stara liczba w panelu wyglądała na aktualną
      let cellsAt = null, seen, want;
      while (true) {
        seen = T.seen(); want = T.want();
        if (cellsAt == null && T.same(seen.cells, want.cells)) cellsAt = Math.round(performance.now() - t0);
        const fine = { agg: T.same(seen.agg, want.agg), months: T.same(seen.months, Object.fromEntries(Object.entries(want.months).filter(([, v]) => v))) };
        const busy = { agg: T.busy("panel-aggregation-workbench"), months: T.busy("panel-monthly-summary") };
        if (cellsAt != null && fine.agg && fine.months && !busy.agg && !busy.months) return { good: true, cellsAt, lie, total: Object.values(want.cells).reduce((s, c) => s + c[0], 0) };
        if (performance.now() - t0 > 4000) return { good: false, cellsAt, fine, busy, lie, seen, want };
        const before = performance.now();
        await new Promise((r) => setTimeout(r, 20));
        for (const k of ["agg", "months"]) if (!fine[k] && !busy[k]) lie[k] += Math.round(performance.now() - before);
      }
    });
    ok(name, got.good && (total === undefined || got.total === total), { ...got, expected: total });
    if (got.good) ok(`${name}: stare liczby nie udają aktualnych`, got.lie.agg < 1000 && got.lie.months < 1000 && got.cellsAt < 1000, got);
  };
  const act = (fn, arg) => page.evaluate(fn, arg);
  const until = (fn, arg, timeout = 5000) => page.waitForFunction(fn, arg, { timeout }).then(() => true, () => false);

  await check("otwarcie", 333333);

  await act(() => document.querySelector('#dataTable tr[data-row-key="wide:1"] td[data-col-index="1"]').dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
  await page.waitForSelector("#dataTable .cell-editor");
  await page.fill("#dataTable .cell-editor", "3");
  await page.keyboard.press("Enter");
  await check("wpis w komórce", 333339);
  await act(() => undoLast());
  await check("Cofnij", 333333);
  await act(() => redoLast());
  await check("Ponów", 333339);
  await act(() => { T.pick("B2"); return pasteClipboardToSelection({ text: "5\n20" }); });
  await check("wklejenie", 333375);
  await act(() => { T.pick("B3"); cfmtClearContents(); });
  await check("usunięcie zawartości", 333315);
  await act(() => { T.pick("B2", "B4"); fillSelection("down"); T.pick("A2"); });
  await check("wypełnianie w dół", 333045);
  await act(() => {
    editOpEl.value = "replace"; editScopeEl.value = "column"; editColumnSelectEl.value = "1";
    document.getElementById("editFind").value = "5"; document.getElementById("editReplace").value = "7";
    applyEditTool();
  });
  await check("Zamień wszystko", 333063);
  await act(() => { T.pick("B3"); return swbRowOpsUi.run("ins", "row", "before"); });
  await settled(page);
  await act(() => T.type("B3", "400"));
  await check("wstawienie wiersza i wpis w nim", 334263);
  await act(() => { T.pick("B3"); return swbRowOpsUi.run("del", "row"); });
  await settled(page);
  await check("usunięcie wiersza", 333063);
  const entry = await page.evaluate(() => window.__entry.commit({ target: { rowIndex0: 1 }, fields: { 1: "8" }, overwrite: [1] }));
  ok("Wpisywanie: kartka zapisana", entry && entry.ok, entry);
  await act(() => setSidebarOpen(true)); // na telefonie Wpisywanie chowa szufladę
  await check("Wpisywanie", 333066);

  await act(() => T.quiet("D7", "5"));
  await check("wyszukana wartość zmieniona w innym arkuszu", 333066);
  ok("wyszukana wartość jest nowa", await page.evaluate(() => T.seen().cells[2][2]) === 16);

  // Kwota liczona w tle (Worker, ADR.POŚR): wynik przychodzi sam, bez udziału człowieka
  const counted = (v) => page.waitForFunction((n) => workbook.Sheets.Dane.B2?.v === n, v); // w tłoku Worker odpowiada późno, a do tego czasu 0 jest poprawne
  await act(() => { T.type("D2", "70"); T.type("B2", '=ADR.POŚR("D2")'); });
  await counted(70);
  await check("wynik formuły policzony w tle", 333252);
  await act(() => T.type("D2", "9"));
  await counted(9);
  await check("zmiana źródła formuły liczonej w tle", 333069);

  // filtr i sortowanie po kolumnie wyliczanej biorą świeże wartości
  await act(() => { T.quiet("B4", "2"); multiSortState = [{ col: "Razy3", dir: "desc" }]; sortRows(); renderActiveTable(); });
  await settled(page);
  const order = await page.evaluate(() => currentDisplayModel.rows.map((r) => r.values[T.col("Razy3")]));
  ok("sortowanie po kolumnie wyliczanej zaraz po wpisie", JSON.stringify(order) === JSON.stringify([300000, 30000, 3000, 27, 21, 6]), order);
  await act(() => { multiSortState = []; sortRows(); T.quiet("B4", "1234"); T.quiet("B5", "1234"); quickSearchOperatorsEl.checked = false; quickSearchEl.value = "3702"; commitQuickSearch(); });
  await settled(page);
  ok("filtr po kolumnie wyliczanej zaraz po wpisie", await page.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1).join()) === "4,5");
  await check("widok z filtrem", 7404);
  await act(() => { quickSearchEl.value = ""; commitQuickSearch(); });
  await settled(page);
  await check("zdjęty filtr", 337452);

  // zapis i eksport: w pliku aplikacji kolumn wyliczanych nie ma, w eksporcie są i mają świeże wartości
  const csv = await page.evaluate(() => { T.quiet("B3", "40"); return new Promise((done) => { Promise.resolve().then(() => { window.rpDeliverFile = async (b) => { done(await b.text()); return "saved"; }; runCsvExport(); }); }); });
  const line = csv.split(/\r?\n/).find((l) => l.startsWith("B") && /[;,\t]40[;,\t]/.test(l)) || csv;
  ok("eksport CSV ma świeże kolumny wyliczane", /[;,\t]120[;,\t]121[;,\t]7$/.test(line), line);
  const xlsx = await page.evaluate(() => { T.quiet("B3", "41"); return new Promise((done) => { window.rpDeliverFile = async (b) => { done([...new Uint8Array(await b.arrayBuffer())]); return "saved"; }; runXlsxExport(); }); });
  const ex = XLSX.utils.sheet_to_json(Object.values(XLSX.read(Buffer.from(xlsx), { type: "buffer" }).Sheets)[0]);
  ok("eksport XLSX ma świeże kolumny wyliczane", ex[1].Razy3 === 123 && ex[1].Plus1 === 124 && ex[1].Stawka === 7, ex[1]);
  await check("po eksporcie", 337554);

  // ustawienia paneli, tekst w trakcie pisania, zaznaczenie i przewinięcie przeżywają odświeżenie
  await act(() => { swbRibbon.openPanel("panel-aggregation-workbench"); document.getElementById("panel-monthly-summary").open = true; });
  await page.waitForFunction(() => { const b = document.querySelector("#aggregationWorkbenchList .aggregation-result-search"); b?.focus(); return b && document.activeElement === b; });
  await page.keyboard.type("kow"); // jeszcze bez Entera
  await act(() => {
    const box = document.querySelector("#aggregationWorkbenchList .aggregation-result-search");
    if (document.activeElement !== box || box.value !== "kow") throw new Error(`szukajka wyników bez fokusu: ${document.activeElement?.outerHTML.slice(0, 200)} | ${box.value}`);
    box.setSelectionRange(1, 2);
    window.scrollBox = document.querySelector(".sidebar-scroll") || document.querySelector(".sidebar");
    box.scrollIntoView({ block: "center" }); // tak widzi je człowiek, który właśnie w nim pisze
    window.was = { top: scrollBox.scrollTop, focus: JSON.stringify(focusedCellState) };
    T.quiet("B3", "42");
  });
  await check("wpis przy tekście w szukajce wyników", 337557);
  const kept = await page.evaluate(() => {
    const box = document.querySelector("#aggregationWorkbenchList .aggregation-result-search");
    return { text: box.value, at: [box.selectionStart, box.selectionEnd], here: document.activeElement === box, top: Math.abs(scrollBox.scrollTop - was.top) <= 2, tops: [was.top, scrollBox.scrollTop, scrollBox.scrollHeight - scrollBox.clientHeight], cell: JSON.stringify(focusedCellState) === was.focus,
      measures: aggregationWorkbenchState.measures.join() === `column:${T.col("Razy3")}`, method: aggregationWorkbenchState.aggregation, search: aggregationWorkbenchState.resultSearch };
  });
  ok("niezatwierdzony tekst, kursor, przewinięcie i zaznaczenie zostają", kept.text === "kow" && kept.at.join() === "1,2" && kept.here && kept.top && kept.cell && kept.measures && kept.method === "sum" && kept.search === "", kept);
  // liczba wpisana w pole panelu tuż przed odświeżeniem dalej zostaje przyjęta przy wyjściu z pola
  await act(() => { Object.assign(aggregationWorkbenchState, { havingMode: "above_value", havingValue: 10 }); renderAggregationWorkbench(); const f = document.querySelector('[data-aggregation-control="having-value"]'); f.focus(); f.select(); window.wasField = f; });
  await page.keyboard.type("25");
  await act(() => T.quiet("B3", "43"));
  await check("wpis przy liczbie wpisywanej w panelu", 337560);
  const half = await page.evaluate(() => { const f = document.querySelector('[data-aggregation-control="having-value"]'); return { nowe: f !== wasField, value: f.value, here: document.activeElement === f }; });
  await act(() => document.activeElement.blur());
  ok("wpisana liczba zostaje i działa", half.nowe && half.value === "25" && half.here && await page.evaluate(() => aggregationWorkbenchState.havingValue === 25), half);
  await act(() => { aggregationWorkbenchState.havingMode = "all"; T.quiet("B3", "42"); renderAggregationWorkbench(); });
  await act(() => { document.querySelector("#aggregationWorkbenchList .aggregation-result-search").value = ""; document.activeElement.blur(); });

  // otwarta komórka: świeże liczby obok nie zamykają edytora ani nie zjadają tekstu
  await act(() => document.querySelector('#dataTable tr[data-row-key="wide:3"] td[data-col-index="1"]').dispatchEvent(new MouseEvent("dblclick", { bubbles: true })));
  await page.waitForSelector("#dataTable .cell-editor");
  await page.fill("#dataTable .cell-editor", "77");
  await act(() => T.quiet("A2", "B")); // Kat: nie czyta jej żadna formuła, więc nic innego nie rysuje tabeli
  await check("zmiana innej komórki przy otwartym edytorze", 337557);
  ok("edytor i wpisywany tekst zostają", await page.evaluate(() => document.querySelector("#dataTable .cell-editor")?.value) === "77");
  await page.keyboard.press("Escape");
  await act(() => { setSidebarOpen(true); T.type("A2", "A"); T.type("B2", "6"); }); // Esc mógł schować szufladę

  // kolumna na chwilę bez danych nie kasuje wyboru człowieka
  await act(() => { monthlySummaryState.dateCols = [T.col("Data2")]; renderMonthlySummary(); T.pick("F2", "F7"); cfmtClearContents(); T.pick("A2", "A7"); cfmtClearContents(); });
  ok("bez dat i kategorii panel przelicza się", await until(() => !T.busy("panel-monthly-summary") && !T.busy("panel-aggregation-workbench") && !document.querySelector("#aggregationWorkbenchList .duration-person-title")?.textContent.match(/^[AB]$/)));
  await act(async () => { undoLast(); undoLast(); });
  ok("po Cofnij wraca wybrana data i grupowanie", await until(() => monthlySummaryState.dateCols.join() === String(T.col("Data2")) && aggregationWorkbenchState.groupBy === "Kat" && !T.busy("panel-monthly-summary")
    && [...document.querySelectorAll("#monthlySummary [data-monthly-datecol].active")].map((e) => e.textContent).join() === "Data2"), await page.evaluate(() => [monthlySummaryState, aggregationWorkbenchState.groupBy]));
  await act(() => { monthlySummaryState.dateCols = [T.col("Data")]; renderMonthlySummary(); });
  await check("po powrocie danych", 337548);

  // zwinięty panel przelicza się przy otwarciu
  await act(() => { document.getElementById("panel-aggregation-workbench").open = false; T.quiet("B2", "8"); });
  await act(() => new Promise((r) => setTimeout(r, 0)));
  await act(() => { document.getElementById("panel-aggregation-workbench").open = true; });
  await check("panel otwarty po zmianie", 337554);

  // Analiza skoroszytu i Formuły
  await act(() => { ["panel-workbench-analysis", "panel-formula-workbench"].forEach((id) => { document.getElementById(id).open = true; }); scheduleViewRefresh({ analyses: true, formula: true, sync: true }); });
  const insight = () => page.evaluate(() => sheetInsightsEl.textContent);
  const formulasBefore = await page.evaluate(() => formulaWorkbenchSummaryEl.textContent);
  const insightsBefore = await insight();
  await act(() => T.quiet("D5", "=1+1"));
  ok("liczba formuł w Formułach po wpisie", await until((b) => formulaWorkbenchSummaryEl.textContent !== b && formulaWorkbenchListEl.textContent.includes("1+1"), formulasBefore), formulasBefore);
  ok("Analiza skoroszytu po wpisie", await until((b) => sheetInsightsEl.textContent !== b, insightsBefore), insightsBefore);

  // KPI nad nagłówkiem, sekcje i czas trwania w arkuszu z cyklami
  await act(() => { headerRowEl.value = "3"; sheetSelect.value = "Raport"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Raport" && currentHeaders.includes("Osoba"));
  await settled(page);
  await act(() => { ["panel-kpi-extractor", "panel-sheet-inspector"].forEach((id) => { document.getElementById(id).open = true; }); });
  ok("KPI przed zmianą", await until(() => kpiListEl.textContent.includes("500")), await page.evaluate(() => kpiListEl.textContent));
  ok("czas trwania przed zmianą", await until(() => durationAnalysisListEl.textContent.includes("Jan")), await page.evaluate(() => durationAnalysisSummaryEl.textContent));
  const jan = () => page.evaluate(() => [...durationAnalysisListEl.children].find((e) => e.textContent.includes("Jan"))?.textContent);
  const janBefore = await jan();
  await act(() => { updateSheetCell(0, 1, { value: 640, type: "number" }); T.quiet("D4", "2026-01-25"); });
  ok("KPI po zmianie", await until(() => kpiListEl.textContent.includes("640")), await page.evaluate(() => kpiListEl.textContent));
  ok("czas trwania po zmianie", await until((b) => { const now = [...durationAnalysisListEl.children].find((e) => e.textContent.includes("Jan"))?.textContent; return now && now !== b; }, janBefore), janBefore);

  ok("bez błędów strony", !errors.length, errors);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: OK`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

// live-numbers-playwright.js — liczby po zmianach w otwartym pliku mówią to samo co komórki.
//   node scripts/live-numbers-playwright.js     ENGINE=webkit …
// Błąd powstały po wpisie nie liczy się jako zero, suma nie jest zaokrąglona mocniej niż komórki,
// lata nie sumują się jak kwoty (także po filtrze), a „pokaż tylko” idzie za słownikiem.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const LABEL = `liczby na żywo (${ENGINE})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// nagłówek: [wartości, format, oczekiwana suma]
const SUMS = {
  Powierzchnia: [[12.345, 1.001, 2.002], '0.000" m2"', "15,348"],
  Stawka: [[0.123, 0.123, 0.123], '0.000" zł/m3"', "0,369"],
  Ulamek: [[0.125, 0.125, 0.125], "# ?/?", "0,375"],
  Male: [[0.001, 0.001, 0.001], "0.00", "0,003"],
  Ujemne: [[-0.001, -0.001, 0], "0.00", "-0,002"],
  Szum: [[100.10001, 200.20002, 246.80001], "0.00", "547,1"],
  Zero: [[0.3, -0.1, -0.2], "0.00", "0"],
};
const YEARS = [["Kat", "Budowa rok", "Modernizacja rok", "Sprzedaż rok"],
  ["A", 1895, 2020, 45000], ["A", 1995, null, 900], ["B", 2005, 20226, 2060], ["B", 2015, 2019, 1999]];

function fixture() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Kat", "Kwota", "Sztuk", "Cena", "Status", "Slownik"],
    ["A", 100, 4, 25, "tak", "tak"], ["B", 200, 5, 40, "nie", "nie"], ["A", 300, 3, 100, "moze", null], ["B", 90, 9, 10, "zle", null]]);
  for (let r = 2; r <= 5; r++) ws[`D${r}`] = { t: "n", v: ws[`D${r}`].v, f: `B${r}/C${r}` };
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  const other = XLSX.utils.aoa_to_sheet([["Kat", "Stawka"], ["A", 3], ["B", 7]]);
  other.B3 = { t: "e", v: 7, w: "#DIV/0!", f: "1/0" };
  other.C2 = { t: "e", v: 42, w: "#N/A" };
  other["!ref"] = "A1:C3";
  XLSX.utils.book_append_sheet(wb, other, "Inny");
  const heads = Object.keys(SUMS);
  const sums = XLSX.utils.aoa_to_sheet([heads, ...[0, 1, 2].map((i) => heads.map((h) => SUMS[h][0][i]))]);
  heads.forEach((h, c) => { for (let r = 1; r <= 3; r++) sums[XLSX.utils.encode_cell({ r, c })].z = SUMS[h][1]; });
  XLSX.utils.book_append_sheet(wb, sums, "Sumy");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(YEARS), "Lata");
  return (bookType) => Buffer.from(XLSX.write(wb, { type: "buffer", bookType }));
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await browser.newPage({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1600, height: 860 } });
  page.setDefaultTimeout(20000);
  page.on("pageerror", (e) => ok("bez błędów na stronie", false, e.message));
  await page.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-derived-columns", JSON.stringify([
      { name: "Z dostawą", expr: "[Cena]+15" }, { name: "Podwójna", expr: 'WYSZUKAJ([Kat];"Inny";"Kat";"Stawka")*2' }]));
  });
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  const file = fixture();
  await page.setInputFiles("#fileInput", { name: "liczby.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: file("xlsx") });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    window.T = {
      at: (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; },
      pick: (ref) => { setSelectionKind("cell", { repaint: false }); setFocusedCell(...T.at(ref), { scroll: true }); giveGridDomFocus(); },
      select: (a, b) => { setSelectionKind("cell", { repaint: false }); setFocusedCell(...T.at(a)); setSelectedCell(...T.at(b)); updateCellStats(); },
      column: (h) => baseRows.map((r) => getDisplayValue(r, currentHeaders.indexOf(h))),
      stats: () => Object.fromEntries([...document.querySelectorAll("#cellStatsBar .cell-stat")].map((e) => [e.dataset.statKey.startsWith("tot:") ? e.firstChild.textContent.slice(2) : e.dataset.statKey, e.querySelector(".cell-stat-value").textContent.replace(/\s/g, "").replace("−", "-")])),
    };
  });
  const act = (fn, arg) => page.evaluate(fn, arg);
  const until = (fn, arg) => page.waitForFunction(fn, arg, { timeout: 8000 }).then(() => true, () => false);
  const enter = async (ref, text) => { await act((r) => T.pick(r), ref); await page.keyboard.type(text); await page.keyboard.press("Enter"); await act(() => swbFormulaWhenIdle(15000)); await settled(page); };
  const go = async (name) => { await act((n) => { sheetSelect.value = n; loadBtn.click(); }, name); await page.waitForFunction((n) => currentSheetName === n && currentDisplayModel, name); await settled(page); };
  const totals = async () => { await act(() => T.select("A2", "A2")); await until(() => !columnProfilesTimer && document.querySelector("#cellStatsBar.view-totals .cell-stat")); return act(() => T.stats()); };

  // ── błąd powstały w otwartym pliku ──
  const live = () => act(() => ({ cena: T.column("Cena"), dostawa: T.column("Z dostawą"), stawka: T.column("Podwójna") }));
  await enter("C3", "0");
  const broken = await live();
  ok("błąd po wpisie idzie do kolumny wyliczanej jako błąd", broken.cena[1] === "#DZIEL/0!" && broken.dostawa.join() === "40,#BŁĄD,115,25", broken);
  ok("WYSZUKAJ trafia w błąd w innym arkuszu: wynik to błąd", broken.stawka.join() === "6,#BŁĄD,6,#BŁĄD", broken);
  await act(() => T.select("D2", "D5"));
  const sel = await act(() => T.stats());
  ok("zaznaczenie z takim błędem: liczy tylko liczby", sel.sum === "135" && sel.avg === "45" && sel.min === "10", sel);
  await act(() => rebuildCurrentSheetData());
  await settled(page);
  ok("po ponownym wczytaniu tych samych danych wynik jest ten sam", JSON.stringify(await live()) === JSON.stringify(broken), await live());
  await act(() => undoLast());
  await act(() => swbFormulaWhenIdle(15000));
  await settled(page);
  ok("Cofnij: błąd znika w całym wierszu", (await live()).dostawa.join() === "40,55,115,25", await live());
  await act(() => { workbook.Sheets.Inny.B3 = { t: "n", v: 7 }; bumpSheetDataStamp(); dcRefresh(); });
  ok("poprawione źródło wyszukiwania: błąd znika", (await live()).stawka.join() === "6,14,6,14", await live());

  // ── „pokaż tylko” ze słownikiem ──
  await act(() => {
    setSidebarOpen(true);
    document.getElementById("panel-validation").open = true;
    validationColumnEl.value = String(currentHeaders.indexOf("Status"));
    validationSourceEl.value = "column";
    validationSourceEl.dispatchEvent(new Event("change"));
    validationDictColumnEl.value = String(currentHeaders.indexOf("Slownik"));
    validationShowOnlyEl.checked = true;
    runValidation();
  });
  const seen = () => act(() => currentDisplayModel.rows.map((r) => r.values[4]).join());
  const write = (ref, text) => act(([r, v]) => { const [key, c] = T.at(r); writeCellFromInput(currentDisplayModel, baseRows.find((x) => getRowSelectionKey(x) === key), c, v); setDirtyState(true); }, [ref, text]);
  const before = await seen();
  await write("F4", "moze");
  ok("„pokaż tylko”: nowe słowo w słowniku zabiera wiersz z tabeli", before === "moze,zle" && await until(() => currentDisplayModel.rows.map((r) => r.values[4]).join() === "zle"), [before, await seen()]);
  await act(() => setSidebarOpen(false));
  await write("F5", "zle");
  await act(() => refreshValidationView());
  ok("„pokaż tylko” przy schowanej szufladzie: filtr bierze bieżący słownik", await seen() === "", await seen());
  await act(() => clearValidation());

  // ── sumy ──
  await go("Sumy");
  const bar = await totals();
  for (const [name, want] of Object.entries(SUMS).map(([h, v]) => [h, v[2]])) {
    const c = Object.keys(SUMS).indexOf(name);
    await act((i) => { const col = XLSX.utils.encode_col(i); T.select(`${col}2`, `${col}4`); }, c);
    const got = [bar[name], (await act(() => T.stats())).sum];
    ok(`suma „${name}” = ${want}, na pasku i w zaznaczeniu`, got.every((v) => v === want), got);
  }

  // ── lata ──
  await act(() => { derivedColumns = []; applyDerivedColumns(); }); // ich „#BŁĄD” pasowałby do szukanego „B”
  await go("Lata");
  const all = await totals();
  ok("lata z jedną odstającą liczbą się nie sumują, kwoty za rok tak", !("Budowa rok" in all) && !("Modernizacja rok" in all) && all["Sprzedaż rok"] === "49959", all);
  await act(() => { searchQueryEl.value = "B"; filtersCommitted = true; applyFilters(); sortRows(); renderActiveTable(); scheduleViewRefresh({ analyses: true }); });
  await until(() => viewRows.length === 2 && !columnProfilesTimer);
  const filtered = await totals();
  ok("po filtrze suma „Sprzedaż rok” zostaje", filtered["Sprzedaż rok"] === "4059", filtered);
  const kinds = await act(() => collectAggregationProfiles(currentDisplayModel).filter((p) => /rok$/.test(p.header)).map((p) => `${p.header}:${p.numericCount}/${p.dateCount}`));
  ok("po filtrze Agregacje widzą kwoty, nie daty", kinds.includes("Sprzedaż rok:2/0"), kinds);

  // ── stary .xls czyta SheetJS, który trzyma błąd jako numer ──
  await act(() => setDirtyState(false));
  await page.setInputFiles("#fileInput", { name: "stary.xls", mimeType: "application/vnd.ms-excel", buffer: file("biff8") });
  await page.waitForFunction(() => currentHeaders.includes("Cena") && currentDisplayModel?.rows.length === 4);
  await go("Inny");
  ok("plik .xls: błąd to nie liczba 7", await act(() => baseRows[1].values[1]) === "#DIV/0!", await act(() => baseRows.map((r) => r.values)));
  await act(() => sheetEditUi.setMode("edit"));
  await enter("B2", "5");
  // #SPILL! i błąd z silnika formuł biblioteka zna tylko jako numer albo wcale
  await act(() => { Object.assign(workbook.Sheets.Inny, { D2: { t: "e", v: "#SPILL!" }, D3: { t: "e", v: "#REF!", f: "1/0" }, "!ref": "A1:D3" }); });
  for (const ext of ["xls", "xlsx"]) {
    const got = await act(async (e) => {
      const ws = XLSX.read(await buildOutputBytes(e), { type: "array" }).Sheets.Inny;
      return ["B2", "B3", "C2", "D2", "D3"].map((r) => ws[r]?.w ?? String(ws[r]?.v)).join();
    }, ext);
    ok(`zapis .${ext}: błędy wracają takie same`, got === "5,#DIV/0!,#N/A,#VALUE!,#REF!", got);
  }
  const kept = await act(() => ["B3", "C2", "D2"].map((r) => workbook.Sheets.Inny[r].v).join());
  ok("zapis nie zmienia danych w aplikacji", kept === "#DIV/0!,#N/A,#SPILL!", kept);

  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko dobrze`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e); process.exit(1); });

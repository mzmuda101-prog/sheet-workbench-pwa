// totals-fresh-playwright.js — suma kolumny w dolnym pasku („Σ Kwota”) zgadza się z tabelą po KAŻDEJ zmianie danych.
//   node scripts/totals-fresh-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
// Każdy krok: zmiana tak, jak robi ją aplikacja → pasek dochodzi do sumy policzonej tu od nowa z komórek arkusza
// i równej liczbie podanej z góry. Dopóki liczenie trwa, pasek jest oznaczony (aria-busy), nigdy stary „jak aktualny”.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `suma w pasku (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const fails = [];
const ok = (name, cond, got) => {
  console.log(`${cond ? "ok" : "✗ "} ${name}${cond ? "" : ` | jest: ${JSON.stringify(got)}`}`);
  if (!cond) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 150000).unref();

function fixture() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Kat", "Kwota", "Podwojnie", "Tlo"], ...[1, 10, 100, 1000, 10000, 100000].map((n, i) => ["AB"[i % 2], n])]);
  for (let r = 2; r <= 7; r++) ws[`C${r}`] = { t: "n", v: ws[`B${r}`].v * 2, f: `B${r}*2` };
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kat", "Kwota"], ["X", 5], ["Y", 6]]), "Inny");
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await browser.newPage({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 } });
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
  await page.setInputFiles("#fileInput", { name: "sumy.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: Buffer.from(fixture()) });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [`wide:${r}`, c - currentStartCol]; };
    const num = (s) => Number(String(s).replace(/[\s\u00a0\u202f]/g, "").replace(",", "."));
    window.T = {
      pick(a, b = a) { setSelectionKind("cell", { repaint: false }); setFocusedCell(...at(a)); if (b !== a) setSelectedCell(...at(b)); },
      bar: () => Object.fromEntries([...document.querySelectorAll("#cellStatsBar.view-totals .cell-stat")].map((e) => [
        e.querySelector(".cell-stat-label").textContent.replace("Σ ", ""),
        num(e.querySelector("number-flow")?.getAttribute("aria-label") || e.querySelector(".cell-stat-value").textContent)])),
      busy: () => document.getElementById("cellStatsBar").getAttribute("aria-busy") === "true",
      // niezależne wyliczenie: prosto z komórek arkusza, z pominięciem wierszy schowanych filtrem
      cells(header) {
        const ws = workbook.Sheets[currentSheetName];
        const { e } = XLSX.utils.decode_range(ws["!ref"]);
        const shown = new Set(currentDisplayModel.rows.map((r) => r.rowIndex0));
        let sum = 0;
        for (let c = 0; c <= e.c; c++) {
          if (ws[XLSX.utils.encode_cell({ r: 0, c })]?.v !== header) continue;
          for (let r = 1; r <= e.r; r++) { const x = ws[XLSX.utils.encode_cell({ r, c })]; if (shown.has(r) && typeof x?.v === "number") sum += x.v; }
        }
        return sum;
      },
      type(ref, text) { const [key, col] = at(ref); writeCellFromInput(currentDisplayModel, getRowByKey(key), col, text); setDirtyState(true); renderActiveTable(); },
    };
  });

  // Pasek ma dojść do `want` (nagłówek → suma). Do tego czasu stara liczba musi być oznaczona.
  const check = async (name, want) => {
    const got = await page.evaluate(async (want) => {
      const same = () => { const b = T.bar(); return Object.keys(want).every((h) => b[h] === want[h]); };
      let lied = 0; // jak długo stara suma wyglądała na aktualną
      const t0 = performance.now();
      while (performance.now() - t0 < 2500 && (!same() || T.busy())) {
        const before = performance.now();
        const looksFresh = !same() && !T.busy();
        await new Promise((r) => setTimeout(r, 20));
        if (looksFresh) lied += performance.now() - before;
      }
      return { bar: T.bar(), cells: Object.fromEntries(Object.keys(want).map((h) => [h, T.cells(h)])), busy: T.busy(), lied: Math.round(lied) };
    }, want);
    const all = Object.keys(want).every((h) => got.bar[h] === want[h] && got.cells[h] === want[h]);
    ok(name, all && !got.busy, { ...got, want });
    if (all) ok(`${name}: stara suma nie udaje aktualnej`, got.lied < 1000, got.lied);
  };
  const act = async (fn, arg) => { await page.evaluate(fn, arg); };

  await check("otwarcie", { Kwota: 111111, Podwojnie: 222222 });

  // wpis z klawiatury, w otwartej komórce
  await act(() => { const td = document.querySelector('#dataTable tr[data-row-key="wide:1"] td[data-col-index="1"]'); td.dispatchEvent(new MouseEvent("dblclick", { bubbles: true })); });
  await page.waitForSelector("#dataTable .cell-editor");
  await page.fill("#dataTable .cell-editor", "3");
  await page.keyboard.press("Enter");
  await check("wpis (i formuła obok)", { Kwota: 111113, Podwojnie: 222226 });

  await act(() => undoLast());
  await check("Cofnij", { Kwota: 111111, Podwojnie: 222222 });
  await act(() => redoLast());
  await check("Ponów", { Kwota: 111113, Podwojnie: 222226 });

  await act(() => { T.pick("B2"); return pasteClipboardToSelection({ text: "5\n20" }); });
  await check("wklejenie", { Kwota: 111125, Podwojnie: 222250 });

  await act(() => { T.pick("B3"); cfmtClearContents(); });
  await check("usunięcie zawartości", { Kwota: 111105, Podwojnie: 222210 });

  await act(() => { T.pick("B2", "B4"); fillSelection("down"); T.pick("A2"); });
  await check("wypełnianie w dół", { Kwota: 111015, Podwojnie: 222030 });

  await act(() => {
    editOpEl.value = "replace"; editScopeEl.value = "column"; editColumnSelectEl.value = "1";
    document.getElementById("editFind").value = "5"; document.getElementById("editReplace").value = "7";
    applyEditTool();
  });
  await check("Zamień wszystko", { Kwota: 111021, Podwojnie: 222042 });

  await act(() => { T.pick("B3"); return swbRowOpsUi.run("ins", "row", "before"); });
  await settled(page);
  await act(() => T.type("B3", "400"));
  await check("wstawienie wiersza i wpis w nim", { Kwota: 111421 });
  await act(() => { T.pick("B3"); return swbRowOpsUi.run("del", "row"); });
  await settled(page);
  await check("usunięcie wiersza", { Kwota: 111021, Podwojnie: 222042 });

  const entry = await page.evaluate(() => window.__entry.commit({ target: { rowIndex0: 1 }, fields: { 1: "8" }, overwrite: [1] }));
  ok("Wpisywanie: kartka zapisana", entry && entry.ok, entry);
  await check("Wpisywanie", { Kwota: 111022, Podwojnie: 222044 });

  // wynik liczony w tle (Worker): ADR.POŚR zna tylko on
  await act(() => { for (let r = 2; r <= 7; r++) T.type(`D${r}`, `=ADR.POŚR("B${r}")`); });
  await check("wynik formuły policzony w tle", { Kwota: 111022, Tlo: 111022 });
  await act(() => T.type("B2", "9"));
  await check("zmiana źródła formuły liczonej w tle", { Kwota: 111023, Tlo: 111023, Podwojnie: 222046 });

  // filtr: suma widocznych, także po wpisie
  await act(() => { quickSearchOperatorsEl.checked = false; quickSearchEl.value = "B"; commitQuickSearch(); });
  await settled(page);
  await check("filtr", { Kwota: 101007 });
  await act(() => T.type("B3", "17"));
  await check("wpis przy filtrze", { Kwota: 101017 });
  await act(() => { quickSearchEl.value = ""; commitQuickSearch(); });
  await check("zdjęty filtr", { Kwota: 111033 });

  // zaznaczenie i profil kolumn w panelu „Układ arkusza” biorą te same dane
  await act(() => T.pick("B2", "B4"));
  await act(() => { const [k, c] = ["wide:1", 1]; writeCellFromInput(currentDisplayModel, getRowByKey(k), c, "50"); setDirtyState(true); });
  const sel = await page.waitForFunction(() => document.querySelector('#cellStatsBar [data-stat-key="sum"] .cell-stat-value')?.textContent.replace(/\D/g, "").startsWith("74"), null, { timeout: 5000 }).then(() => true, () => false);
  ok("suma zaznaczenia po zmianie", sel, await page.evaluate(() => document.getElementById("cellStatsBar").textContent));
  await act(() => T.pick("A2"));
  await act(() => { setSidebarOpen(true); document.getElementById("panel-sheet-inspector").open = true; });
  const top = (want) => page.waitForFunction((w) => [...document.querySelectorAll("#columnProfiler .column-profile-item")]
    .some((e) => e.querySelector(".column-profile-title").textContent === "Kwota" && e.textContent.includes(w)), want, { timeout: 5000 }).then(() => true, () => false);
  ok("profil kolumny przed zmianą", await top("50 ×1"));
  await act(() => { writeCellFromInput(currentDisplayModel, getRowByKey("wide:1"), 1, "51"); setDirtyState(true); });
  ok("profil kolumny w otwartym panelu po wpisie", await top("51 ×1"));
  await check("pasek po wpisie przy otwartym panelu", { Kwota: 111075 });

  await act(() => { sheetSelect.value = "Inny"; loadBtn.click(); });
  await check("inny arkusz", { Kwota: 11 });
  await act(() => T.type("B2", "50"));
  await check("wpis w innym arkuszu", { Kwota: 56 });
  await act(() => { sheetSelect.value = "Dane"; loadBtn.click(); });
  await check("powrót do arkusza", { Kwota: 111075 });

  ok("bez błędów strony", !errors.length, errors);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: OK`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

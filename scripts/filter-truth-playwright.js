// filter-truth-playwright.js — filtry, szukanie i sumy mówią prawdę i nie znikają podczas pracy.
//
//  B15 wstawienie / usunięcie wiersza i kolumny, „Formatuj jako tabelę”, przeniesienie, Cofnij i Ponów:
//      szukanie, filtry i sortowanie zostają, filtr dotyczy tej samej kolumny; usunięta kolumna filtra
//      = filtr znika z komunikatem; wstawiony pusty wiersz widać obok miejsca wstawienia.
//  B16 filtr dat patrzy tylko na daty (kwota 96 to nie 5.04.1900).
//  B11 pasek sum i grupowanie bez wierszy podsumowań; suma zaznaczenia bez zmian.
//  F1  szukanie bez polskich znaków, podświetlenie na właściwych literach; „=” zostaje dokładne.
//
// Części są niezależne i idą naraz, każda we własnej karcie jednej przeglądarki.
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px; PART=wiersze — tylko jedna część.

const pw = require("playwright");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";

setTimeout(() => { console.error(`BŁĄD filter-truth (${ENGINE}): przekroczony czas`); process.exit(1); }, 170000).unref();

(async () => {
  const browser = await pw[ENGINE].launch();
  const fails = [];
  const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}${cond ? "" : ` — ${JSON.stringify(got)}`}`); if (!cond) fails.push(name); };
  const eq = (name, got, want) => ok(name, JSON.stringify(got) === JSON.stringify(want), { got, want });
  const newPage = async (part) => {
  const ctx = await browser.newContext({ viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, hasTouch: MOBILE, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.setDefaultTimeout(20000);
  page.on("pageerror", (e) => { fails.push(`${part}: błąd strony: ${e.message}`); console.log("BŁĄD strony", part, e.message); });

  await page.goto(APP_URL);
  await page.waitForFunction(() => typeof handleFile === "function" && typeof swbDrafts !== "undefined");
  await page.evaluate(async () => {
    let files = 0; // inna nazwa pliku za każdym razem: część stanu aplikacja pamięta per plik
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(false);
    const T = (window.__t = {});
    const wait = (ms) => new Promise((r) => setTimeout(r, ms));
    T.idle = async () => {
      await wait(80);
      for (let i = 0; i < 400 && (swbSheetOpsUi.isBusy() || document.body.getAttribute("aria-busy") === "true"); i++) await wait(25);
      await wait(120);
      // przerysowanie bywa odłożone (animacja sceny, bezczynność) — model ma już pokazywać bieżące wiersze
      const drawn = () => {
        const m = currentDisplayModel && currentDisplayModel.rows;
        const held = swbRowOrderHold && swbRowOrderHold.src === viewRows;
        return m && !_viewRefreshRaf && m.length === viewRows.length && (held || m.every((r, i) => r.rowIndex0 === viewRows[i].rowIndex0));
      };
      for (let i = 0; i < 200 && !drawn(); i++) await wait(25);
    };
    // cells: { A1: wartość | { f, v } | { d: numer dnia } }
    T.open = async (cells, name = "Wydatki") => {
      const ws = {};
      const box = { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
      for (const [ref, x] of Object.entries(cells)) {
        const p = XLSX.utils.decode_cell(ref);
        box.e.r = Math.max(box.e.r, p.r); box.e.c = Math.max(box.e.c, p.c);
        ws[ref] = x && x.f ? { t: "n", f: x.f, v: x.v } : x && x.d != null ? { t: "n", v: x.d, z: x.z || "dd.mm.yyyy" } : { t: typeof x === "number" ? "n" : "s", v: x };
      }
      ws["!ref"] = XLSX.utils.encode_range(box);
      const bytes = XLSX.write({ SheetNames: [name], Sheets: { [name]: ws } }, { type: "array", bookType: "xlsx" });
      setDirtyState(false);
      await handleFile(new File([bytes], `test-${++files}.xlsx`));
      sheetSelect.value = name;
      loadBtn.click();
      await T.idle();
      sheetEditUi.setMode("edit");
      if (typeof setSidebarOpen === "function") setSidebarOpen(false);
      await T.idle();
    };
    T.search = async (q, { ops = false, action = "filter" } = {}) => {
      if (quickSearchOperatorsEl) quickSearchOperatorsEl.checked = ops;
      quickSearchActionEl.value = action;
      quickSearchEl.value = q;
      commitQuickSearch();
      await T.idle();
    };
    T.sort = async (col, dir) => { setPrimarySort(col, dir); applyCurrentSort(); await T.idle(); };
    T.dates = async (mode, from, to, neg = false) => {
      dateModeEl.value = mode; dateFromEl.value = from; dateToEl.value = to; dateNegateEl.checked = neg;
      applyFilterBtn.click();
      await T.idle();
    };
    T.reset = async () => { resetFiltersBtn.click(); if (multiSortState.length) swbResetSort(); await T.idle(); };
    T.rows = () => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1);
    T.col = (c) => currentDisplayModel.rows.map((r) => String(getDisplayValue(r, c)));
    T.focus = (r1, c) => setFocusedCell(`wide:${r1 - 1}`, c, { scroll: true });
    T.op = async (kind, axis, side) => { const done = await swbRowOpsUi.run(kind, axis, side); await T.idle(); return done; };
    T.undo = async () => { undoLast(); await T.idle(); };
    T.redo = async () => { redoLast(); await T.idle(); };
    T.state = () => ({ q: searchQueryEl.value, box: quickSearchEl.value, sort: multiSortState.map((r) => `${r.col} ${r.dir}`), chips: [...document.querySelectorAll("#activeFilters:not(.hidden) .af-chip")].map((e) => e.dataset.filter) });
    T.toasts = () => [...document.querySelectorAll(".toast")].map((e) => e.textContent).join(" | ");
    T.bar = () => Object.fromEntries([...document.querySelectorAll("#cellStatsBar .cell-stat")].map((e) => [e.querySelector(".cell-stat-label").textContent, computeViewTotals()?.columns.find((c) => `Σ ${c.header}` === e.querySelector(".cell-stat-label").textContent)?.sum]));
    T.BUDGET = {
      A1: "Data", B1: "Kategoria", C1: "Kwota", D1: "VAT", E1: "Razem", F1: "Opis",
      ...Object.fromEntries([["Mieszkanie", 300, 30, "Czynsz"], ["Jedzenie", 96, 9, "Targ"], ["Mieszkanie", 100, 10, "Prąd"], ["Transport", 50, 5, "Paliwo"], ["Mieszkanie", 200, 20, "Woda"], ["Jedzenie", 40, 4, "Łódź rybna"]]
        .flatMap(([kat, kw, vat, op], i) => { const r = i + 2; return [[`A${r}`, { d: 46357 + i * 2 }], [`B${r}`, kat], [`C${r}`, kw], [`D${r}`, vat], [`E${r}`, { f: `SUM(C${r}:D${r})`, v: kw + vat }], [`F${r}`, op]]; })),
      B8: "Suma", C8: { f: "SUM(C2:C7)", v: 786 }, D8: { f: "SUBTOTAL(9,D2:D7)", v: 78 }, E8: { f: "SUM(C8:D8)", v: 864 },
      B9: "w tym Mieszkanie", C9: { f: 'SUMIF(B2:B7,"Mieszkanie",C2:C7)', v: 600 },
    }; // 46357 = 1.12.2026; daty 1, 3, 5, 7, 9, 11 grudnia
  });
  return page;
  };

  const tools = (page) => {
  const t = (fn, ...args) => page.evaluate(([name, a]) => window.__t[name](...a), [fn, args]);
  const budget = () => page.evaluate(() => window.__t.open(window.__t.BUDGET));
  return { page, t, budget };
  };

  const parts = {};

  parts.wiersze = async ({ page, t, budget }) => {
  // ── B15: wiersze ────────────────────────────────────────────────────────────
  await budget();
  await t("search", "Mieszkanie");
  await t("sort", "Kwota", "desc");
  const start = await t("state");
  eq("B15 start: przefiltrowane i posortowane", await t("rows"), [9, 2, 6, 4]);
  await t("focus", 6, 2);
  await t("op", "ins", "row", "after");
  eq("B15 wstaw wiersz: szukanie, filtr i sortowanie zostają", await t("state"), start);
  eq("B15 wstaw wiersz: pusty wiersz 7 zaraz pod wierszem 6", await t("rows"), [10, 2, 6, 7, 4]);
  eq("B15 wstaw wiersz: kursor w nowym wierszu", await page.evaluate(() => focusedCellState && focusedCellState.rowKey), "wide:6");
  // edycja nowego wiersza go nie chowa
  await page.evaluate(() => { updateSheetCell(6, 1, { type: "string", value: "Nowe" }); swbRefreshRows(); renderActiveTable(); });
  eq("B15 edycja nowego wiersza: dalej widoczny na swoim miejscu", await t("rows"), [10, 2, 6, 7, 4]);
  await t("undo");
  await t("undo");
  eq("B15 Cofnij: stan zostaje", await t("state"), start);
  eq("B15 Cofnij: wiersze jak przed wstawieniem", await t("rows"), [9, 2, 6, 4]);
  await t("redo");
  eq("B15 Ponów: stan zostaje", await t("state"), start);
  eq("B15 Ponów: pusty wiersz znowu na miejscu", await t("rows"), [10, 2, 6, 7, 4]);
  await t("undo");
  await t("focus", 6, 2);
  await t("op", "del", "row");
  eq("B15 usuń wiersz: stan zostaje", await t("state"), start);
  eq("B15 usuń wiersz: reszta w tej samej kolejności", await t("rows"), [8, 2, 4]);
  await t("undo");
  eq("B15 Cofnij usunięcia: wiersz wraca na miejsce", await t("rows"), [9, 2, 6, 4]);
  // zmiana filtra kończy „przypięcie” wstawionego wiersza
  await t("focus", 2, 2);
  await t("op", "ins", "row", "before");
  ok("B15 wstaw powyżej: nowy wiersz nad wierszem", JSON.stringify(await t("rows")) === "[10,2,3,7,5]", await t("rows"));
  await t("search", "Jedzenie");
  ok("B15 nowe szukanie: pusty wiersz już nie wisi", !(await t("rows")).includes(2), await t("rows"));
  // przeniesienie komórek (Wytnij → Wklej / przeciągnij)
  await budget();
  await t("search", "Mieszkanie");
  const s1 = await t("state");
  await page.evaluate(() => { swbMoveBlock({ r1: 3, r2: 3, c1: 5, c2: 5 }, -2, 0); });
  await t("idle");
  eq("B15 przeniesienie: stan zostaje", await t("state"), s1);
  await t("undo");
  eq("B15 Cofnij przeniesienia: stan zostaje", [await t("state"), await t("rows")], [s1, [2, 4, 6, 9]]);

  };

  parts.kolumny = async ({ page, t, budget }) => {
  // ── B15: kolumny ────────────────────────────────────────────────────────────
  await budget();
  await t("search", 'Kategoria:="Mieszkanie" && Kwota:>>150', { ops: true });
  await t("sort", "Kwota", "asc");
  const s2 = await t("state");
  eq("B15 kolumny start", await t("rows"), [6, 2]);
  await t("focus", 2, 0);
  await t("op", "ins", "col", "before");
  eq("B15 wstaw kolumnę: filtr dalej na „Kategoria” i „Kwota”", [await t("state"), await t("rows")], [s2, [6, 2]]);
  await t("undo");
  eq("B15 Cofnij wstawienia kolumny", [await t("state"), await t("rows")], [s2, [6, 2]]);
  await t("focus", 2, 2);
  await t("op", "del", "col");
  const s3 = await t("state");
  eq("B15 usunięta kolumna: znika tylko jej warunek i sortowanie", [s3.q, s3.sort, await t("rows")], ['Kategoria:="Mieszkanie"', [], [2, 4, 6]]);
  ok("B15 usunięta kolumna: komunikat z nazwą", /Kwota/.test(await t("toasts")) && /filtr/i.test(await t("toasts")), await t("toasts"));
  await t("undo");
  eq("B15 Cofnij usunięcia kolumny: filtr i sortowanie wracają", [await t("state"), await t("rows")], [s2, [6, 2]]);
  // kolumny bez nazwy i powtórzone zmieniają nazwę po przesunięciu — filtr idzie za kolumną, nie za nazwą
  await page.evaluate(() => window.__t.open({ A1: "Osoba", B1: "Kwota", C1: "Kwota", A2: "Ala", B2: 1, C2: 5, D2: "x", A3: "Ola", B3: 5, C3: 2, D3: "y", A4: "Ela", B4: 5, C4: 5, D4: "x" }));
  const heads = await page.evaluate(() => currentHeaders.slice());
  await page.evaluate((h) => { columnSelections.filter1 = new Set([h]); }, heads[2]);
  await t("search", "5");
  eq("B15 druga „Kwota”: wiersze 2 i 4", await t("rows"), [2, 4]);
  await t("focus", 2, 1);
  await t("op", "del", "col");
  eq("B15 po usunięciu pierwszej „Kwoty” filtr zostaje na drugiej", [await t("rows"), await page.evaluate(() => [...columnSelections.filter1])], [[2, 4], ["Kwota"]]);
  await t("undo");
  eq("B15 Cofnij: znowu druga „Kwota”", [await t("rows"), await page.evaluate(() => [...columnSelections.filter1])], [[2, 4], [heads[2]]]);
  await page.evaluate((h) => { columnSelections.filter1 = new Set([h]); }, heads[3]);
  await t("search", "x");
  await t("focus", 2, 0);
  await t("op", "ins", "col", "before");
  eq("B15 kolumna bez nazwy (D → E): filtr idzie za nią", [await t("rows"), await page.evaluate(() => [...columnSelections.filter1])], [[2, 4], ["E"]]);

  };

  parts.tabela = async ({ page, t, budget }) => {
  // ── B15: tabela, daty, wyróżnianie, zmiana nazwy arkusza ─────────────────────
  await budget();
  await t("dates", "before", "", "05.12.2026");
  await t("sort", "Kwota", "desc");
  const s4 = await t("state");
  const r4 = await t("rows");
  await page.evaluate(() => swbSheetOpsUi.formatAsTable());
  await t("idle");
  ok("B15 tabela powstała", await page.evaluate(() => Object.keys(currentTables || {}).length > 0));
  eq("B15 Formatuj jako tabelę: filtr dat i sortowanie zostają", [await t("state"), await t("rows"), await page.evaluate(() => dateToEl.value)], [s4, r4, "05.12.2026"]);
  await t("undo");
  eq("B15 Cofnij tabeli", [await t("state"), await t("rows")], [s4, r4]);
  await t("redo");
  eq("B15 Ponów tabeli", [await t("state"), await t("rows")], [s4, r4]);
  await budget();
  await t("search", "Mieszkanie", { action: "highlight" });
  const mark = () => page.evaluate(() => [quickSearchHighlightMode, matchedRowIndexes.size, viewRows.length]);
  eq("B15 „Zaznacz” start", await mark(), [true, 4, 8]);
  await t("focus", 3, 1);
  await t("op", "ins", "row", "before");
  eq("B15 „Zaznacz” zostaje po wstawieniu wiersza", await mark(), [true, 4, 9]);

  };

  parts.daty = async ({ page, t, budget }) => {
  // ── B16 ─────────────────────────────────────────────────────────────────────
  await budget();
  await t("dates", "before", "", "05-12-2026");
  eq("B16 DO: tylko daty do 5.12", await t("rows"), [2, 3, 4]);
  await t("dates", "after", "07-12-2026", "");
  eq("B16 OD: daty od 7.12", await t("rows"), [5, 6, 7]);
  await t("dates", "between", "03-12-2026", "07-12-2026");
  eq("B16 Między", await t("rows"), [3, 4, 5]);
  await t("dates", "before", "", "05-12-2026", true);
  eq("B16 Odwróć: bez wierszy z datą do 5.12", await t("rows"), [5, 6, 7, 8, 9]);
  await page.evaluate(() => window.__t.open({ A1: "Kiedy", B1: "Czas", C1: "Numer", A2: "01.12.2026", B2: { d: 0.5, z: "hh:mm" }, C2: "96", A3: "10.12.2026", B3: { d: 0.25, z: "hh:mm" }, C3: "120" }));
  await t("dates", "before", "", "05-12-2026");
  eq("B16 daty wpisane tekstem tak; liczby w tekście i godziny nie", await t("rows"), [2]);

  };

  parts.sumy = async ({ page, t, budget }) => {
  // ── B11 ─────────────────────────────────────────────────────────────────────
  await budget();
  await page.evaluate(() => { focusedCellState = null; selectedCellState = null; updateCellStats(); });
  eq("B11 pasek: bez wierszy „Suma” i „w tym”", await t("bar"), { "Σ Kwota": 786, "Σ VAT": 78, "Σ Razem": 864 });
  const sel = await page.evaluate(() => { setFocusedCell("wide:1", 2, { scroll: false }); setSelectedCell("wide:7", 2, { scroll: false }); return computeSelectionStats(getSelectionRectangle()).sum; });
  eq("B11 suma zaznaczonych komórek bez zmian (z sumą)", sel, 1572);
  const agg = await page.evaluate(async () => {
    Object.assign(aggregationWorkbenchState, { groupBy: "Kategoria", groupBy2: "", groupBy3: "", aggregation: "sum" });
    await ensureAnalysisHeavy();
    const probe = buildAggregationWorkbenchResult();
    const m = probe.measures.find((x) => x.header === "Kwota" || x.label === "Kwota" || String(x.id || x.value || "").includes("Kwota"));
    if (m) { aggregationWorkbenchState.measureId = m.id; aggregationWorkbenchState.measureIds = [m.id]; }
    const res = buildAggregationWorkbenchResult();
    return { labels: res.entries.map((e) => e.label).sort(), rows: res.summary.sourceRows };
  });
  eq("B11 grupowanie: trzy kategorie, 6 wierszy źródła", agg, { labels: ["Jedzenie", "Mieszkanie", "Transport"], rows: 6 });

  };

  parts.szukanie = async ({ page, t, budget }) => {
  // ── F1 ──────────────────────────────────────────────────────────────────────
  await page.evaluate(() => window.__t.open({ A1: "Nazwa", B1: "Nr", A2: "Prąd", B2: 1, A3: "Fabryka Łódź", B3: 2, A4: "Lodz", B4: 3, A5: "Woda", B5: 4, A6: "Za\u0301bka zo\u0301łta", B6: 5 }));
  for (const [q, want] of [["prad", [2]], ["Prąd", [2]], ["lodz", [3, 4]], ["Łódź", [3, 4]], ["LODZ", [3, 4]], ["łodz", [3, 4]], ["zolta", [6]], ["żaba", []]]) {
    await t("search", q);
    eq(`F1 „${q}”`, await t("rows"), want);
  }
  await t("search", "Nazwa:!lodz", { ops: true });
  eq("F1 wykluczenie bez ogonków", await t("rows"), [2, 5, 6]);
  await t("search", 'Nazwa:="Lodz"', { ops: true });
  eq("F1 „Kolumna:=wartość” (Pokaż tylko takie) zostaje dokładne", await t("rows"), [4]);
  await t("reset");
  const marks = await page.evaluate(() => {
    const one = (text, q) => { const el = document.createElement("div"); appendTypedRestLabel(el, text, q); return [el.textContent, el.querySelector(".cell-suggest-typed")?.textContent]; };
    return [one("Fabryka Łódź", "lodz"), one("Prąd", "prad"), one("Za\u0301bka zo\u0301łta", "zolta"), one("Prąd i woda", "WODA"), one("Woda", "xyz")];
  });
  eq("F1 podświetlenie na właściwych literach", marks, [["Fabryka Łódź", "Łódź"], ["Prąd", "Prąd"], ["Za\u0301bka zo\u0301łta", "zo\u0301łta"], ["Prąd i woda", "woda"], ["Woda", undefined]]);
  if (!MOBILE) {
    await page.click("#quickSearchInput, #quickSearch").catch(() => page.evaluate(() => quickSearchEl.focus()));
    await page.keyboard.type("lodz");
    await page.waitForFunction(() => qsContexts.some((c) => c.liveEl?.querySelector(".cell-suggest-typed")), null, { timeout: 5000 }).catch(() => {});
    eq("F1 podgląd na żywo: trafienie z podświetleniem", await page.evaluate(() => qsContexts.flatMap((c) => [...(c.liveEl?.querySelectorAll(".cell-suggest-typed") || [])].map((e) => e.textContent))), ["Łódź", "Lodz"]);
  }

  };

  const run = Object.keys(parts).filter((p) => !process.env.PART || p === process.env.PART);
  await Promise.all(run.map(async (part) => {
    try { await parts[part](tools(await newPage(part))); } catch (e) { fails.push(`${part}: ${e.message}`); console.log(`BŁĄD ${part}: ${e.stack}`); }
  }));
  await browser.close();
  console.log(fails.length ? `\nPorażki (${fails.length}):\n- ${fails.join("\n- ")}` : `\nWszystko ok (${ENGINE}${MOBILE ? ", 390 px" : ""})`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });

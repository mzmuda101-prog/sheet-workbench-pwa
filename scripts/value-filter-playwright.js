// value-filter-playwright.js — „Filtruj wartości…”: lista wartości kolumny z ptaszkami (app/value-filter.js).
//
// Wszystko prawdziwymi ruchami: menu nagłówka, ptaszki, klawisze, dotyk. Sprawdza listę (tekst jak w tabeli, liczby,
// kolejność, puste, bez podsumowań), kilka kolumn naraz, szukanie i sortowanie obok, zdjęcie filtra z menu i z paska,
// życie filtra po zmianach w arkuszu oraz to, że Delete, wycinanie, wypełnianie i usuwanie nie ruszają ukrytych wierszy.
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px z dotykiem.

const pw = require("playwright");
const settled = require("./table-settled.js");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";

setTimeout(() => { console.error(`✗ value-filter (${ENGINE}): przekroczony czas`); process.exit(1); }, 170000).unref();

(async () => {
  const browser = await pw[ENGINE].launch();
  const fails = [];
  const eq = (name, got, want) => {
    const good = JSON.stringify(got) === JSON.stringify(want);
    console.log(good ? `ok  ${name}` : `✗ ${name}\n    jest:   ${JSON.stringify(got)}\n    ma być: ${JSON.stringify(want)}`);
    if (!good) fails.push(name);
  };
  const ctx = await browser.newContext({ viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, hasTouch: MOBILE, isMobile: MOBILE, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.setDefaultTimeout(15000);
  page.on("pageerror", (e) => { fails.push(e.message); console.log("✗ błąd strony:", e.message); });

  await page.goto(APP_URL);
  await page.waitForFunction(() => typeof handleFile === "function" && typeof swbOpenValueFilter === "function");
  await page.evaluate(async () => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(false);
    const T = (window.__t = {});
    let files = 0;
    T.open = async (rows, extra = {}) => {
      const ws = XLSX.utils.aoa_to_sheet(rows);
      Object.entries(extra).forEach(([ref, cell]) => { ws[ref] = cell; });
      const bytes = XLSX.write({ SheetNames: ["Wydatki", "Inny"], Sheets: { Wydatki: ws, Inny: XLSX.utils.aoa_to_sheet([["Kategoria"], ["a"], ["b"]]) } }, { type: "array", bookType: "xlsx" });
      setDirtyState(false);
      await handleFile(new File([bytes], `test-${++files}.xlsx`));
      T.sheet("Wydatki");
    };
    T.sheet = (name) => { sheetLoadedName = null; sheetSelect.value = name; loadBtn.click(); };
    T.rows = () => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1);
    T.cells = (c) => baseRows.map((r) => String(getDisplayValue(r, c)));
    T.chips = () => [...document.querySelectorAll("#activeFilters:not(.hidden) .af-chip")].map((e) => [...e.querySelectorAll(".af-part")].map((p) => p.textContent).join(" "));
    T.marked = () => [...document.querySelectorAll("#dataTable th.col-filtered")].map((e) => /** @type {any} */ (e).dataset.sortHeader);
    T.list = () => [...document.querySelectorAll(".vf-row")].map((r) => `${{ true: "x", false: "-", mixed: "~" }[r.getAttribute("aria-checked")]} ${r.querySelector(".vf-text").textContent}${r.querySelector(".vf-n") ? ` ${r.querySelector(".vf-n").textContent}` : ""}`);
  });
  const t = (fn, ...a) => page.evaluate(([f, x]) => window.__t[f](...x), [fn, a]);
  const calm = () => settled(page);
  const sheet = async (name) => { await t("sheet", name); await page.waitForFunction((n) => sheetLoadedName === n, name); await calm(); };
  const open = async (rows, extra) => {
    await t("open", rows, extra);
    await page.waitForFunction(() => sheetLoadedName === "Wydatki" && document.body.getAttribute("aria-busy") !== "true");
    await page.evaluate(() => { sheetEditUi.setMode("edit"); setSidebarOpen(false); });
    await calm();
  };
  const th = (name) => page.locator(`#dataTable tr.header-row th[data-sort-header="${name}"]`);
  const menu = async (name) => {
    if (!MOBILE) await th(name).click({ button: "right" });
    else { // przytrzymanie palcem: WebKit w Playwright nie zna długiego dotyku, więc wołamy to, co ono
      await th(name).evaluate((el) => el.scrollIntoView({ inline: "center", block: "nearest" })); // przewinięcie zamyka menu, więc najpierw spokój
      await calm();
      await th(name).evaluate((el) => { const r = el.getBoundingClientRect(); swbOpenHeaderMenu(el, { x: r.left + 5, y: r.bottom }); });
    }
  };
  const press = (sel) => (MOBILE ? page.locator(sel).tap() : page.locator(sel).click());
  const openList = async (name) => { await menu(name); await press(".cmi-hdr-filter"); await page.locator(".vf-panel").waitFor(); };
  const row = (text) => page.locator(".vf-row").filter({ has: page.locator(".vf-text", { hasText: new RegExp(`^${text.replace(/[()]/g, "\\$&")}$`) }) });
  const tick = async (text) => (MOBILE ? row(text).locator(".vf-text").tap() : row(text).locator(".vf-text").click());
  const okBtn = async () => { await press(".vf-btn.primary"); await calm(); };
  const cancel = () => press(".vf-btn.ghost");

  const D = (n) => ({ t: "n", v: n, z: "dd.mm.yyyy" });
  const PLN = (n) => ({ t: "n", v: n, z: '#,##0.00\\ "zł"' });
  const DATA = [["Data", "Kategoria", "Kwota", "Opis"],
    [46366, "Jedzenie", 96, "Targ"], [46357, "Mieszkanie", 1300, "Czynsz"], [46361, "jedzenie", 9.5, "Łódź rybna"],
    [46357, "Transport", 50, "Paliwo"], [46363, "", 96, "Bez kategorii"], [46359, "Odzież && buty", 200, "Kurtka"], ["", "Suma", null, ""]];
  const EXTRA = Object.assign({ C8: { t: "n", v: 1751.5, f: "SUM(C2:C7)", z: '#,##0.00\\ "zł"' } },
    ...DATA.slice(1, 7).map((r, i) => ({ [`A${i + 2}`]: D(r[0]), [`C${i + 2}`]: PLN(r[2]) })));
  const budget = () => open(DATA, EXTRA);

  // ── lista ──
  await budget();
  await openList("Kategoria");
  eq("lista: jak w tabeli, z liczbą, alfabetycznie, puste na końcu, bez wiersza sumy", await t("list"),
    ["x (Zaznacz wszystko)", "x Jedzenie 2", "x Mieszkanie 1", "x Odzież && buty 1", "x Transport 1", "x (puste) 1"]);
  eq("lista: mówi o pominiętym podsumowaniu", await page.locator(".vf-note").textContent(), "Bez wierszy podsumowań: 1");
  const sizes = await page.evaluate(async () => {
    await Promise.all(document.querySelector(".vf-panel").getAnimations().map((a) => a.finished));
    const box = (s) => document.querySelector(s).getBoundingClientRect();
    const p = box(".vf-panel");
    return { inside: p.left >= 0 && p.top >= 0 && p.right <= innerWidth && p.bottom <= innerHeight, small: [".vf-row", ".vf-only", ".vf-search", ".vf-btn"].filter((s) => box(s).height < 36 || box(s).width < 36) };
  });
  eq("panel mieści się na ekranie, a cele mają co najmniej 36 px", sizes, { inside: true, small: [] });
  if (MOBILE) {
    eq("dotyk: otwarcie listy nie wysuwa klawiatury", await page.evaluate(() => document.activeElement.id), "vfList");
    // klawiatura iPhone'a: widoczny obszar maleje, a panel idzie za nim
    const over = await page.evaluate(async () => {
      Object.defineProperty(visualViewport, "height", { value: 420, configurable: true });
      visualViewport.dispatchEvent(new Event("resize"));
      const r = document.querySelector(".vf-panel").getBoundingClientRect();
      const list = document.querySelector(".vf-list").getBoundingClientRect();
      delete /** @type {any} */ (visualViewport).height;
      visualViewport.dispatchEvent(new Event("resize"));
      return { top: r.top >= 0, bottom: r.bottom <= 420, list: list.height >= 88 };
    });
    eq("klawiatura nie zasłania listy", over, { top: true, bottom: true, list: true });
  }

  // ── „pokaż Jedzenie i Transport” ──
  await row("Jedzenie").hover();
  await row("Jedzenie").locator(".vf-only")[MOBILE ? "tap" : "click"]();
  await tick("Transport");
  await okBtn();
  eq("Tylko Jedzenie + Transport: wiersze", await t("rows"), [2, 4, 5]);
  eq("pasek filtrów mówi, co działa", await t("chips"), ["Kategoria = Jedzenie, Transport"]);
  eq("znaczek w nagłówku tej kolumny", await t("marked"), ["Kategoria"]);

  // ── druga kolumna: tylko możliwe wartości, daty po kolei ──
  await openList("Data");
  eq("druga kolumna: tylko daty możliwe przy pierwszym filtrze, po kolei", await t("list"),
    ["x (Zaznacz wszystko)", "x 01.12.2026 1", "x 05.12.2026 1", "x 10.12.2026 1"]);
  await tick("05.12.2026");
  await okBtn();
  eq("dwa filtry naraz", await t("rows"), [2, 5]);
  await openList("Kategoria");
  eq("pierwsza kolumna dalej pokazuje, z czego można wybrać", await t("list"),
    ["~ (Zaznacz wszystko)", "- Mieszkanie 1", "x Jedzenie 1", "- Odzież && buty 1", "x Transport 1", "- (puste) 1"].sort((a, b) => (a[0] === "~" ? -1 : b[0] === "~" ? 1 : a.includes("(puste)") ? 1 : b.includes("(puste)") ? -1 : a.slice(2).localeCompare(b.slice(2), "pl"))));
  await cancel();
  eq("Anuluj nic nie zmienia", await t("rows"), [2, 5]);

  // ── szukanie i sortowanie obok, potem zdjęcie filtra z paska i z menu ──
  await page.evaluate(() => { quickSearchEl.value = "targ"; commitQuickSearch(); setPrimarySort("Kwota", "asc"); applyCurrentSort(); });
  await calm();
  eq("szukanie zawęża dalej, filtry kolumn zostają", [await t("rows"), (await t("chips")).length], [[2], 4]);
  await page.evaluate(() => { quickSearchActionEl.value = "highlight"; commitQuickSearch(); });
  await calm();
  eq("„Zaznacz” wyróżnia, ale filtr kolumny dalej chowa wiersze", await t("rows"), [5, 2]);
  await page.evaluate(() => { quickSearchActionEl.value = "filter"; quickSearchEl.value = ""; commitQuickSearch(); });
  await calm();
  await press('#activeFilters .af-chip[data-filter="values"]:has-text("Data") .af-remove');
  await calm();
  eq("× na pasku zdejmuje filtr jednej kolumny, sortowanie zostaje", await t("rows"), [4, 5, 2]);
  await menu("Kategoria");
  await press(".cmi-hdr-filter-clear");
  await page.evaluate(() => swbResetSort());
  await calm();
  eq("„Usuń filtr kolumny” z menu nagłówka", [(await t("rows")).length, await t("marked")], [7, []]);

  // ── pole szukania na liście ──
  await openList("Opis");
  await page.locator(".vf-search").fill("lodz");
  eq("szukanie na liście bez polskich znaków", await t("list"), ["x (Zaznacz znalezione)", "x Łódź rybna 1"]);
  await page.keyboard.press("Enter");
  await calm();
  eq("Enter po szukaniu = tylko znalezione (jak Excel)", await t("rows"), [4]);
  await press("#activeFilters .af-clear-all");
  await calm();
  eq("„Wyczyść” na pasku zdejmuje też filtr wartości", (await t("rows")).length, 7);

  // ── kwoty po wartości, puste ──
  await openList("Kwota");
  eq("kwoty po wielkości, z formatem z tabeli", (await t("list")).map((x) => x.replace(/\s/g, " ")), ["x (Zaznacz wszystko)", "x 9,50 zł 1", "x 50,00 zł 1", "x 96,00 zł 2", "x 200,00 zł 1", "x 1 300,00 zł 1"]);
  await cancel();
  await openList("Kategoria");
  await tick("(Zaznacz wszystko)");
  eq("nic nie zaznaczone: nie da się zatwierdzić", await page.locator(".vf-btn.primary").isDisabled(), true);
  await tick("(puste)");
  await okBtn();
  eq("tylko puste, bez wiersza sumy", await t("rows"), [6]);
  await menu("Kategoria"); await press(".cmi-hdr-filter-clear"); await calm();

  // ── „Pokaż tylko takie” i lista to ten sam filtr ──
  await page.evaluate(() => { cellMenuTarget = { header: "Kategoria", value: "Transport" }; applyCellFilter(false); });
  await calm();
  eq("„Pokaż tylko takie”: znaczek w nagłówku", [await t("rows"), await t("marked")], [[5], ["Kategoria"]]);
  await openList("Kategoria");
  await tick("Mieszkanie");
  await okBtn();
  eq("lista dokłada wartość do „Pokaż tylko takie”", [await t("rows"), await t("chips"), await page.evaluate(() => searchQueryEl.value)], [[3, 5], ["Kategoria = Transport, Mieszkanie"], ""]);

  // ── filtr przeżywa zmiany w arkuszu ──
  await sheet("Inny");
  eq("inny arkusz z tą samą kolumną: bez filtra", (await t("rows")).length, 2);
  await sheet("Wydatki");
  eq("powrót do arkusza: filtr jest", await t("rows"), [3, 5]);
  const op = async (kind, axis, r, c) => { await page.evaluate(async ([k, a, r0, c0]) => { setFocusedCell(`wide:${r0}`, c0, { scroll: true }); await swbRowOpsUi.run(k, a); }, [kind, axis, r - 1, c]); await calm(); };
  const undo = async (fn) => { await page.evaluate((f) => { window[f](); }, fn); await page.waitForFunction(() => !swbSheetOpsUi.isBusy()); await calm(); };
  await op("ins", "col", 3, 0);
  eq("wstawiona kolumna: filtr idzie za swoją", [await t("rows"), await t("marked")], [[3, 5], ["Kategoria"]]);
  await undo("undoLast");
  eq("Cofnij kolumny: filtr zostaje", [await t("rows"), await t("marked")], [[3, 5], ["Kategoria"]]);
  await op("del", "row", 3, 1);
  eq("usunięty wiersz: tylko ten widoczny, filtr zostaje", [await t("rows"), await t("cells", 1)], [[4], ["Jedzenie", "jedzenie", "Transport", "", "Odzież && buty", "Suma"]]);
  await undo("undoLast");
  eq("Cofnij: wiersz i filtr", await t("rows"), [3, 5]);
  await undo("redoLast");
  eq("Ponów: filtr zostaje", await t("rows"), [4]);
  await undo("undoLast");
  await page.evaluate(() => swbRenameColumn(1, "Rodzaj"));
  await calm();
  eq("zmiana nazwy kolumny: filtr idzie za nią", [await t("rows"), await t("marked")], [[3, 5], ["Rodzaj"]]);
  await undo("undoLast");
  eq("Cofnij zmiany nazwy", await t("marked"), ["Kategoria"]);

  // ── zmiany danych ruszają tylko widoczne wiersze (3 i 5; wiersz 4 jest ukryty) ──
  const pick = () => page.evaluate(() => { setSelectionKind("cell", { repaint: false }); setFocusedCell("wide:2", 3, { scroll: true }); setSelectedCell("wide:4", 3, { scroll: false }); });
  const OPIS = ["Targ", "Czynsz", "Łódź rybna", "Paliwo", "Bez kategorii", "Kurtka", ""];
  const changed = async (name, run, want) => {
    await pick();
    await run();
    await calm();
    eq(name, await t("cells", 3), want);
    while (await page.evaluate(() => undoStack.length)) await undo("undoLast");
    eq(`${name}: Cofnij przywraca`, await t("cells", 3), OPIS);
  };
  await changed("Delete czyści tylko widoczne", () => page.evaluate(() => cfmtClearContents()), ["Targ", "", "Łódź rybna", "", "Bez kategorii", "Kurtka", ""]);
  await changed("Wypełnij w dół pomija ukryte", () => page.evaluate(() => swbFillCopy("down")), ["Targ", "Czynsz", "Łódź rybna", "Czynsz", "Bez kategorii", "Kurtka", ""]);
  // blok z ukrytym wierszem w środku: odmowa (jak dotąd przy każdym filtrze), sam widoczny wiersz przechodzi
  const cutTo = (key) => page.evaluate(async (k) => { const did = await cutSelectionToClipboard(); if (did) { setFocusedCell(k, 3, { scroll: true }); await pasteClipboardToSelection({ source: "app" }); } return did; }, key);
  await pick();
  eq("Wytnij przez ukryty wiersz: odmowa, nic się nie rusza", [await cutTo("wide:2"), await t("cells", 3)], [false, OPIS]);
  await page.evaluate(() => { setSelectedCell("", -1); setFocusedCell("wide:2", 3, { scroll: true }); });
  eq("Wytnij widoczną komórkę i wklej do drugiej widocznej: ukryta nietknięta", [await cutTo("wide:4"), await t("cells", 3)], [true, ["Targ", "", "Łódź rybna", "Czynsz", "Bez kategorii", "Kurtka", ""]]);
  while (await page.evaluate(() => undoStack.length)) await undo("undoLast");
  await pick();
  await page.evaluate(() => swbRowOpsUi.run("del", "row"));
  await calm();
  eq("Usuń wiersze: znikają tylko widoczne", await page.evaluate(() => baseRows.map((r) => String(getDisplayValue(r, 3)))), ["Targ", "Łódź rybna", "Bez kategorii", "Kurtka", ""]);

  // ── zapisany widok ──
  await budget();
  await openList("Kategoria");
  await tick("Mieszkanie");
  await okBtn();
  eq("odznaczona jedna wartość: reszta zostaje, suma się chowa", [await t("rows"), await t("chips")], [[2, 4, 5, 6, 7], ["Kategoria ≠ Mieszkanie"]]);
  const back = await page.evaluate(() => {
    const vs = JSON.parse(JSON.stringify(captureViewState()));
    resetFiltersBtn.click();
    const res = applyViewState(vs);
    return [res.ok, viewRows.length, viewFilterKey(vs) === viewFilterKey(captureViewState()), describeViewState(vs), columnValueFilters.size];
  });
  eq("zapisany widok pamięta filtr wartości", back, [true, 5, true, "Kategoria ≠ Mieszkanie", 1]);

  // ── klawiatura ──
  if (!MOBILE) {
    await budget();
    await openList("Kategoria");
    for (const k of [" ", "ArrowDown", " ", "End", "ArrowUp", " "]) await page.keyboard.press(k === " " ? "Space" : k);
    await page.keyboard.press("Enter");
    await calm();
    eq("klawiatura: Spacja, strzałki, Enter", await t("rows"), [2, 4, 5]);
    await openList("Kategoria");
    await page.keyboard.press("Space");
    await page.keyboard.press("Escape");
    eq("Esc zamyka bez zmian", [await page.locator(".vf").count(), await t("rows")], [0, [2, 4, 5]]);
    await openList("Kategoria");
    await page.keyboard.type("trans");
    eq("pisanie na liście od razu szuka", [await page.locator(".vf-search").inputValue(), await t("list")], ["trans", ["x (Zaznacz znalezione)", "x Transport 1"]]);
    await page.keyboard.press("Escape");
  }

  // ── dużo różnych wartości: w DOM tylko widoczne pozycje ──
  await open([["Kod", "Grupa"], ...Array.from({ length: 5000 }, (_, i) => [`K${String(i).padStart(5, "0")}`, `g${i % 3}`])]);
  await openList("Kod");
  const many = await page.evaluate(() => ({ dom: document.querySelectorAll(".vf-row").length < 40, status: document.querySelector(".vf-status").textContent.replace(/\s/g, " ") }));
  eq("5000 wartości: krótki DOM, pełny licznik", many, { dom: true, status: "Wybrane: 5000 z 5000 · wiersze: 5000" });
  await page.locator(".vf-list").focus();
  await page.keyboard.press("End");
  eq("End przewija na ostatnią wartość", (await t("list")).at(-1), "x K04999 1");
  await page.keyboard.press("Escape");

  await browser.close();
  if (fails.length) { console.log(`\n✗ value-filter (${ENGINE}${MOBILE ? " 390 px" : ""}): ${fails.length} błędów`); process.exit(1); }
  console.log(`\nOK value-filter (${ENGINE}${MOBILE ? " 390 px" : ""})`);
})().catch((e) => { console.error("✗ value-filter:", e.message); process.exit(1); });

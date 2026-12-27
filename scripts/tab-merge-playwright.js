// tab-merge-playwright.js — Tab na zaznaczonej komórce idzie do komórki obok i nie gubi pisania; zakres i wpis na scaleniach.
//   node scripts/tab-merge-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     PART=tab | wpis | zakres (bez tego wszystkie)

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const PART = process.env.PART || "";
const part = (name) => !PART || PART === name;
const LABEL = `Tab i scalenia (${ENGINE}${MOBILE ? ", 390 px" : ""}${PART ? `, ${PART}` : ""})`;
const fails = [];
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

const book = (sheets) => {
  const wb = XLSX.utils.book_new();
  for (const [name, ws] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, ws, name);
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
};
const grid = (rows, merges = []) => {
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga", "E", "F"], ...Array.from({ length: rows }, (_, i) => [i + 1, "ABC"[i % 3], 5, 5, 5, 5])]);
  ws["!merges"] = merges.map((x) => XLSX.utils.decode_range(x));
  for (const m of ws["!merges"]) for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) delete ws[XLSX.utils.encode_cell({ r, c })];
  return ws;
};
const MERGES = ["A10:F10", "C14:D17", "E20:F22"];

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const boot = async (url) => { await page.goto(url); await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    const enc = (s) => s && XLSX.utils.encode_cell({ r: Number(s.rowKey.split(":")[1]), c: s.colIndex0 + currentStartCol });
    window.T = {
      pick(ref, kind = "cell") {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind(kind, { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref) => { const x = workbook.Sheets[currentSheetName][ref]; return x?.f ? `=${x.f}` : x?.v ?? null; },
      at: () => enc(focusedCellState),
      // gdzie stoi fokus strony: adres komórki, "body" albo "poza"
      dom: () => { const a = document.activeElement; if (a === document.body) return "body"; return a.matches("#dataTable tr[data-row-key] > td") ? enc({ rowKey: a.parentElement.dataset.rowKey, colIndex0: Number(a.dataset.colIndex) }) : "poza"; },
      box: () => { const r = getSelectionRectangle(); return r && XLSX.utils.encode_range({ s: { r: r.model.rows[r.rowStart].rowIndex0, c: r.colMin }, e: { r: r.model.rows[r.rowEnd].rowIndex0, c: r.colMax } }); },
      cells: () => Object.fromEntries(Object.entries(workbook.Sheets[currentSheetName]).filter(([k, x]) => k[0] !== "!" && x.v != null && x.v !== "").map(([k, x]) => [k, x.v])),
    };
  }); };
  await boot(APP_URL);
  const load = async (name, sheets) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: book(sheets) });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
  };
  const pick = (ref, kind) => page.evaluate(([r, k]) => T.pick(r, k), [ref, kind]);
  const press = async (...keys) => { for (const k of keys) await page.keyboard.press(k); };
  const where = () => page.evaluate(() => [T.at(), T.dom()]);
  const v = (...refs) => page.evaluate((list) => list.map((r) => T.v(r)), refs);
  const cells = () => page.evaluate(() => T.cells());
  const changed = (a, b) => Object.keys({ ...a, ...b }).filter((k) => a[k] !== b[k]).sort();
  const undo = async () => { await page.evaluate(() => { undoLast(); }); await settled(page); };

  // ── Tab na zaznaczonej komórce ──
  if (part("tab")) {
    await load("tab.xlsx", { Dane: grid(29, MERGES), Drugi: grid(5) });
    for (const [from, keys, want] of [
      ["B4", ["Tab"], "C4"], ["B4", ["Tab", "Tab"], "D4"], ["C4", ["Shift+Tab"], "B4"], ["C4", ["Tab", "Shift+Tab"], "C4"],
      ["E4", ["Tab", "Tab", "Tab"], "F4"], ["B4", ["Shift+Tab", "Shift+Tab"], "A4"],
      ["B15", ["Tab"], "C14"], ["B15", ["Tab", "Tab"], "E15"], ["E15", ["Shift+Tab", "Shift+Tab"], "B15"], ["A10", ["Tab"], "A10"],
      ["B4", ["Tab", "Tab", "Enter"], "B5"], ["B4", ["Tab", "ArrowDown", "Enter"], "C6"],
    ]) {
      await pick(from); await press(...keys);
      ok(`${from} ${keys.join(", ")}`, await where(), [want, want]);
    }
    await pick("E5"); await press("Tab", "Tab", "7", "7", "Enter");
    ok("ostatnia kolumna: pisanie po Tab trafia w zaznaczoną komórkę, nowej kolumny nie ma", [await v("F5", "G5"), await page.evaluate(() => currentHeaders.length)], [[77, null], 6]);
    await pick("B6", "row"); await press("Tab");
    ok("Edycja, zaznaczony wiersz: Tab schodzi na komórkę obok", [await where(), await page.evaluate(() => selectionKind)], [["C6", "C6"], "cell"]);
    await pick("B7"); await page.evaluate(() => document.activeElement.blur()); await press("Tab");
    ok("fokus spadł z tabeli na stronę: Tab dalej idzie po komórkach", await where(), ["C7", "C7"]);
    // wyjście: Esc, potem Tab albo Shift+Tab, jednym skokiem
    for (const key of ["Tab", "Shift+Tab"]) {
      await pick("C8"); await press("Escape");
      ok(`Esc przed ${key}: nic nie jest zaznaczone`, await where(), [null, "body"]);
      await press(key);
      ok(`Esc, ${key}: fokus poza tabelą`, await where(), [null, "poza"]);
      await press(key === "Tab" ? "Shift+Tab" : "Tab");
      ok(`powrót po Esc, ${key}: ta sama komórka`, await where(), ["C8", "C8"]);
    }
    await pick("B5"); await press("Shift+ArrowRight", "Shift+ArrowDown", "Escape", "Escape", "Tab");
    ok("zaznaczony zakres: Esc dwa razy, potem Tab wychodzi", await where(), [null, "poza"]);
    // otwarte menu działa na zaznaczeniu, z którym je otwarto: Tab je zamyka, a zaznaczenia nie rusza
    if (!MOBILE) {
      const menus = () => page.evaluate(() => [...document.querySelectorAll("#cellMenu, #rowOpsMenu, .vf-panel, [role=dialog]")].filter((x) => x.offsetParent || x.getClientRects().length).length);
      const state = () => page.evaluate(() => [T.at(), T.box(), selectionKind]);
      const right = (sel) => page.click(sel, { button: "right" });
      for (const [name, open] of [
        ["komórki na zakresie", () => right('#dataTable tr[data-row-key="wide:4"] > td[data-col-index="2"]')],
        ["numeru wiersza", () => right('#dataTable tr[data-row-key="wide:4"] > td.row-head')],
        ["nagłówka", () => right('#dataTable tr.header-row th[data-sort-header][data-col-index="2"]')],
        ["komórki z klawiatury", () => press("Shift+F10")],
        ["wiersza z klawiatury", () => page.evaluate(() => swbRowOpsUi.openMenu("ins", { x: 300, y: 300 }, { keyboard: true }))],
      ]) {
        await pick("B5"); await press("Shift+ArrowRight", "Shift+ArrowDown"); await settled(page);
        await open(); await page.waitForTimeout(150);
        const before = [await menus(), await state()];
        await press("Tab"); await page.waitForTimeout(100);
        ok(`menu ${name}, Tab: menu zamknięte, zaznaczenie bez zmian`, [before[0], await menus(), await state()], [1, 0, before[1]]);
      }
      // panel filtra kolumny: Tab krąży po jego polach, a bez fokusu w środku zamyka go
      await pick("B5"); await press("Shift+ArrowRight"); await page.evaluate(() => swbOpenValueFilter("Kat")); await page.waitForTimeout(300);
      const before = [await menus(), await state()];
      await press("Tab", "Shift+Tab", "Tab");
      ok("filtr kolumny, Tab: panel zostaje, zaznaczenie bez zmian", [before[0], await menus(), await state()], [1, 1, before[1]]);
      await page.evaluate(() => /** @type {any} */ (document.activeElement).blur()); await press("Tab");
      ok("filtr kolumny bez fokusu, Tab: zamknięty, zaznaczenie bez zmian", [await menus(), await state()], [0, before[1]]);
    }
    // komórka nad nagłówkiem tabeli: powrót też ją zaznacza
    const titled = XLSX.utils.aoa_to_sheet([["Raport miesięczny"], [], ["Nr", "Kat", "Kwota"], ...Array.from({ length: 12 }, (_, i) => [i + 1, "ABC"[i % 3], 5])]);
    await load("tytuł.xlsx", { Dane: titled });
    ok("plik z tytułem nad nagłówkiem", await page.evaluate(() => swbSelView().preCount > 0), true);
    await pick("A1"); await press("Escape", "Tab", "Shift+Tab");
    ok("powrót po Esc do komórki nad nagłówkiem: zaznaczona", await where(), ["A1", "A1"]);
    await load("tab.xlsx", { Dane: grid(29, MERGES) });
    await page.evaluate(() => { sheetEditUi.setMode("view"); }); await pick("C9", "row"); await press("Tab");
    ok("Podgląd, zaznaczony wiersz: Tab wychodzi z tabeli", (await where())[1], "poza");
    await page.evaluate(() => { sheetEditUi.setMode("edit"); });
    // przycisk ma fokus: Tab zostaje przy przyciskach
    await pick("C9"); await page.evaluate(() => { [...document.querySelectorAll("button")].find((b) => b.offsetParent && !b.disabled).focus(); }); await press("Tab");
    ok("fokus na przycisku: Tab nie rusza komórki", (await where())[0], "C9");
    // filtr, sortowanie i drugi arkusz
    await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
    await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
    await pick("B6"); await press("Tab", "4", "2", "Tab", "4", "3", "Enter");
    ok("filtr: wpisy przez Tab w swoim wierszu", [await v("C6", "D6"), (await where())[0]], [[42, 43], "B9"]);
    ok("czytnik ekranu: tabela ma nazwę i opis klawiszy", await page.evaluate(() => { const g = document.getElementById("dataTable"); return [g.getAttribute("role"), !!g.getAttribute("aria-label"), document.getElementById(g.getAttribute("aria-describedby")).textContent.includes("Esc")]; }), ["grid", true, true]);
  }

  // ── zakres, który dotyka scalenia, obejmuje je całe; Delete czyści to, co podświetlone ──
  if (part("zakres")) {
    const file = () => load("zakres.xlsx", { Dane: grid(29, [...MERGES, "D9:D10"].filter((x) => x !== "A10:F10")) });
    const box = () => page.evaluate(() => T.box());
    const lit = () => page.evaluate(() => [...document.querySelectorAll("#dataTable td.cell-in-range")].map((td) => XLSX.utils.encode_cell({ r: Number(td.parentElement.dataset.rowKey.split(":")[1]), c: Number(td.dataset.colIndex) })).sort());
    const range = async (from, to) => { await pick(from); await page.evaluate((r) => { const { r: row, c } = XLSX.utils.decode_cell(r); setSelectedCell(`wide:${row}`, c, {}); giveGridDomFocus(); }, to); await settled(page); };
    await file();
    for (const [from, to, want] of [["D10", "D11", "D9:D11"], ["D11", "D10", "D9:D11"], ["B15", "C15", "B14:D17"], ["D13", "D14", "C13:D17"], ["B12", "E20", "B12:F22"], ["B4", "C5", "B4:C5"], ["B5", "B5", "B5"]]) {
      await range(from, to);
      ok(`zakres ${from}:${to}`, await box(), want);
    }
    await range("D15", "E20");
    ok("scalenie dołożone do zakresu dotyka następnego: też wchodzi", await box(), "C14:F22");
    // obwódka domknięta z każdej strony, także na scaleniu w rogu
    await range("B13", "D14");
    ok("obwódka na scaleniu w rogu zakresu", await page.evaluate(() => { const td = document.querySelector('#dataTable tr[data-row-key="wide:13"] > td[data-col-index="2"]'); return ["bottom", "right", "left"].map((x) => td.classList.contains(`range-edge-${x}`)); }), [true, true, false]);
    if (!MOBILE) ok("uchwyt wypełniania stoi na scaleniu w rogu", await page.evaluate(() => document.querySelector("#dataTable .has-fill-handle")?.dataset.colIndex), "2");
    // Delete
    const start = await cells();
    await range("D10", "D11"); let seen = await lit(); await press("Delete"); await settled(page);
    ok("Delete na zakresie dotykającym scalenia czyści je", changed(start, await cells()), ["D11", "D9"]);
    ok("Delete: wszystko, co zniknęło, było podświetlone", ["D11", "D9"].every((x) => seen.includes(x)), true);
    await undo();
    ok("Cofnij oddaje obie wartości", changed(start, await cells()), []);
    // cały wiersz i cała kolumna nie rosną, a scalenie zaczynające się poza nimi zostaje
    await page.evaluate(() => swbSelectWholeRows("wide:14", "wide:14")); await settled(page);
    ok("cały wiersz nie rośnie o scalenie", await box(), "A15:F15");
    await page.evaluate(() => { workbook.Sheets.Dane.D15 = { t: "n", v: 99 }; currentDisplayModel.rows.find((x) => x.rowIndex0 === 14).values[3] = 99; }); // wartość ukryta pod scaleniem, jak z obcego programu
    const hidden = await cells();
    seen = await lit(); await press("Delete"); await settled(page);
    ok("Delete na wierszu w środku scalenia: tylko komórki, które widać", [changed(hidden, await cells()), seen.includes("D15")], [["A15", "B15", "E15", "F15"], false]);
    await undo();
    await page.evaluate(() => swbSelectWholeCols(3, 3)); await settled(page);
    ok("cała kolumna nie rośnie o scalenie", (await box()).replace(/\d+/g, ""), "D:D");
    await press("Delete"); await settled(page);
    ok("Delete na kolumnie: scalenie zaczynające się w sąsiedniej zostaje", await v("C14", "D15", "D9", "D13"), [5, 99, null, null]);
    // filtr ukrywa początek scalenia: reszta jego wierszy to zwykłe, osobne komórki
    await file();
    await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
    await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
    await range("B15", "C15");
    ok("początek scalenia ukryty filtrem: zakres nie rośnie", await box(), "B15:C15");
    // scalenie wyższe niż 300 wierszy włącza skróconą tabelę (200 wierszy) także przy zwykłych ustawieniach
    const tall = async (...more) => { await load("wysokie.xlsx", { Dane: grid(339, ["D2:D321", ...more]) }); await page.evaluate(() => { maxRowsEl.value = "200"; renderActiveTable(); }); await settled(page); };
    const seenRows = () => page.evaluate(() => Math.max(...[...document.querySelectorAll("#dataTable tbody tr[data-row-key]")].map((tr) => Number(tr.dataset.rowKey.split(":")[1]) + 1)));
    const rowsOf = (list) => [...new Set(list.map((x) => Number(x.replace(/\D/g, ""))))];
    await tall();
    ok("wysokie scalenie: na ekranie wiersze do 201", await seenRows(), 201);
    const full = await cells();
    await pick("C5"); await press("Shift+ArrowRight"); await settled(page);
    ok("wysokie scalenie: zakres kończy się z tabelą", await box(), "C2:D201");
    seen = await lit(); await press("Delete"); await settled(page);
    let hit = changed(full, await cells());
    ok("wysokie scalenie, Delete: tylko podświetlone", [hit.length, hit.filter((x) => !seen.includes(x))], [201, []]);
    await undo();
    await pick("C2"); await page.keyboard.type("9"); await press("Enter"); await settled(page);
    const nine = await cells();
    await pick("C5"); await press("Shift+ArrowRight"); await settled(page);
    await page.evaluate(() => fillSelection("down")); await settled(page);
    hit = changed(nine, await cells());
    ok("wysokie scalenie, wypełnianie: tylko podświetlone", [hit.length, hit.filter((x) => !seen.includes(x))], [199, []]);
    await undo();
    await tall("C199:C205");
    const cutFrom = await cells();
    const block = async () => { await pick("B198"); await press("Shift+ArrowDown", "Shift+ArrowRight"); await settled(page); return box(); };
    ok("scalenie na granicy tabeli: zakres do ostatniego widocznego", await block(), "B198:C201");
    await page.evaluate(async () => { await cutSelectionToClipboard(); }); await pick("E100");
    await page.evaluate(() => pasteClipboardToSelection({ source: "app" })); await settled(page);
    hit = rowsOf(changed(cutFrom, await cells()));
    ok("wytnij i wklej: nic poza ekranem", hit.filter((r) => r > 201), []);
    await tall("C199:C205");
    await block(); await page.evaluate(() => swbRowOpsUi.run("del", "row")); await page.waitForFunction(() => !swbSheetOpsUi.isBusy() && currentDisplayModel); await settled(page);
    ok("Usuń wiersze: tylko cztery podświetlone", await page.evaluate(() => { const nr = new Set(baseRows.map((r) => r.values[0])); return Array.from({ length: 339 }, (_, i) => i + 1).filter((n) => !nr.has(n)); }), [197, 198, 199, 200]);
    // stara tabela pokazuje tylko 200 wierszy: zakres i Delete kończą się tam, gdzie ona
    await page.evaluate(() => setDirtyState(false));
    await boot(`${APP_URL}?virt=0`);
    await load("długi.xlsx", { Dane: grid(259, ["C150:D250"]) });
    await page.evaluate(() => { maxRowsEl.value = "200"; renderActiveTable(); }); await settled(page);
    await range("B149", "C150");
    ok("stara tabela, scalenie za limitem wierszy: zakres do ostatniego widocznego", await box(), "B149:D201");
    const long = await cells();
    seen = await lit(); await press("Delete"); await settled(page);
    const gone = changed(long, await cells());
    ok("stara tabela: Delete czyści tylko podświetlone", [gone.length, gone.filter((x) => !seen.includes(x))], [56, []]);
    await undo();
    ok("stara tabela: Cofnij oddaje wszystko", changed(long, await cells()), []);
  }

  // ── filtr ukrył początek scalenia: wpis w przykrytej części nie znika po cichu ──
  if (part("wpis")) {
    const toasts = () => page.evaluate(() => [...document.querySelectorAll(".toast")].map((x) => x.textContent).join(" | "));
    const clear = () => page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
    const filter = async (q) => { await page.evaluate((x) => { searchQueryEl.value = x; document.getElementById("applyFilterBtn").click(); }, q); await page.waitForFunction((x) => (viewRows.length < baseRows.length) === !!x, q); await settled(page); };
    await load("wpis.xlsx", { Dane: grid(29, MERGES) });
    const start = await cells();
    const same = async () => changed(start, await cells());
    await filter("B"); // z C14:D17 zostaje wiersz 15, z E20:F22 wiersz 21
    await pick("C15"); await clear(); await page.keyboard.type("77"); await press("Enter"); await settled(page);
    ok("pisanie w przykrytej komórce: odmowa ze wskazaniem scalenia", [await same(), (await toasts()).includes("C14"), (await toasts()).includes("Wyczyść filtr")], [[], true, true]);
    await pick("D15"); await clear(); await press("F2");
    ok("F2: edytor się nie otwiera", [await page.evaluate(() => !!activeCellEditor), (await toasts()).includes("C14")], [false, true]);
    if (!MOBILE) { // telefon pokazuje pasek formuły dopiero w trakcie pisania w komórce, a tu się ono nie zaczyna
      await pick("C15"); await clear(); await page.focus("#formulaInput"); await page.keyboard.type("88"); await press("Enter"); await settled(page);
      ok("pasek formuły: odmowa, tekst zostaje w polu", [await same(), (await toasts()).includes("C14"), await page.evaluate(() => /** @type {any} */ (document.getElementById("formulaInput")).value)], [[], true, "88"]);
      await press("Escape");
    }
    // sąsiednia, zwykła komórka tego samego wiersza przyjmuje wpis
    await pick("B15"); await page.keyboard.type("nowa"); await press("Enter"); await settled(page);
    ok("zwykła komórka obok: wpis jak dotąd", await same(), ["B15"]);
    await undo();
    // wklejanie i wypełnianie: reszta trafia na miejsce, o pominiętej komórce mówi dymek
    const paste = async (ref, text) => { await pick(ref); await clear(); await page.evaluate((x) => pasteClipboardToSelection({ got: { text: x, source: "os" } }), text); await settled(page); };
    await paste("B15", "x\ty\tz\tw");
    ok("wklejenie wiersza: przykryte pominięte i policzone", [await v("B15", "C15", "D15", "E15"), (await toasts()).includes(await page.evaluate(() => t("mergeSkipped", { count: 2 })))], [["x", null, null, "w"], true]);
    await undo();
    await pick("C12"); await page.evaluate(() => { setSelectedCell("wide:14", 2, {}); }); await settled(page); await clear();
    await page.evaluate(() => fillSelection("down")); await settled(page);
    ok("wypełnianie w dół: przykryta pominięta, z komunikatem", [await v("C15"), (await toasts()).includes(await page.evaluate(() => t("mergeSkipped", { count: 1 })))], [[null], true]);
    await pick("C12"); await page.keyboard.type('=""'); await press("Enter"); await settled(page);
    await pick("C12"); await page.evaluate(() => { setSelectedCell("wide:14", 2, {}); }); await settled(page); await clear();
    await page.evaluate(() => fillSelection("down")); await settled(page);
    ok("wypełnianie formułą z pustym wynikiem: pominięcie też z komunikatem", (await toasts()).includes(await page.evaluate(() => t("mergeSkipped", { count: 1 }))), true);
    await undo();
    // Wpisywanie
    ok("Wpisywanie: przykryta komórka blokuje kartkę z powodem", await page.evaluate(() => { const p = swbEntry.plan({ target: { rowIndex0: 14 }, fields: { 2: "9" } }); return [p.ok, p.errors.map((e) => e.reason)]; }), [false, ["merged"]]);
    ok("Wpisywanie: zwykła komórka tego wiersza działa", await page.evaluate(() => swbEntry.plan({ target: { rowIndex0: 14 }, fields: { 4: "9" } }).errors.map((e) => e.reason)), ["overwrite-not-allowed"]);
    // początek scalenia widać, ale leży poza zaznaczeniem: wartość i tak przepada, więc dymek o tym mówi
    await filter("A"); // z C14:D17 zostają wiersze 14 i 17
    const skips = async (n) => (await toasts()).includes(await page.evaluate((x) => t("mergeSkipped", { count: x }), n));
    const span = async (from, r, c) => { await pick(from); await page.evaluate(([a, b]) => { setSelectedCell(`wide:${a}`, b, {}); }, [r, c]); await settled(page); await clear(); };
    await span("C17", 16, 4);
    await page.evaluate(() => pasteClipboardToSelection({ got: { text: "PP", source: "os" } })); await settled(page);
    ok("jedna wartość na C17:E17, początek scalenia obok: pominięte policzone", [await v("C14", "C17", "D17", "E17"), await skips(2)], [[5, null, null, "PP"], true]);
    await undo();
    await span("B17", 16, 4); await page.evaluate(() => fillSelection("right")); await settled(page);
    ok("wypełnianie w prawo, początek scalenia obok: pominięte policzone", [await v("C17", "D17", "E17"), await skips(2)], [[null, null, "A"], true]);
    await undo();
    await pick("C17"); await clear(); await page.keyboard.type("7"); await settled(page);
    ok("początek scalenia widać mimo filtra: komunikat nie każe go zdejmować", [(await toasts()).includes("Wpisz w C14"), (await toasts()).includes("Wyczyść filtr")], [true, false]);
    await filter("");
    ok("po zdjęciu filtra: arkusz bez ukrytych wpisów", await same(), []);
    // bez filtra: wpis w scalenie i wklejenie na nie działają, a pod nie nic nie wpada
    await pick("C14"); await page.keyboard.type("55"); await press("Enter"); await settled(page);
    ok("wpis w scalonej komórce", await v("C14"), [55]);
    await paste("C13", "1\n2\n3");
    ok("wklejenie przez scalenie: pierwsza wartość w nim, następna policzona jako pominięta", [await v("C13", "C14", "C15"), (await toasts()).includes(await page.evaluate(() => t("mergeSkipped", { count: 1 })))], [[1, 2, null], true]);
    await pick("C13"); await page.evaluate(() => { setSelectedCell("wide:17", 2, {}); }); await settled(page); await clear();
    await page.evaluate(() => fillSelection("down")); await settled(page);
    ok("wypełnianie przez scalenie: ono dostaje wartość, bez straszenia", [await v("C14", "C15", "C18"), (await toasts()).includes("pod scaloną")], [[1, null, 1], false]);
    await pick("C13"); await page.evaluate(() => { setSelectedCell("wide:17", 3, {}); }); await settled(page); await clear();
    await page.evaluate(() => pasteClipboardToSelection({ got: { text: "1\t2\n3\t4", source: "os" } })); await settled(page);
    ok("wklejenie powtarzanego bloku 2×2 przez scalenie: różne wartości pod nim policzone", [await v("C13", "D13", "C14", "D14", "C18", "D18"), (await toasts()).includes(await page.evaluate(() => t("mergeSkipped", { count: 7 })))], [[1, 2, 3, null, 3, 4], true]);
    await undo();
    await span("C14", 17, 2); await page.evaluate(() => fillSelection("down")); await settled(page);
    ok("wypełnianie od samego scalenia: jego wartość widać, bez straszenia", [await v("C14", "C15", "C18"), (await toasts()).includes("pod scaloną")], [[1, null, 1], false]);
    // przeniesienie bloku z wartościami pod scalenie
    const before = await cells(); await clear();
    ok("przeniesienie bloku pod scalenie: odmowa", [await page.evaluate(() => swbMoveBlock({ r1: 1, r2: 2, c1: 0, c2: 0 }, 13, 2)), changed(before, await cells()), (await toasts()).includes("Wpisz w C14"), (await toasts()).includes("Wyczyść filtr")], [false, [], true, false]);
  }

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `ok — ${LABEL}`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.message}`); process.exit(1); });

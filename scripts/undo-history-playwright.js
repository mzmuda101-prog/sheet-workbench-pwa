// undo-history-playwright.js — Cofnij/Ponów (undo.js) + historia zapytań (qs-history.js).
//
// Cofnij — co musi być prawdą:
//   1. edycja komórki → Ctrl+Z przywraca DOKŁADNIE stan sprzed: wartość i typ w arkuszu,
//      brak wpisu w pendingEdits (zapis nie dotknie tej komórki), tekst w siatce,
//   2. Ctrl+Shift+Z ponawia, Ctrl+Y też,
//   3. „Wypełnij w dół" na 5 wierszach = JEDEN krok cofania,
//   4. nowa zmiana po cofnięciu czyści „Ponów",
//   5. Ctrl+Z w polu tekstowym NIE cofa arkusza (tam działa cofanie pisania),
//   6. przycisk ↶ w pasku pojawia się po zmianie i działa tak samo jak skrót.
// Historia — co musi być prawdą:
//   7. puste pole szukania pokazuje ostatnie zapytania (najnowsze na górze, z ikonką ≠),
//   8. ☆ przypina (sekcja „Przypięte", trwałe w localStorage), × usuwa,
//   9. klik we wpis stosuje zapytanie RAZEM z ≠ i operatorami (ten sam wynik co ręcznie),
//  10. ↓ z pustego pola wchodzi na listę historii; ↓/↑ (okienko i pasek) idą po jednej pozycji, także tuż po pisaniu.
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const tableSettled = require("./table-settled");
const { hold } = require("./page-clock.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const FILE = path.join(__dirname, "stress-test-workbench.xlsx");
const ENGINE = process.env.ENGINE === "webkit" ? webkit : chromium;
// SLEEP_SCALE (run-tests.mjs): skraca przerwy „odczekaj po kroku” w szybkim przebiegu;
// powtórka porażki idzie ze skalą 1 (pełne przerwy). sleepFixed = przerwa, która MUSI
// przeczekać timer aplikacji (debounce, opóźnienie podpowiedzi, bezczynność) — bez skali.
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));
const sleepFixed = (ms) => new Promise((r) => setTimeout(r, ms)); // eslint-disable-line no-unused-vars

async function run() {
  const browser = await ENGINE.launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); localStorage.removeItem("excel-workbench-qs-history"); });
  await page.evaluate(() => { try { ensureXlsxLibs && ensureXlsxLibs(false); } catch {} });
  await page.setInputFiles("#fileInput", FILE);
  await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 0, null, { timeout: 15000 });
  await tableSettled(page);
  await page.evaluate(() => loadBtn.click());
  await tableSettled(page);
  await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });
  await tableSettled(page);

  const failures = [];
  const report = {};
  const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

  // Stan komórki: arkusz + pendingEdits + wiersz + DOM.
  const cellState = (rowIndex0, col) => page.evaluate(({ rowIndex0, col }) => {
    const ref = XLSX.utils.encode_cell({ r: rowIndex0, c: currentStartCol + col });
    const c = workbook.Sheets[currentSheetName][ref];
    const row = baseRows.find((r) => r.rowIndex0 === rowIndex0);
    const td = document.querySelector(`tbody tr[data-row-key="wide:${rowIndex0}"] td[data-col-index="${col}"]`);
    return {
      ref,
      v: c ? (c.v instanceof Date ? c.v.toISOString() : c.v) : null,
      t: c ? c.t : null,
      pending: !!(pendingEdits[currentSheetName] && Object.prototype.hasOwnProperty.call(pendingEdits[currentSheetName], ref)),
      rowDisplay: row ? String(getDisplayValue(row, col)) : null,
      td: td ? td.textContent : null,
    };
  }, { rowIndex0, col });

  // Edycja przez prawdziwy edytor komórki (Enter zatwierdza).
  const editCell = async (rowIndex0, col, text) => {
    await page.evaluate(({ rowIndex0, col }) => {
      const td = document.querySelector(`tbody tr[data-row-key="wide:${rowIndex0}"] td[data-col-index="${col}"]`);
      setFocusedCell(`wide:${rowIndex0}`, col, { scroll: true });
      openCellEditor(td);
    }, { rowIndex0, col });
    await page.waitForSelector("input.cell-editor");
    await page.fill("input.cell-editor", text);
    await page.keyboard.press("Enter");
    await tableSettled(page);
    await page.evaluate(() => { document.activeElement?.blur?.(); giveGridDomFocus && giveGridDomFocus(); });
  };

  const target = await page.evaluate(() => {
    const row = currentDisplayModel.rows.find((r) => String(getDisplayValue(r, 2) ?? "").trim() !== "");
    return { rowIndex0: row.rowIndex0, col: 2 };
  });
  const before = await cellState(target.rowIndex0, target.col);
  report.before = before;

  // 1. edycja → Ctrl+Z
  await editCell(target.rowIndex0, target.col, "ZZZ-test");
  const edited = await cellState(target.rowIndex0, target.col);
  ok("edycja zadziałała (warunek testu)", edited.v === "ZZZ-test" && edited.pending, edited);
  const btnAfterEdit = await page.evaluate(() => !document.getElementById("undoBtn").classList.contains("hidden") && !document.getElementById("undoBtn").disabled);
  ok("6. przycisk ↶ pojawia się po zmianie", btnAfterEdit, btnAfterEdit);

  await page.keyboard.press("ControlOrMeta+z");
  await tableSettled(page);
  const undone = await cellState(target.rowIndex0, target.col);
  report.undone = undone;
  ok("1. Ctrl+Z przywraca wartość i typ", undone.v === before.v && undone.t === before.t, { undone, before });
  ok("1. Ctrl+Z zdejmuje komórkę z pendingEdits", undone.pending === before.pending, undone);
  ok("1. siatka i wiersz pokazują starą wartość", undone.rowDisplay === before.rowDisplay && undone.td === before.td, { undone, before });

  // 2. ponów
  await page.keyboard.press("ControlOrMeta+Shift+z");
  await tableSettled(page);
  const redone = await cellState(target.rowIndex0, target.col);
  ok("2. Ctrl+Shift+Z ponawia", redone.v === "ZZZ-test" && redone.pending && redone.td === "ZZZ-test", redone);
  await page.keyboard.press("ControlOrMeta+z");
  await tableSettled(page);
  // Ctrl+Y = Ponów tylko poza Makiem (na Macu ⌘⇧Z; Control jest tam wolny — mac-keys-playwright)
  await page.keyboard.press(process.platform === "darwin" ? "Meta+Shift+z" : "Control+y");
  await tableSettled(page);
  const redoneY = await cellState(target.rowIndex0, target.col);
  ok("2. Ctrl+Y (poza Makiem) / ⌘⇧Z też ponawia", redoneY.v === "ZZZ-test", redoneY);
  // przycisk ↶ = to samo co skrót
  await page.click("#undoBtn");
  await tableSettled(page);
  const viaBtn = await cellState(target.rowIndex0, target.col);
  ok("6. przycisk ↶ cofa", viaBtn.v === before.v, viaBtn);

  // 3. Wypełnij w dół na 5 wierszach = jeden krok
  const fill = await page.evaluate(() => {
    const rows = currentDisplayModel.rows.slice(0, 5);
    const col = 3;
    const keys = rows.map((r) => getRowSelectionKey(r));
    const beforeVals = rows.map((r) => String(getDisplayValue(r, col) ?? ""));
    setFocusedCell(keys[0], col, { scroll: false });
    setSelectedCell(keys[4], col, { scroll: false });
    fillSelection("down");
    return { col, idx: rows.map((r) => r.rowIndex0), beforeVals };
  });
  await tableSettled(page);
  const filled = await page.evaluate(({ idx, col }) => idx.map((i) => String(getDisplayValue(baseRows.find((r) => r.rowIndex0 === i), col) ?? "")), fill);
  ok("wypełnienie zadziałało (warunek testu)", filled.every((v) => v === fill.beforeVals[0]), { filled, fill });
  await page.evaluate(() => giveGridDomFocus && giveGridDomFocus());
  await page.keyboard.press("ControlOrMeta+z");
  await tableSettled(page);
  const unfilled = await page.evaluate(({ idx, col }) => idx.map((i) => String(getDisplayValue(baseRows.find((r) => r.rowIndex0 === i), col) ?? "")), fill);
  ok("3. „Wypełnij w dół” cofa się JEDNYM Ctrl+Z", JSON.stringify(unfilled) === JSON.stringify(fill.beforeVals), { unfilled, before: fill.beforeVals });

  // 4. nowa zmiana czyści Ponów
  await editCell(target.rowIndex0, target.col, "nowe");
  const redoState = await page.evaluate(() => ({ hidden: document.getElementById("redoBtn").classList.contains("hidden"), stack: redoStack.length }));
  ok("4. nowa zmiana czyści Ponów", redoState.hidden && redoState.stack === 0, redoState);

  // 5. Ctrl+Z w polu tekstowym nie rusza arkusza
  const beforeInput = await cellState(target.rowIndex0, target.col);
  await page.evaluate(() => { const i = document.getElementById("quickSearch"); document.getElementById("quickSearchWrap").classList.remove("hidden"); i.focus(); });
  await page.keyboard.press("ControlOrMeta+z");
  await tableSettled(page);
  const afterInput = await cellState(target.rowIndex0, target.col);
  ok("5. Ctrl+Z w polu tekstowym nie cofa arkusza", afterInput.v === beforeInput.v && afterInput.v === "nowe", afterInput);
  await page.evaluate(() => { document.activeElement.blur(); document.getElementById("quickSearchWrap").classList.add("hidden"); });

  // 1b. Edytuj → Cofnij → ZAPIS: w pliku wynikowym komórka ma ORYGINAŁ,
  //     a zmiana, której nie cofnięto („nowe"), jest zapisana.
  const other = await page.evaluate(({ skip }) => {
    const row = currentDisplayModel.rows.find((r) => r.rowIndex0 !== skip && String(getDisplayValue(r, 1) ?? "").trim() !== "");
    return { rowIndex0: row.rowIndex0, col: 1 };
  }, { skip: target.rowIndex0 });
  const otherBefore = await cellState(other.rowIndex0, other.col);
  await editCell(other.rowIndex0, other.col, "DO-COFNIECIA");
  await page.evaluate(() => giveGridDomFocus && giveGridDomFocus());
  await page.keyboard.press("ControlOrMeta+z");
  await tableSettled(page);
  const saved = await page.evaluate(async ({ a, b }) => {
    const bytes = await buildOutputBytes("xlsx");
    const wb = XLSX.read(bytes, { cellDates: true });
    const sh = wb.Sheets[currentSheetName];
    const val = (ref) => { const c = sh[ref]; return c ? (c.v instanceof Date ? c.v.toISOString() : c.v) : null; };
    return { undoneCell: val(a), keptCell: val(b) };
  }, { a: otherBefore.ref, b: target && (await cellState(target.rowIndex0, target.col)).ref });
  report.saved = { ...saved, original: otherBefore.v };
  ok("1b. po Cofnij zapis ma w komórce oryginał, a niecofnięta zmiana jest w pliku",
    saved.undoneCell === otherBefore.v && saved.keptCell === "nowe", report.saved);

  // ── Historia zapytań ──
  const commit = async (q, { neg = false } = {}) => {
    await page.evaluate(({ q, neg }) => {
      closeQuickSearchPopup(); openQuickSearchPopup();
      filterNegateEl.checked = neg; filterModeEl.value = "contains"; syncQuickSearchModeControls();
      document.getElementById("quickSearchPopupOperators").checked = true;
      const input = document.getElementById("quickSearchPopupInput");
      input.value = q; input.focus();
    }, { q, neg });
    await page.keyboard.press("Enter");
    await sleep(350);
    return page.evaluate(() => viewRows.length);
  };
  const nAlpha = await commit("Alpha");
  const nNegBeta = await commit("Beta", { neg: true });
  report.hist = { nAlpha, nNegBeta };

  const openEmpty = async () => {
    await page.evaluate(() => {
      closeQuickSearchPopup(); openQuickSearchPopup();
      const input = document.getElementById("quickSearchPopupInput");
      input.value = ""; input.dispatchEvent(new Event("input", { bubbles: true })); input.blur(); input.focus();
    });
    await sleep(300);
    return page.evaluate(() => ({
      visible: !document.getElementById("qsLiveResultsPopup").classList.contains("hidden"),
      groups: [...document.querySelectorAll("#qsLiveResultsPopup .qs-live-group")].map((g) => g.textContent),
      items: [...document.querySelectorAll("#qsLiveResultsPopup .qs-hist-item")].map((b) => b.textContent),
    }));
  };
  const h1 = await openEmpty();
  report.h1 = h1;
  ok("7. puste pole pokazuje ostatnie zapytania, najnowsze na górze z ≠", h1.visible && h1.items[0] === "≠Beta" && h1.items[1] === "Alpha", h1);

  // 10. ↓ wchodzi na listę
  await page.keyboard.press("ArrowDown");
  const onHist = await page.evaluate(() => document.activeElement?.classList?.contains("qs-hist-item"));
  ok("10. ↓ z pustego pola wchodzi na historię", onHist, onHist);
  // 10b–10e. Strzałki po liście, prawdziwymi klawiszami, w okienku i na pasku. Zegar strony stoi (page-clock.js), więc
  // „tuż po pisaniu” to zawsze 0 ms, czyli przed odświeżeniem listy, które przychodzi 180 ms po ostatniej literze.
  await page.evaluate(() => { filterNegateEl.checked = false; syncQuickSearchModeControls(); }); // „≠” z zapytania wyżej
  await hold(page);
  const at = (list) => page.evaluate((id) => {
    const items = [...document.querySelectorAll(`#${id} .qs-live-item`)];
    const a = document.activeElement;
    return { pos: items.indexOf(/** @type {HTMLElement} */ (a)), text: a?.textContent.slice(0, 40), first: items[0]?.textContent.slice(0, 40), n: items.length, input: a?.tagName === "INPUT" };
  }, list);
  for (const [where, input, list] of [["okienko", "#quickSearchPopupInput", "qsLiveResultsPopup"], ["pasek", "#quickSearch", "qsLiveResults"]]) {
    await page.evaluate((popup) => { closeQuickSearchPopup(); if (popup) openQuickSearchPopup(); else document.getElementById("quickSearchWrap").classList.remove("hidden"); }, where === "okienko");
    const write = async (q) => { await page.click(input); await page.keyboard.press("ControlOrMeta+a"); await page.keyboard.press("Backspace"); await page.keyboard.type(q); };
    const press = async (key) => { await page.keyboard.press(key); await page.clock.runFor(300); return at(list); };
    await write("");
    const e1 = await press("ArrowDown");
    ok(`10b. ${where}: ↓ tuż po wyczyszczeniu pola staje na pierwszej pozycji historii`, e1.pos === 0 && e1.text === "≠Beta", e1);
    await write("Alpha");
    const d1 = await press("ArrowDown");
    ok(`10b. ${where}: ↓ tuż po wpisaniu słowa staje na pierwszym wyniku tego słowa`, d1.pos === 0 && d1.n > 2 && /^[A-Z]+[0-9]+Alpha/.test(d1.text), d1);
    const d2 = await press("ArrowDown"), d3 = await press("ArrowDown"), u2 = await press("ArrowUp");
    ok(`10c. ${where}: na liście każde naciśnięcie to jeden wynik (↓ ↓ ↑)`, d2.pos === 1 && d3.pos === 2 && u2.pos === 1, [d2.pos, d3.pos, u2.pos]);
    await press("ArrowUp");
    const back = await press("ArrowUp");
    ok(`10c. ${where}: ↑ z pierwszego wyniku wraca do pola`, back.input, back);
    await write("Alpha");
    await page.clock.runFor(300);
    const slow = await press("ArrowDown");
    ok(`10d. ${where}: ↓ po chwili przerwy też staje na pierwszym wyniku`, slow.pos === 0 && slow.text === d1.text, slow);
    await write("Alpha");
    const up = await press("ArrowUp");
    ok(`10e. ${where}: ↑ z pola staje na ostatnim wyniku`, up.n > 2 && up.pos === up.n - 1, up);
    await page.keyboard.press("Escape");
  }
  await page.clock.resume();
  await page.evaluate(() => { document.getElementById("quickSearchWrap").classList.add("hidden"); });
  await openEmpty();

  // 8. przypnij „Alpha"
  await page.evaluate(() => {
    const rows = [...document.querySelectorAll("#qsLiveResultsPopup .qs-hist-row")];
    rows.find((r) => r.querySelector(".qs-hist-text").textContent === "Alpha").querySelector(".qs-hist-pin").click();
  });
  await sleep(200);
  const h2 = await page.evaluate(() => ({
    groups: [...document.querySelectorAll("#qsLiveResultsPopup .qs-live-group")].map((g) => g.textContent),
    first: document.querySelector("#qsLiveResultsPopup .qs-hist-item")?.textContent,
    stored: JSON.parse(localStorage.getItem("excel-workbench-qs-history") || "{}"),
    stillOpen: !document.getElementById("qsLiveResultsPopup").classList.contains("hidden"),
  }));
  ok("8. ☆ przypina (sekcja Przypięte, zapis w localStorage)", h2.stillOpen && h2.groups.length === 2 && h2.first === "Alpha" && h2.stored.pinned?.[0]?.q === "Alpha", h2);

  // 9. klik we wpis „≠ Beta" → te same wiersze co ręcznie + ≠ przywrócone
  await page.evaluate(() => { filterNegateEl.checked = false; syncQuickSearchModeControls(); });
  await page.evaluate(() => {
    const item = [...document.querySelectorAll("#qsLiveResultsPopup .qs-hist-item")].find((b) => b.textContent === "≠Beta");
    item.click();
  });
  await sleep(400);
  const applied = await page.evaluate(() => ({ n: viewRows.length, q: searchQueryEl.value, neg: filterNegateEl.checked }));
  ok("9. klik we wpis stosuje zapytanie z ≠", applied.n === nNegBeta && applied.q === "Beta" && applied.neg, { applied, nNegBeta });

  // 8b. × usuwa
  await openEmpty();
  await page.evaluate(() => {
    const rows = [...document.querySelectorAll("#qsLiveResultsPopup .qs-hist-row")];
    rows.find((r) => r.querySelector(".qs-hist-text").textContent === "Beta").querySelector(".qs-hist-del").click();
  });
  await sleep(200);
  const h3 = await page.evaluate(() => [...document.querySelectorAll("#qsLiveResultsPopup .qs-hist-item")].map((b) => b.textContent));
  ok("8. × usuwa wpis", !h3.includes("≠Beta") && h3.includes("Alpha"), h3);

  ok("brak błędów w konsoli", errors.length === 0, errors);
  await browser.close();

  console.log(JSON.stringify(report, null, 2));
  if (failures.length) {
    console.log("\n❌ " + failures.length + " błędów:\n ✗ " + failures.join("\n ✗ "));
    process.exit(1);
  }
  console.log("\n✅ undo-history: wszystko OK");
}

run().catch((e) => { console.error(e); process.exit(1); });

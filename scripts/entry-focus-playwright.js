// entry-focus-playwright.js — wpis i zaznaczenie trafiają tam, gdzie patrzy człowiek: skok ⌘/Ctrl+strzałka przy scaleniach, nowe wiersze
// w posortowanym arkuszu, kliknięcie zaraz po filtrze i blokadzie, Cofnij w scaleniu, pasek formuły po Esc.
//   node scripts/entry-focus-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844), WIDTH=320

const pw = require("playwright");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const WIDTH = Number(process.env.WIDTH || 390);
const LABEL = `wpis i zaznaczenie (${ENGINE}${MOBILE ? `, ${WIDTH} px` : ""})`;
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
const MERGES = ["A10:F10", "C14:D17", "E20:F22", "A30:F30"];

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: WIDTH, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const load = async (name, buffer) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
  };
  const sheet = async (name) => {
    await page.evaluate((n) => { sheetSelect.value = n; loadBtn.click(); }, name);
    await page.waitForFunction((n) => currentSheetName === n && document.body.getAttribute("aria-busy") !== "true", name);
    await settled(page);
  };
  await load("scalenia.xlsx", book({ Dane: grid(29, MERGES), Drugi: grid(29, MERGES) }));
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    window.T = {
      pick(ref) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref) => { const x = workbook.Sheets[currentSheetName][ref]; return x?.f ? `=${x.f}` : x?.v ?? null; },
      focus: () => focusedCellState && XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 + currentStartCol }),
      field: () => (activeCellEditor && activeCellEditor.input.isConnected ? activeCellEditor.input.value : null),
      order: () => currentDisplayModel.rows.slice(-3).map((r) => r.rowIndex0 + 1),
    };
  });
  const keys = async (...list) => { for (const k of list) { if (/^((Shift|ControlOrMeta)\+)*(Arrow\w+|Enter|Tab|Escape|F2|z)$/.test(k) && k !== "z") await page.keyboard.press(k); else for (const ch of k) await page.keyboard.press(ch); } };
  const start = (ref) => page.evaluate((r) => T.pick(r), ref);
  const state = (...refs) => page.evaluate((list) => [...list.map((r) => T.v(r)), T.focus(), T.field()], refs);
  const jump = (dir) => `ControlOrMeta+Arrow${dir}`;
  const undo = async () => { await page.evaluate(() => { undoLast(); }); await settled(page); };
  const redo = async () => { await page.evaluate(() => { redoLast(); }); await settled(page); };

  // ── ⌘/Ctrl+strzałka przy scaleniach ──
  // Wyrocznia Excela (2026-12-23, Range.End): D5↓D9, D9↓D11, D10↓D11, A10↓A30, C14↓C18, D16↓D18, B15→E15, C14→E14, D29↑D18. D29↓ i D21→ idą w Excelu
  // na koniec arkusza; u nas brzegiem jest tabela, a tam leży scalenie, więc kursor staje na całym scaleniu.
  for (const [from, dir, want] of [["D5", "Down", "D9"], ["D9", "Down", "D11"], ["A10", "Down", "A30"], ["C14", "Down", "C18"], ["B15", "Right", "E15"], ["C14", "Right", "E14"], ["D29", "Up", "D18"]]) {
    await start(from); await keys(jump(dir));
    ok(`skok ${from} ${dir} jak w Excelu`, await state(), [want, null]);
  }
  await start("D29"); await keys(jump("Down"), "71", "ArrowUp");
  ok("skok w dół na scalony ostatni wiersz: wpis trafia w scalenie, ↑ wraca do kolumny D", await state("A30", "D30"), [71, null, "D29", null]);
  await undo();
  await start("D21"); await keys(jump("Right"), "72", "ArrowLeft");
  ok("skok w bok w środek scalenia: wpis trafia w scalenie, ← wraca do wiersza 21", await state("E20", "F21"), [72, null, "D21", null]);
  await undo();
  await start("D9"); await keys("ArrowDown", jump("Down"));
  ok("skok ze scalenia liczy się z kolumny, z której się weszło (Excel: D10 ↓ D11)", await state(), ["D11", null]);
  await start("D29"); await keys(jump("Down"), jump("Down"), jump("Up"));
  ok("drugi skok na brzegu zostaje na scaleniu, powrót idzie kolumną D", await state(), ["D29", null]);
  await start("D25"); await keys("ControlOrMeta+Shift+ArrowDown");
  ok("skok z Shift dalej rozszerza zaznaczenie", await page.evaluate(() => [T.focus(), selectedCellState.rowKey, selectedCellState.colIndex0]), ["D25", "wide:28", 3]);
  await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
  await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
  await start("A12"); await keys(jump("Down"), "73", "ArrowUp");
  const filtered = await page.evaluate(() => [viewRows.at(-1).rowIndex0 + 1, T.field()]);
  ok("przy filtrze skok staje w widocznej komórce i wpis się zapisuje", [await page.evaluate((r) => T.v(`A${r}`), filtered[0]), filtered[1]], [73, null]);
  await undo();
  await page.evaluate(() => document.getElementById("resetFiltersBtn").click()); await page.waitForFunction(() => viewRows.length === baseRows.length); await settled(page);
  // ── nowe wiersze w posortowanym arkuszu nie zamieniają się miejscami ──
  for (const dir of ["desc", "asc"]) {
    await load("sort.xlsx", book({ Dane: grid(12) }));
    await page.evaluate((d) => { sheetEditUi.setMode("edit"); setPrimarySort("Kat", d); sortRows(); renderActiveTable(); }, dir); await settled(page);
    const last = await page.evaluate(() => currentDisplayModel.rows.at(-1).rowIndex0 + 1);
    await start(`B${last}`); await keys("k", "Enter", dir === "desc" ? "c" : "z", "Enter", dir === "desc" ? "z" : "c", "Enter");
    ok(`sortowanie ${dir}: nowe wiersze stoją w kolejności dodania`, await page.evaluate(() => T.order()), [14, 15, 16]);
    await page.evaluate(() => { renderActiveTable(); }); await settled(page);
    await start("B15"); await keys("Shift+Enter");
    ok(`sortowanie ${dir}: po odświeżeniu Shift+Enter idzie wiersz wyżej`, await state("B14", "B15"), [dir === "desc" ? "c" : "z", dir === "desc" ? "z" : "c", "B14", null]);
    await page.evaluate(() => { rebuildCurrentSheetData(); }); await settled(page);
    ok(`sortowanie ${dir}: kolejność zostaje po przeliczeniu danych`, await page.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1).filter((r) => r > 13)), await page.evaluate(() => currentDisplayModel.rows.some((r) => r.rowIndex0 === 15)) ? [14, 15, 16] : [14, 15]);
    await undo(); await redo();
    ok(`sortowanie ${dir}: Cofnij i Ponów nie zamieniają wierszy`, await page.evaluate(() => currentDisplayModel.rows.map((r) => r.rowIndex0 + 1).filter((r) => r === 14 || r === 15)), [14, 15]);
    await page.evaluate((d) => { setPrimarySort("Kat", d); sortRows(); renderActiveTable(); }, dir); await settled(page);
    ok(`sortowanie ${dir}: ponowne sortowanie układa także nowe wiersze`, await page.evaluate(() => currentDisplayModel.rows.map((r) => T.v(`B${r.rowIndex0 + 1}`)).filter((v) => v === "c" || v === "z")), dir === "desc" ? ["z", "c"] : ["c", "z"]);
  }
  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

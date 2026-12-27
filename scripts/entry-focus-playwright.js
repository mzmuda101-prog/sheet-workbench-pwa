// entry-focus-playwright.js — wpis i zaznaczenie trafiają tam, gdzie patrzy człowiek: skok ⌘/Ctrl+strzałka przy scaleniach, nowe wiersze
// w posortowanym arkuszu, kliknięcie zaraz po filtrze i blokadzie, Cofnij w scaleniu, pasek formuły po Esc.
//   node scripts/entry-focus-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844), WIDTH=320

const pw = require("playwright");
require("./evaluate-reply.cjs");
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
  const goTo = async (ref) => { if (MOBILE) await page.evaluate((r) => { const b = document.getElementById("nameBox"); b.value = r; b.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); }, ref); else { await page.fill("#nameBox", ref); await page.press("#nameBox", "Enter"); } };
  await start("B3"); await goTo("D10"); await keys("74", "ArrowDown");
  ok("pole nazwy, przykryte D10: wpis trafia w scalenie, ↓ idzie kolumną D", await state("A10", "D10"), [74, null, "D11", null]);
  await undo();
  await start("B3"); await goTo("D16"); await keys("75", "ArrowRight");
  ok("pole nazwy, przykryte D16: wpis trafia w scalenie, → idzie wierszem 16", await state("C14", "D16"), [75, null, "E16", null]);
  await undo();
  await start("D25"); await keys("ControlOrMeta+Shift+ArrowDown");
  ok("skok z Shift dalej rozszerza zaznaczenie", await page.evaluate(() => [T.focus(), selectedCellState.rowKey, selectedCellState.colIndex0]), ["D25", "wide:28", 3]);
  await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
  await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
  await start("A12"); await keys(jump("Down"), "73", "ArrowUp");
  const filtered = await page.evaluate(() => [viewRows.at(-1).rowIndex0 + 1, T.field()]);
  ok("przy filtrze skok staje w widocznej komórce i wpis się zapisuje", [await page.evaluate((r) => T.v(`A${r}`), filtered[0]), filtered[1]], [73, null]);
  await undo();
  await page.evaluate(() => document.getElementById("resetFiltersBtn").click()); await page.waitForFunction(() => viewRows.length === baseRows.length); await settled(page);
  // ── Cofnij w scaleniu i zmiana arkusza ──
  await start("D9"); await keys("1", "ArrowDown", "tytul", "ArrowDown"); await undo(); await keys("ArrowDown");
  ok("Cofnij wpisu w scaleniu: ↓ wraca do kolumny D", await state("A10"), [9, "D11", null]);
  await redo(); await keys("2", "ArrowDown");
  ok("Ponów: wpis w scaleniu i ↓ też w kolumnie D", await state("A10", "A11"), [2, 10, "D11", null]);
  await undo(); await undo(); await undo();
  await start("B16"); await keys("ArrowRight", "=1/0", "ArrowRight"); await undo(); await keys("ArrowRight");
  ok("Cofnij formuły z błędem w scaleniu: → wraca do wiersza 16", await state("C14"), [5, "E16", null]);
  await start("A10"); await keys("3", "ArrowDown"); await undo(); await keys("ArrowDown");
  ok("scalenie wybrane wprost: Cofnij nie wymyśla kolumny", await state("A10"), [9, "A11", null]);
  await start("D9"); await keys("ArrowDown"); await sheet("Drugi"); await keys("ArrowDown");
  ok("zmiana arkusza kasuje pamięć kolumny", await state(), ["A11", null]);
  await start("D9"); await keys("ArrowDown", "4", "ArrowDown"); await sheet("Dane"); await undo(); await sheet("Drugi");
  ok("Cofnij z drugiego arkusza wycofuje wpis", await page.evaluate(() => T.v("A10")), 9);
  await start("D9"); await keys("ArrowDown"); await load("drugi-plik.xlsx", book({ Dane: grid(29, MERGES) }));
  await page.evaluate(() => { sheetEditUi.setMode("edit"); if (!focusedCellState) T.pick("A10"); giveGridDomFocus(); }); await keys("ArrowDown");
  ok("drugi plik kasuje pamięć kolumny", await state(), ["A11", null]);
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
    await load("sort.xlsx", book({ Dane: grid(12) }));
    await page.evaluate((d) => { sheetEditUi.setMode("edit"); setPrimarySort("Kat", d); sortRows(); renderActiveTable(); }, dir); await settled(page);
    await start(`B${last}`); await page.evaluate(() => pasteClipboardToSelection({ text: "k\nc\nz" })); await settled(page);
    await undo(); await redo();
    await start("B15"); await keys("Enter", "m", "Enter", "a", "Enter", "y", "Enter");
    ok(`sortowanie ${dir}: wklejenie, Cofnij i Ponów, potem nowe wiersze: kolejność dodania`, await page.evaluate(() => [currentDisplayModel.rows.map((r) => r.rowIndex0 + 1).filter((r) => r > 13 && r < 19), T.v("B16"), T.v("B17"), T.v("B18")]), [[14, 15, 16, 17, 18], "m", "a", "y"]);
  }
  // ── kliknięcie zaraz po filtrze i po blokadzie kolumn ──
  if (!MOBILE) {
    // wciśnięcie i puszczenie w tym samym miejscu ekranu, bez czekania po przewinięciu
    const spot = (rowKey, col) => page.evaluate(([k, c]) => { const b = findCellElement({ rowKey: k, colIndex0: c }).getBoundingClientRect(); return [b.x + 8, b.y + 8]; }, [rowKey, col]);
    const press = async (at) => {
      await page.mouse.move(...at); await page.mouse.down(); await page.mouse.up();
      return page.evaluate(() => focusedCellState && [focusedCellState.rowKey, focusedCellState.colIndex0]);
    };
    const wide = XLSX.utils.aoa_to_sheet([Array.from({ length: 30 }, (_, i) => `K${i}`), ...Array.from({ length: 60 }, (_, r) => Array.from({ length: 30 }, (_, i) => (i === 1 ? "ABC"[r % 3] : r + i)))]);
    await load("klik.xlsx", book({ Dane: wide }));
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
    await page.waitForFunction(() => viewRows.length < baseRows.length && document.querySelector(".flip-ghosts"));
    const range = await page.evaluate(() => { const layer = document.querySelector(".flip-ghosts"); const during = tableWrapEl.scrollHeight; layer.style.display = "none"; const real = tableWrapEl.scrollHeight; layer.style.display = ""; return [during, real]; });
    ok("animacja filtra nie wydłuża przewijanego obszaru", range[0], range[1]);
    const key = await page.evaluate(() => { tableWrapEl.scrollTop = 1e6; const view = tableWrapEl.getBoundingClientRect(); return [...tbodyEl.querySelectorAll("tr[data-row-key]")].filter((tr) => tr.getBoundingClientRect().bottom < view.bottom - 40).at(-1).dataset.rowKey; });
    ok("kliknięcie w trakcie animacji filtra zaznacza wskazaną komórkę", await press(await spot(key, 2)), [key, 2]);
    await page.evaluate(() => { document.getElementById("resetFiltersBtn").click(); for (const e of [freezeHeadersEl, freezeFirstColEl]) { e.checked = true; e.dispatchEvent(new Event("change", { bubbles: true })); } });
    await page.waitForFunction(() => viewRows.length === baseRows.length && tableWrapEl.classList.contains("freeze-first-col")); await settled(page);
    for (const [name, left, typed] of [["w dół", 0, "7"], ["w dół i w bok", 600, "8"]]) {
      await page.evaluate((x) => { setFocusedCell("", -1); document.activeElement?.blur(); tableWrapEl.scrollTo(x, 0); }, left);
      await page.waitForFunction(() => !__freezePane.isActive());
      await page.evaluate(() => new Promise((r) => { tableWrapEl.addEventListener("scroll", () => requestAnimationFrame(r), { once: true }); tableWrapEl.scrollTop = 500; }));
      await page.waitForFunction(() => !__freezePane.isActive());
      const row = await page.evaluate(() => document.elementFromPoint(tableWrapEl.getBoundingClientRect().x + 60, 450).closest("tr").dataset.rowKey);
      const at = await spot(row, 0); // szyba odkleja prawdziwą komórkę, więc miejsce na ekranie mierzymy przed nią
      ok(`blokada, przewinięte ${name}: szyba jak w trakcie przewijania`, await page.evaluate(() => __freezePane.start()), true); // sama zostaje do następnego przewinięcia
      ok(`blokada, przewinięte ${name}: kliknięcie w zablokowaną kolumnę zaznacza ją od razu`, await press(at), [row, 0]);
      await page.keyboard.press(typed); await page.keyboard.press("Enter");
      ok(`blokada, przewinięte ${name}: wpis trafia w klikniętą komórkę`, await page.evaluate((k) => T.v(`A${Number(k.split(":")[1]) + 1}`), row), Number(typed));
      await page.evaluate(() => __freezePane.stop());
    }
  }
  // ── pasek formuły po Esc ──
  await load("esc.xlsx", book({ Dane: grid(12, ["C5:D6"]), Drugi: grid(12) }));
  await page.evaluate(() => sheetEditUi.setMode("edit"));
  const bar = () => page.evaluate(() => new Promise((r) => { setTimeout(() => r(document.getElementById("formulaInput").value), 0); }));
  for (const [name, ref, text, was] of [["liczba", "D8", "107", "5"], ["formuła", "D9", "=C9+", "5"], ["scalona komórka", "C5", "99", "5"]]) {
    await start(ref); await keys(text, "Escape");
    ok(`Esc, ${name}: pasek formuły pokazuje starą wartość`, [await bar(), await page.evaluate((r) => T.v(r), ref)], [was, 5]);
  }
  await start("D8"); await keys("41", "Enter"); await start("D8");
  ok("po zapisie pasek pokazuje nową wartość", await bar(), "41");
  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

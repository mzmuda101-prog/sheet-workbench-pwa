// range-undo-playwright.js — zaznaczenie zakresu i historia wpisów nie giną: przeciąganie i uchwyt na zablokowanej kolumnie zaraz po
// przewinięciu, zakres kończący się na przykrytej części scalenia, Cofnij wpisów sprzed wstawienia lub usunięcia wiersza.
//   node scripts/range-undo-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)

const pw = require("playwright");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `zakres i historia (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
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
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => {
    document.getElementById("heroSplash")?.remove();
    const enc = (row, col) => XLSX.utils.encode_cell({ r: Number(row.split(":")[1]), c: col + currentStartCol });
    window.T = {
      pick(ref) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref, sheet = currentSheetName) => { const x = workbook.Sheets[sheet][ref]; return x?.f ? `=${x.f}` : x?.v ?? null; },
      range: () => [focusedCellState && enc(focusedCellState.rowKey, focusedCellState.colIndex0), selectedCellState && enc(selectedCellState.rowKey, selectedCellState.colIndex0)],
      seen: (r, c) => String(currentDisplayModel.rows.find((x) => x.rowIndex0 === r)?.display[c] ?? ""),
    };
  });
  const load = async (name, sheets) => {
    await page.evaluate(() => { setDirtyState(false); window.__before = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: book(sheets) });
    await page.waitForFunction(() => workbook !== window.__before && currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
  };
  const pick = (ref) => page.evaluate((r) => T.pick(r), ref);
  const range = () => page.evaluate(() => T.range());

  // ── przeciąganie zaczęte na zablokowanej kolumnie, zanim zniknie nakładka z przewijania ──
  if (!MOBILE) {
    const wide = XLSX.utils.aoa_to_sheet([Array.from({ length: 30 }, (_, i) => `K${i}`), ...Array.from({ length: 60 }, (_, r) => Array.from({ length: 30 }, (_, i) => r + i))]);
    await load("blokada.xlsx", { Dane: wide });
    await page.evaluate(() => { for (const e of [freezeHeadersEl, freezeFirstColEl]) { e.checked = true; e.dispatchEvent(new Event("change", { bubbles: true })); } });
    await page.waitForFunction(() => tableWrapEl.classList.contains("freeze-first-col")); await settled(page);
    const spot = (ref) => page.evaluate((r) => { const at = XLSX.utils.decode_cell(r); const b = findCellElement({ rowKey: `wide:${at.r}`, colIndex0: at.c }).getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2]; }, ref);
    const drag = async (from, to) => { await page.mouse.move(...from); await page.mouse.down(); await page.mouse.move(...to, { steps: 6 }); await page.mouse.up(); await settled(page); };
    for (const [name, left] of [["w dół", 0], ["w dół i w bok", 600]]) {
      await page.evaluate((x) => { setFocusedCell("", -1); tableWrapEl.scrollTo(x, 300); }, left);
      await page.waitForFunction(() => tableWrapEl.scrollTop === 300 && !__freezePane.isActive());
      const pane = async () => { await page.evaluate(() => document.activeElement?.blur()); return page.evaluate(() => __freezePane.start()); }; // sama zostaje do następnego przewinięcia
      const [a, b] = [await spot("A16"), await spot("A20")];
      ok(`blokada, przewinięte ${name}: nakładka jak w trakcie przewijania`, await pane(), true);
      await drag(a, b);
      ok(`blokada, przewinięte ${name}: przeciągnięcie zaznacza zakres`, await range(), ["A16", "A20"]);
      await page.waitForTimeout(400);
      await page.mouse.click(...a); await settled(page);
      const handle = await page.evaluate(() => { const h = document.querySelector(".fill-handle:not(.sel-start)").getBoundingClientRect(); return [h.x + h.width / 2, h.y + h.height / 2]; });
      await pane();
      await drag(handle, b);
      ok(`blokada, przewinięte ${name}: uchwyt wypełnia kolumnę`, [await page.evaluate(() => ["A16", "A17", "A20", "A21"].map((r) => T.v(r))), await range()], [[14, 14, 14, 19], ["A16", "A20"]]);
      await page.evaluate(() => { undoLast(); }); await settled(page);
      ok(`blokada, przewinięte ${name}: Cofnij wypełnienia`, await page.evaluate(() => ["A16", "A17", "A20"].map((r) => T.v(r))), [14, 15, 18]);
    }
  }
  // ── zakres na przykrytej części scalenia ──
  await load("scalenia.xlsx", { Dane: grid(29, MERGES) });
  const press = async (...keys) => { for (const k of keys) await page.keyboard.press(k); };
  for (const [from, keys, want] of [
    ["D9", ["Shift+ArrowDown"], ["D9", "D10"]], ["D9", ["Shift+ArrowDown", "Shift+ArrowDown"], ["D9", "D11"]], ["D11", ["Shift+ArrowUp", "Shift+ArrowUp"], ["D11", "D9"]],
    ["B15", ["Shift+ArrowRight", "Shift+ArrowRight"], ["B15", "E15"]], ["E15", ["Shift+ArrowLeft", "Shift+ArrowLeft"], ["E15", "B15"]], ["D13", ["Shift+ArrowDown", "Shift+ArrowDown"], ["D13", "D18"]],
    ["D25", ["ControlOrMeta+Shift+ArrowDown", "ControlOrMeta+Shift+ArrowDown"], ["D25", "D30"]],
  ]) {
    await pick(from); await press(...keys);
    ok(`${from} ${keys.join(", ")}: zakres zostaje`, await range(), want);
    await page.evaluate(() => { renderActiveTable(); }); await settled(page);
    ok(`${from} ${keys.join(", ")}: także po odświeżeniu tabeli`, await range(), want);
  }
  const goTo = (ref) => page.evaluate((r) => { const b = document.getElementById("nameBox"); b.focus(); b.value = r; b.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); }, ref);
  for (const [ref, want] of [["D10:D12", ["A10", "F12"]], ["D12:D10", ["A10", "F12"]], ["D15:E16", ["C14", "E17"]], ["B4:D6", ["B4", "D6"]], ["D9:D10", ["D9", "D10"]]]) {
    await pick("B3"); await goTo(ref);
    ok(`pole nazwy ${ref}: zakres i fokus w tabeli`, [await range(), await page.evaluate(() => document.activeElement?.tagName)], [want, "TD"]);
  }
  await pick("B3"); await goTo("D10:D12"); await press("7", "7", "Enter");
  ok("pole nazwy D10:D12: wpis trafia w scalenie", await page.evaluate(() => [T.v("A10"), T.v("D10"), document.getElementById("nameBox").value.includes("77")]), [77, null, false]);
  // filtr dalej kasuje zakres, którego końca nie widać
  await pick("D9"); await press("Shift+ArrowDown");
  await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); });
  await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
  ok("filtr ukrył koniec zakresu: zakresu nie ma", await page.evaluate(() => getSelectionRectangle()), null);
  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

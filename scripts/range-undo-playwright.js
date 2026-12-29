// range-undo-playwright.js — zaznaczenie zakresu i historia wpisów nie giną: przeciąganie i uchwyt na zablokowanej kolumnie zaraz po
// przewinięciu, zakres kończący się na przykrytej części scalenia, Cofnij wpisów sprzed wstawienia lub usunięcia wiersza.
//   node scripts/range-undo-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     PART=zakres | cofnij-1 | cofnij-2 (jedna część, bez tego wszystkie)

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const PART = process.env.PART || "";
const part = (name) => !PART || PART === name;
const LABEL = `zakres i historia (${ENGINE}${MOBILE ? ", 390 px" : ""}${PART ? `, ${PART}` : ""})`;
const fails = [];
const ok = (name, got, want) => {
  const good = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, PART ? 170000 : 420000).unref();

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
  if (part("zakres") && !MOBILE) {
    const wide = XLSX.utils.aoa_to_sheet([Array.from({ length: 30 }, (_, i) => `K${i}`), ...Array.from({ length: 60 }, (_, r) => Array.from({ length: 30 }, (_, i) => r + i))]);
    await load("blokada.xlsx", { Dane: wide });
    await page.evaluate(() => { for (const e of [freezeHeadersEl, freezeFirstColEl]) { e.checked = true; e.dispatchEvent(new Event("change", { bubbles: true })); } });
    await page.waitForFunction(() => tableWrapEl.classList.contains("freeze-first-col")); await settled(page);
    const spot = (ref) => page.evaluate((r) => { const at = XLSX.utils.decode_cell(r); const b = findCellElement({ rowKey: `wide:${at.r}`, colIndex0: at.c }).getBoundingClientRect(); return [b.x + b.width / 2, b.y + b.height / 2]; }, ref);
    const drag = async (from, to) => { await page.mouse.move(...from); await page.mouse.down(); await page.mouse.move(...to, { steps: 6 }); await page.mouse.up(); await settled(page); };
    for (const [name, left] of [["w dół", 0], ["w dół i w bok", 600]]) {
      // Nakładkę włącza dopiero zdarzenie „scroll”, klatkę po scrollTo. Pod nią prawdziwe komórki odjeżdżają w bok,
      // więc miejsca mierzymy po tym zdarzeniu i po zniknięciu nakładki (inaczej mysz trafiała 600 px w lewo, poza ekran).
      await page.evaluate((x) => new Promise((done) => {
        setFocusedCell("", -1);
        tableWrapEl.addEventListener("scroll", done, { once: true });
        tableWrapEl.scrollTo(x, 300);
      }), left);
      await page.waitForFunction((x) => tableWrapEl.scrollTop === 300 && tableWrapEl.scrollLeft === x && !__freezePane.isActive(), left);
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
  if (part("zakres")) {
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
  }
  // ── Cofnij i Ponów wpisów sprzed wstawienia i usunięcia wiersza ──
  const idle = async () => { await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy() && currentDisplayModel); await settled(page); };
  const cells = () => page.evaluate(() => Object.fromEntries(workbook.SheetNames.map((n) => [n, Object.fromEntries(Object.entries(workbook.Sheets[n]).filter(([k, c]) => k[0] !== "!" && c.v != null && c.v !== "").map(([k, c]) => [k, c.f ? `=${c.f}|${c.v}` : c.v]).sort())])));
  // to, co trafiłoby do zapisanego pliku
  const saved = async () => {
    const wb = XLSX.read(Buffer.from(await page.evaluate(async () => { const u8 = await swbSheetOpsUi.currentBytes(); let out = ""; for (let i = 0; i < u8.length; i += 8192) out += String.fromCharCode(...u8.subarray(i, i + 8192)); return btoa(out); }), "base64"));
    return Object.fromEntries(wb.SheetNames.map((n) => [n, Object.fromEntries(Object.entries(wb.Sheets[n]).filter(([k, c]) => k[0] !== "!" && c.v != null && c.v !== "").map(([k, c]) => [k, c.f ? `=${c.f}|${c.v}` : c.v]).sort())]));
  };
  const diff = (a, b) => Object.fromEntries(Object.keys({ ...a, ...b }).flatMap((n) => Object.keys({ ...a[n], ...b[n] }).filter((k) => a[n]?.[k] !== b[n]?.[k]).map((k) => [`${n}!${k}`, [a[n]?.[k] ?? null, b[n]?.[k] ?? null]])));
  const undo = async () => { await page.evaluate(() => { undoLast(); }); await idle(); };
  const redo = async () => { await page.evaluate(() => { redoLast(); }); await idle(); };
  const type = async (ref, text) => { await pick(ref); await page.keyboard.type(text); await page.keyboard.press("Enter"); await idle(); };
  const row = async (kind, ref, side) => { await pick(ref); await page.evaluate(([k, s]) => swbRowOpsUi.run(k, "row", s), [kind, side]); await idle(); };
  const sheet = async (name) => { await page.evaluate((n) => { sheetSelect.value = n; loadBtn.click(); }, name); await page.waitForFunction((n) => currentSheetName === n, name); await idle(); };
  const sort = async () => { await page.evaluate(() => { setPrimarySort("Kat", "desc"); sortRows(); renderActiveTable(); }); await settled(page); };
  const filter = async () => { await page.evaluate(() => { searchQueryEl.value = "B"; document.getElementById("applyFilterBtn").click(); }); await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page); };
  // Kroki po kolei; potem Cofnij do początku i Ponów do końca: po każdym ruchu arkusze mają być takie jak wtedy, a na obu końcach także plik.
  const story = async (name, sheets, steps) => {
    await load("historia.xlsx", sheets);
    const states = [await cells()];
    const depth = [0];
    for (const step of steps) { await step(); states.push(await cells()); depth.push(await page.evaluate(() => undoStack.filter((s) => s.workbook === workbook).length)); }
    const file = await saved();
    const wrong = [];
    const walk = async (to, move) => {
      for (let guard = 0; guard < 30 && (await page.evaluate(() => undoStack.filter((s) => s.workbook === workbook).length)) !== depth[to]; guard++) await move();
      const d = diff(states[to], await cells());
      if (Object.keys(d).length) wrong.push([to, d]);
    };
    for (let i = steps.length - 1; i >= 0; i--) await walk(i, undo);
    ok(`${name}: Cofnij oddaje każdy wcześniejszy stan`, wrong.splice(0), []);
    ok(`${name}: po cofnięciu wszystkiego plik jest jak na początku`, diff(states[0], await saved()), {});
    ok(`${name}: po cofnięciu wszystkiego nic nie czeka na zapis`, await page.evaluate(() => Object.values(pendingEdits).flatMap((x) => Object.keys(x))), []);
    for (let i = 1; i <= steps.length; i++) await walk(i, redo);
    ok(`${name}: Ponów oddaje każdy późniejszy stan`, wrong, []);
    ok(`${name}: po Ponów plik jest jak przed cofaniem`, diff(file, await saved()), {});
  };
  const two = () => { const a = grid(29, MERGES); a.G2 = { t: "n", f: "SUM(C2:C9)", v: 40 }; a["!ref"] = "A1:G30"; return { Dane: a, Drugi: grid(12) }; };
  if (part("cofnij-1")) await story("wstawienie", two(), [() => type("C5", "100"), () => row("ins", "B4", "before"), () => type("C4", "300"), () => type("C6", "400")]);
  if (part("cofnij-1")) await story("usunięcie wiersza z wpisem", two(), [() => type("C5", "101"), () => type("C6", "tekst"), () => row("del", "B5"), () => type("C5", "301"), () => row("ins", "B2", "after"), () => type("B3", "nowe")]);
  if (part("cofnij-1")) await story("scalenia", two(), [() => type("C14", "77"), () => row("ins", "B15", "before"), () => type("C14", "78"), () => row("del", "B12"), () => type("E20", "79")]);
  if (part("cofnij-2")) await story("sortowanie", { Dane: grid(12) }, [() => type("C5", "11"), sort, () => type("C7", "12"), () => row("ins", "B9", "before"), () => type("C3", "13"), () => row("del", "B3"), () => type("C6", "14")]);
  if (part("cofnij-2")) await story("filtr", { Dane: grid(12) }, [() => type("C3", "21"), filter, () => type("C6", "22"), () => row("del", "B9"), () => type("C3", "23")]);
  if (part("cofnij-2")) await story("drugi arkusz", two(), [() => type("C5", "31"), () => sheet("Drugi"), () => type("C4", "32"), () => row("ins", "B3", "before"), () => sheet("Dane"), () => type("C6", "33"), () => row("del", "B8")]);
  if (part("cofnij-2")) await story("nowy wiersz pod danymi", { Dane: grid(12) }, [() => type("C13", "41"), () => type("C14", "42"), () => row("ins", "B5", "before"), () => type("C16", "43"), () => row("del", "B14")]);
  if (part("cofnij-1")) {
    // cofnięty wpis widać w jego wierszu, a kursor tam wraca
    await load("wiersz.xlsx", { Dane: grid(12) });
    await sort(); await type("C5", "55"); await row("ins", "B4", "before"); await undo();
    ok("po Cofnij wstawienia wpis stoi w swoim wierszu", await page.evaluate(() => [T.seen(4, 2), T.seen(5, 2)]), ["55", "5"]);
    await undo();
    ok("Cofnij wpisu: ten sam wiersz, kursor na nim", [await page.evaluate(() => [T.seen(4, 2), T.v("C5")]), await range()], [["5", 5], ["C5", null]]);
    // dodanie arkusza dalej zaczyna historię od nowa
    await type("C5", "56"); await page.evaluate(() => swbSheetOpsUi.addSheet()); await idle();
    ok("nowy arkusz: historia od nowa", await page.evaluate(() => undoStack.length), 0);
  }
  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

// arrow-entry-playwright.js — strzałka zaraz po wpisaniu nowej treści zapisuje ją i przechodzi do sąsiedniej komórki, jak w Excelu.
//   node scripts/arrow-entry-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
// Excel ma dwa tryby: Wprowadź (zaczęte pisaniem na komórce) i Edycja (F2, dwuklik, pasek formuły). W drugim strzałki ruszają kursorem.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const XLSX = require("../lib/xlsx.full.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `strzałki po wpisie (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const LAST = 41; // ostatni wiersz danych
const fails = [];
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const ok = (name, got, want) => {
  const good = same(got, want);
  console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}, ma być: ${JSON.stringify(want)}`}`);
  if (!good) fails.push(name);
};
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// Kat = kolumna słownikowa (podpowiedzi z kolumny), Lista = lista z reguły pliku, C20:D22 scalone, wiersz 30 i kolumna E ukryte w pliku
function fixture() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga", "Ukryta", "Lista"], ...Array.from({ length: LAST - 1 }, (_, i) => [i + 1, ["Wół", "Wołowina", "Cielę"][i % 3], 5, 5, 5, "Tak"])]);
  for (const ref of ["D20", "C21", "D21", "C22", "D22"]) delete ws[ref];
  ws["!merges"] = [XLSX.utils.decode_range("C20:D22")];
  ws["!rows"] = []; ws["!rows"][29] = { hidden: true };
  ws["!cols"] = [{}, {}, {}, {}, { hidden: true }, {}];
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
}

// Drugi arkusz: tytuły sekcji A10:F10 i dwa pod rząd A20:F20, A21:F21; kategorie C14:C17 i dwie obok siebie C25:C28, D25:D28;
// scalenie B41:B600 (powyżej 500 wierszy tabela go nie pokazuje w całości) i szersze niż dane F31:H31
function merged() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Nr", "Kat", "Kwota", "Druga", "E", "F"], ...Array.from({ length: LAST - 1 }, (_, i) => [i + 1, "x", 5, 5, 5, 5])]);
  ws["!merges"] = ["A10:F10", "A20:F20", "A21:F21", "C14:C17", "C25:C28", "D25:D28", "B41:B600", "F31:H31"].map((x) => XLSX.utils.decode_range(x));
  for (const m of ws["!merges"]) for (let r = m.s.r; r <= Math.min(m.e.r, LAST); r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) delete ws[XLSX.utils.encode_cell({ r, c })];
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  return Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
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
  await load("strzalki.xlsx", fixture());
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    window.T = {
      pick(ref) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r)), c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref) => workbook.Sheets.Dane[ref]?.v ?? null,
      f: (ref) => workbook.Sheets.Dane[ref]?.f ?? null,
      focus: () => focusedCellState && XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 + currentStartCol }),
      field: () => (activeCellEditor && activeCellEditor.input.isConnected ? activeCellEditor.input.value : null),
      caret: () => activeCellEditor?.input.selectionStart ?? null,
    };
  });
  const keys = async (...list) => { for (const k of list) { if (/^((Shift\+)?(Arrow\w+|Enter|Tab)|Escape|Backspace|F2|ControlOrMeta\+a)$/.test(k)) await page.keyboard.press(k); else for (const ch of k) await (ch < "\x7f" ? page.keyboard.press(ch) : page.keyboard.insertText(ch)); } };
  const start = (ref) => page.evaluate((r) => T.pick(r), ref);
  const state = (...refs) => page.evaluate((list) => [...list.map((r) => T.v(r)), T.focus(), T.field()], refs);

  // ── cztery strzałki ──
  await start("C5"); await keys("10", "ArrowDown", "20", "ArrowRight", "30", "ArrowUp", "40", "ArrowLeft");
  ok("10 ↓ 20 → 30 ↑ 40 ←: każda liczba w swojej komórce", await state("C5", "C6", "D6", "D5"), [10, 20, 30, 40, "C5", null]);
  await start("C8"); await keys("11", "Tab", "12", "ArrowDown");
  ok("strzałka w dół po Tab idzie prosto w dół (do początku serii wraca tylko Enter)", await state("C8", "D8"), [11, 12, "D9", null]);
  await page.evaluate(() => { undoLast(); });
  ok("wpis zakończony strzałką to jeden krok Cofnij", (await state("C8", "D8")).slice(0, 2), [11, 5]);
  await start("C9"); await keys("7", "Backspace", "ArrowDown");
  ok("wpis skasowany do pusta i strzałka czyści komórkę", await state("C9"), [null, "C10", null]);

  // ── poprawianie: strzałki ruszają kursorem ──
  await start("C11"); await keys("107", "F2", "ArrowLeft", "3");
  ok("F2 w trakcie wpisywania: strzałka rusza kursorem", await state("C11"), [5, "C11", "1037"]);
  await keys("ArrowDown", "ArrowUp");
  ok("po F2 także ↓ i ↑ zostają w polu", await state("C11"), [5, "C11", "1037"]);
  await keys("Enter");
  await start("C12"); await keys("F2");
  await page.waitForFunction(() => T.caret() === 1); // kursor na koniec wchodzi po chwili
  await keys("7", "ArrowLeft", "6");
  ok("F2 na komórce z treścią", await state("C12"), [5, "C12", "567"]);
  await keys("Escape");
  const cell = page.locator('#dataTable tr[data-row-key="wide:12"] > td[data-col-index="2"]');
  await cell.scrollIntoViewIfNeeded();
  await cell.dblclick();
  await page.waitForFunction(() => T.field() === "5");
  await keys("ArrowRight", "7", "ArrowLeft", "6");
  ok("dwuklik: strzałka rusza kursorem", await state("C13"), [5, "C13", "567"]);
  await keys("Escape");
  await start("C14"); await keys("107");
  await page.locator("input.cell-editor").click();
  await keys("ArrowRight", "ArrowRight", "ArrowRight", "ArrowLeft", "3");
  ok("kliknięcie w pole w trakcie wpisywania przełącza na poprawianie", await state("C14"), [5, "C14", "1037"]);
  await keys("Escape");
  await start("C15"); if (MOBILE) await keys("F2"); // na telefonie pasek formuły widać dopiero przy edycji
  await page.click("#formulaInput"); await keys("ControlOrMeta+a", "107", "ArrowLeft", "3");
  ok("pasek formuły: strzałka rusza kursorem", await page.evaluate(() => [document.getElementById("formulaInput").value, T.v("C15"), document.activeElement.id]), ["1037", 5, "formulaInput"]);
  await keys("Enter");

  // ── formuły ──
  await start("D16"); await keys("=C16+1", "ArrowDown");
  ok("gotowa formuła: strzałka zapisuje i przechodzi", [await page.evaluate(() => T.f("D16")), ...await state()], ["C16+1", "D17", null]);
  await start("D17"); await keys("=C17+", "ArrowDown");
  ok("formuła urwana na operatorze: strzałka jej nie zatwierdza", await state("D17"), [5, "D17", "=C17+"]);
  await keys("1", "ArrowDown");
  ok("…a dokończoną już tak", [await page.evaluate(() => T.f("D17")), ...await state()], ["C17+1", "D18", null]);
  await start("A17"); await keys("=50%", "ArrowDown");
  ok("procent na końcu to gotowa formuła", [await page.evaluate(() => T.f("A17")), ...await state()], ["50%", "A18", null]);
  await start("D18"); await keys("=ŚRED");
  await page.waitForFunction(() => document.querySelectorAll(".fx-suggest:not([hidden]) .fx-suggest-item").length > 1);
  const picked = () => page.evaluate(() => [...document.querySelectorAll(".fx-suggest-item")].findIndex((b) => b.getAttribute("aria-selected") === "true"));
  const list = [await picked()];
  await keys("ArrowDown"); list.push(await picked()); await keys("ArrowUp"); list.push(await picked()); await keys("ArrowDown");
  const name = await page.evaluate(() => document.querySelector('.fx-suggest-item[aria-selected="true"] .fx-suggest-name').textContent);
  await keys("Enter");
  ok("lista funkcji: ↓ i ↑ wybierają podpowiedź, Enter ją wstawia", [list, ...await state("D18")], [[0, 1, 0], 5, "D18", `=${name}(`]);
  await keys("Escape", "Escape");
  await start("D18"); await keys("=ŚRED", "ArrowLeft");
  ok("lista funkcji otwarta: ← rusza kursorem", [await page.evaluate(() => T.caret()), ...await state("D18")], [4, 5, "D18", "=ŚRED"]);
  await keys("Escape", "Escape");
  await start("D18"); await keys("=");
  const to = page.locator('#dataTable tr[data-row-key="wide:16"] > td[data-col-index="2"]');
  if (MOBILE) await to.tap(); else await to.click();
  await page.waitForFunction(() => T.field() === "=C17" && document.activeElement === activeCellEditor.input);
  await keys("ArrowDown");
  ok("adres wskazany kliknięciem: strzałka nie kończy formuły", await state("D18"), [5, "D18", "=C17"]);
  await keys("+1", "ArrowDown");
  ok("…a po dopisaniu reszty zapisuje", [await page.evaluate(() => T.f("D18")), ...await state()], ["C17+1", "D19", null]);

  // ── podpowiedzi z kolumny i lista z pliku ──
  await start("B24"); await keys("Wo"); await page.waitForSelector(".cell-suggest:not(.hidden)");
  await keys("ArrowDown", "Wo", "F2", "ArrowDown", "Enter");
  ok("podpowiedzi z kolumny nie zatrzymują strzałki; po F2 wybiera się z nich strzałką", (await state("B24", "B25")).slice(0, 2), ["Wo", "Wołowina"]);
  await page.evaluate(() => { // reguła listy jak z pliku, na kolumnie „Lista”
    const file = getCellDataValidation;
    window.__fileRule = file; window.getCellDataValidation = (sheet, r, c) => (c === 5 ? { values: ["Tak", "Nie", "Nie wiem"], mode: "stop", allowBlank: true } : file(sheet, r, c));
  });
  await start("F5"); await keys("Nie"); await page.waitForSelector(".cell-suggest:not(.hidden)");
  await keys("ArrowDown", "ArrowDown", "Enter");
  ok("lista z pliku: ↓ wybiera z niej pozycję", await page.evaluate(() => T.v("F5")), "Nie wiem");

  // ── krawędzie arkusza ──
  await start("A2"); await keys("71", "ArrowLeft");
  ok("lewa krawędź: wpis zapisany, komórka zostaje", await state("A2"), [71, "A2", null]);
  await start("C2"); await keys("72", "ArrowUp");
  ok("pierwszy wiersz danych: wpis zapisany", await state("C2"), [72, "C2", null]);
  await start(`C${LAST}`); await keys("73", "ArrowDown", "74", "ArrowDown", "75", "ArrowUp");
  ok("ostatni wiersz: ↓ otwiera nowy, a następna liczba nie nadpisuje poprzedniej", await state(`C${LAST}`, `C${LAST + 1}`, `C${LAST + 2}`), [73, 74, 75, `C${LAST + 1}`, null]);
  await start("F10"); await keys("Nie", "ArrowRight", "76", "ArrowLeft");
  ok("ostatnia kolumna: → otwiera następną", await state("F10", "G10"), ["Nie", 76, "F10", null]);

  // ── scalone i ukryte ──
  await start("C20"); await keys("81", "ArrowDown", "82", "ArrowUp");
  ok("scalone C20:D22: ↓ wychodzi pod scalenie, ↑ wraca na nie", await state("C20", "C21", "C23"), [81, null, 82, "C20", null]);
  await keys("83", "ArrowRight", "84", "ArrowLeft");
  ok("scalone: → wychodzi za scalenie, ← wraca", await state("C20", "D20", "E20"), [83, null, 84, "C20", null]);
  await start("E21"); await keys("85", "ArrowLeft", "86", "Enter", "87", "Enter");
  ok("scalone: wejście z boku w środek i Enter", await state("E21", "C20", "D21", "C23"), [85, 86, null, 87, "C24", null]);
  await start("D28"); await keys("91", "ArrowDown", "92", "ArrowDown", "93", "ArrowRight", "94", "ArrowRight");
  ok("wiersz i kolumna ukryte w pliku: aplikacja je pokazuje, więc wpis trafia w widoczną komórkę", await state("D28", "D29", "D30", "E30"), [91, 92, 93, 94, "F30", null]);
  await page.evaluate(() => { searchQueryEl.value = "Cielę"; document.getElementById("applyFilterBtn").click(); });
  await page.waitForFunction(() => viewRows.length < baseRows.length); await settled(page);
  await start("C4"); await keys("95", "ArrowDown", "96", "ArrowDown");
  ok("wiersze ukryte filtrem: strzałka je omija", await state("C4", "C5", "C6", "C7"), [95, 10, 20, 96, "C10", null]);

  // ── składanie znaków (IME) — tylko Chromium pozwala je zagrać z zewnątrz ──
  if (ENGINE === "chromium") {
    const cdp = await page.context().newCDPSession(page);
    await start("B4"); await keys("a");
    await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
    await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", key: "ArrowDown", code: "ArrowDown", windowsVirtualKeyCode: 229 });
    const mid = await state("B4");
    await cdp.send("Input.insertText", { text: "日本" });
    await keys("ArrowDown");
    ok("IME: strzałka w trakcie składania wybiera znak, dopiero następna kończy wpis", [mid, await state("B4")], [["Cielę", "B4", "aにほん"], ["a日本", "B7", null]]);
  } else { // Safari oznacza klawisze składania kodem 229
    await start("B4"); await keys("a");
    await page.evaluate(() => activeCellEditor.input.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", keyCode: 229, bubbles: true, cancelable: true })));
    ok("IME: strzałka składania znaków nie kończy wpisu", await state("B4"), ["Cielę", "B4", "a"]);
    await keys("Escape");
  }

  // ── filtr i wiersz sumy: gdy kursor nie ma dokąd iść, aplikacja to mówi ──
  const said = (key) => page.evaluate((k) => { const hit = [...document.querySelectorAll(".toast")].some((x) => x.textContent.includes(t(k))); document.querySelectorAll(".toast").forEach((x) => x.remove()); return hit; }, key);
  const lastShown = await page.evaluate(() => viewRows.at(-1).rowIndex0 + 1);
  await said("addRowFiltered");
  for (const key of ["ArrowDown", "Enter"]) {
    await start(`C${lastShown}`); await keys("41", key);
    ok(`filtr, ostatni widoczny wiersz, ${key}: wpis zapisany i komunikat, bez nowego wiersza`, [await said("addRowFiltered"), ...await state(`C${lastShown}`), await page.evaluate((r) => viewRows.at(-1).rowIndex0 + 1 === r, lastShown)], [true, 41, `C${lastShown}`, null, true]);
  }
  await start(`C${lastShown}`); await keys("Enter");
  ok("sam Enter bez wpisu nie pokazuje komunikatu", await said("addRowFiltered"), false);

  await page.evaluate(() => { window.getCellDataValidation = window.__fileRule; });

  // ── drugi plik: przejście przez scalenia ──
  await page.evaluate(() => { document.getElementById("resetFiltersBtn").click(); });
  await load("scalenia.xlsx", merged());
  const walk = async (name, from, list, want) => { await start(from); await keys(...list); const got = await state(...Object.keys(want.v)); ok(name, got, [...Object.values(want.v), want.at, null]); };
  await walk("przez tytuł sekcji, Enter: wraca do kolumny D", "D9", ["10", "Enter", "Enter", "20", "Enter"], { v: { D9: 10, D11: 20, A11: 10 }, at: "D12" });
  await walk("przez tytuł sekcji, strzałki", "E9", ["10", "ArrowDown", "ArrowDown", "30", "ArrowUp", "ArrowUp"], { v: { E9: 10, E11: 30, A11: 10 }, at: "E9" });
  await walk("przez scaloną kategorię, Tab: wraca do wiersza 16", "B16", ["x", "Tab", "Tab", "77", "ArrowDown"], { v: { B16: "x", D16: 77, D14: 5 }, at: "D17" });
  await walk("przez scaloną kategorię w lewo", "D16", ["ArrowLeft", "ArrowLeft", "88", "ArrowDown"], { v: { B16: 88, B14: "x" }, at: "B17" });
  await walk("dwa tytuły pod rząd", "D19", ["ArrowDown", "ArrowDown", "ArrowDown", "22", "ArrowDown"], { v: { D22: 22, A22: 21 }, at: "D23" });
  await walk("dwie kategorie obok siebie", "E27", ["ArrowLeft", "ArrowLeft", "ArrowLeft", "27", "ArrowDown"], { v: { B27: 27, B25: "x" }, at: "B28" });
  await walk("wpis w samo scalenie nie gubi kolumny", "D9", ["ArrowDown", "tytul", "ArrowDown", "11", "ArrowDown"], { v: { A10: "tytul", D11: 11, A11: 10 }, at: "D12" });
  await walk("seria Tab przez scalenie, Enter wraca na jej początek wiersz niżej", "B16", ["1", "Tab", "2", "Enter"], { v: { B16: 1, C14: 2 }, at: "B17" });
  await start("D9"); await keys("ArrowDown");
  const title = page.locator('#dataTable tr[data-row-key="wide:9"] > td[data-col-index="0"]');
  await title.scrollIntoViewIfNeeded(); if (MOBILE) await start("A10"); else await title.click();
  await keys("ArrowDown");
  ok("wybór scalenia od nowa kasuje pamięć kolumny", await state(), ["A11", null]);
  await start("D9"); await keys("ArrowDown"); await start("F12"); await start("A10"); await keys("ArrowDown");
  ok("wybór innej komórki kasuje pamięć kolumny", await state(), ["A11", null]);
  await start("A10"); await keys("ArrowLeft", "ArrowDown");
  ok("brzeg arkusza w scaleniu zostaje w miejscu", await state(), ["A11", null]);
  await page.evaluate(() => { T.pick("C14"); setSelectionKind("row"); });
  await keys("ArrowDown"); const rowSteps = [await page.evaluate(() => T.focus())]; await keys("ArrowDown"); rowSteps.push(await page.evaluate(() => T.focus()));
  ok("zaznaczony cały wiersz idzie po jednym wierszu", rowSteps, ["C15", "C16"]);
  await page.evaluate(() => setSelectionKind("cell"));
  await walk("scalenie w ostatniej kolumnie: → otwiera kolumnę za nim", "F31", ["61", "ArrowRight", "62", "ArrowLeft"], { v: { F31: 61, G31: null, I31: 62 }, at: "F31" });
  await walk(`scalenie o 560 wierszy dłuższe niż dane: ↓ nie otwiera przykrytego wiersza`, `B${LAST}`, ["51", "ArrowDown", "52", "ArrowDown"], { v: { B41: 52, B42: null }, at: "B41" });

  // ── puste pole otwarte przez aplikację to nowy wpis ──
  const opened = () => page.waitForFunction(() => T.field() === "" && document.activeElement === activeCellEditor.input);
  await load("strzalki.xlsx", fixture());
  await page.evaluate(() => { tableWrapEl.scrollTop = tableWrapEl.scrollHeight; }); await settled(page);
  await page.locator('.ghost-body tr:first-child td[data-ghost-col="0"]').click(); await opened();
  await keys("10", "ArrowDown", "20", "ArrowDown");
  ok("pusty wiersz pod danymi: 10 ↓ 20 w dwóch komórkach", await state(`A${LAST + 1}`, `A${LAST + 2}`), [10, 20, `A${LAST + 3}`, null]);
  await page.locator("#addRowBtn").dispatchEvent("click"); await opened(); // na telefonie przycisk jest ukryty
  await keys("11", "ArrowDown", "21", "ArrowDown");
  ok("„Dodaj wiersz”: 11 ↓ 21 w dwóch komórkach", await state(`A${LAST + 3}`, `A${LAST + 4}`), [11, 21, `A${LAST + 5}`, null]);
  await page.evaluate(() => { for (const r of ["C5", "C6", "C7", "C8"]) { const row = getRowByKey(`wide:${parseInt(r.slice(1)) - 1}`); delete workbook.Sheets.Dane[r]; row.values[2] = null; row.display[2] = ""; } renderActiveTable(); });
  await start("C4"); await keys("1", "Shift+ArrowDown"); await opened(); await keys("2", "ArrowDown", "3", "ArrowDown");
  ok("Shift+strzałka na pustą komórkę: 2 ↓ 3 w dwóch komórkach", await state("C4", "C5", "C6"), [1, 2, 3, "C7", null]);
  await keys("F2"); await opened(); await keys("12", "ArrowLeft", "0");
  ok("F2 na pustej komórce to dalej poprawianie", await state("C7"), [null, "C7", "102"]);
  await keys("Escape");
  await start("C9"); await keys("1", "Shift+ArrowUp"); await opened(); await keys("Escape");
  await page.locator('#dataTable tr[data-row-key="wide:6"] > td[data-col-index="2"]').dblclick(); await opened(); await keys("12", "ArrowLeft", "0");
  ok("dwuklik na pustej komórce to dalej poprawianie", await state("C7"), [null, "C7", "102"]);
  await keys("Escape");
  await page.evaluate(() => { tableWrapEl.scrollLeft = tableWrapEl.scrollWidth; tableWrapEl.scrollTop = 0; }); await settled(page);
  const edge = await page.evaluate(() => { const th = document.querySelector("#dataTable thead th.ghost-col-cell").getBoundingClientRect(), tr = document.querySelector('#dataTable tr[data-row-key="wide:3"]').getBoundingClientRect(); return [th.x + 20, tr.y + tr.height / 2]; });
  if (MOBILE) await page.evaluate(() => { swbRowGrow.addColumn({ rowKey: "wide:3" }); }); else await page.mouse.click(...edge);
  await page.waitForFunction(() => document.activeElement?.closest(".app-dialog")?.querySelector("input") === document.activeElement); await page.keyboard.press("Enter"); await opened();
  await keys("31", "ArrowDown", "32", "ArrowDown");
  ok("pusta kolumna z prawej: 31 ↓ 32 w dwóch komórkach", await state("G4", "G5"), [31, 32, "G6", null]);

  // ── sama nazwa funkcji to nie gotowa formuła ──
  const kept = [];
  for (const [text, ...rest] of [["=SUM", "Escape"], ["=SUMA", "Escape"], ["=ŚRED", "ArrowLeft", "ArrowRight"], ["=C4+SUM", "Escape"]]) {
    await start("D7"); await keys(text, ...rest, "ArrowDown"); kept.push(await page.evaluate(() => [T.field(), T.f("D7")]));
    await keys("Escape", "Escape");
  }
  ok("sama nazwa funkcji: strzałka jej nie zapisuje", kept, [["=SUM", null], ["=SUMA", null], ["=ŚRED", null], ["=C4+SUM", null]]);
  await start("D7"); await keys("=PRAWDA", "Escape", "ArrowDown");
  ok("PRAWDA to gotowa treść", await state(), ["D8", null]);

  // ── tabela zakończona wierszem sumy ──
  await load("scalenia.xlsx", merged());
  await page.evaluate((last) => { currentTables = { t: { ref: `A1:F${last}`, sheetName: "Dane", headerRows: 1, totalsRows: 1, displayName: "t", columns: [] } }; }, LAST);
  for (const key of ["ArrowDown", "Enter"]) {
    await said("addRowTotalsTable"); await start(`D${LAST}`); await keys("9", key);
    ok(`wiersz sumy na końcu tabeli, ${key}: komunikat`, [await said("addRowTotalsTable"), ...await state(`D${LAST}`)], [true, 9, `D${LAST}`, null]);
  }

  // ── nad nagłówkiem: scalenie, które wychodzi w dane, jest rysowane jako osobne komórki ──
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Raport", "maj"], ["Nr", "Kat", "Kwota"], ...Array.from({ length: 20 }, (_, i) => [i + 1, "x", 5])]);
  ws["!merges"] = [XLSX.utils.decode_range("A1:B3")];
  XLSX.utils.book_append_sheet(wb, ws, "Dane");
  await load("nad.xlsx", Buffer.from(XLSX.write(wb, { type: "buffer", bookType: "xlsx" })));
  await page.evaluate(() => { headerRowEl.value = "2"; autoHeaderRowEl.checked = false; loadBtn.click(); });
  await page.waitForFunction(() => currentHeaderRow === 2 && document.querySelector("tr.pre-row")); await settled(page);
  const pre = [await page.evaluate(() => [currentHeaderRow, document.querySelectorAll("tr.pre-row td.pre-cell").length])];
  const key = () => page.evaluate(() => [focusedCellState.rowKey, focusedCellState.colIndex0]);
  await page.evaluate(() => { setSelectionKind("cell"); setFocusedCell("pre:0", 0, { scroll: true }); giveGridDomFocus(); });
  await keys("ArrowRight"); pre.push(await key()); await keys("ArrowLeft", "ArrowDown"); pre.push(await key());
  ok("scalenie wychodzące spod nagłówka nie zmienia kroku strzałki", pre, [[2, 3], ["pre:0", 1], ["wide:2", 0]]);

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

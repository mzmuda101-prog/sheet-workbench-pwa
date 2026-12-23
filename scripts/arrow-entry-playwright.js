// arrow-entry-playwright.js — strzałka zaraz po wpisaniu nowej treści zapisuje ją i przechodzi do sąsiedniej komórki, jak w Excelu.
//   node scripts/arrow-entry-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
// Excel ma dwa tryby: Wprowadź (zaczęte pisaniem na komórce) i Edycja (F2, dwuklik, pasek formuły). W drugim strzałki ruszają kursorem.

const pw = require("playwright");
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
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 120000).unref();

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

(async () => {
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) })).newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", { name: "strzalki.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: fixture() });
  await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th"));
  await settled(page);
  await page.evaluate(() => {
    sheetEditUi.setMode("edit");
    window.T = {
      pick(ref) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        setSelectionKind("cell", { repaint: false }); setFocusedCell(`wide:${r}`, c - currentStartCol, { scroll: true }); giveGridDomFocus();
      },
      v: (ref) => workbook.Sheets.Dane[ref]?.v ?? null,
      f: (ref) => workbook.Sheets.Dane[ref]?.f ?? null,
      focus: () => focusedCellState && XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 + currentStartCol }),
      field: () => (activeCellEditor && activeCellEditor.input.isConnected ? activeCellEditor.input.value : null),
      caret: () => activeCellEditor?.input.selectionStart ?? null,
    };
  });
  const keys = async (...list) => { for (const k of list) { if (/^(Arrow\w+|Enter|Tab|Escape|Backspace|F2|ControlOrMeta\+a)$/.test(k)) await page.keyboard.press(k); else for (const ch of k) await (ch < "\x7f" ? page.keyboard.press(ch) : page.keyboard.insertText(ch)); } };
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
    window.getCellDataValidation = (sheet, r, c) => (c === 5 ? { values: ["Tak", "Nie", "Nie wiem"], mode: "stop", allowBlank: true } : file(sheet, r, c));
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

  ok("bez błędów strony", errors, []);
  await browser.close();
  console.log(fails.length ? `✗ ${LABEL}: ${fails.length} błędów` : `${LABEL}: wszystko w porządku`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack || e}`); process.exit(1); });

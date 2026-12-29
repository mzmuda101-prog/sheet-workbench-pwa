// input-formats-playwright.js — wpisywanie i formaty jak w Excelu (zwiad 2026-12-22: B1, B2, B12, B18, B19
// oraz daty w pliku 1904 i kwoty z PLN / €).
//   node scripts/input-formats-playwright.js     ENGINE=webkit …
//
// Świadome odstępstwo od Excela: „12,50 PLN” jest kwotą (Excel zostawia tekst); „12,50 €” i „€ 12,50” Excel też
// bierze za liczbę (wyrocznia 2026-12-22).

const pw = require("playwright");
require("./evaluate-reply.cjs");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawnSync } = require("child_process");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const VENV_PY = path.join(__dirname, "..", ".venv/bin/python");
const PY = fs.existsSync(VENV_PY) ? VENV_PY : "python3";
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "input-formats-"));
const py = (code, ...args) => {
  const r = spawnSync(PY, ["-c", code, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
};

const fails = [];
const ok = (name, cond, got) => { console.log(`${cond ? "ok  " : "BŁĄD"} ${name}`); if (!cond) fails.push(`${name} — ${JSON.stringify(got)}`); };
const same = (name, got, want) => ok(name, JSON.stringify(got) === JSON.stringify(want), got);

// ten sam arkusz w systemie 1904 i 1900: daty, pusta sformatowana kolumna, formuła
py(`
import sys, datetime
from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
for name in ("1904", "1900"):
    wb = Workbook()
    if name == "1904": wb.epoch = CALENDAR_MAC_1904
    ws = wb.active; ws.title = "Dane"
    ws.append(["Data", "Opis", "Druga", "Pusta", "Godzina", "Trwa", "Inne"])
    for i in range(1, 7): ws.append([datetime.datetime(2026, 12, i), "x", None])
    for r in range(2, 8):
        ws.cell(r, 1).number_format = "dd.mm.yyyy"
        for c, (v, f) in enumerate([(None, "dd.mm.yyyy"), (datetime.time(8, 30), "h:mm"), (datetime.timedelta(hours=36), "[h]:mm")], 4):
            ws.cell(r, c).value = v; ws.cell(r, c).number_format = f
    wb.save(sys.argv[1] + "/" + name + ".xlsx")
wb = Workbook(); ws = wb.active; ws.title = "Dane"
ws.append(["Kwota", "Udzial", "Kod", "Data", "Tekst", "Zwykla"])
for i in range(3): ws.append([1850.5 + i, 0.4987, 7 + i, datetime.datetime(2026, 12, 5), "0007", 12.5])
for r in range(2, 5):
    for c, f in enumerate(['#,##0.00 "zł"', "0.00%", "0000", "dd.mm.yyyy", "@"], 1): ws.cell(r, c).number_format = f
wb.save(sys.argv[1] + "/formaty.xlsx")
`, tmp);
// openpyxl: wartość i format wskazanych komórek pierwszego arkusza
const read = (bytes, refs, values = false) => {
  const file = path.join(tmp, "zapis.xlsx");
  fs.writeFileSync(file, Buffer.from(bytes));
  return JSON.parse(py(`
import sys, json, openpyxl
ws = openpyxl.load_workbook(sys.argv[1], data_only=sys.argv[3] == "1").worksheets[0]
print(json.dumps([[str(ws[r].value), ws[r].number_format] for r in sys.argv[2].split(",")]))
`, file, refs.join(","), values ? "1" : "0"));
};

(async () => {
  const browser = await pw[process.env.ENGINE || "chromium"].launch();
  const profile = async () => {
    const ctx = await browser.newContext({ viewport: { width: 1280, height: 860 }, serviceWorkers: "block", locale: "pl-PL", timezoneId: "Europe/Warsaw" });
    ctx.setDefaultTimeout(20000);
    await ctx.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.removeItem("swb-active-session-v1"); });
    return ctx;
  };
  let ctx = await profile();
  const errors = [];
  const ready = async (page) => {
    await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th") && document.body.getAttribute("aria-busy") !== "true", null, { timeout: 20000 });
    await settled(page);
  };
  const blank = async () => {
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL);
    await page.evaluate(() => {
      document.getElementById("heroSplash")?.remove();
      window.__toasts = [];
      const orig = window.toast;
      window.toast = (msg, ...rest) => { window.__toasts.push(String(msg)); return orig(msg, ...rest); };
      window.__ref = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [baseRows.find((x) => x.rowIndex0 === r), c - currentStartCol]; };
      window.__see = (...refs) => refs.map((ref) => { const [row, col] = window.__ref(ref); return row ? String(getDisplayValue(row, col)).replace(/[\u00a0\u202f]/g, " ") : null; });
      window.__type = (ref, text) => { const [row, col] = window.__ref(ref); return writeCellFromInput(currentDisplayModel, row, col, text); };
      window.__formula = (ref, text) => { const [row, col] = window.__ref(ref); return swbFormulaCommit(row, col, text); };
      window.__find = (q) => { quickSearchEl.value = q; commitQuickSearch(); return viewRows.length; };
      window.__save = async () => Array.from(new Uint8Array(await buildOutputBytes("xlsx")));
    });
    return page;
  };
  const open = async (file) => {
    const page = await blank();
    if (file) await page.setInputFiles("#fileInput", file);
    else await page.locator("#emptyNewBtn").click();
    await ready(page);
    return page;
  };
  // karta zamknięta bez zapisu → nowa karta → „Przywróć”
  const restoreDraft = async (page) => {
    await page.evaluate(async () => {
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      await swbDrafts._flush();
      localStorage.removeItem("swb-active-session-v1"); // ten test sprawdza ręczną kartę „Przywróć”
    });
    await page.close({ runBeforeUnload: false });
    page = await blank();
    await page.click("#draftRecovery .btn.primary");
    await page.waitForFunction(() => currentDisplayModel && baseRows.length >= 3);
    await ready(page);
    return page;
  };
  const exported = (page) => page.evaluate(async () => {
    let blob;
    window.rpDeliverFile = async (b) => { blob = b; return "saved"; };
    await runXlsxExport();
    return Array.from(new Uint8Array(await blob.arrayBuffer()));
  });
  const see = (page, ...refs) => page.evaluate((r) => window.__see(...r), refs);
  const save = (page) => page.evaluate(() => window.__save());
  const reopen = async (bytes) => {
    const file = path.join(tmp, "ponownie.xlsx");
    fs.writeFileSync(file, Buffer.from(bytes));
    return open(file);
  };
  const head = (page) => page.evaluate(() => [currentHeaders.slice(0, 4), document.querySelector("input.hdr-editor")?.closest("th").dataset.colIndex ?? null]);
  const cursor = (page) => page.evaluate(() => focusedCellState && XLSX.utils.encode_cell({ r: Number(focusedCellState.rowKey.split(":")[1]), c: focusedCellState.colIndex0 }));
  const keys = async (page, ...list) => { for (const k of list) await (/^(Shift\+)?(Tab|Enter|Escape)$/.test(k) ? page.keyboard.press(k) : page.keyboard.type(k)); };

  // ── B1: Tab w wierszu nazw kolumn ──────────────────────────────────────────
  let page = await open();
  await page.click('#dataTable tr.header-row th[data-col-index="0"]');
  await page.waitForSelector("input.hdr-editor");
  await keys(page, "Data", "Tab", "Opis", "Tab", "Kateg", "Tab", "Kwota");
  await page.evaluate(() => renderActiveTable()); // przerysowanie w trakcie pisania (np. wynik formuły z tła)
  await keys(page, "!", "Shift+Tab");
  same("B1. Tab zapisuje i otwiera następną nazwę, Shift+Tab poprzednią", await head(page), [["Data", "Opis", "Kateg", "Kwota!"], "2"]);
  await keys(page, "Opis", "Tab");
  same("B1. zajęta nazwa: pole zostaje z wpisem", [(await head(page))[1], await page.inputValue("input.hdr-editor")], ["2", "Opis"]);
  await keys(page, "Kategoria", "Tab", "Kwota", "Enter");
  same("B1. Enter po serii: pierwszy wiersz danych pod pierwszą nazwą", [await head(page), await cursor(page)], [[["Data", "Opis", "Kategoria", "Kwota"], null], "A2"]);

  // ── polskie litery z klawiatury Maca (Option + litera) zaczynają wpis ───────
  // keyboard.type dla „Ł” wysyła sam tekst, bez keydown — prawdziwa klawiatura wysyła keydown z Option
  const letters = { Ł: ["KeyL", 76], Ó: ["KeyO", 79], Ż: ["KeyZ", 90], ś: ["KeyS", 83] };
  const cdp = (process.env.ENGINE || "chromium") === "chromium" ? await ctx.newCDPSession(page) : null;
  const firsts = [];
  for (const [key, [code, vk]] of Object.entries(letters)) {
    await page.evaluate(() => { const [row] = window.__ref("D2"); setFocusedCell(getRowSelectionKey(row), 3, { focusDom: true }); });
    const shift = key !== key.toLowerCase();
    if (cdp) for (const type of ["keyDown", "keyUp"]) await cdp.send("Input.dispatchKeyEvent", { type, key, code, windowsVirtualKeyCode: vk, modifiers: 1 + (shift ? 8 : 0), ...(type === "keyDown" ? { text: key, unmodifiedText: key } : {}) });
    else await page.evaluate(([k, c, s]) => document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key: k, code: c, altKey: true, shiftKey: s, bubbles: true, cancelable: true })), [key, code, shift]);
    await page.keyboard.type("dz");
    firsts.push(await page.evaluate(() => document.querySelector("input.cell-editor")?.value ?? null));
    await keys(page, "Escape");
  }
  same("pierwsza litera Ł, Ó, Ż, ś (Option) otwiera edytor i nie ginie", firsts, ["Łdz", "Ódz", "Żdz", "śdz"]);
  await page.evaluate(() => { const [row] = window.__ref("A2"); setFocusedCell(getRowSelectionKey(row), 0, { focusDom: true }); });

  // ── B2: Enter po serii Tab ─────────────────────────────────────────────────
  await keys(page, "3.12.2026", "Tab", "Zakupy", "Tab", "Tab", "1 234,56 zł", "Enter");
  same("B2. Enter wraca do kolumny początku serii, wiersz niżej (także po pominiętej komórce)", [await cursor(page), await see(page, "A2", "B2", "D2")], ["A3", ["3.12.2026", "Zakupy", "1 234,56 zł"]]);
  await keys(page, "4.12.2026", "Tab", "Kino", "Shift+Tab", "5.12.2026", "Tab", "Tab", "Rozrywka", "Enter");
  same("B2. Shift+Tab nie przerywa serii", [await cursor(page), await see(page, "A3", "B3", "C3")], ["A4", ["5.12.2026", "Kino", "Rozrywka"]]);
  await keys(page, "x", "Tab");
  await page.click('#dataTable tr[data-row-key="wide:2"] td[data-col-index="2"]');
  await keys(page, "inne", "Enter");
  same("B2. wybór innej komórki kończy serię", await cursor(page), "C4");
  // wąski ekran: Enter wraca do A, a kolumna A nie może zostać pod numerami wierszy
  await page.setViewportSize({ width: 390, height: 844 });
  await page.evaluate(() => { tableWrapEl.scrollLeft = 0; const [row] = window.__ref("A3"); setFocusedCell(getRowSelectionKey(row), 0, { scroll: true, focusDom: true }); });
  await keys(page, "5.12.2026", "Tab", "Kino", "Tab", "Rozrywka", "Tab");
  const scrolled = await page.evaluate(() => tableWrapEl.scrollLeft);
  await keys(page, "1", "Enter");
  // brak aktywnej komórki = tabela właśnie się przerysowuje: czekaj dalej (i nie łykaj błędu — pomiar byłby za wcześnie)
  const shownA = await page.waitForFunction(() => { const td = tbodyEl.querySelector('td.cell-active[data-col-index="0"]'); return !!td && td.getBoundingClientRect().left >= theadEl.querySelector("tr.guide-row").cells[0].getBoundingClientRect().right - 1; }).then(() => true, (e) => e.message);
  await page.waitForTimeout(500); // WebKit dosuwa widok do kursora z opóźnieniem — kolumna A ma zostać na miejscu
  const stays = await page.evaluate(() => tableWrapEl.scrollLeft);
  ok("B2. na telefonie Enter odsłania całą pierwszą kolumnę i ona zostaje", scrolled > 0 && stays === 0 && shownA === true && (await cursor(page)) === "A4", [scrolled, shownA, stays, await cursor(page)]);
  await page.setViewportSize({ width: 1280, height: 860 });

  // ── B12: daty po Cofnij/Ponów i po „Przywróć” ──────────────────────────────
  const dates = async (name) => same(name, [await see(page, "A2", "A3", "D2"), await page.evaluate(() => window.__find("3.12.2026"))], [["3.12.2026", "5.12.2026", "1 234,56 zł"], 1]);
  await page.evaluate(() => { const n = undoStack.length; for (let i = 0; i < n; i++) undoLast(); });
  await page.evaluate(() => { while (redoStack.length) redoLast(); });
  await page.evaluate(() => rebuildCurrentSheetData());
  await dates("B12. daty po Cofnij i Ponów wszystkiego wyglądają jak przedtem i da się je znaleźć");
  page = await restoreDraft(page);
  await dates("B12. po „Przywróć” tak samo");
  await page.close();

  // ── B18: funkcja, której nie ma ────────────────────────────────────────────
  page = await open(path.join(tmp, "formaty.xlsx"));
  await page.evaluate(() => { const [row] = window.__ref("F2"); setFocusedCell(getRowSelectionKey(row), 5); });
  await keys(page, "=SUMMA(A2:A4)", "Enter");
  same("B18. literówka: komunikat, edycja zostaje, komórka bez zmian",
    [await page.inputValue("input.cell-editor"), await page.evaluate(() => [window.__toasts.at(-1).startsWith("Nie ma funkcji SUMMA"), workbook.Sheets.Dane.F2.f ?? null])], ["=SUMMA(A2:A4)", [true, null]]);
  await keys(page, "Escape");
  same("B18. funkcje, których aplikacja nie liczy, wchodzą jak dotąd (też pod polską nazwą)",
    await page.evaluate(() => [window.__formula("F2", '=WARTOŚĆ.MODUŁU("a")'), window.__formula("F3", "=FORECAST.ETS(A2;A2:A4;A2:A4)"), workbook.Sheets.Dane.F2.f]), ["ok", "ok", 'CUBEVALUE("a")']);
  await page.evaluate(() => window.__type("F4", "=SUMMA(A2:A4)")); // wklejona: jak w Excelu #NAZWA?, nic nie ginie
  same("B18. na ekranie", await see(page, "F2", "F3", "F4"), ["(policzy Excel)", "(policzy Excel)", "#NAZWA?"]);
  let bytes = await save(page);
  // plik ze starszej wersji: literówka bez wyniku
  fs.writeFileSync(path.join(tmp, "zapis.xlsx"), Buffer.from(bytes));
  py(`
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1]); wb.active["E2"] = "=SUMMA(A2:A4)"; wb.active["E2"].number_format = "General"; wb.save(sys.argv[1])
`, path.join(tmp, "zapis.xlsx"));
  await page.close();
  page = await reopen(fs.readFileSync(path.join(tmp, "zapis.xlsx")));
  same("B18. po zapisie i otwarciu żadna nie pokazuje 0", await see(page, "E2", "F2", "F3", "F4"), ["#NAZWA?", "(policzy Excel)", "(policzy Excel)", "#NAZWA?"]);
  await page.close();

  // ── B19: eksport do Excela ─────────────────────────────────────────────────
  page = await open(path.join(tmp, "formaty.xlsx"));
  await page.evaluate(() => { window.__type("F2", "7.12.2026"); window.__type("F3", "12,50 €"); });
  bytes = await exported(page);
  same("B19. eksport zachowuje formaty", read(bytes, ["A2", "B2", "C2", "D2", "E2", "F2", "F3", "F4"]), [
    ["1850.5", '#,##0.00 "zł"'], ["0.4987", "0.00%"], ["7", "0000"], ["2026-12-05 00:00:00", "dd.mm.yyyy"], ["0007", "@"],
    ["2026-12-07 00:00:00", "mm-dd-yy"], ["12.5", '#,##0.00 "€"'], ["12.5", "General"]]);
  await page.close();

  // ── daty w pliku 1904 (i bez zmian w 1900) ─────────────────────────────────
  for (const name of ["1904", "1900"]) {
    page = await open(path.join(tmp, `${name}.xlsx`));
    await page.evaluate(async () => {
      window.__type("C2", "24.12.2026"); // wpisana
      setFocusedCell(getRowSelectionKey(window.__ref("C3")[0]), 2);
      await pasteClipboardToSelection({ text: "25.12.2026\n26.12.2026 14:30" }); // wklejona z zewnątrz
      setFocusedCell(getRowSelectionKey(window.__ref("A2")[0]), 0);
      await copySelectionToClipboard({ quiet: true });
      setFocusedCell(getRowSelectionKey(window.__ref("C5")[0]), 2);
      await pasteClipboardToSelection({ source: "app" }); // własna kopia
      setFocusedCell(getRowSelectionKey(window.__ref("C5")[0]), 2);
      setSelectedCell(getRowSelectionKey(window.__ref("C7")[0]), 2);
      swbFillSeriesSelection(); // wypełniona seria
      window.__formula("A7", "=C2+1"); // komórka z formatem daty
    });
    const refs = ["A2", "C2", "C3", "C4", "C5", "C6", "C7"];
    const want = ["01.12.2026", "24.12.2026", "25.12.2026", "26.12.2026 14:30", "01.12.2026", "02.12.2026", "03.12.2026"];
    const norm = (list) => list.map((x) => x.replace(/^(\d)\./, "0$1."));
    same(`${name}. na ekranie`, norm(await see(page, ...refs)), want);
    bytes = await save(page);
    same(`${name}. według openpyxl te same daty`, read(bytes, refs).map((x) => x[0]), want.map((x) => { const [d, m, y, t] = x.split(/[. ]/); return `${y}-${m}-${d} ${t || "00:00"}:00`; }));
    await page.close();
    page = await reopen(bytes);
    same(`${name}. po zapisie i otwarciu`, norm(await see(page, ...refs, "A7")), [...want, "25.12.2026"]);
    await page.close();
  }

  // ── seria z jednej godziny: +1 h, nie +1 dzień (wyrocznia Excela 2026-12-22, pliki 1904 i 1900) ──
  for (const name of ["1904", "1900"]) {
    page = await open(path.join(tmp, `${name}.xlsx`));
    await page.evaluate(() => {
      for (const c of [4, 5]) {
        for (const r of [3, 4]) window.__type(XLSX.utils.encode_cell({ r: r - 1, c }), "");
        setFocusedCell(getRowSelectionKey(window.__ref("E2")[0]), c);
        setSelectedCell(getRowSelectionKey(window.__ref("E4")[0]), c);
        swbFillSeriesSelection();
      }
    });
    const refs = ["E2", "E3", "E4", "F2", "F3", "F4"];
    const want = ["8:30", "9:30", "10:30", "36:00", "37:00", "38:00"];
    same(`${name}. seria godzin i czasu trwania na ekranie`, await see(page, ...refs), want);
    bytes = await save(page);
    same(`${name}. seria godzin w pliku`, read(bytes, refs).map((x) => x[0]), ["08:30:00", "09:30:00", "10:30:00", "1 day, 12:00:00", "1 day, 13:00:00", "1 day, 14:00:00"]);
    await page.close();
    page = await reopen(bytes);
    same(`${name}. seria godzin po ponownym otwarciu`, await see(page, ...refs), want);
    await page.close();
  }

  // godzina z pliku i godzina wpisana to jeden ciąg
  for (const name of ["1904", "1900"]) {
    page = await open(path.join(tmp, `${name}.xlsx`));
    await page.evaluate(() => {
      window.__type("E3", "9:30");
      const row = (ref) => currentDisplayModel.rows.indexOf(window.__ref(ref)[0]);
      swbFillRange(currentDisplayModel, { rowStart: row("E2"), rowEnd: row("E3"), colMin: 4, colMax: 4 }, "down", row("E5"));
    });
    same(`${name}. seria z godziny z pliku i wpisanej`, await see(page, "E2", "E3", "E4", "E5"), ["8:30", "9:30", "10:30", "11:30"]);
    await page.close();
  }

  // ── stary .xls: wpisy w komórkach Ogólnych zostają sobą po zapisie ──────────
  page = await blank();
  await page.evaluate(() => ensureXlsxLibs(true));
  const xls = await page.evaluate(() => {
    const ws = XLSX.utils.aoa_to_sheet([["Data", "Kwota", "Nowe", "Inne"], [46000, 1234.5, "x", 5], [46001, 7, "y", 6], [46002, 8, "z", 7]]);
    for (const r of [2, 3, 4]) { ws[`A${r}`].z = "dd.mm.yyyy"; ws[`B${r}`].z = "0.00"; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    return Array.from(new Uint8Array(XLSX.write(wb, { bookType: "xls", type: "array" })));
  });
  await page.close();
  fs.writeFileSync(path.join(tmp, "stary.xls"), Buffer.from(xls));
  page = await open(path.join(tmp, "stary.xls"));
  await page.evaluate(() => { [["C2", "24.12.2026"], ["C3", "24.12.2026 14:30"], ["C4", "8:30"], ["D2", "12,50 zł"], ["D3", "15%"], ["B3", "5.12.2026"]].forEach(([r, x]) => window.__type(r, x)); });
  const xlsRefs = ["A2", "B2", "C2", "C3", "C4", "D2", "D3", "D4"];
  const xlsSeen = await see(page, ...xlsRefs);
  same("xls. na ekranie po wpisaniu", xlsSeen, ["09.12.2025", "1234,50", "24.12.2026", "24.12.2026 14:30", "8:30", "12,50 zł", "15%", "7"]);
  bytes = await save(page);
  same("xls. w zapisanym pliku daty są datami", read(bytes, ["A2", "C2", "C3", "C4", "B3"]).map((x) => x[0]), ["2025-12-09 00:00:00", "2026-12-24 00:00:00", "2026-12-24 14:30:00", "08:30:00", "2026-12-05 00:00:00"]);
  await page.close();
  page = await reopen(bytes);
  same("xls. po zapisie i otwarciu tak samo jak przed", await see(page, ...xlsRefs), xlsSeen);
  await page.close();

  // ── kwoty z PLN i € ────────────────────────────────────────────────────────
  const AMOUNTS = [["1 234,56 PLN", 1234.56], ["12,50 €", 12.5], ["€ 12,50", 12.5], ["-5,00 PLN", -5], ["-€12,50", -12.5], ["1 000 000 PLN", 1000000]];
  const TEXTS = ["PLN 2026", "PLN", "€", "12 PLN/szt.", "600 100 200", "0012 PLN"];
  const csv = path.join(tmp, "kwoty.csv");
  fs.writeFileSync(csv, `Kwota;Nr\n${[...AMOUNTS.map((a) => a[0]), ...TEXTS].map((x, i) => `${x};${i}`).join("\n")}\n`);
  page = await open(csv);
  const col = (n, from = 2) => Array.from({ length: n }, (_, i) => `A${i + from}`);
  const values = (refs) => page.evaluate((r) => r.map((x) => workbook.Sheets[currentSheetName][x].v), refs);
  const shown = [...AMOUNTS.map((a) => a[0]), ...TEXTS];
  same("CSV: kwoty są liczbami, reszta zostaje tekstem", await values(col(shown.length)), [...AMOUNTS.map((a) => a[1]), ...TEXTS]);
  same("CSV: na ekranie jak w pliku", await see(page, ...col(shown.length)), shown);
  bytes = await save(page);
  await page.close();
  page = await reopen(bytes);
  same("CSV: po zapisie i otwarciu tak samo", [await see(page, ...col(shown.length)), await values(col(AMOUNTS.length))], [shown, AMOUNTS.map((a) => a[1])]);
  await page.close();

  page = await open(path.join(tmp, "1900.xlsx"));
  const typed = await page.evaluate((list) => list.map((x) => { window.__type("C2", x); const c = workbook.Sheets.Dane.C2; const out = [c.t, c.v, window.__see("C2")[0]]; undoCloseStep(); undoLast(); return out; }), AMOUNTS.map((a) => a[0]).concat("PLN 2026"));
  same("wpisane: liczba z formatem waluty", typed, [...AMOUNTS.map(([s, n]) => ["n", n, s]), ["s", "PLN 2026", "PLN 2026"]]);
  const again = await page.evaluate(async () => {
    window.__type("C2", "€ 12,50");
    window.__type("C3", "-5,00 PLN");
    window.__type("C4", "-€ 12,50");
    const text = await new Promise((done) => { window.rpDeliverFile = async (b) => { done(await b.text()); return "saved"; }; runCsvExport(); });
    const sh = swbCsvWorkbook(new TextEncoder().encode(text)).Sheets.Sheet1;
    return [sh.C2.v, sh.C3.v, sh.C4.v];
  });
  same("eksport do CSV i ponowne otwarcie: nadal kwoty", again, [12.5, -5, -12.5]);

  // ── recenzja PR 62: 1904 z formułą po „Przywróć”; godziny między plikami ────
  await ctx.close();
  ctx = await profile(); // bez szkiców po poprzednich częściach: „Przywróć” ma dotyczyć tego pliku
  page = await open(path.join(tmp, "1904.xlsx"));
  await page.evaluate(() => { window.__type("C2", "24.12.2026"); window.__formula("C3", "=C2+1"); window.__formula("D2", "=C2+2"); window.__formula("C4", "=DATA(2026;12;31)"); window.__formula("G2", "=ROK(C3)"); window.__type("D4", "45000"); setDirtyState(true); });
  const after = ["C3", "D2", "C4", "G2", "D4"];
  const norm2 = (list) => list.map((x) => x.replace(/^(\d{4})-(\d\d)-(\d\d)$/, "$3.$2.$1"));
  const dates1904 = ["25.12.2026", "26.12.2026", "31.12.2026", "2026", "16.03.2027"];
  same("1904. formuły i liczba w komórce daty na ekranie", norm2(await see(page, ...after)), dates1904);
  page = await restoreDraft(page);
  same("1904. po „Przywróć” daty z formuł i wyniki zależne", norm2(await see(page, ...after)), dates1904);
  const iso = ["2026-12-25 00:00:00", "2026-12-26 00:00:00", "2026-12-31 00:00:00", "2026", "2027-03-16 00:00:00"];
  bytes = await save(page);
  same("1904. po „Przywróć”: wyniki w zapisanym pliku", read(bytes, after, true).map((x) => x[0]), iso);
  same("1904. po „Przywróć”: eksport do Excela", read(await exported(page), after).map((x) => x[0]), iso);
  await page.close();
  for (const [from, to] of [["1900", "1904"], ["1904", "1900"]]) {
    page = await open(path.join(tmp, `${from}.xlsx`));
    await page.evaluate(async () => {
      setFocusedCell(getRowSelectionKey(window.__ref("E2")[0]), 4);
      setSelectedCell(getRowSelectionKey(window.__ref("F2")[0]), 5);
      await copySelectionToClipboard({ quiet: true });
    });
    await page.evaluate(() => { window.__old = currentDisplayModel; });
    await page.setInputFiles("#fileInput", path.join(tmp, `${to}.xlsx`));
    // Dane są gotowe, zanim tabela się narysuje; do tego czasu wklejanie odmawia (wolny komputer w CI).
    await page.waitForFunction((name) => currentFileName === name && currentDisplayModel && currentDisplayModel !== window.__old && currentDisplayModel.mode === "wide", `${to}.xlsx`);
    await ready(page);
    await page.evaluate(async () => {
      setFocusedCell(getRowSelectionKey(window.__ref("C4")[0]), 2);
      await pasteClipboardToSelection({ source: "app" });
      window.__formula("G2", "=SUMA(C4:D4)*24");
    });
    const shownT = await see(page, "C4", "D4", "G2");
    bytes = await save(page);
    same(`${from} → ${to}. skopiowana godzina i czas trwania zachowują wartość`, [shownT, read(bytes, ["C4", "D4"]).map((x) => x[0])], [["8:30", "36:00", "44,5"], ["08:30:00", "1 day, 12:00:00"]]);
    await page.close();
  }

  // ── recenzja PR 62: kropka tysięcy, inna waluta, funkcje, ostatnia kolumna ──
  page = await open(path.join(tmp, "formaty.xlsx"));
  const put = (ref, ...list) => page.evaluate(([r, l]) => l.map((x) => { window.__type(r, x); const c = workbook.Sheets.Dane[r]; const out = [c.t, window.__see(r)[0]]; undoCloseStep(); undoLast(); return out; }), [ref, list]);
  same("„1.234 €” to nie 1,23 €: zostaje tekstem", await put("F2", "1.234 €", "1.234 PLN", "1.234 zł", "-€ 1.234", "1.234,50 €", "1,234 €"),
    [["s", "1.234 €"], ["s", "1.234 PLN"], ["s", "1.234 zł"], ["s", "-€ 1.234"], ["n", "1 234,50 €"], ["n", "1,23 €"]]);
  same("inna waluta niż w formacie komórki: wygrywa wpisana", [await put("A2", "12,50 €", "€ 100", "12,50 zł", "12,50 PLN", "7"), await put("D2", "5 €", "5 zł"), await put("B2", "5 PLN"), await put("A2", "1 1/2 €")],
    [[["n", "12,50 €"], ["n", "€ 100"], ["n", "12,50 zł"], ["n", "12,50 zł"], ["n", "7,00 zł"]], [["n", "5 €"], ["n", "5 zł"]], [["n", "5 PLN"]], [["n", "1 1/2 €"]]]);
  await page.evaluate(async () => { window.__type("A2", "12,50 €"); window.__type("A3", "9 €"); window.__type("A3", "8 zł"); });
  same("inna waluta: tak samo w pliku", read(await save(page), ["A2", "A3", "A4"]), [["12.5", '#,##0.00 "€"'], ["8", '#,##0 "zł"'], ["1852.5", '#,##0.00 "zł"']]);
  await page.evaluate(async () => { setFocusedCell(getRowSelectionKey(window.__ref("F2")[0]), 5); await pasteClipboardToSelection({ text: "1.234 €\t1.234\n2.500,00 €\t2.500,00\n12.50 €\t12.50" }); });
  same("wklejony blok czyta kropkę w kolumnie jednakowo", await see(page, "F2", "F3", "F4", "G2", "G3", "G4"), ["1.234 €", "2 500,00 €", "12.50 €", "1.234", "2 500,00", "12.50"]);
  same("funkcja Excela, której nie znamy, wchodzi; literówka nie", await page.evaluate(() => ['=FIELDVALUE(A4;"Price")', "=THAIDAYOFWEEK(D2)", "=_xlfn.NOWAFUNKCJA(A4)", "=JEŻELI.BŁĄD(DODATEK(A4);0)", "=SUMMA(A4)"].map((f) => window.__formula("E2", f))), ["ok", "ok", "ok", "ok", "error"]);
  same("nieznana funkcja nie udaje błędu ani zera", [await see(page, "E2"), await page.evaluate(() => workbook.Sheets.Dane.E2.f)], [["(policzy Excel)"], "IFERROR(DODATEK(A4),0)"]);
  await page.evaluate(() => cfmtApplyAt(window.__ref("D3")[0], 3, { numFmt: "@" }));
  same("eksport: data w formacie Tekst zostaje datą", read(await exported(page), ["D3"])[0][0], "2026-12-05 00:00:00");
  await page.close();
  page = await open(path.join(tmp, "1900.xlsx"));
  await page.evaluate(() => setFocusedCell(getRowSelectionKey(window.__ref("G3")[0]), 6, { scroll: true, focusDom: true }));
  await keys(page, "ost", "Tab", "dalej", "Tab", "jeszcze", "Enter");
  same("Tab w ostatniej kolumnie idzie do następnej, wpis zostaje", [await see(page, "G3", "H3", "I3"), await cursor(page)], [["ost", "dalej", "jeszcze"], "G4"]);
  bytes = await save(page);
  same("Tab w ostatniej kolumnie: w pliku", read(bytes, ["G3", "H3", "I3"]).map((x) => x[0]), ["ost", "dalej", "jeszcze"]);
  for (let i = 0; i < 3; i++) await page.evaluate(() => undoLast());
  same("Tab w ostatniej kolumnie: Cofnij zdejmuje wpisy i dołożone kolumny", await page.evaluate(() => [currentHeaders.length, workbook.Sheets.Dane.G3?.v ?? null]), [7, null]);
  await page.close();

  ok("bez błędów strony", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`\n❌ input-formats: ${fails.length}\n  ✗ ${fails.join("\n  ✗ ")}`); process.exit(1); }
  console.log("\n✅ input-formats");
})().catch((e) => { console.error("❌ input-formats:", e, fails); process.exit(1); });

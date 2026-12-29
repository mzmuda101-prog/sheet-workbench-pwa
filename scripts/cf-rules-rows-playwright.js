// cf-rules-rows-playwright.js — panel „Reguły kolorów”: daty, okresy i kolorowanie całego wiersza.
//   node scripts/cf-rules-rows-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     TABLET=1 (iPad pionowo, 820×1180)
// TO NIE MOŻE SIĘ STAĆ:
// 1. „29.12.2026” wpisane po polsku trafia do pliku jako inny dzień albo zamienia dzień z miesiącem,
// 2. „Cały wiersz” koloruje wiersz, w którym warunek nie jest spełniony, pomija kolumnę albo pusty wiersz dostaje kolor
//    (filtr, kolumna za Z, kwota z przecinkiem, tekst z cudzysłowem),
// 3. zapis rusza wykres, obraz, tabelę albo cudzą regułę w tym samym pliku,
// 4. po zmianie, usunięciu, Cofnij albo Ponów ginie inna reguła, wcześniejszy wpis albo część historii.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const F = require("./charts-fixtures.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const TABLET = process.env.TABLET === "1";
const TOUCH = MOBILE || TABLET;
const LABEL = `daty i cały wiersz w panelu reguł (${ENGINE}${MOBILE ? ", 390 px" : TABLET ? ", 820 px" : ""})`;
const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${String(JSON.stringify(got)).slice(0, 900)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// Zlecenia: nagłówek w 1. wierszu, dane 2–41, wiersze 10 i 20 puste. Zegar strony: wtorek 29.12.2026.
const TODAY = 46385, LAST = 41;
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${esc(s)}</t></is></c>`;
const num = (ref, v, s = 0) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
const HEAD = ["Klient", "Status", "Kwota", "Termin", "Uwagi"];
const STATUS = ["Pilne", "W toku", 'pół "etatu"', "Zrobione"];
const empty = (r) => r === 10 || r === 20;
const status = (r) => STATUS[r % 4];
const amount = (r) => (r * 137) % 2000 + 0.5;
const term = (r) => TODAY - 20 + r + (r % 3 ? 0 : 0.75); // co trzeci termin z godziną 18:00
const ROWS = Array.from({ length: LAST - 1 }, (_, i) => i + 2);
const filled = ROWS.filter((r) => !empty(r));
const data = `<sheetData><row r="1">${HEAD.map((h, i) => txt(`${O.colName(i + 1)}1`, h)).join("")}</row>${ROWS.map((r) => (empty(r) ? `<row r="${r}"/>`
  : `<row r="${r}">${txt(`A${r}`, `Klient ${r}`)}${txt(`B${r}`, status(r))}${num(`C${r}`, amount(r))}${num(`D${r}`, term(r), 1)}${r % 7 ? "" : txt(`E${r}`, "uwaga")}</row>`)).join("")}</sheetData>`;
const OLD = '<conditionalFormatting sqref="E2:E41"><cfRule type="expression" dxfId="0" priority="1"><formula>LEN(E2)&gt;2</formula></cfRule></conditionalFormatting>';
const STYLES = '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>';
async function book(sheets, old1904 = false) {
  const zip = await JSZip.loadAsync(await O.book(sheets));
  zip.file("xl/styles.xml", (await zip.file("xl/styles.xml").async("string")).replace(/<cellXfs[\s\S]*<\/cellXfs>/, STYLES));
  if (old1904) zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml").async("string")).replace("<sheets>", '<workbookPr date1904="1"/><sheets>'));
  return zip.generateAsync({ type: "nodebuffer" });
}

(async () => {
  const browser = await pw[ENGINE].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : TABLET ? { width: 820, height: 1180 } : { width: 1280, height: 860 }, ...(TOUCH ? { hasTouch: true, isMobile: true } : {}) });
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.clock.setFixedTime(new Date(2026, 11, 29, 12, 0, 0));
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const load = async (name, buffer) => {
    await page.setInputFiles("#fileInput", { name, mimeType: XLSX_TYPE, buffer });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), name);
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await settled(page);
  };
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await load("zlecenia.xlsx", await book([{ name: "Zlecenia", tail: OLD, data }]));

  // ── pomocnicze ──
  const settle = async () => { await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy()); await settled(page); };
  const parts = async () => {
    const bytes = await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; });
    const zip = await JSZip.loadAsync(Buffer.from(bytes)), all = {};
    for (const f of Object.keys(zip.files)) if (!zip.files[f].dir) all[f] = await zip.file(f).async("base64");
    const s1 = await zip.file("xl/worksheets/sheet1.xml").async("string");
    return { all, s1, tail: O.tailOf(s1), cells: s1.slice(0, s1.indexOf("</sheetData>")) };
  };
  const pick = (r1, c1, r2 = r1, c2 = c1) => page.evaluate(([a, b, c, d]) => {
    setSelectionKind("cell", { repaint: false });
    const key = (r) => getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r - 1));
    setFocusedCell(key(a), b, { scroll: false });
    if (a !== c || b !== d) setSelectedCell(key(c), d, { scroll: false });
  }, [r1, c1, r2, c2]);
  const frame = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r(true)))));
  const tap = async (sel) => { await (TOUCH ? page.locator(sel).first().tap() : page.locator(sel).first().click()); await frame(); };
  const openPanel = async () => {
    if (!(await page.evaluate(() => isSidebarOpen() && document.getElementById("panel-color-rules").classList.contains("rb-pane-on")))) {
      await page.evaluate(() => { swbRibbon.openPanel("panel-color-rules"); });
      await page.waitForTimeout(400); // wysunięcie panelu
    }
    await page.waitForSelector("#cfListTitle");
    await frame();
  };
  const fill = async (kind, values = [], style = "") => {
    await page.selectOption("#cfKind", kind);
    if (values[0] != null) await page.fill("#cfValue", values[0]);
    if (values[1] != null) await page.fill("#cfValue2", values[1]);
    if (style) await tap(`#cfForm .cf-swatch:has(input[value="${style}"])`);
  };
  const pill = (name, value) => tap(`#cfForm .cf-pill:has(input[name="${name}"][value="${value}"])`);
  const where = () => page.textContent("#cfWhere");
  const send = async () => { await tap("#cfSubmit"); await page.waitForTimeout(50); await settle(); if (MOBILE && !(await page.isVisible("#cfError"))) await page.waitForFunction(() => !isSidebarOpen()); };
  const list = () => page.$$eval("#cfList .cf-rule", (l) => l.map((x) => `${x.querySelector(".cf-name").textContent} | ${x.querySelector(".cf-range").textContent}`));
  const edit = async (n = 1) => { await openPanel(); await tap(`#cfList .cf-rule:nth-child(${n}) .cf-pencil`); await page.waitForSelector("#cfCancel"); };
  // komórki o tym tle z reguł (wszystkie, także poza ekranem i odfiltrowane)
  const painted = (rgb) => page.evaluate((want) => {
    const out = [], map = getSheetCFMap(currentSheetName), used = XLSX.utils.decode_range(workbook.Sheets[currentSheetName]["!ref"]);
    for (let r = 0; r <= used.e.r + 3; r++) for (let c = 0; c <= used.e.c + 1; c++) if (map?.at(r, c)?.fillColor?.replace("#", "").slice(-6).toUpperCase() === want) out.push(XLSX.utils.encode_cell({ r, c }));
    return out;
  }, rgb);
  const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const undo = async () => { await page.evaluate(() => undoLast()); await settle(); };
  const redo = async () => { await page.evaluate(() => redoLast()); await settle(); };
  const RED = "FFC7CE", GREEN = "C6EFCE", BLUE = "BDD7EE", YELLOW = "FFEB9C";
  const inCol = (letter, test) => filled.filter(test).map((r) => `${letter}${r}`);

  // ── 1. data po polsku: wpis, plik, kolory, zmiana ──
  await page.evaluate(() => updateSheetCell(1, 4, { value: "Wpis wcześniejszy", type: "string" }));
  const start = await parts();
  await pick(2, 3);
  await openPanel();
  await pill("cfScope", "col");
  await fill("before");
  ok("pole daty mówi, co wpisać", (await page.textContent("#cfValueLabel")) === "Data" && (await page.getAttribute("#cfValue", "placeholder")) === "29.12.2026", await page.getAttribute("#cfValue", "placeholder"));
  for (const [text, say] of [["", "Wpisz wartość."], ["abc", "Wpisz datę, np. 29.12.2026."], ["46385", "Wpisz datę, np. 29.12.2026."], ["31.02.2026", "Wpisz datę, np. 29.12.2026."], ["29.12.2026 8:30", "Godziny w regułach"]]) {
    await page.fill("#cfValue", text);
    await send();
    const got = await page.textContent("#cfError");
    ok(`data „${text}” odrzucona zrozumiałym zdaniem`, got.startsWith(say), got);
  }
  await page.fill("#cfValue", "05.01.2027"); // dzień i miesiąc do pomylenia
  await send();
  const before = await parts();
  ok("plik: „przed 5 stycznia” jako wzór z DATE, stara reguła tylko z numerem o 1 wyżej", before.tail === OLD.replace('priority="1"', 'priority="2"') + '<conditionalFormatting sqref="D2:D41"><cfRule type="expression" dxfId="3" priority="1"><formula>AND(ISNUMBER(D2),D2&lt;DATE(2027,1,5))</formula></cfRule></conditionalFormatting>', before.tail);
  ok("kolory: terminy przed 5.01.2027, bez pustych wierszy", same(await painted(RED), inCol("D", (r) => term(r) < TODAY + 7)), await painted(RED));
  await openPanel();
  ok("lista mówi datą", (await list())[0] === "Przed 05.01.2027 | D2:D41", await list());
  await edit();
  ok("zmiana: formularz pokazuje rodzaj i datę", (await page.inputValue("#cfKind")) === "before" && (await page.inputValue("#cfValue")) === "05.01.2027", await page.inputValue("#cfValue"));
  await fill("dbetween", ["2.1.2027", "2026-12-29"], "green");
  await send();
  await openPanel();
  ok("„między”: odwrócone daty ustawione po kolei, ostatni dzień z godziną wchodzi", (await list())[0] === "Od 29.12.2026 do 02.01.2027 | D2:D41" && same(await painted(GREEN), inCol("D", (r) => Math.floor(term(r)) >= TODAY && Math.floor(term(r)) <= TODAY + 4)), [await list(), await painted(GREEN)]);

  // ── 2. okres: bez pola wartości, zapis jak Excel ──
  await fill("thisMonth", [], "blue");
  ok("okres nie pyta o wartość", !(await page.isVisible("#cfValue")), null);
  await pill("cfScope", "col");
  await send();
  const month = await parts();
  ok("plik: timePeriod z formułą Excela", month.tail.includes('<cfRule type="timePeriod" dxfId="5" priority="1" timePeriod="thisMonth"><formula>AND(MONTH(D2)=MONTH(TODAY()),YEAR(D2)=YEAR(TODAY()))</formula></cfRule>'), month.tail);
  ok("ten miesiąc: grudzień 2026", same(await painted(BLUE), inCol("D", (r) => term(r) < TODAY + 3)), await painted(BLUE));

  // ── 3. usunięcie, Cofnij i Ponów przez wszystkie kroki ──
  await openPanel();
  await tap("#cfList .cf-trash");
  await page.waitForTimeout(50);
  await settle();
  const removed = await parts();
  ok("usunięty okres: data i reguła z Excela zostają", !removed.tail.includes("timePeriod") && removed.tail.includes("DATE(2027,1,2)") && (await list()).length === 2, await list());
  await undo();
  ok("Cofnij usunięcie", (await parts()).tail === month.tail, (await parts()).tail);
  await undo(); await undo();
  ok("Cofnij okres i zmianę daty", (await parts()).tail === before.tail, (await parts()).tail);
  await undo();
  ok("Cofnij dodanie: plik jak na początku, wcześniejszy wpis dalej jest", (await parts()).tail === start.tail && (await parts()).cells.includes("Wpis wcześniejszy"), (await parts()).tail);
  for (let i = 0; i < 4; i++) await redo();
  ok("Ponów do końca", (await parts()).tail === removed.tail, (await parts()).tail);

  // ── 4. data przy liczbach („większe niż”) i numer dnia z Excela pokazany jako data ──
  await pick(2, 3);
  await openPanel();
  await pill("cfScope", "col");
  await fill("gt", ["29.12.2026"], "yellow");
  await send();
  ok("„większe niż” data: w pliku numer dnia jak w Excelu", (await parts()).tail.includes('operator="greaterThan"><formula>46385</formula>'), (await parts()).tail);
  await openPanel();
  ok("lista: numer dnia pokazany jako data", (await list())[0] === "Większe niż 29.12.2026 | D2:D41", await list());

  // ── 5. plik z datami od 1904: ta sama data, inny numer dnia ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("stare.xlsx", await book([{ name: "Zlecenia", tail: "", data: data.replace(/(<c r="D\d+" s="1"><v>)([\d.]+)/g, (m, a, v) => a + (v - 1462)) }], true));
  for (const [kind, rgb, style] of [["lt", YELLOW, "yellow"], ["before", RED, "red"]]) {
    await pick(2, 3);
    await openPanel();
    await pill("cfScope", "col");
    await fill(kind, ["29.12.2026"], style);
    await send();
    ok(`1904, „${kind}”: terminy przed 29.12.2026`, same(await painted(rgb), kind === "lt" ? ROWS.filter((r) => empty(r) || term(r) < TODAY).map((r) => `D${r}`) : inCol("D", (r) => term(r) < TODAY)), await painted(rgb));
  }
  ok("1904: numer dnia w systemie pliku", (await parts()).tail.includes('operator="lessThan"><formula>44923</formula>'), (await parts()).tail);
  for (const [kind, rgb, style, hit] of [["after", GREEN, "green", (r) => Math.floor(term(r)) > TODAY], ["gt", BLUE, "blue", (r) => term(r) > TODAY + 2]]) {
    await pick(3, 3);
    await openPanel();
    await pill("cfPaint", "row");
    await fill(kind, [kind === "gt" ? "31.12.2026" : "29.12.2026"], style);
    await send();
    ok(`1904, cały wiersz, „${kind}”: właściwe wiersze od A do E`, same(await painted(rgb), filled.filter(hit).flatMap((r) => ["A", "B", "C", "D", "E"].map((c) => `${c}${r}`))), await painted(rgb));
    await undo();
  }

  // ── 5a. progi, których nie da się pokazać jako data ──
  const over = (n, sqref, op, f) => `<conditionalFormatting sqref="${sqref}"><cfRule type="${op ? "cellIs" : "expression"}" dxfId="0" priority="${n}"${op ? ` operator="${op}"` : ""}><formula>${f}</formula></cfRule></conditionalFormatting>`;
  const names = async () => { await openPanel(); return (await list()).map((x) => x.split(" | ")[0]); };
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("progi-1904.xlsx", await book([{ name: "Zlecenia", tail: over(1, "D2:D41", "greaterThan", "0") + over(2, "D2:D41", "lessThan", "2957003") + over(3, "D2:D41", "lessThan", "2957004"), data: data.replace(/(<c r="D\d+" s="1"><v>)([\d.]+)/g, (m, a, v) => a + (v - 1462)) }], true));
  ok("1904: dzień 0 to 01.01.1904, a za końcem kalendarza zostaje liczba", same(await names(), ["Większe niż 01.01.1904", "Mniejsze niż 31.12.9999", "Mniejsze niż 2957004"]), await names());
  await edit();
  ok("1904: formularz też pokazuje 01.01.1904", (await page.inputValue("#cfValue")) === "01.01.1904", await page.inputValue("#cfValue"));
  await send();
  ok("1904: zapis bez zmian zostawia dzień 0", (await parts()).tail.includes('operator="greaterThan"><formula>0</formula>'), (await parts()).tail);
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("progi.xlsx", await book([{ name: "Zlecenia", data, tail: [["greaterThan", "1000000000"], ["lessThan", "60"], ["lessThan", "59"], ["lessThan", "2958465"], ["lessThan", "2958466"], ["greaterThan", "0"]].map(([op, f], i) => over(i + 1, "D2:D41", op, f)).join("")
    + over(7, "H2:H41 D2:D41", "greaterThan", "46385") + over(8, "D2:D41", "", "AND(ISNUMBER(D2),D2&lt;DATE(2026,13,1))") + over(9, "D2:D41", "", "AND(ISNUMBER(D2),D2&lt;DATE(2026,2,28))") }]));
  const told = await names();
  ok("progi na kolumnie dat: data tylko tam, gdzie wróci ten sam numer", same(told.slice(0, 7), ["Większe niż 1000000000", "Mniejsze niż 60", "Mniejsze niż 28.02.1900", "Mniejsze niż 31.12.9999", "Mniejsze niż 2958466", "Większe niż 0", "Większe niż 29.12.2026"]), told);
  ok("DATE(2026,13,1) zostaje regułą z Excela, poprawna data dalej do zmiany", told[8] === "Przed 28.02.2026" && (await list())[7].includes("z Excela") && !/NaN|undefined/.test((await list()).join()), await list());
  await edit(2);
  await send();
  ok("zapis progu 60 bez zmian zostawia 60", (await parts()).tail.includes('operator="lessThan"><formula>60</formula>'), (await parts()).tail);
  // pierwsza komórka zakresu przestaje być datą → lista mówi numerem, bez zamykania panelu
  await openPanel();
  await page.evaluate(() => updateSheetCell(1, 3, { value: 7, type: "number" }));
  await pick(3, 1);
  await frame();
  await frame();
  ok("zmiana danych od razu zmienia opis progu na liście", (await list())[6].startsWith("Większe niż 46385"), await list());

  // ── 5b. „1/2” poza kolumną z datami to tekst, a nie numer dnia ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("ulamki.xlsx", await book([{ name: "Zlecenia", tail: "", data }]));
  await pick(2, 1);
  await openPanel();
  await pill("cfScope", "col");
  await fill("gt", ["1/2"], "red");
  await send();
  ok("„większe niż 1/2” poza datami: prośba o liczbę", (await page.textContent("#cfError")).startsWith("Wpisz liczbę"), await page.textContent("#cfError"));
  await fill("eq", ["1/2"], "red");
  await send();
  ok("„równe 1/2” poza datami: w pliku tekst", (await parts()).tail.includes('operator="equal"><formula>"1/2"</formula>') && (await names())[0] === "Równe „1/2”", (await parts()).tail);
  await edit();
  ok("zmiana: „1/2” wraca jako tekst", (await page.inputValue("#cfValue")) === "'1/2", await page.inputValue("#cfValue"));
  await tap("#cfCancel");
  await page.waitForSelector("#cfCancel", { state: "detached" });
  await pick(2, 3);
  await frame();
  await pill("cfScope", "col");
  await fill("eq", ["1/2"], "red");
  await send();
  ok("„równe 1/2” na kolumnie z datami: 1 lutego", (await parts()).tail.includes('operator="equal"><formula>46054</formula>') && (await names())[0] === "Równe 01.02.2026", (await parts()).tail);

  // ── 5c. „powtórzona” w całym wierszu liczy tylko wiersze reguły, bez nagłówka ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  const words = ["Status", "Pilne", "abc", "xyz", "Pilne"], five = ["A", "B"];
  await load("powtorzone.xlsx", await book([{ name: "Zlecenia", tail: "", data: `<sheetData><row r="1">${txt("A1", "Klient")}${txt("B1", "Status")}</row>${words.map((w, i) => `<row r="${i + 2}">${txt(`A${i + 2}`, `K${i + 2}`)}${txt(`B${i + 2}`, w)}</row>`).join("")}</sheetData>` }]));
  await pick(2, 1, 4, 1);
  await openPanel();
  await pill("cfPaint", "row");
  await pill("cfScope", "sel");
  await fill("dup", [], "red");
  await send();
  ok("powtórzona, wiersze 2–4: nagłówek „Status” i „Pilne” z wiersza 6 się nie liczą", (await parts()).tail.includes('sqref="A2:B4"') && (await parts()).tail.includes('COUNTIF($B$2:$B$4,$B2)&gt;1)') && !(await painted(RED)).length, [(await parts()).tail, await painted(RED)]);
  await edit();
  ok("powtórzona: formularz czyta ją z powrotem", (await page.inputValue("#cfKind")) === "dup" && (await page.isChecked('input[name="cfPaint"][value="row"]')), await list());
  await pill("cfScope", "col");
  await send();
  const both = (rows) => rows.flatMap((r) => five.map((c) => `${c}${r}`));
  ok("powtórzona, cała tabela: wiersze 3 i 6, liczenie do końca arkusza", (await parts()).tail.includes('COUNTIF($B$2:$B$1048576,$B2)&gt;1)') && same(await painted(RED), both([3, 6])), [(await parts()).tail, await painted(RED)]);

  // ── 5d. zaznaczenie w kolumnie wyliczanej nie blokuje „całego wiersza” ──
  await page.evaluate(() => { setSidebarOpen(false); document.getElementById("dcName").value = "Podwojona"; document.getElementById("dcExpr").value = "1+1"; document.getElementById("dcAddBtn").click(); });
  await settle();
  ok("kolumna wyliczana jest w tabeli", await page.evaluate(() => currentDisplayModel.headers.length > swbRealHeaderCount()), null);
  await pick(3, 2);
  await openPanel();
  await pill("cfPaint", "cell");
  const cellSay = await where();
  await pill("cfPaint", "row");
  const tableSay = await where();
  await pill("cfScope", "sel");
  ok("kolumna wyliczana: same komórki nie, cały wiersz tak", !cellSay.startsWith("Obejmie") && tableSay === "Obejmie A2:B6 (wierszy: 5)" && (await where()) === "Obejmie A3:B3 (wierszy: 1)", [cellSay, tableSay, await where()]);
  await page.evaluate(() => { setSidebarOpen(false); updateSheetCell(6, 1, { value: "abc", type: "string" }); });
  await settle();
  ok("powtórzona: dopisany wiersz 7 też się liczy", same(await painted(RED), both([3, 4, 6, 7])) && (await parts()).tail.includes('sqref="A2:B7"'), [await painted(RED), (await parts()).tail]);

  // ── 5d2. po filtrze: ostatni kawałek z jednego wiersza nie rośnie, więc liczenie też kończy się na nim ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("powtorzone.xlsx", await book([{ name: "Zlecenia", tail: "", data: `<sheetData><row r="1">${txt("A1", "Klient")}${txt("B1", "Status")}</row>${words.map((w, i) => `<row r="${i + 2}">${txt(`A${i + 2}`, `K${i + 2}`)}${txt(`B${i + 2}`, w)}</row>`).join("")}</sheetData>` }]));
  const dupTail = async (r1, r2) => { await pick(r1, 1, r2, 1); await openPanel(); await pill("cfPaint", "row"); await pill("cfScope", "sel"); await fill("dup", [], "red"); await send(); return (await parts()).tail; };
  await page.evaluate(() => { quickSearchOperatorsEl.checked = true; quickSearchEl.value = "Status:Pilne"; commitQuickSearch(); });
  await settle();
  const single = await dupTail(3, 6);
  ok("powtórzona po filtrze, kawałki 3 i 6: bez liczenia do końca arkusza", single.includes('sqref="A3:B3 A6:B6"') && single.includes("COUNTIF(") && !single.includes("1048576") && same(await painted(RED), both([3, 6])), [single, await painted(RED)]);
  await page.evaluate(() => { setSidebarOpen(false); resetFiltersBtn.click(); });
  await settle();
  const pair = await dupTail(5, 6);
  ok("powtórzona, wiersze 5–6 do końca danych: liczenie do końca arkusza", pair.includes('sqref="A5:B6"') && pair.includes("$B$5:$B$1048576"), pair);

  // ── 5e. filtr z setką kawałków i bardzo długa nazwa kolumny ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  const LONG = "Bardzo długa nazwa kolumny ".repeat(12).trim();
  await load("kawalki.xlsx", await book([{ name: "Zlecenia", tail: "", data: `<sheetData><row r="1">${txt("A1", "Klient")}${txt("B1", LONG)}</row>${Array.from({ length: 240 }, (_, i) => i + 2).map((r) => `<row r="${r}">${txt(`A${r}`, r % 2 ? "tak" : "nie")}${num(`B${r}`, r % 50)}</row>`).join("")}</sheetData>` }]));
  await page.evaluate(() => { quickSearchOperatorsEl.checked = true; quickSearchEl.value = "Klient:tak"; commitQuickSearch(); });
  await settle();
  const last = await page.evaluate(() => swbSelView().rows.length);
  await pick(3, 1, 241, 1);
  await openPanel();
  await pill("cfPaint", "row");
  await pill("cfScope", "sel");
  await page.selectOption("#cfKind", "dup");
  const refused = await where();
  await page.selectOption("#cfKind", "gt");
  ok(`filtr z ${last} kawałkami: „powtórzona” odmawia zrozumiale, inne rodzaje działają`, last >= 120 && refused.startsWith("Zaznaczenie ma za dużo osobnych kawałków") && (await where()).startsWith("Obejmie"), [last, refused, await where()]);
  const box = await page.evaluate(() => { const s = document.getElementById("cfCol"), b = document.getElementById("cfRulesBody"), cs = getComputedStyle(s); return [s.scrollWidth <= s.clientWidth + 1, b.scrollWidth <= b.clientWidth, cs.textOverflow, cs.overflowX]; });
  ok("długa nazwa kolumny nie wychodzi z listy", box[0] && box[1] && box[2] === "ellipsis", box);
  await page.evaluate(() => resetFiltersBtn.click());
  await settle();


  // ── 6. cały wiersz: status ──
  const rowsOf = (cols, test) => ROWS.filter((r) => !empty(r) && test(r)).flatMap((r) => cols.map((c) => `${c}${r}`)); // kolejność jak w painted
  const ALL = ["A", "B", "C", "D", "E"];
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("wiersze.xlsx", await book([{ name: "Zlecenia", tail: OLD, data }]));
  await pick(3, 1);
  await openPanel();
  ok("bez „całego wiersza” nie ma wyboru kolumny", !(await page.isVisible("#cfCol")), null);
  await pill("cfPaint", "row");
  ok("cały wiersz: od razu cała tabela, warunek na zaznaczonej kolumnie", (await where()) === "Obejmie A2:E41 (wierszy: 40)" && (await page.inputValue("#cfCol")) === "1" && (await page.locator("#cfCol option:checked").textContent()) === "Status (B)", [await where(), await page.inputValue("#cfCol")]);
  await fill("eq", ["pilne"], "red");
  await send();
  const byStatus = await parts();
  ok("plik: wzór z kolumną na sztywno, reguła z Excela zostaje", byStatus.tail === OLD.replace('priority="1"', 'priority="2"') + '<conditionalFormatting sqref="A2:E41"><cfRule type="expression" dxfId="3" priority="1"><formula>$B2="pilne"</formula></cfRule></conditionalFormatting>', byStatus.tail);
  ok("kolor mają dokładnie wiersze „Pilne”, od A do E", same(await painted(RED), rowsOf(ALL, (r) => status(r) === "Pilne")), await painted(RED));
  const td = (r, c) => page.evaluate(([r, c]) => { const x = document.querySelector(`#dataTable tr[data-row-key="wide:${r - 1}"] td[data-col-index="${c}"]`); return x && getComputedStyle(x).backgroundColor; }, [r, c]);
  ok("kolor widać na ekranie w całym wierszu", (await td(4, 0)) === "rgb(255, 199, 206)" && (await td(4, 1)) === "rgb(255, 199, 206)" && (await td(5, 0)) !== "rgb(255, 199, 206)", [await td(4, 0), await td(4, 1), await td(5, 0)]);
  await openPanel();
  ok("lista mówi, według której kolumny", (await list())[0] === "Równe „pilne” | Cały wiersz według Status (B) · A2:E41", await list());

  // ── 7. zmiana warunku na inną kolumnę; potem na same komórki i z powrotem ──
  await edit();
  ok("zmiana: formularz pokazuje cały wiersz i kolumnę", (await page.isChecked('input[name="cfPaint"][value="row"]')) && (await page.inputValue("#cfCol")) === "1" && (await page.inputValue("#cfValue")) === "pilne", null);
  await pick(5, 0);
  await frame();
  ok("zmiana: zaznaczenie w tabeli nie przestawia kolumny reguły", (await page.inputValue("#cfCol")) === "1", await page.inputValue("#cfCol"));
  await page.selectOption("#cfCol", "2");
  await fill("gt", ["1 000,5"], "blue");
  await send();
  ok("kwota z przecinkiem: w pliku kropka", (await parts()).tail.includes("<formula>AND(ISNUMBER($C2),$C2&gt;1000.5)</formula>"), (await parts()).tail);
  ok("kwota > 1000,5: właściwe wiersze", same(await painted(BLUE), rowsOf(ALL, (r) => amount(r) > 1000.5)), await painted(BLUE));
  await edit();
  await pill("cfPaint", "cell");
  ok("tylko komórki: te same wiersze, sama kolumna z warunkiem", (await where()) === "Obejmie C2:C41 (komórek: 40)", await where());
  await send();
  ok("tylko komórki: zwykła reguła w kolumnie C", (await parts()).tail.includes('sqref="C2:C41"><cfRule type="cellIs"') && same(await painted(BLUE), inCol("C", (r) => amount(r) > 1000.5)), (await parts()).tail);
  await edit();
  await pill("cfPaint", "row");
  await fill("past", [], "green");
  await page.selectOption("#cfCol", "3");
  await send();
  const late = await parts();
  ok("po terminie („przed dziś”): całe wiersze", late.tail.includes('sqref="A2:E41"><cfRule type="expression"') && late.tail.includes("<formula>AND(ISNUMBER($D2),$D2&lt;TODAY())</formula>") && same(await painted(GREEN), rowsOf(ALL, (r) => term(r) < TODAY)), late.tail);
  ok("plik: jedna reguła panelu i jedna z Excela, w swojej kolejności", (late.tail.match(/<cfRule/g) || []).length === 2 && late.tail.includes(OLD.replace('priority="1"', 'priority="2"')), late.tail);

  // ── 8. filtr: tylko widoczne wiersze, tekst z cudzysłowem ──
  await page.evaluate(() => { quickSearchOperatorsEl.checked = true; quickSearchEl.value = 'Klient:3'; commitQuickSearch(); });
  await settle();
  const shownRows = await page.evaluate(() => swbSelView().rows.map((x) => x.rowIndex0 + 1).filter((r) => r > 1));
  await pick(shownRows[0], 1, shownRows[5], 1);
  await openPanel();
  await pill("cfPaint", "row");
  await pill("cfScope", "sel");
  ok("filtr: zaznaczone wiersze to tylko widoczne", (await where()).includes("(wierszy: 6)"), await where());
  await fill("eq", ['pół "etatu"'], "yellow");
  await send();
  await page.evaluate(() => resetFiltersBtn.click());
  await settle();
  ok("filtr i cudzysłów: kolor tylko w widocznych wierszach z tym tekstem", same(await painted(YELLOW), rowsOf(ALL, (r) => status(r) === STATUS[2] && shownRows.slice(0, 6).includes(r))) && (await painted(YELLOW)).length > 0 && (await parts()).tail.includes('="pół ""etatu"""</formula>'), [shownRows, await painted(YELLOW)]);
  // zmiana wartości w komórce od razu przestawia kolor całego wiersza
  await page.evaluate(() => updateSheetCell(39, 3, { value: null, type: "blank" }));
  await settle();

  // ── 9. usunięcie, Cofnij, Ponów ──
  const full = await parts();
  await openPanel();
  await tap("#cfList .cf-trash");
  await page.waitForTimeout(50);
  await settle();
  const noPri = (x) => x.replace(/ priority="\d+"/g, ""); // dodanie przesunęło numery o 1, usunięcie ich nie cofa; kolejność ta sama
  ok("usunięta reguła całego wiersza: reszta zostaje", noPri((await parts()).tail) === noPri(late.tail), (await parts()).tail);
  await undo();
  ok("Cofnij usunięcie całego wiersza", (await parts()).tail === full.tail, (await parts()).tail);
  for (let i = 0; i < 5; i++) await undo(); // wpis, żółta, na wiersz, na komórki, kwota
  ok("Cofnij zmiany: pierwsza reguła wraca", (await parts()).tail === byStatus.tail && same(await painted(RED), rowsOf(ALL, (r) => status(r) === "Pilne")), (await parts()).tail);
  await undo();
  ok("Cofnij dodanie: sama reguła z Excela", (await parts()).tail === OLD, (await parts()).tail);
  for (let i = 0; i < 6; i++) await redo();
  ok("Ponów wszystko", (await parts()).tail === full.tail, (await parts()).tail);

  // ── 10. szeroki arkusz: warunek w kolumnie AB, tabela od kolumny A do AD ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  const wide = `<sheetData><row r="1">${Array.from({ length: 30 }, (_, c) => txt(`${O.colName(c + 1)}1`, `K${c + 1}`)).join("")}</row>${[2, 3, 4, 5, 6].map((r) => `<row r="${r}">${r === 5 ? "" : txt(`A${r}`, `w${r}`)}${r === 5 ? "" : txt(`AB${r}`, r % 2 ? "tak" : "nie")}</row>`).join("")}</sheetData>`;
  await load("szeroki.xlsx", await book([{ name: "Szeroki", tail: "", data: wide }]));
  await pick(2, 0);
  await openPanel();
  await pill("cfPaint", "row");
  await page.selectOption("#cfCol", { label: "K28 (AB)" });
  await fill("eq", ["tak"], "red");
  await send();
  ok("kolumna AB: cały wiersz 3 od A do AD", (await parts()).tail.includes('sqref="A2:AD6"><cfRule type="expression" dxfId="3" priority="1"><formula>$AB2="tak"</formula>') && same(await painted(RED), Array.from({ length: 30 }, (_, c) => `${O.colName(c + 1)}3`)), await painted(RED));

  // ── 11. plik z wykresem, obrazem, tabelą i regułą: pozostałe części co do bajtu ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("obiekty.xlsx", (await F.books())["wykres, obrazek, notatka i tabela"]);
  await page.evaluate(() => updateSheetCell(1, 0, { value: "Sty", type: "string" }));
  const obj = await parts();
  await pick(2, 1);
  await openPanel();
  await pill("cfPaint", "row");
  await fill("gt", ["10"], "red");
  await send();
  const objNow = await parts();
  const moved = Object.keys({ ...obj.all, ...objNow.all }).filter((f) => obj.all[f] !== objNow.all[f]);
  ok("wykres, obraz, tabela i reszta pliku bez zmian", same(moved.sort(), ["xl/styles.xml", "xl/worksheets/sheet1.xml"]) && Object.keys(obj.all).some((f) => /chart/.test(f)) && Object.keys(obj.all).some((f) => /media/.test(f)) && Object.keys(obj.all).some((f) => /tables/.test(f)), [moved, Object.keys(obj.all)]);
  ok("arkusz z obiektami: poza regułami bez zmian", objNow.s1.replace(/<conditionalFormatting[\s\S]*<\/conditionalFormatting>/, "") === obj.s1.replace(/<conditionalFormatting[\s\S]*<\/conditionalFormatting>/, ""), objNow.tail);

  // ── 12. dotyk i szerokość panelu ──
  await openPanel();
  await pill("cfPaint", "row");
  const small = await page.$$eval("#cfRulesBody :is(.cf-pill span, .cf-act, .btn, select, input[type=text])", (l) => l.map((e) => { const b = e.getBoundingClientRect(); return [e.className || e.id, Math.round(b.width), Math.round(b.height)]; }).filter((b) => b[2] && b[2] < (matchMedia("(pointer: coarse)").matches ? 44 : 36)));
  ok("cele dotykowe wystarczająco duże", !small.length, small);
  ok("nic nie wystaje w bok", await page.evaluate(() => { const b = document.getElementById("cfRulesBody"); return b.scrollWidth <= b.clientWidth; }), null);

  ok("bez błędów na stronie", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });

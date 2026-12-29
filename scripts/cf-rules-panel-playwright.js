// cf-rules-panel-playwright.js — panel „Reguły kolorów”: dodaj, zmień, usuń regułę w aplikacji.
//   node scripts/cf-rules-panel-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     TABLET=1 (iPad pionowo, 820×1180)
// Co nie może się stać: znika albo zmienia się nieruszana reguła; ruszają się wartości albo zwykłe kolory; Cofnij gubi wcześniejszy
// wpis, a szkic regułę; ginie wpis z otwartej komórki; reguła trafia w inne komórki niż zaznaczone (filtr, sortowanie, scalone,
// ukryta kolumna, nagłówek w 3. wierszu, drugi arkusz); CSV kończy się niejasnym błędem; ekran skacze po dodaniu.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const TABLET = process.env.TABLET === "1";
const TOUCH = MOBILE || TABLET;
const LABEL = `panel reguł kolorów (${ENGINE}${MOBILE ? ", 390 px" : TABLET ? ", 820 px" : ""})`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// Nagłówek w wierszu 3 (nad nim tytuł), dane w 4–63; kolumna D ukryta, B10:B11 scalone.
const ROWS = 60, FIRST = 4, LAST = FIRST + ROWS - 1;
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
const amount = (r) => (r * 7) % 40 + 0.5;
const row = (r) => `<row r="${r}">${txt(`A${r}`, `Osoba ${r}`)}${r === 11 ? "" : `<c r="B${r}"><v>${amount(r)}</v></c>`}${txt(`C${r}`, r % 2 ? "nieparzysty" : "parzysty")}<c r="D${r}"><v>${r}</v></c><c r="E${r}"><v>${r % 5}</v></c></row>`;
const data = `<cols><col min="4" max="4" width="9" hidden="1" customWidth="1"/></cols><sheetData><row r="1">${txt("A1", "Raport")}</row><row r="3">${["Kto", "Kwota", "Rodzaj", "Ukryta", "Reszta"].map((h, i) => txt(`${O.colName(i + 1)}3`, h)).join("")}</row>${Array.from({ length: ROWS }, (_, i) => row(FIRST + i)).join("")}</sheetData>`;
const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"';
const BAR = '<conditionalFormatting sqref="E4:E63"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" ' + X14 + '><x14:id>{0000000A-1111-4222-8333-444444444444}</x14:id></ext></extLst></cfRule></conditionalFormatting>';
const FORMULA = '<conditionalFormatting sqref="A4:A63"><cfRule type="expression" dxfId="2" priority="2"><formula>$E4=3</formula></cfRule></conditionalFormatting>';
const EXT = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{0000000A-1111-4222-8333-444444444444}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>E4:E63</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
const TAIL = `<mergeCells count="1"><mergeCell ref="B10:B11"/></mergeCells>${BAR}${FORMULA}${EXT}`;
const second = `<sheetData><row r="1">${txt("A1", "Kod")}${txt("B1", "Ile")}</row>${[2, 3, 4, 5].map((r) => `<row r="${r}">${txt(`A${r}`, r === 4 ? "k2" : `k${r}`)}<c r="B${r}"><v>${r}</v></c></row>`).join("")}</sheetData>`;

(async () => {
  const buffer = await O.book([{ name: "Kwoty", tail: TAIL, data }, { name: "Drugi", tail: "", data: second }]);
  const browser = await pw[ENGINE].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : TABLET ? { width: 820, height: 1180 } : { width: 1280, height: 860 }, ...(TOUCH ? { hasTouch: true, isMobile: true } : {}) });
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const load = async (name, mimeType, buf) => {
    await page.setInputFiles("#fileInput", { name, mimeType, buffer: buf });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), name);
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await settled(page);
  };
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await load("kwoty.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer);

  // ── pomocnicze ──
  const settle = async () => { await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy()); await settled(page); };
  const parts = async () => {
    const bytes = await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; });
    const zip = await JSZip.loadAsync(Buffer.from(bytes));
    const read = (p) => zip.file(p).async("string");
    const s1 = await read("xl/worksheets/sheet1.xml");
    return { s1, tail: O.tailOf(s1), cells: s1.slice(0, s1.indexOf("</sheetData>")), s2: O.tailOf(await read("xl/worksheets/sheet2.xml")), dxfs: /<dxfs[\s\S]*<\/dxfs>/.exec(await read("xl/styles.xml"))[0], xfs: /<cellXfs[\s\S]*<\/cellXfs>/.exec(await read("xl/styles.xml"))[0] };
  };
  const pick = (r1, c1, r2 = r1, c2 = c1) => page.evaluate(([a, b, c, d]) => {
    setSelectionKind("cell", { repaint: false });
    const key = (r) => getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r - 1));
    setFocusedCell(key(a), b, { scroll: false });
    if (a !== c || b !== d) setSelectedCell(key(c), d, { scroll: false });
  }, [r1, c1, r2, c2]);
  const tap = (sel) => (TOUCH ? page.locator(sel).first().tap() : page.locator(sel).first().click());
  const openPanel = async () => {
    if (!(await page.evaluate(() => isSidebarOpen() && document.getElementById("panel-color-rules").classList.contains("rb-pane-on")))) {
      if (!MOBILE) await page.click("#rbTab-home");
      const b = page.locator('#rbCmds [data-rb-panel="panel-color-rules"]').first();
      await b.scrollIntoViewIfNeeded();
      await (TOUCH ? b.tap() : b.click());
    }
    await page.waitForSelector("#cfListTitle, #cfNoFile");
    await page.waitForTimeout(400); // wysunięcie panelu
  };
  const fill = async (kind, values = [], style = "") => {
    await page.selectOption("#cfKind", kind);
    if (values[0] != null) await page.fill("#cfValue", values[0]);
    if (values[1] != null) await page.fill("#cfValue2", values[1]);
    if (style) await tap(`#cfForm .cf-swatch:has(input[value="${style}"])`);
  };
  const scopeTo = (value) => tap(`#cfForm .cf-pill:has(input[value="${value}"])`);
  const where = () => page.textContent("#cfWhere");
  const send = async () => { await tap("#cfSubmit"); await page.waitForTimeout(50); await settle(); if (MOBILE && !(await page.isVisible("#cfError"))) await page.waitForFunction(() => !isSidebarOpen()); }; // telefon: po udanym zapisie widać tabelę
  const list = () => page.$$eval("#cfList .cf-rule", (l) => l.map((x) => `${x.querySelector(".cf-name").textContent} | ${x.querySelector(".cf-range").textContent}`));
  // komórki o tym tle z reguł (wszystkie, także poza ekranem)
  const painted = (rgb) => page.evaluate((want) => {
    const out = [], map = getSheetCFMap(currentSheetName);
    for (const r of baseRows) for (let c = 0; c < currentHeaders.length; c++) {
      const v = map?.at(r.rowIndex0, c);
      if (v?.fillColor?.replace("#", "").slice(-6).toUpperCase() === want) out.push(XLSX.utils.encode_cell({ r: r.rowIndex0, c }));
    }
    return out;
  }, rgb);
  const onScreen = (r, c) => page.evaluate(([r, c]) => { const td = document.querySelector(`#dataTable tr[data-row-key="wide:${r - 1}"] td[data-col-index="${c}"]`); return td && getComputedStyle(td).backgroundColor; }, [r, c]);
  const undo = async () => { await page.evaluate(() => undoLast()); await settle(); };
  const redo = async () => { await page.evaluate(() => redoLast()); await settle(); };
  const start = await parts();

  // ── 1. dodanie: zaznaczenie, polski przecinek, wcześniejszy wpis i wpis z otwartej komórki ──
  await page.evaluate(() => updateSheetCell(4, 0, { value: "Wpis wcześniejszy", type: "string" }));
  await pick(FIRST, 1, 23, 1);
  await openPanel();
  ok("zakres widać przed zatwierdzeniem", (await where()) === "Obejmie B4:B23 (komórek: 20)", await where());
  ok("lista: reguły z Excela w kolejności, pasek danych raz", JSON.stringify(await list()) === JSON.stringify(["Paski danych | E4:E63 · z Excela", "Formuła | A4:A63 · z Excela"]), await list());
  await send();
  ok("bez wartości: zdanie w panelu, plik bez zmian", (await page.textContent("#cfError")) === "Wpisz wartość." && !(await page.evaluate(() => undoStack.some((s) => s.file))), await page.textContent("#cfError"));
  for (const [text, say] of [["abc", "Wpisz liczbę, np. 12,5."], ["8:30", "Godziny w regułach"], ["29.12.2026 8:30", "Godziny w regułach"], ["=A1", "Wpisz zwykłą wartość"]]) {
    await fill("gt", [text]);
    await send();
    const got = await page.textContent("#cfError");
    ok(`„${text}” odrzucone zrozumiałym zdaniem`, got.startsWith(say), got);
  }
  await fill("gt", ["12,5"], "green");
  await send();
  await openPanel();
  const added = await parts();
  const NEW = '<conditionalFormatting sqref="B4:B23"><cfRule type="cellIs" dxfId="3" priority="1" operator="greaterThan"><formula>12.5</formula></cfRule></conditionalFormatting>';
  ok("plik: nowa reguła na górze z kropką 12.5, stare tylko z numerem o 1 wyżej", added.tail === TAIL.replace(BAR, BAR.replace('priority="1"', 'priority="2"')).replace(FORMULA, FORMULA.replace('priority="2"', 'priority="3"') + NEW), added.tail);
  ok("plik: style reguł tylko dopisane na końcu", added.dxfs.replace(/count="\d+"/, "").startsWith(start.dxfs.replace(/count="\d+"/, "").replace("</dxfs>", "")), added.dxfs);
  ok("plik: wcześniejszy wpis jest, reszta komórek i zwykłe style bez zmian", added.cells.includes("Wpis wcześniejszy") && added.xfs === start.xfs && added.cells.replace(/<c r="A5"[\s\S]*?<\/c>/, "") === start.cells.replace(/<c r="A5"[\s\S]*?<\/c>/, ""), added.cells.slice(0, 900));
  const green = await painted("C6EFCE");
  const want = Array.from({ length: 20 }, (_, i) => FIRST + i).filter((r) => r !== 11 && amount(r) > 12.5).map((r) => `B${r}`);
  ok("kolory tylko w zaznaczonych komórkach większych niż 12,5", JSON.stringify(green) === JSON.stringify(want), green);
  ok("kolor widać na ekranie", (await onScreen(5, 1)) === "rgb(198, 239, 206)" && (await onScreen(6, 1)) !== "rgb(198, 239, 206)", [await onScreen(5, 1), await onScreen(6, 1)]);
  ok("zaznaczenie zostaje", (await page.evaluate(() => `${focusedCellState?.rowKey} ${selectedCellState?.rowKey}`)) === "wide:3 wide:22", null);
  ok("lista: nowa reguła na górze", (await list())[0] === "Większe niż 12,5 | B4:B23", await list());

  // ── 2. zmiana: rodzaj, wartości, kolor; zakres zostaje ──
  await tap("#cfList .cf-pencil");
  await page.waitForSelector("#cfCancel");
  await tap("#cfCancel");
  await page.waitForSelector("#cfCancel", { state: "detached" });
  await tap("#cfList .cf-pencil");
  await page.waitForSelector("#cfCancel");
  ok("zmiana i Anuluj nie zamykają panelu", await page.evaluate(() => isSidebarOpen()), null);
  ok("zmiana: formularz pokazuje regułę", (await page.inputValue("#cfValue")) === "12,5" && (await page.inputValue("#cfKind")) === "gt" && (await page.isChecked('#cfForm input[value="green"]')) && (await where()).includes("B4:B23"), await where());
  await fill("between", ["30", "20,5"], "blue");
  await send();
  await openPanel();
  const edited = await parts();
  ok("plik: zmieniona tylko ta reguła", edited.tail === added.tail.replace(/<cfRule type="cellIs"[\s\S]*?<\/cfRule>/, '<cfRule type="cellIs" dxfId="4" priority="1" operator="between"><formula>20.5</formula><formula>30</formula></cfRule>'), edited.tail);
  ok("lista po zmianie", (await list())[0] === "Między 20,5 a 30 | B4:B23", await list());

  // ── 3. usunięcie, Cofnij i Ponów przez wszystkie kroki ──
  await tap("#cfList .cf-trash");
  await page.waitForTimeout(50);
  await settle();
  ok("po usunięciu panel dalej otwarty", await page.evaluate(() => isSidebarOpen()), null);
  ok("po usunięciu cudze reguły zostają, znika tylko ta", !(await parts()).tail.includes("cellIs") && (await list()).length === 2, await list());
  await undo();
  ok("Cofnij usunięcie", (await parts()).tail === edited.tail, (await parts()).tail);
  await undo();
  ok("Cofnij zmianę", (await parts()).tail === added.tail, (await parts()).tail);
  await undo();
  const back = await parts();
  ok("Cofnij dodanie: reguły jak w pliku, wcześniejszy wpis dalej jest", back.tail === TAIL && back.cells.includes("Wpis wcześniejszy"), back.tail);
  await undo();
  ok("Cofnij sięga też wpisu sprzed reguł", !(await parts()).cells.includes("Wpis wcześniejszy"), null);
  await redo(); await redo(); await redo();
  ok("Ponów: wpis, dodanie i zmiana wracają", (await parts()).tail === edited.tail && (await parts()).cells.includes("Wpis wcześniejszy"), (await parts()).tail);

  // ── 4. niezapisany wpis w otwartej komórce i miejsce na ekranie ──
  await page.evaluate(() => { setSidebarOpen(false); setFocusedCell("wide:49", 0, { scroll: true }); });
  await settled(page);
  await page.evaluate(() => { openCellEditor(findCellElement(focusedCellState)); activeCellEditor.input.value = "Z edytora"; });
  const top = await page.evaluate(() => tableWrapEl.scrollTop);
  await page.evaluate(() => { swbRibbon.openPanel("panel-color-rules"); });
  await page.waitForTimeout(400);
  await fill("contains", ["osoba"], "yellow");
  await scopeTo("col");
  ok("„Cała kolumna” = wiersze danych pod nagłówkiem", (await where()) === "Obejmie A4:A63 (komórek: 60)", await where());
  await send();
  const typed = await parts();
  ok("wpis z otwartej komórki jest w pliku", typed.cells.includes("Z edytora"), null);
  ok("„zawiera” zapisane jak w Excelu", typed.tail.includes('type="containsText" dxfId="5" priority="1" operator="containsText" text="osoba"><formula>NOT(ISERROR(SEARCH("osoba",A4)))</formula>') || typed.tail.includes("SEARCH(&quot;osoba&quot;,A4)"), typed.tail);
  ok("ekran nie skacze", top > 200 && Math.abs((await page.evaluate(() => tableWrapEl.scrollTop)) - top) < 3, [top, await page.evaluate(() => tableWrapEl.scrollTop)]);

  // ── 5. filtr, sortowanie, scalone, ukryta kolumna, wiersz nad nagłówkiem ──
  const scopeAt = async (...sel) => { await pick(...sel); await openPanel(); await page.waitForFunction(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r(true))))); return where(); };
  ok("scalona komórka = całe scalenie", (await scopeAt(10, 1)).includes("B10:B11"), await where());
  ok("ukryta kolumna w środku zaznaczenia wchodzi jak w Excelu", (await scopeAt(5, 2, 6, 4)).includes("C5:E6"), await where());
  ok("wiersz nad nagłówkiem", (await scopeAt(1, 0)).includes("A1 "), await where());
  await page.evaluate(() => { quickSearchOperatorsEl.checked = true; quickSearchEl.value = 'Rodzaj:="nieparzysty"'; commitQuickSearch(); });
  await settle();
  ok("filtr: tylko widoczne wiersze", (await scopeAt(5, 1, 9, 1)) === "Obejmie B5, B7, B9 (komórek: 3)", await where());
  await fill("lt", ["100"], "violet");
  await send();
  ok("filtr: w pliku te same kawałki, a filtr zostaje", (await parts()).tail.includes('sqref="B5 B7 B9"') && (await page.evaluate(() => viewRows.length)) === ROWS / 2, (await parts()).tail);
  await page.evaluate(() => { resetFiltersBtn.click(); setSidebarOpen(false); });
  await settle();
  await page.evaluate(() => { setPrimarySort("Kwota", "desc"); applyCurrentSort(); });
  await settle();
  const seen = await page.evaluate(() => { const v = swbSelView(), i = v.rows.findIndex((r) => r.rowIndex0 >= 3), two = v.rows.slice(i, i + 3); setFocusedCell(getRowSelectionKey(two[0]), 1, { scroll: false }); setSelectedCell(getRowSelectionKey(two[2]), 1, { scroll: false }); return two.map((r) => `B${r.rowIndex0 + 1}`); });
  await openPanel();
  await page.waitForTimeout(100);
  const sorted = await where();
  ok("sortowanie: te wiersze, które widać", seen.every((ref) => new RegExp(`\\b${ref}\\b`).test(sorted)) && /komórek: 3\)/.test(sorted), [seen, sorted]);
  await page.evaluate(() => { swbResetSort(); });

  // ── 6. drugi arkusz ──
  await page.evaluate(() => { setSidebarOpen(false); sheetSelect.value = "Drugi"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Drugi" && currentHeaders.includes("Kod"));
  await settle();
  const firstBefore = (await parts()).tail;
  await pick(2, 0, 5, 0);
  await openPanel();
  ok("drugi arkusz ma własną listę", (await page.textContent("#cfListTitle")) === "W tym arkuszu nie ma jeszcze reguł.", await page.textContent("#cfListTitle"));
  await fill("dup", [], "red");
  ok("powtórzone: bez pola wartości", !(await page.isVisible("#cfValue")), null);
  await send();
  const both = await parts();
  ok("reguła trafia do drugiego arkusza, pierwszy bez zmian", /sqref="A2:A5"><cfRule type="duplicateValues" dxfId="\d+" priority="1"\/>/.test(both.s2) && both.tail === firstBefore, both.s2);
  ok("powtórzone kolorują oba „k2”", JSON.stringify(await painted("FFC7CE")) === '["A2","A4"]', await painted("FFC7CE"));

  // ── 7. ukryte kolory, dotyk, nic nie wychodzi poza panel ──
  await openPanel();
  await page.evaluate(() => { showConditionalFormattingEl.click(); });
  await page.waitForTimeout(100);
  ok("ukryte kolory: informacja z przyciskiem", await page.isVisible("#cfHidden .btn"), null);
  await tap("#cfHidden .btn");
  await page.waitForTimeout(100);
  ok("„Pokaż” włącza kolory", !(await page.isVisible("#cfHidden")) && (await page.isChecked("#showConditionalFormatting")), null);
  const small = await page.$$eval("#cfRulesBody :is(.cf-pill span, .cf-swatch span, .cf-act, .btn, select, input[type=text])", (l) => l.map((e) => { const b = e.getBoundingClientRect(); return [e.className || e.id, Math.round(b.width), Math.round(b.height)]; }).filter((b) => b[2] && b[2] < (matchMedia("(pointer: coarse)").matches ? 44 : 36)));
  ok("cele dotykowe wystarczająco duże", !small.length, small);
  ok("nic nie wystaje w bok", await page.evaluate(() => { const b = document.getElementById("cfRulesBody"); return b.scrollWidth <= b.clientWidth; }), null);

  // ── 8. szkic ──
  const id = await page.evaluate(async () => { await swbDrafts.saveImmediately(); await swbDrafts._flush(); return swbDrafts._id(); });
  await page.evaluate((x) => swbDrafts.restore(x), id);
  await settle();
  const draft = await parts();
  ok("szkic ma reguły z obu arkuszy", draft.tail === both.tail && draft.s2 === both.s2, [draft.tail, draft.s2]);

  // ── 9. CSV ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  await load("lista.csv", "text/csv", Buffer.from("Kto;Ile\nAnna;3\nOla;5\n"));
  await openPanel();
  ok("CSV: jasne zdanie zamiast formularza", (await page.textContent("#cfNoFile")).includes(".xlsx") && !(await page.$("#cfForm")), null);

  // ── 10. .ods i .xlsb: też ZIP, ale bez arkuszy w XML-u Excela ──
  for (const ext of ["ods", "xlsb"]) {
    await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
    const bytes = await page.evaluate((type) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kto", "Ile"], ["Anna", 3], ["Ola", 5]]), "A"); return [...new Uint8Array(XLSX.write(wb, { bookType: type, type: "array" }))]; }, ext);
    await load(`lista.${ext}`, "application/octet-stream", Buffer.from(bytes));
    await openPanel();
    ok(`.${ext}: jasne zdanie zamiast formularza`, (await page.$("#cfNoFile")) && (await page.textContent("#cfNoFile")).includes(".xlsx") && !(await page.$("#cfForm")), null);
  }

  // ── 11. zmiana cudzej reguły: styl, zapisy liczb i tekstu, Cofnij przy otwartym formularzu ──
  await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
  const is = (sq, op, f, dxf, pri) => `<conditionalFormatting sqref="${sq}"><cfRule type="cellIs" dxfId="${dxf}" priority="${pri}" operator="${op}"><formula>${f}</formula></cfRule></conditionalFormatting>`;
  const excel = await JSZip.loadAsync(await O.book([{ name: "Kody", tail: is("B2:B5", "greaterThan", "2", 0, 1) + is("A2:A5", "equal", '""', 1, 2) + is("A2:A5", "equal", '"k2 "', 1, 3), data: second }]));
  const BOLD = '<dxf><font><b/><strike/><color rgb="FF9C0006"/></font><numFmt numFmtId="164" formatCode="0.000"/><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>';
  const styles = await excel.file("xl/styles.xml").async("string");
  excel.file("xl/styles.xml", styles.replace(/<dxfs[^>]*>/, (m) => `${m.replace(/count="(\d+)"/, (_, n) => `count="${Number(n) + 1}"`)}${BOLD}`));
  await load("kody.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", await excel.generateAsync({ type: "nodebuffer" }));
  const file = async () => { const bytes = await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; }); const z = await JSZip.loadAsync(Buffer.from(bytes)); return { tail: O.tailOf(await z.file("xl/worksheets/sheet1.xml").async("string")), styles: await z.file("xl/styles.xml").async("string") }; };
  const change = async (n, value, style = "") => {
    await openPanel();
    await tap(`#cfList .cf-rule:nth-child(${n}) .cf-pencil`);
    await page.waitForSelector("#cfCancel");
    const shown = await page.inputValue("#cfValue");
    if (value != null) await page.fill("#cfValue", value);
    if (style) await tap(`#cfForm .cf-swatch:has(input[value="${style}"])`);
    await send();
    return shown;
  };
  await change(1, "3");
  let now = await file();
  ok("zmiana samej liczby zostawia styl Excela (pogrubienie, przekreślenie, format)", now.tail.includes('dxfId="0" priority="1" operator="greaterThan"><formula>3<') && now.styles.includes(BOLD), now.tail);
  await change(1, "1 000 000");
  ok("„1 000 000” w „większe niż” to milion", (await file()).tail.includes("<formula>1000000</formula>"), (await file()).tail);
  ok("pusty tekst: pole pokazuje apostrof i da się zapisać bez zmian", (await change(2, null)) === "'" && (await file()).tail.includes('priority="2" operator="equal"><formula>""</formula>'), (await file()).tail);
  ok("spacja na końcu tekstu przeżywa zapis bez zmian", (await change(3, null)) === "'k2 " && (await file()).tail.includes('<formula>"k2 "</formula>'), (await file()).tail);
  await change(3, "2 500 000");
  ok("„2 500 000” w „równe” to liczba", (await file()).tail.includes("<formula>2500000</formula>"), (await file()).tail);
  await change(3, "'500 600 700");
  ok("po apostrofie tekst: numer telefonu", (await file()).tail.includes('<formula>"500 600 700"</formula>'), (await file()).tail);
  ok("numer telefonu wraca do pola jako tekst", (await change(3, null)) === "'500 600 700" && (await file()).tail.includes('<formula>"500 600 700"</formula>'), null);
  await openPanel();
  await fill("contains", ["k2 "]);
  await pick(2, 0, 5, 0);
  await send();
  ok("„zawiera” szuka ze spacją na końcu", (await file()).tail.includes('text="k2 "'), (await file()).tail);
  await undo();
  // Cofnij zmianę rodzaju i koloru, gdy formularz pokazuje już nowe
  await openPanel();
  await tap("#cfList .cf-pencil");
  await page.waitForSelector("#cfCancel");
  await page.selectOption("#cfKind", "lt");
  await send();
  await openPanel();
  await tap("#cfList .cf-pencil");
  await page.waitForSelector("#cfCancel");
  ok("formularz pokazuje „mniejsze”", (await page.inputValue("#cfKind")) === "lt", null);
  await undo();
  await page.waitForTimeout(100);
  ok("Cofnij: formularz nie trzyma się reguły, której już nie ma", !(await page.$("#cfCancel")) && (await list())[0].startsWith("Większe niż"), await list());
  // wejście w scalenie: kolumna, z której przyszła strzałka
  ok("miejsce wejścia w scalenie zostaje po zapisie i po Cofnij", await (async () => {
    await pick(3, 1);
    await page.evaluate(() => { swbMergeLane = { rowKey: "wide:2", col: 1 }; });
    await openPanel();
    await fill("dup");
    await send();
    const after = await page.evaluate(() => swbMergeLane?.col);
    await undo();
    return after === 1 && (await page.evaluate(() => swbMergeLane?.col)) === 1;
  })(), null);

  ok("bez błędów na stronie", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });

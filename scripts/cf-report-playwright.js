// cf-report-playwright.js — kolory z reguł w Raporcie, w „Drukuj / PDF” i w pobranym PDF.
//   node scripts/cf-report-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)
// TO NIE MOŻE SIĘ STAĆ:
// 1. komórka w Raporcie albo PDF ma inne tło, kolor tekstu, pogrubienie lub kursywę niż w tabeli (reguły z Excela i z panelu,
//    skala kolorów, daty, cały wiersz), także w układzie „cykl jako wiersz” i po podziale na strony,
// 2. ciemny motyw zmienia kolory na kartce,
// 3. kolory rozpychają kartkę: tekst ucięty, wiersz poza marginesem, inna liczba stron niż bez reguł,
// 4. „Oszczędny (cz-b)” drukuje kolory, a wyłączone w Widoku kolory i tak są na kartce,
// 6. jasny tekst z reguły znika na białej kartce, bo ciemne tło komórki (z pliku albo z paska tabeli) zostało na ekranie,
// 5. plik bez reguł dostaje w Raporcie jakiekolwiek kolory.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const O = require("./row-ops-oracle/cf-ranges.js");
const JSZip = require("../lib/jszip.min.js");
const C = require("../app/cf-rules.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const LABEL = `kolory z reguł w Raporcie i PDF (${ENGINE}${MOBILE ? ", 390 px" : ""})`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

const NOW = new Date(2026, 11, 29, 12, 0, 0), TODAY = 46385; // wtorek 29.12.2026 na zegarze strony
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${esc(s)}</t></is></c>`;
const num = (ref, v, s = 0) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
const rule = (sqref, attrs, ...f) => `<conditionalFormatting sqref="${sqref}"><cfRule ${attrs}>${f.map((x) => `<formula>${esc(x)}</formula>`).join("")}</cfRule></conditionalFormatting>`;

// Zlecenia: Klient, Status, Kwota, Termin, Ocena. 60 wierszy = kilka stron, wiersz 7 pusty.
const N = 60;
const STATUS = ["Pilne", "W toku", "Zrobione"];
const orders = `<sheetData><row r="1">${["Klient", "Status", "Kwota", "Termin", "Ocena"].map((h, i) => txt(`${O.colName(i + 1)}1`, h)).join("")}</row>${Array.from({ length: N }, (_, i) => i + 2).map((r) => (r === 7 ? `<row r="7"/>`
  : `<row r="${r}">${txt(`A${r}`, `Klient ${r}`)}${txt(`B${r}`, STATUS[r % 3])}${num(`C${r}`, (r * 137) % 2000)}${num(`D${r}`, TODAY - 20 + r, 1)}${num(`E${r}`, r % 11)}</row>`)).join("")}</sheetData>`;
const ORDER_RULES = rule(`A2:E${N + 1}`, 'type="expression" dxfId="0" priority="1"', '$B2="Pilne"')
  + rule(`C2:C${N + 1}`, 'type="cellIs" dxfId="1" priority="2" operator="greaterThan"', "1000")
  + rule(`D2:D${N + 1}`, 'type="timePeriod" dxfId="2" priority="3" timePeriod="thisWeek"', "TRUE")
  + `<conditionalFormatting sqref="E2:E${N + 1}"><cfRule type="colorScale" priority="4"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>`;
// Obieg: 3 cykle po 3 kolumny (etykiety scalone nad nagłówkiem) → układ „cykl jako wiersz”
const loop = `<sheetData><row r="1">${[1, 2, 3].map((n) => txt(`${O.colName(n * 3 - 1)}1`, `${n} Cykl`)).join("")}</row><row r="2">${["Nr", "Osoba", "od", "do", "Osoba", "od", "do", "Osoba", "od", "do"].map((h, i) => txt(`${O.colName(i + 1)}2`, h)).join("")}</row>${Array.from({ length: 12 }, (_, i) => i + 3).map((r) => `<row r="${r}">${txt(`A${r}`, `T-${r}`)}${[0, 1, 2].filter((n) => n <= r % 3).map((n) => txt(`${O.colName(n * 3 + 2)}${r}`, `Osoba numer ${r + n}`) + num(`${O.colName(n * 3 + 3)}${r}`, TODAY - r - n * 9, 1) + num(`${O.colName(n * 3 + 4)}${r}`, TODAY - r - n * 9 + 4, 1)).join("")}</row>`).join("")}</sheetData>`;
const LOOP_TAIL = `<mergeCells count="3"><mergeCell ref="B1:D1"/><mergeCell ref="E1:G1"/><mergeCell ref="H1:J1"/></mergeCells>${rule("E3:E14", 'type="containsText" dxfId="0" priority="1" operator="containsText" text="1"', 'NOT(ISERROR(SEARCH("1",E3)))')}${rule("J3:J14 D3:D14", 'type="cellIs" dxfId="1" priority="2" operator="lessThan"', "TODAY()-5")}`;
// Statusy z własnym ciemnym tłem (styl 2) i reguła, która zmienia tylko kolor tekstu na biały; kolumna C bez tła.
const dark = orders.replace(/<c r="B(\d+)" t/g, (m, r) => (r === "1" ? m : `<c r="B${r}" s="2" t`));
const DARK_RULES = rule(`A2:C${N + 1}`, 'type="expression" dxfId="3" priority="1"', '$B2="Pilne"');
const DXFS = `<dxfs count="4"><dxf><font><b/><i/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf><dxf><font><color rgb="FF006100"/></font></dxf><dxf><fill><patternFill><bgColor rgb="FF1F4E79"/></patternFill></fill></dxf><dxf><font><b/><i/><color rgb="FFFFFFFF"/></font></dxf></dxfs>`;

(async () => {
  const zip = await JSZip.loadAsync(await O.book([{ name: "Zlecenia", tail: ORDER_RULES, data: orders }, { name: "Obieg", tail: LOOP_TAIL, data: loop }, { name: "Zwykły", tail: "", data: orders }, { name: "Panel", tail: "", data: orders }, { name: "Ciemne", tail: DARK_RULES, data: dark }]));
  zip.file("xl/styles.xml", (await zip.file("xl/styles.xml").async("string")).replace(/<dxfs[\s\S]*<\/dxfs>/, DXFS).replace(/<cellXfs[\s\S]*<\/cellXfs>/, '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/></cellXfs>')
    .replace('<fills count="2">', '<fills count="3">').replace("</fills>", '<fill><patternFill patternType="solid"><fgColor rgb="FF1F2937"/></patternFill></fill></fills>'));
  // reguły zapisane tak, jak robi to panel: data w kolumnie, cały wiersz według statusu i według terminu
  const area = (c1, c2) => [{ s: { r: 1, c: c1 }, e: { r: N, c: c2 } }];
  await C.apply(zip, { sheet: "Panel", add: { ranges: area(0, 4), kind: "past", values: [], col: 3, style: C.STYLES.yellow } });
  await C.apply(zip, { sheet: "Panel", add: { ranges: area(0, 4), kind: "eq", values: ["Pilne"], col: 1, style: C.STYLES.red } });
  await C.apply(zip, { sheet: "Panel", add: { ranges: area(3, 3), kind: "before", values: ["2027-01-05"], style: C.STYLES.blue } });
  const buffer = await zip.generateAsync({ type: "nodebuffer" });
  const browser = await pw[ENGINE].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: true } : {}) });
  const page = await context.newPage();
  page.setDefaultTimeout(20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.clock.setFixedTime(NOW);
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.setInputFiles("#fileInput", { name: "zlecenia.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
  await page.waitForFunction(() => currentFileName === "zlecenia.xlsx" && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'));
  await settled(page);

  const sheet = async (name) => {
    await page.evaluate((n) => { sheetSelect.value = n; loadBtn.click(); }, name);
    await page.waitForFunction((n) => currentSheetName === n && document.body.getAttribute("aria-busy") !== "true", name);
    await settled(page);
  };
  // wygląd komórek tabeli: prawdziwy <td> narysowany tą samą drogą co na ekranie (wszystkie wiersze, nie tylko widoczne)
  const LOOK = `(td) => { const s = getComputedStyle(td); return [s.backgroundColor, td.style.color ? s.color : "", td.style.fontWeight, td.style.fontStyle].join("|"); }`;
  const tableLook = () => page.evaluate((src) => {
    const look = eval(src), out = {};
    const model = currentDisplayModel, box = document.createElement("div");
    box.style.cssText = "position:absolute;left:-9999px";
    box.innerHTML = "<table><tbody></tbody></table>";
    document.body.append(box);
    const map = getSheetCFMap(currentSheetName);
    model.rows.forEach((row) => { const tr = box.querySelector("tbody").insertRow(); row.values.forEach((_, i) => { const td = tr.insertCell(); applyCfToCell(td, map && map.at(row.rowIndex0, currentStartCol + i)); if (td.getAttribute("style")) out[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + i })] = look(td); }); });
    box.remove();
    return out;
  }, LOOK);
  // to samo z prawdziwych wierszy na ekranie: czy powyższe naprawdę odpowiada tabeli
  const screenLook = () => page.evaluate((src) => {
    const look = eval(src), out = {};
    document.querySelectorAll('#dataTable tbody tr[data-row-key^="wide:"]').forEach((tr) => tr.querySelectorAll("td[data-col-index]").forEach((td) => { if (td.getAttribute("style")) out[XLSX.utils.encode_cell({ r: Number(tr.dataset.rowKey.slice(5)), c: currentStartCol + Number(td.dataset.colIndex) })] = look(td); }));
    return out;
  }, LOOK);
  // komórki kartki po kluczu „tekst pierwszej kolumny wiersza + nazwa kolumny”
  const paper = () => page.evaluate((src) => {
    const look = eval(src), out = {};
    document.querySelectorAll("#rpPage .rp-data table").forEach((table) => {
      const heads = [...table.tHead.rows[table.tHead.rows.length - 1].cells].map((x) => x.textContent);
      [...table.tBodies[0].rows].filter((tr) => !tr.ariaHidden).forEach((tr) => [...tr.cells].forEach((td, i) => { out[`${tr.cells[0].textContent}/${heads[i]}${heads.indexOf(heads[i]) === i ? "" : `#${i}`}`] = td.getAttribute("style") ? look(td) : ""; }));
    });
    return out;
  }, LOOK);
  // odstępy i wysokość wiersza kolorowych komórek takie same jak zwykłych
  const boxes = () => page.evaluate(() => [...new Set([...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden]) td")].map((td) => { const s = getComputedStyle(td); return `${s.padding} ${s.fontSize} ${s.lineHeight}`; }))]);
  const fit = () => page.evaluate(() => ({ pages: __report.pageCount(), out: __report.marginViolations(), cut: [...document.querySelectorAll("#rpPage .rp-data td")].filter((td) => !td.closest("[aria-hidden]") && (!td.offsetWidth || td.scrollWidth > td.clientWidth + 1)).map((td) => td.textContent).slice(0, 5) }));
  const openTable = async () => { await page.evaluate(() => __report.openTable()); await page.waitForFunction(() => __report.isOpen() && !!document.querySelector("#rpPage .rp-data table")); };
  const close = () => page.evaluate(() => __report.close());
  const differ = (want, got) => Object.keys({ ...want, ...got }).filter((k) => (want[k] || "") !== (got[k] || "")).map((k) => [k, want[k], got[k]]).slice(0, 6);
  const HEAD = ["Klient", "Status", "Kwota", "Termin", "Ocena"];
  const byPaper = (looks) => Object.fromEntries(Object.entries(looks).map(([ref, v]) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [`Klient ${m[2]}/${HEAD[m[1].charCodeAt(0) - 65]}`, v]; }));

  // ── 1. tabela na papierze = tabela na ekranie, jasny i ciemny motyw ──
  const want = await tableLook();
  const seen = await screenLook();
  ok("reguły kolorują tabelę: cały wiersz, liczba, daty, skala", Object.keys(want).length > 80 && want.A6?.startsWith("rgb(255, 199, 206)|rgb(156, 0, 6)|700|italic") && want.D20?.startsWith("rgb(31, 78, 121)") && !want.A7, { n: Object.keys(want).length, A6: want.A6, D20: want.D20, A7: want.A7 });
  ok("ekran pokazuje te same style", Object.keys(seen).length > 10 && Object.entries(seen).every(([k, v]) => want[k] === v), Object.entries(seen).filter(([k, v]) => want[k] !== v).slice(0, 4).map(([k, v]) => [k, v, want[k]]));
  const wantPaper = byPaper(want);
  let pages = 0;
  for (const theme of ["light", "dark"]) {
    await page.evaluate((t) => { document.documentElement.dataset.theme = t; }, theme);
    await openTable();
    const got = await paper();
    ok(`kartka jak tabela (${theme}): ${Object.keys(wantPaper).length} kolorowych komórek`, !differ(wantPaper, got).length, differ(wantPaper, got));
    ok(`kolorowe komórki mają te same odstępy co zwykłe (${theme})`, (await boxes()).length === 1, await boxes());
    const f = await fit();
    pages = f.pages;
    ok(`nic nie ucięte i w marginesach (${theme})`, !f.out.length && !f.cut.length, f);
    await close();
  }
  await page.evaluate(() => { document.documentElement.dataset.theme = "light"; });

  // ── 2. pobrany PDF: piksele obrazu strony w miejscach komórek ──
  await openTable();
  const pdf = await page.evaluate(async () => {
    await rpEnsureHtml2canvas();
    const real = window.html2canvas, shots = [];
    window.html2canvas = async (...a) => { const c = await real(...a); const copy = document.createElement("canvas"); copy.width = c.width; copy.height = c.height; copy.getContext("2d").drawImage(c, 0, 0); shots.push({ copy, y: a[1].y, k: c.width / a[1].width }); return c; };
    const box = rpPageEl.getBoundingClientRect(), scale = box.width / rpPageEl.offsetWidth;
    const cells = [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden]) td")].map((td) => { const b = td.getBoundingClientRect(); return { name: td.textContent, bg: getComputedStyle(td).backgroundColor, x: (b.left - box.left) / scale + 3, y: (b.top - box.top) / scale + 3 }; });
    const out = await __report.downloadPdf({ deliver: false });
    window.html2canvas = real;
    const bad = [];
    let checked = 0;
    for (const c of cells) {
      const shot = shots.find((s) => c.y >= s.y && c.y < s.y + s.copy.height / s.k);
      if (!shot) { bad.push([c.name, "poza stronami"]); continue; }
      const p = shot.copy.getContext("2d").getImageData(Math.round(c.x * shot.k), Math.round((c.y - shot.y) * shot.k), 1, 1).data;
      const m = c.bg.match(/[\d.]+/g).map(Number), rgb = m[3] === 0 ? [255, 255, 255] : m;
      checked++;
      if ([0, 1, 2].some((i) => Math.abs(p[i] - rgb[i]) > 3)) bad.push([c.name, c.bg, [...p]]);
    }
    return { pages: out?.pages, checked, colored: cells.filter((c) => !/, 0\)$/.test(c.bg)).length, bad: bad.slice(0, 6) };
  });
  ok("PDF: tło każdej komórki jak na kartce", pdf.pages === pages && pdf.checked > 250 && pdf.colored > 100 && !pdf.bad.length, pdf);
  await close();

  // ── 3. „Oszczędny (cz-b)” i kolory wyłączone w Widoku ──
  await page.evaluate(() => { rpLoadPrefs(); rpPrefs.style = "ink"; rpSavePrefs(); });
  await openTable();
  const ink = await page.evaluate(() => [...new Set([...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden]) td")].map((td) => { const s = getComputedStyle(td); return `${s.backgroundColor} ${s.color}`; }))]);
  ok("cz-b: bez kolorów z reguł, pogrubienie zostaje", ink.length === 1 && ink[0].startsWith("rgba(0, 0, 0, 0)") && await page.evaluate(() => [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden]) td")].some((td) => td.style.fontWeight === "700")), ink);
  const plainInkOf = (/** @type {string[]} */ list) => list[0].replace(/^.*\) /, ""); // kolor zwykłego tekstu w cz-b
  await close();
  await page.evaluate(() => { rpPrefs.style = "modern"; rpSavePrefs(); showConditionalFormattingEl.click(); });
  await settled(page);
  await openTable();
  ok("kolory wyłączone w Widoku: na kartce też ich nie ma", Object.values(await paper()).every((v) => !v), null);
  const plain = await fit();
  ok("reguły nie zmieniają liczby stron", plain.pages === pages, [plain.pages, pages]);
  await close();
  await page.evaluate(() => showConditionalFormattingEl.click());
  await settled(page);

  // ── 4. Raport (sekcja „Tabela danych”) z filtrem ──
  await page.evaluate(() => { quickSearchOperatorsEl.checked = true; quickSearchEl.value = 'Status:="Pilne"'; commitQuickSearch(); });
  await settled(page);
  await page.evaluate(() => { __report.open(); if (!__report.sections().includes("data")) __report.toggleSection("data", true); });
  await page.waitForSelector("#rpPage .rp-data table");
  const filtered = await paper();
  const rowsShown = new Set(Object.keys(filtered).map((k) => k.split("/")[0]));
  ok("Raport z filtrem: kolory przy właściwych wierszach", rowsShown.size === 20 && !differ(Object.fromEntries(Object.entries(wantPaper).filter(([k]) => rowsShown.has(k.split("/")[0]))), filtered).length, [rowsShown.size, differ(Object.fromEntries(Object.entries(wantPaper).filter(([k]) => rowsShown.has(k.split("/")[0]))), filtered)]);
  if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/raport-${ENGINE}${MOBILE ? "-390" : ""}.png` });
  await close();
  await page.evaluate(() => resetFiltersBtn.click());

  // ── 5. „cykl jako wiersz”: kolor idzie za swoim cyklem ──
  await sheet("Obieg");
  const loopWant = await tableLook();
  await openTable();
  await page.evaluate(() => { rpTableLayout = "rows"; rpRender(); });
  const long = await page.evaluate((src) => { const look = eval(src); return [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden])")].map((tr) => [...tr.cells].map((td) => [td.textContent, td.getAttribute("style") ? look(td) : ""])); }, LOOK);
  const bad = [];
  let colored = 0;
  for (const [nr, group, who, from, to] of long) {
    const r = Number(nr[0].slice(2)), n = Number(group[0][0]) - 1;
    [who, from, to].forEach((cell, i) => { const ref = `${O.colName(n * 3 + 2 + i)}${r}`; if (loopWant[ref]) colored++; if ((loopWant[ref] || "") !== cell[1]) bad.push([ref, loopWant[ref], cell]); });
    if (nr[1] || group[1]) bad.push(["kolor w złej kolumnie", nr, group]);
  }
  const cont = await page.evaluate(() => { rpPrefs.style = "ink"; rpRender(); return new Promise((done) => requestAnimationFrame(() => { const tds = [...document.querySelectorAll("#rpPage .rp-data td.rp-cont")]; const free = tds.map((td) => getComputedStyle(td).color); tds.forEach((td) => { td.classList.add("rp-cf"); td.style.color = "#9C0006"; }); done([[...new Set(free)], [...new Set(tds.map((td) => getComputedStyle(td).color))]]); })); });
  ok("cz-b: powtórzony opis wyszarzony także z kolorem z reguły", cont[0].length === 1 && JSON.stringify(cont[0]) === JSON.stringify(cont[1]) && cont[0][0] !== plainInkOf(ink), cont);
  await page.evaluate(() => { rpPrefs.style = "modern"; rpRender(); });
  ok(`„cykl jako wiersz”: ${colored} kolorowych komórek przy swoim cyklu`, long.length === 24 && colored > 8 && !bad.length, [long.length, colored, bad.slice(0, 5)]);
  await close();

  // ── 6. reguły z panelu: cały wiersz i data ──
  await sheet("Panel");
  const panelWant = await tableLook();
  const bg = (ref) => panelWant[ref]?.split("|")[0];
  // wiersz r: status Pilne co trzeci (r % 3 = 0), termin = dziś - 20 + r
  const due = Array.from({ length: N }, (_, i) => i + 2).filter((r) => r !== 7);
  ok("tabela: „Pilne” czerwone od A do E, po terminie żółte, termin przed 5.01.2027 niebieski", due.every((r) => ["A", "B", "C", "E"].every((c) => bg(`${c}${r}`) === (r % 3 === 0 ? "rgb(255, 199, 206)" : r < 20 ? "rgb(255, 235, 156)" : undefined)) && bg(`D${r}`) === (r < 27 ? "rgb(189, 215, 238)" : bg(`A${r}`))) && !panelWant.A7, Object.entries(panelWant).slice(0, 8));
  await openTable();
  const panelPaper = await paper();
  ok("kartka: te same wiersze i daty", !differ(byPaper(panelWant), panelPaper).length, differ(byPaper(panelWant), panelPaper));
  const panelFit = await fit();
  ok("reguły z panelu: nic nie ucięte i w marginesach", !panelFit.out.length && !panelFit.cut.length, panelFit);
  await close();

  // ── 6a. biały tekst z reguły na ciemnym tle komórki ──
  await sheet("Ciemne");
  // kolumna A dostaje tło z paska tabeli Excela (parzyste wiersze arkusza), jak przy „Formatuj jako tabelę”
  await page.evaluate((last) => { currentTables = { pas: { sheetName: "Ciemne", ref: `A1:A${last}`, styleName: "TableStyleLight2", rowStripes: true, headerRows: 1, totalsRows: 0, columns: {}, colNames: ["Klient"] } }; renderActiveTable(); }, N + 1);
  await settled(page);
  const onScreenDark = await page.evaluate(() => { const td = document.querySelector('#dataTable tr[data-row-key="wide:2"] td[data-col-index="1"]'), s = getComputedStyle(td); return [s.backgroundColor, s.color, td.textContent.trim()]; });
  ok("tabela: biały tekst na ciemnym tle", onScreenDark[0] === "rgb(31, 41, 55)" && onScreenDark[1] === "rgb(255, 255, 255)" && onScreenDark[2].includes("Pilne"), onScreenDark);
  await openTable();
  const inkOf = () => page.evaluate(() => [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden])")].filter((tr) => tr.cells[1].textContent === "Pilne").map((tr) => [Number(tr.cells[0].textContent.slice(7)), ...[...tr.cells].slice(0, 3).map((td) => { const s = getComputedStyle(td); return `${s.color}|${s.backgroundColor}|${s.fontWeight}|${s.fontStyle}`; })]));
  const plainInk = await page.evaluate(() => { const td = [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden])")].find((tr) => tr.cells[1].textContent === "W toku").cells[1]; return getComputedStyle(td).color; });
  const DARK = `${plainInk}|rgba(0, 0, 0, 0)|700|italic`, WHITE = "rgb(255, 255, 255)|rgba(0, 0, 0, 0)|700|italic";
  const inks = await inkOf();
  ok("kartka: status z własnym tłem ciemnym drukiem, pogrubienie i kursywa zostają", inks.length === 20 && inks.every((x) => x[2] === DARK), [plainInk, inks.slice(0, 2)]);
  ok("kartka: to samo przy tle z paska tabeli", inks.filter((x) => x[0] % 2 === 0).every((x) => x[1] === DARK) && inks.filter((x) => x[0] % 2 === 1).every((x) => x[1] === WHITE), inks.slice(0, 4));
  ok("kartka: komórka bez własnego tła jak w tabeli", inks.every((x) => x[3] === WHITE), inks.slice(0, 2));
  // PDF: w miejscu słowa „Pilne” są ciemne piksele
  const pdfDark = await page.evaluate(async () => {
    await rpEnsureHtml2canvas();
    const real = window.html2canvas, shots = [];
    window.html2canvas = async (...a) => { const c = await real(...a); const copy = document.createElement("canvas"); copy.width = c.width; copy.height = c.height; copy.getContext("2d").drawImage(c, 0, 0); shots.push({ copy, y: a[1].y, k: c.width / a[1].width }); return c; };
    const box = rpPageEl.getBoundingClientRect(), scale = box.width / rpPageEl.offsetWidth;
    const cells = [...document.querySelectorAll("#rpPage .rp-data tbody tr:not([aria-hidden]) td:nth-child(2)")].filter((td) => td.textContent === "Pilne").map((td) => { const b = td.getBoundingClientRect(); return { x: (b.left - box.left) / scale, y: (b.top - box.top) / scale, w: b.width / scale, h: b.height / scale }; });
    await __report.downloadPdf({ deliver: false });
    window.html2canvas = real;
    return cells.map((c) => {
      const shot = shots.find((s) => c.y >= s.y && c.y < s.y + s.copy.height / s.k);
      const p = shot.copy.getContext("2d").getImageData(Math.round(c.x * shot.k) + 2, Math.round((c.y - shot.y) * shot.k) + 2, Math.round(c.w * shot.k) - 4, Math.round(c.h * shot.k) - 6).data;
      let low = 255;
      for (let i = 0; i < p.length; i += 4) low = Math.min(low, Math.max(p[i], p[i + 1], p[i + 2]));
      return low;
    });
  });
  ok("PDF: status czytelny w każdym takim wierszu", pdfDark.length === 20 && pdfDark.every((v) => v < 110), pdfDark);
  await close();

  // ── 7. arkusz bez reguł ──
  await sheet("Zwykły");
  await openTable();
  ok("arkusz bez reguł: kartka bez kolorów", Object.values(await paper()).every((v) => !v), null);
  await close();

  ok("bez błędów na stronie", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });

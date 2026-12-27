// cf-fresh-playwright.js — kolory reguł w dużej tabeli: przewinięcie do końca, wpis, Cofnij, wklejenie, filtr, nowy wiersz.
// Tabela liczy kolory tylko dla rysowanych wierszy, więc po każdej czynności porównujemy WSZYSTKIE wiersze na ekranie
// z regułą policzoną tu osobno, wprost z danych arkusza.
//   node scripts/cf-fresh-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     ROWS=50000 (500 tys. komórek, ręcznie)

const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const XLSX = require("../lib/xlsx.full.min.js");
const JSZip = require("../lib/jszip.min.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const ROWS = Number(process.env.ROWS || 3000);
const LABEL = `kolory reguł na bieżąco (${ENGINE}${MOBILE ? ", 390 px" : ""}, ${ROWS} wierszy)`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${JSON.stringify(got)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 170000).unref();

// Kwota: 3 najwyższe (czerwone); Druga: skala czarny–biały; Trzecia: „> 500” (zielone); reszta: „> 0” na całej tabeli (żółte)
async function book() {
  const wb = XLSX.utils.book_new();
  const rows = Array.from({ length: ROWS }, (_, i) => [100 + ((i * 37) % 800), (i * 53) % 256, (i * 71) % 1000, ...Array.from({ length: 7 }, (_, k) => i + k + 1)]);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kwota", "Druga", "Trzecia", "D", "E", "F", "G", "H", "I", "J"], ...rows]), "Dane");
  const zip = await JSZip.loadAsync(XLSX.write(wb, { type: "buffer", bookType: "xlsx" }));
  const last = ROWS + 1;
  const cf = `<conditionalFormatting sqref="A2:A${last}"><cfRule type="top10" dxfId="0" priority="1" rank="3"/></conditionalFormatting>`
    + `<conditionalFormatting sqref="B2:B${last}"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale></cfRule></conditionalFormatting>`
    + `<conditionalFormatting sqref="C2:C${last}"><cfRule type="cellIs" dxfId="1" priority="3" operator="greaterThan"><formula>500</formula></cfRule></conditionalFormatting>`
    + `<conditionalFormatting sqref="D2:J${last}"><cfRule type="cellIs" dxfId="2" priority="4" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>`;
  const p = "xl/worksheets/sheet1.xml";
  zip.file(p, (await zip.file(p).async("string")).replace("</sheetData>", `</sheetData>${cf}`));
  const dxf = (c) => `<dxf><fill><patternFill><bgColor rgb="FF${c}"/></patternFill></fill></dxf>`;
  const styles = await zip.file("xl/styles.xml").async("string");
  zip.file("xl/styles.xml", styles.replace(/<dxfs\b[^>]*\/>|<dxfs\b[\s\S]*?<\/dxfs>/, `<dxfs count="3">${dxf("FF0000")}${dxf("00FF00")}${dxf("FFFF00")}</dxfs>`));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 1 } });
}

(async () => {
  const buffer = await book();
  const browser = await pw[ENGINE].launch();
  const page = await (await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 860 }, ...(MOBILE ? { hasTouch: true, isMobile: ENGINE !== "firefox" } : {}) })).newPage();
  page.setDefaultTimeout(ROWS > 5000 ? 60000 : 20000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.setInputFiles("#fileInput", { name: "kolory.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer });
  await page.waitForFunction(() => !!document.querySelector('#dataTable tbody tr[data-row-key="wide:1"]'));
  await settled(page);

  // wiersze z tabeli kontra reguły policzone z danych arkusza
  const compare = () => page.evaluate(() => {
    const ws = workbook.Sheets[currentSheetName];
    const end = currentCFRules.get(currentSheetName)[0].ranges[0].e.r;
    const num = (r, c) => { const x = ws[XLSX.utils.encode_cell({ r, c })]; return x && typeof x.v === "number" ? x.v : null; };
    const a = [], b = [];
    for (let r = 1; r <= end; r++) { const x = num(r, 0), y = num(r, 1); if (x !== null) a.push(x); if (y !== null) b.push(y); }
    const limit = a.sort((x, y) => y - x)[2];
    const lo = b.reduce((x, y) => Math.min(x, y)), hi = b.reduce((x, y) => Math.max(x, y));
    const rgb = (td) => { const m = /rgba?\((\d+), (\d+), (\d+)/.exec(td.style.background); return m ? m.slice(1).join() : ""; };
    const wrong = [];
    let rows = 0, top = 0;
    document.querySelectorAll('#dataTable tbody tr[data-row-key^="wide:"]').forEach((tr) => {
      const r = Number(/** @type {HTMLElement} */ (tr).dataset.rowKey.split(":")[1]);
      if (r > end) return;
      rows++;
      const v = [0, 1, 2, 3].map((c) => num(r, c));
      const gray = v[1] === null ? "" : String(Math.round(255 * (v[1] - lo) / (hi - lo)));
      const want = [v[0] !== null && v[0] >= limit ? "255,0,0" : "", gray && [gray, gray, gray].join(), v[2] !== null && v[2] > 500 ? "0,255,0" : "", v[3] !== null && v[3] > 0 ? "255,255,0" : ""];
      if (want[0]) top++;
      want.forEach((w, c) => { const td = tr.querySelector(`td[data-col-index="${c}"]`); if (td && rgb(td) !== w) wrong.push([r + 1, c, rgb(td), w]); });
    });
    return { rows, top, wrong: wrong.slice(0, 4), n: wrong.length, end: end + 1 };
  });
  const same = async (name, more = () => true) => { await settled(page); const x = await compare(); ok(`${name} (wierszy na ekranie: ${x.rows})`, x.rows > 0 && !x.n && more(x), x); };
  const pick = (r, c) => page.evaluate(([r, c]) => { setSelectionKind("cell", { repaint: false }); setFocusedCell(`wide:${r}`, c, { scroll: true }); }, [r, c]);
  const write = (r, c, value) => page.evaluate(([r, c, value]) => { updateSheetCell(r, c, { value, type: "number" }); swbRerunFilters(); }, [r, c, value]);

  await same("po otwarciu");

  // przewijanie do końca: ostatni wiersz pokolorowany, bez zamrożenia
  const gap = await page.evaluate(async () => {
    let worst = 0, last = performance.now();
    const max = tableWrapEl.scrollHeight;
    for (let i = 1; i <= 60; i++) {
      tableWrapEl.scrollTop = max * i / 60;
      await new Promise((r) => requestAnimationFrame(r));
      const t = performance.now(); worst = Math.max(worst, t - last); last = t;
    }
    return Math.round(worst);
  });
  console.log(`   najdłuższa przerwa między klatkami przy przewijaniu: ${gap} ms`);
  await same("po przewinięciu do końca");
  ok("ostatni wiersz jest na ekranie i ma kolor", await page.evaluate((r) => !!document.querySelector(`#dataTable tbody tr[data-row-key="wide:${r}"] td[data-col-index="3"].cell-has-fill`), ROWS));
  await page.evaluate(() => { tableWrapEl.scrollTop = 0; });
  await same("z powrotem na górze");

  // wpisy ciągiem (Shift+strzałka od razu otwiera następną komórkę), Escape: dawne najwyższe kwoty tracą kolor,
  // także wiersz, który był już narysowany i wraca na ekran przy przewijaniu
  const OLD = 628; // 899, najwyższa kwota z pliku
  const goTo = async (r) => { await page.evaluate((r) => { swbVirt.ensureRowRendered(`wide:${r}`); }, r); await settled(page); };
  const red = (r) => page.evaluate((r) => { const td = /** @type {HTMLElement | null} */ (document.querySelector(`#dataTable tbody tr[data-row-key="wide:${r}"] td[data-col-index="0"]`)); return td ? td.style.background : null; }, r);
  await goTo(OLD);
  ok("najwyższa kwota z pliku ma kolor", (await red(OLD)) === "rgb(255, 0, 0)", await red(OLD));
  await page.evaluate(() => { tableWrapEl.scrollTop = 0; });
  await settled(page);
  await pick(2, 0);
  await page.keyboard.press("F2");
  for (const v of ["3001", "3002", "3003"]) {
    await page.waitForSelector("input.cell-editor, textarea.cell-editor");
    await page.keyboard.press("ControlOrMeta+a");
    await page.keyboard.type(v);
    await page.keyboard.press("Shift+ArrowDown");
  }
  await page.keyboard.press("Escape");
  await same("po wpisach ciągiem i Escape", (x) => x.top === 3);
  await goTo(OLD);
  ok("dawna najwyższa kwota bez koloru po przewinięciu", (await red(OLD)) === "", await red(OLD));
  await same("przewinięte do dawnej najwyższej kwoty");
  await page.evaluate(() => { tableWrapEl.scrollTop = 0; });
  await settled(page);

  // prawdziwy wpis: nowa największa wartość zmienia próg i skalę także w innych wierszach
  await pick(2, 0);
  await page.keyboard.press("F2");
  await page.waitForSelector("input.cell-editor, textarea.cell-editor");
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("5000");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Escape");
  await same("po wpisaniu największej kwoty", (x) => x.top >= 1);
  await pick(3, 1);
  await page.evaluate(() => { undoLast(); });
  await same("po Cofnij");
  await page.evaluate(() => { redoLast(); });
  await same("po Ponów", (x) => x.top >= 1);

  await pick(4, 0);
  await page.evaluate(() => pasteClipboardToSelection({ text: "7000\t900\t10\n8000\t-50\t999" }));
  await settled(page);
  ok("wklejenie trafiło do arkusza", await page.evaluate(() => workbook.Sheets[currentSheetName].A6?.v === 8000 && workbook.Sheets[currentSheetName].B6?.v === -50), await page.evaluate(() => [workbook.Sheets[currentSheetName].A5?.v, workbook.Sheets[currentSheetName].A6?.v]));
  await same("po wklejeniu", (x) => x.top >= 3);

  // filtr: zostają nieliczne wiersze; zmiana ukrytego progu przy włączonym filtrze, potem filtr zdjęty
  const search = (text) => page.evaluate((text) => { quickSearchActionEl.value = "filter"; quickSearchEl.value = text; commitQuickSearch(); }, text);
  const all = await page.evaluate(() => currentDisplayModel.rows.length);
  await search("8000");
  await page.waitForFunction((n) => currentDisplayModel.rows.length < n, all);
  await same("po filtrze", (x) => x.top >= 1);
  await write(5, 0, 1);
  await search("");
  await page.waitForFunction((n) => currentDisplayModel.rows.length === n, all);
  await same("po zmianie przy filtrze i zdjęciu filtra");

  // nowy wiersz pod danymi: reguła rośnie razem z nim
  const row = await page.evaluate(() => { swbRowGrow.addDraft({ col: 0 }); return currentDisplayModel.rows.reduce((m, x) => Math.max(m, x.rowIndex0), 0) + 1; });
  await settled(page);
  await page.keyboard.type("9999");
  await page.keyboard.press("Tab");
  await same("po dodaniu wiersza", (x) => x.end === row && x.top >= 1);
  await page.evaluate(() => { tableWrapEl.scrollTop = 0; });
  await same("góra tabeli po dodaniu wiersza");
  await pick(1, 0);
  await page.keyboard.press("F2");
  await page.waitForSelector("input.cell-editor, textarea.cell-editor");
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("20000");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Escape");
  await same("wpis w zwykłym wierszu po dodaniu nowego", (x) => x.top >= 1);

  ok("bez błędów strony", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.join("; ")}`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}:`, e); process.exit(1); });

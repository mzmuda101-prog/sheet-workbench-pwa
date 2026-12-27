// file-switch-playwright.js — plik otwarty po innym pliku wygląda tak samo jak otwarty jako pierwszy.
//
// Nowy skoroszyt jest podmieniany dopiero na końcu wczytywania (broken-file-playwright.js pilnuje dlaczego), więc to, co
// liczy się wcześniej, musi brać dane z wczytywanego pliku, a nie z otwartego. Pilnuje:
//   1. kolory formatowania warunkowego z motywu pliku (styl reguły, reguła x14, skala kolorów), w pamięci i na ekranie;
//   2. godziny, których tekst składa aplikacja, w systemie dat tego pliku (1900 albo 1904).
// Każde otwarcie: pierwszy plik w karcie, po pliku o innym motywie i systemie dat, z powrotem. Czytnik główny i zapasowy.
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/). ENGINE=webkit.
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const JSZip = require("../lib/jszip.min.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SHOTS = process.env.SHOTS || "";
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

// Akcenty 1–4 motywu; żaden nie jest z domyślnego motywu aplikacji.
const FIRST = ["C00000", "00B050", "7030A0", "FFFF99"];
const SECOND = ["156082", "E97132", "196B24", "0F9ED5"];

/** @param {string[]} accents @param {boolean} date1904 */
function book(accents, date1904) {
  const xml = (body) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`;
  const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const pkg = "http://schemas.openxmlformats.org/package/2006";
  const part = (name, type) => `<Override PartName="/xl/${name}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;
  const scheme = { dk1: "000000", lt1: "FFFFFF", dk2: "0E2841", lt2: "E8E8E8", accent1: accents[0], accent2: accents[1], accent3: accents[2], accent4: accents[3], accent5: "A02B93", accent6: "4EA72E", hlink: "467886", folHlink: "96607D" };
  const fonts = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>';
  const text = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
  const rows = [1, 2, 3, 4].map((v) => `<row r="${v + 1}"><c r="A${v + 1}"><v>${v}</v></c><c r="B${v + 1}"><v>${v}</v></c><c r="C${v + 1}"><v>${v}</v></c><c r="D${v + 1}" s="1"><v>${v + 0.3125}</v></c></row>`).join("");
  const cellIs = (min) => `type="cellIs" priority="${min}" operator="greaterThan"`;
  const zip = new JSZip();
  zip.file("[Content_Types].xml", xml(`<Types xmlns="${pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${part("workbook.xml", "spreadsheetml.sheet.main")}${part("worksheets/sheet1.xml", "spreadsheetml.worksheet")}${part("styles.xml", "spreadsheetml.styles")}${part("theme/theme1.xml", "theme")}</Types>`));
  zip.file("_rels/.rels", xml(`<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`));
  zip.file("xl/workbook.xml", xml(`<workbook ${main} xmlns:r="${rel}"><workbookPr${date1904 ? ' date1904="1"' : ""}/><sheets><sheet name="Dane" sheetId="1" r:id="rId1"/></sheets></workbook>`));
  zip.file("xl/_rels/workbook.xml.rels", xml(`<Relationships xmlns="${pkg}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/theme" Target="theme/theme1.xml"/><Relationship Id="rId3" Type="${rel}/styles" Target="styles.xml"/></Relationships>`));
  zip.file("xl/theme/theme1.xml", xml(`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:clrScheme name="Test">${Object.entries(scheme).map(([k, v]) => `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`).join("")}</a:clrScheme><a:fontScheme name="Test"><a:majorFont>${fonts}</a:majorFont><a:minorFont>${fonts}</a:minorFont></a:fontScheme><a:fmtScheme name="Test"></a:fmtScheme></a:themeElements></a:theme>`));
  // „[h].mm”: kropki w formacie godzin biblioteka nie umie, więc tekst takiej komórki składa aplikacja
  zip.file("xl/styles.xml", xml(`<styleSheet ${main}><numFmts count="1"><numFmt numFmtId="170" formatCode="[h].mm"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
    + '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
    + '<dxfs count="1"><dxf><font><color theme="7"/></font><fill><patternFill><bgColor theme="4"/></patternFill></fill><border><left style="thin"><color theme="6"/></left></border></dxf></dxfs></styleSheet>'));
  zip.file("xl/worksheets/sheet1.xml", xml(`<worksheet ${main}><dimension ref="A1:D5"/><sheetData><row r="1">${text("A1", "Reguła")}${text("B1", "Nowsza")}${text("C1", "Skala")}${text("D1", "Godziny")}</row>${rows}</sheetData>`
    + `<conditionalFormatting sqref="A2:A5"><cfRule ${cellIs(1)} dxfId="0"><formula>2</formula></cfRule></conditionalFormatting>`
    + '<conditionalFormatting sqref="C2:C5"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color theme="4"/><color theme="5"/></colorScale></cfRule></conditionalFormatting>'
    + `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule ${cellIs(3)} id="{00000000-000E-0000-0000-000001000000}"><xm:f>2</xm:f><x14:dxf><fill><patternFill><bgColor theme="5"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>`));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

const rgb = (hex) => `rgb(${[0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16)).join(", ")})`;
/** Kolory w wierszu 5 (reguły spełnione, skala na końcu), początek skali i godziny 1,3125 doby. */
const want = (accents) => ({ fill: rgb(accents[0]), font: rgb(accents[3]), border: `#${accents[2]}`, x14: rgb(accents[1]), scaleMin: rgb(accents[0]), scaleMax: rgb(accents[1]), hours: "31.30" });

async function open(page, name, buffer) {
  await page.evaluate(() => { window.__opens = 0; fileInput.value = ""; });
  await page.setInputFiles("#fileInput", { name, mimeType: "application/octet-stream", buffer });
  await page.waitForFunction((name) => window.__opens > 0 && currentFileName === name && !!currentDisplayModel && document.body.getAttribute("aria-busy") !== "true"
    && !!document.querySelector('#dataTable tbody tr[data-row-index="2"] td[data-col-index="0"]'), name, { timeout: 20000 });
}
const look = (page) => page.evaluate(() => {
  const td = (r, c) => document.querySelector(`#dataTable tbody tr[data-row-index="${r}"] td[data-col-index="${c}"]`);
  const bg = (r, c) => getComputedStyle(td(r, c)).backgroundColor;
  return { fill: bg(4, 0), font: getComputedStyle(td(4, 0)).color, border: currentDxfs[0]?.borderColor, x14: bg(4, 1), scaleMin: bg(1, 2), scaleMax: bg(4, 2), hours: td(1, 3).textContent.trim() };
});

async function run() {
  const browser = await (ENGINE_NAME === "webkit" ? webkit : chromium).launch({ headless: true });
  const errors = [];
  const books = { "pierwszy.xlsx": [await book(FIRST, false), want(FIRST)], "drugi.xlsx": [await book(SECOND, true), want(SECOND)] };
  for (const noWasm of [false, true]) {
    const reader = noWasm ? "czytnik zapasowy" : "czytnik główny";
    // każdy plik raz jako pierwszy w karcie, raz po drugim, raz po powrocie
    for (const order of [["pierwszy.xlsx", "drugi.xlsx", "pierwszy.xlsx"], ["drugi.xlsx", "pierwszy.xlsx", "drugi.xlsx"]]) {
      const ctx = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 820 } });
      await ctx.addInitScript(() => { localStorage.setItem("introPlayed", "true"); localStorage.setItem("excel-workbench-lang", "pl"); });
      if (noWasm) await ctx.route("**/sheet-core.wasm*", (r) => r.abort());
      const page = await ctx.newPage();
      page.on("pageerror", (e) => errors.push(e.message));
      await page.goto(APP_URL, { waitUntil: "load" });
      await page.evaluate(() => {
        document.getElementById("heroSplash")?.remove();
        const w = /** @type {any} */ (window), real = w.handleFile;
        w.handleFile = async (...args) => { const ok = await real(...args); w.__opens++; return ok; };
      });
      for (const [i, name] of order.entries()) {
        const [bytes, expected] = books[name];
        await open(page, name, bytes);
        const got = await look(page);
        const wrong = Object.keys(expected).filter((k) => got[k] !== expected[k]);
        check(`${reader}: ${name} ${i ? `po ${order[i - 1]}` : "jako pierwszy"} — kolory i godziny z tego pliku`, !wrong.length, wrong.map((k) => `${k}: ${got[k]}, ma być ${expected[k]}`));
        if (SHOTS) await page.screenshot({ path: `${SHOTS}/${ENGINE_NAME}-${noWasm ? "js" : "wasm"}-${order[0]}-${i + 1}.png` });
      }
      await ctx.close();
    }
  }
  await browser.close();
  check("brak błędów strony", !errors.length, errors);
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : ` → ${JSON.stringify(r.detail)?.slice(0, 700)}`}`));
  console.log(`\n${ENGINE_NAME}: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
}
run().catch((e) => { results.filter((r) => !r.ok).forEach((r) => console.log(`✗ ${r.name}`)); console.error("✗", e); process.exit(1); });

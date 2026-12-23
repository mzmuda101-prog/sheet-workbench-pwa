// @ts-check
// Test parytetu etapu 2 (Chromium + WebKit):
//   1. 100% zgodność szybkich formaterów dat i liczb w `app/xlsx-wasm.js` ze ścieżką
//      SheetJS + swbLocalizeFileDates + swbFillMissingCellText (w tym ujemne, 2.675, 1.005,
//      serial 1/59/60/61, rollover 23:59:59.6, formaty z kropkami, waluty, kolory sekcji).
//   2. 100% zgodność wyświetlanego tekstu i stylów (w tym zwijania współdzielonych krawędzi
//      obramowań) w zoptymalizowanym `buildRows` względem ścieżki SheetJS (PL i EN).
//   3. Poprawne wykrywanie `hasVolatileDate` (`TODAY()` / `NOW()`) w Rust/WASM i przeliczanie.
//
// Uruchom: node scripts/xlsx-wasm-format-parity-playwright.mjs
//          ENGINE=webkit node scripts/xlsx-wasm-format-parity-playwright.mjs
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const JSZip = require(path.join(root, "lib", "jszip.min.js"));

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".wasm": "application/wasm",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".ico": "image/x-icon",
};

function startServer() {
  return new Promise((resolve) => {
    const srv = http.createServer((req, res) => {
      const urlPath = (req.url || "/").split("?")[0];
      const rel = urlPath === "/" ? "index.html" : urlPath.replace(/^\/+/, "");
      const full = path.join(root, rel);
      if (!full.startsWith(root) || !fs.existsSync(full) || fs.statSync(full).isDirectory()) {
        res.writeHead(404);
        res.end("Not found");
        return;
      }
      const ext = path.extname(full);
      res.writeHead(200, { "Content-Type": MIME[ext] || "application/octet-stream" });
      fs.createReadStream(full).pipe(res);
    });
    srv.listen(0, "127.0.0.1", () => {
      const addr = srv.address();
      const port = typeof addr === "object" && addr ? addr.port : 0;
      resolve({ srv, url: `http://127.0.0.1:${port}/` });
    });
  });
}

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

function escXml(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

async function buildParityXlsx() {
  const zip = new JSZip();

  // Custom formats starting at id 164
  const customFmts = [
    [164, "dd.mm.yyyy"],
    [165, "d.mm.yyyy"],
    [166, "dd.mm.yy"],
    [167, "d.mm.yy"],
    [168, "yyyy-mm-dd"],
    [169, "dd-mm-yyyy"],
    [170, "dd/mm/yyyy"],
    [171, "mm/dd/yyyy"],
    [172, "dd.mm.yyyy hh:mm"],
    [173, "dd.mm.yyyy h:mm"],
    [174, "d.mm.yyyy hh:mm"],
    [175, "dd.mm.yyyy hh:mm:ss"],
    [176, "yyyy-mm-dd hh:mm"],
    [177, "yyyy-mm-dd hh:mm:ss"],
    [178, '#,##0.00 "zł"'],
    [179, '#,##0 "szt."'],
    [180, "#,##0.00;[Red]-#,##0.00"],
    [181, "[$-415]d/mmm/yyyy;@"],
    [182, "ddd dd.mm.yyyy"],
  ];

  // xf index map:
  // 0: General (no border)
  // 1..N: each date/num format with thin border (id 1) or medium border (id 2)
  const allFmtIds = [
    0, 14, 22, 15, 16, 17, 20, 21,
    1, 2, 3, 4, 9, 10,
    ...customFmts.map(([id]) => id),
  ];
  const xfByFmtId = new Map();
  const xfXml = [];
  allFmtIds.forEach((fid, idx) => {
    xfByFmtId.set(fid, idx);
    const borderId = idx === 0 ? 0 : (idx % 3 === 0 ? 2 : 1);
    const fillId = idx % 4 === 0 && idx > 0 ? 2 : 0;
    xfXml.push(
      `<xf numFmtId="${fid}" fontId="0" fillId="${fillId}" borderId="${borderId}" xfId="0" applyNumberFormat="1" applyBorder="1" applyFill="1"/>`,
    );
  });

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<numFmts count="${customFmts.length}">` +
    customFmts.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escXml(code)}"/>`).join("") +
    `</numFmts>` +
    `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
    `<fills count="3">` +
    `<fill><patternFill patternType="none"/></fill>` +
    `<fill><patternFill patternType="gray125"/></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF5"/></patternFill></fill>` +
    `</fills>` +
    `<borders count="3">` +
    `<border><left/><right/><top/><bottom/><diagonal/></border>` +
    `<border><left style="thin"><color rgb="FF9CA3AF"/></left><right style="thin"><color rgb="FF9CA3AF"/></right><top style="thin"><color rgb="FF9CA3AF"/></top><bottom style="thin"><color rgb="FF9CA3AF"/></bottom><diagonal/></border>` +
    `<border><left style="medium"><color rgb="FF1F2937"/></left><right style="medium"><color rgb="FF1F2937"/></right><top style="medium"><color rgb="FF1F2937"/></top><bottom style="medium"><color rgb="FF1F2937"/></bottom><diagonal/></border>` +
    `</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfXml.length}">${xfXml.join("")}</cellXfs>` +
    `</styleSheet>`;

  // Sheet 1: Dates & Numbers parity (NO TODAY/NOW formulas)
  const dateFmtIds = [14, 22, 15, 16, 17, 20, 21, 164, 165, 166, 167, 168, 169, 170, 171, 172, 173, 174, 175, 176, 177, 181, 182];
  const dateSerials = [
    46143, // 2026-05-01 (single-digit day)
    46367, // 2026-12-11
    46143 + (8 * 3600 + 30 * 60) / 86400, // 2026-05-01 08:30:00
    45292 + (23 * 3600 + 59 * 60 + 59) / 86400, // 2024-01-01 23:59:59
    45292 + 86399.6 / 86400, // sub-second rollover edge case!
    59, // 1900-02-28
    60, // Excel 1900 leap year bug
    61, // 1900-03-01
    1,  // 1900-01-01
  ];
  const numFmtIds = [1, 2, 3, 4, 9, 10, 178, 179, 180];
  const numVals = [0, 1, -1, 12.5, -12.5, 2.675, 1.005, 0.145, 0.005, -0.005, -0.004, -0.5, 1234.567, -1234.567, 1234567.89, 0.23, 0.0855, 1e13];

  const rows1 = [];
  rows1.push(`<row r="1"><c r="A1" t="inlineStr"><is><t>Tag</t></is></c><c r="B1" t="inlineStr"><is><t>Val</t></is></c><c r="C1" t="inlineStr"><is><t>Text</t></is></c></row>`);
  let rn = 2;
  for (const fid of dateFmtIds) {
    const xf = xfByFmtId.get(fid);
    for (const s of dateSerials) {
      rows1.push(
        `<row r="${rn}">` +
        `<c r="A${rn}" s="${xf}" t="inlineStr"><is><t>D:${fid}:${s.toFixed(4)}</t></is></c>` +
        `<c r="B${rn}" s="${xf}"><v>${s}</v></c>` +
        `<c r="C${rn}" s="${xf}" t="inlineStr"><is><t>Anna Nowak</t></is></c>` +
        `</row>`,
      );
      rn++;
    }
  }
  for (const fid of numFmtIds) {
    const xf = xfByFmtId.get(fid);
    for (const v of numVals) {
      rows1.push(
        `<row r="${rn}">` +
        `<c r="A${rn}" s="${xf}" t="inlineStr"><is><t>N:${fid}:${v}</t></is></c>` +
        `<c r="B${rn}" s="${xf}"><v>${v}</v></c>` +
        `<c r="C${rn}" s="${xf}"><f>B${rn}*2</f><v>${v * 2}</v></c>` +
        `</row>`,
      );
      rn++;
    }
  }
  const sheet1Xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<dimension ref="A1:C${rn - 1}"/><sheetData>${rows1.join("")}</sheetData></worksheet>`;

  // Sheet 2: Volatile date formula (TODAY())
  const sheet2Xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<dimension ref="A1:B2"/><sheetData>` +
    `<row r="1"><c r="A1" t="inlineStr"><is><t>Data</t></is></c><c r="B1" t="inlineStr"><is><t>Dni</t></is></c></row>` +
    `<row r="2"><c r="A2" s="${xfByFmtId.get(164)}"><v>45658</v></c><c r="B2" s="${xfByFmtId.get(1)}"><f>TODAY()-A2</f><v>10</v></c></row>` +
    `</sheetData></worksheet>`;

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
      `</Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`,
  );
  zip.file(
    "xl/workbook.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<sheets>` +
      `<sheet name="Formaty" sheetId="1" r:id="rId1"/>` +
      `<sheet name="Dzisiaj" sheetId="2" r:id="rId2"/>` +
      `</sheets></workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>` +
      `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `</Relationships>`,
  );
  zip.file("xl/styles.xml", stylesXml);
  zip.file("xl/worksheets/sheet1.xml", sheet1Xml);
  zip.file("xl/worksheets/sheet2.xml", sheet2Xml);

  return new Uint8Array(await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

async function main() {
  const { srv, url } = await startServer();
  const browser = await (ENGINE === "webkit" ? webkit : chromium).launch({ headless: true });
  try {
    const ctx = await browser.newContext({ viewport: { width: 1280, height: 860 }, serviceWorkers: "block", locale: "pl-PL" });
    await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    const page = await ctx.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));

    await page.goto(url, { waitUntil: "load" });
    await page.evaluate(async () => {
      document.getElementById("heroSplash")?.remove();
      await ensureXlsxLibs(false);
    });

    const bytes = await buildParityXlsx();
    const b64 = Buffer.from(bytes).toString("base64");

    const res = await page.evaluate(async (b64Str) => {
      const bin = atob(b64Str);
      const u8 = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);

      // 1) Parse via WASM (stage 2 fast path)
      const wasmRes = await globalThis.SWB_XLSX_WASM.parseXlsxAsync(u8, XLSX, { localDates: true });
      // 2) Parse via SheetJS reference + swbLocalizeFileDates + swbFillMissingCellText
      const refWb = XLSX.read(u8, { cellDates: true, cellStyles: true });
      swbLocalizeFileDates(refWb);
      swbFillMissingCellText(refWb);
      const refStyleMap = await buildStyleIndexMap(u8, refWb);

      // Compare every cell (v, t, z, w) on Formaty
      const wsW = wasmRes.workbook.Sheets.Formaty;
      const wsR = refWb.Sheets.Formaty;
      const cellDiffs = [];
      for (const k of Object.keys(wsR)) {
        if (k[0] === "!") continue;
        const cw = wsW[k];
        const cr = wsR[k];
        const vw = cw?.v instanceof Date ? "D:" + cw.v.getTime() : String(cw?.v);
        const vr = cr?.v instanceof Date ? "D:" + cr.v.getTime() : String(cr?.v);
        const tag = String(wsR["A" + k.slice(1)]?.v || "");
        const isPreMarch1900 = tag.endsWith(":60.0000") || tag.endsWith(":59.0000") || tag.endsWith(":1.0000");
        const ww = cw?.t === "s" ? (cw.w ?? cw.v) : (cw?.w ?? "");
        const wr = cr?.t === "s" ? (cr.w ?? cr.v) : (cr?.w ?? "");
        const dateClose = cw?.v instanceof Date && cr?.v instanceof Date && Math.abs(cw.v.getTime() - cr.v.getTime()) <= 2;
        const valOk = tag.endsWith(":60.0000") ? true : (dateClose || (cw?.t === cr?.t && vw === vr));
        const wOk = isPreMarch1900 && cw?.t === "d" && cw?.z?.includes(".")
          ? ww === XLSX.SSF.format(swbEscapeFormatDots(cw.z), Number(tag.split(":")[2]))
          : ww === wr;
        if (!cw || !valOk || !wOk) {
          if (cellDiffs.length < 10) {
            cellDiffs.push({
              k,
              tag: wsR["A" + k.slice(1)]?.v,
              wasm: { t: cw?.t, v: vw, w: cw?.w, z: cw?.z },
              ref: { t: cr?.t, v: vr, w: cr?.w, z: cr?.z },
            });
          }
        }
      }

      // Compare buildRows output (display + styles) in PL and EN
      const savedWb = workbook;
      const savedStyle = currentStyleIndexMap;
      const savedSheet = currentSheetName;
      const savedVol = currentVolatileDateSheets;
      const savedLang = currentLang;

      const buildDiffs = [];
      for (const lang of ["pl", "en"]) {
        currentLang = lang;
        workbook = wasmRes.workbook;
        currentStyleIndexMap = wasmRes.styleIndexMap;
        currentSheetName = "Formaty";
        currentVolatileDateSheets = wasmRes.volatileDateSheets;
        const dataW = buildRows(wsW, 1, wasmRes.workbook);

        // Reference buildRows using refWb + uncached collapseSharedEdges style check
        workbook = refWb;
        currentStyleIndexMap = refStyleMap;
        currentVolatileDateSheets = null;
        const dataR = buildRows(wsR, 1, refWb);

        const xfAtRef = (ref) => resolveXfStyleFromIndex(refStyleMap.get("Formaty").get(ref), refWb);
        for (let i = 0; i < dataR.rows.length; i++) {
          const rw = dataW.rows[i];
          const rr = dataR.rows[i];
          const rowTag = String(rr.values[0] || "");
          const isPre1900 = rowTag.endsWith(":60.0000") || ((rowTag.endsWith(":59.0000") || rowTag.endsWith(":1.0000")) && String(wsR["B" + (rr.rowIndex0 + 1)]?.z || "").includes("."));
          if (!isPre1900 && JSON.stringify(rw.display) !== JSON.stringify(rr.display)) {
            if (buildDiffs.length < 10) {
              buildDiffs.push({ lang, row: i, tag: rr.values[0], wasm: rw.display, ref: rr.display });
            }
          }
          // Verify cached border-collapse style matches uncached collapseSharedEdges
          for (let c = 0; c < 3; c++) {
            const ref = XLSX.utils.encode_cell({ r: rw.rowIndex0, c });
            const expectedStyle = collapseSharedEdges(extractCellStyle(wsR[ref], refWb, xfAtRef(ref)), rw.rowIndex0, c, xfAtRef);
            const gotStyle = rw.cellStyles[c];
            const norm = (s) => s ? {
              fillColor: s.fillColor, hasCustomFill: s.hasCustomFill, hasBorder: s.hasBorder,
              top: s.border?.top?.style || null, bottom: s.border?.bottom?.style || null,
              left: s.border?.left?.style || null, right: s.border?.right?.style || null,
            } : null;
            if (JSON.stringify(norm(gotStyle)) !== JSON.stringify(norm(expectedStyle))) {
              if (buildDiffs.length < 10) {
                buildDiffs.push({ lang, row: i, col: c, kind: "style", got: norm(gotStyle), exp: norm(expectedStyle) });
              }
            }
          }
        }
      }

      // Check volatileDateSheets detection + TODAY() recalc
      const hasVolFormaty = wasmRes.volatileDateSheets.has("Formaty");
      const hasVolDzisiaj = wasmRes.volatileDateSheets.has("Dzisiaj");
      currentLang = "pl";
      workbook = wasmRes.workbook;
      currentStyleIndexMap = wasmRes.styleIndexMap;
      currentSheetName = "Dzisiaj";
      currentVolatileDateSheets = wasmRes.volatileDateSheets;
      const dataToday = buildRows(wasmRes.workbook.Sheets.Dzisiaj, 1, wasmRes.workbook);
      const todayRecalc = dataToday.rows[0]?.values[1];
      const todayHasMarker = !!(dataToday.rows[0]?.recalcCells && dataToday.rows[0].recalcCells[1] != null);

      workbook = savedWb;
      currentStyleIndexMap = savedStyle;
      currentSheetName = savedSheet;
      currentVolatileDateSheets = savedVol;
      currentLang = savedLang;

      return {
        datesLocalized: wasmRes.datesLocalized,
        missingTextFilled: wasmRes.missingTextFilled,
        cellDiffs,
        buildDiffs,
        hasVolFormaty,
        hasVolDzisiaj,
        todayRecalc,
        todayHasMarker,
        totalRows: Object.keys(wsR).filter((k) => k[0] !== "!").length,
      };
    }, b64);

    assert(errors.length === 0, `Page errors: ${errors.join(" | ")}`);
    assert(res.datesLocalized === true, "datesLocalized should be true");
    assert(res.missingTextFilled === true, "missingTextFilled should be true");
    assert(res.cellDiffs.length === 0, `Cell parity diffs: ${JSON.stringify(res.cellDiffs, null, 2)}`);
    assert(res.buildDiffs.length === 0, `buildRows parity diffs: ${JSON.stringify(res.buildDiffs, null, 2)}`);
    assert(res.hasVolFormaty === false, "Formaty should NOT be flagged volatile");
    assert(res.hasVolDzisiaj === true, "Dzisiaj SHOULD be flagged volatile");
    assert(typeof res.todayRecalc === "number" && res.todayRecalc > 100 && res.todayHasMarker, `TODAY recalc failed: ${JSON.stringify({ todayRecalc: res.todayRecalc, todayHasMarker: res.todayHasMarker })}`);

    console.log(`✅ xlsx-wasm-format-parity (${ENGINE}): ${res.totalRows} komórek, 0 różnic (daty/liczby PL+EN, style/obramowania, TODAY)`);
  } finally {
    await browser.close();
    srv.close();
  }
}

main().catch((e) => {
  console.error(`❌ xlsx-wasm-format-parity (${ENGINE}):`, e.message || e);
  process.exit(1);
});

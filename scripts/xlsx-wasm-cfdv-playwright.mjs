// @ts-check
// Test parytetu i zero-JSZip dla jednego przebiegu Rust/WASM (CF, DV, DXF, tabele przy otwarciu pliku).
// Weryfikuje w przeglądarce (Chromium / WebKit):
//   1. Identyczny wynik currentDxfs, currentCFRules, dvRulesBySheet i currentTables
//      między torem Rust/WASM (`handleFile`) a dotychczasowym torem JSZip.
//   2. Obsługę standardowych i rozszerzonych elementów OOXML: cellIs, expression, x14:conditionalFormatting,
//      inline/zakres/structured-ref DV, x14:dataValidation, tabele z calculatedColumnFormula, prefiksy x:.
//   3. Zero wywołań `JSZip.loadAsync` podczas otwierania pliku (zarówno ze stylami, jak i bez stylów).
//
// Uruchom: node scripts/xlsx-wasm-cfdv-playwright.mjs
//          ENGINE=webkit node scripts/xlsx-wasm-cfdv-playwright.mjs
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const XLSX = require(path.join(root, "lib", "xlsx.full.min.js"));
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

async function buildFeaturedXlsx() {
  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.aoa_to_sheet([
    ["Nr", "Status", "Kwota", "Premia"],
    [1, "W trakcie", 100, 10],
    [2, "PRZETERMINOWANY", 250, 25],
    [3, "Zamknięte", 50, 5],
  ]);
  const ws2 = XLSX.utils.aoa_to_sheet([
    ["SlownikStatus"],
    ["W trakcie"],
    ["PRZETERMINOWANY"],
    ["Zamknięte"],
  ]);
  XLSX.utils.book_append_sheet(wb, ws1, "Rejestr");
  XLSX.utils.book_append_sheet(wb, ws2, "Slownik");

  const raw = XLSX.write(wb, { type: "buffer", bookType: "xlsx", compression: true });
  const zip = await JSZip.loadAsync(raw);

  // Dodaj CF (cellIs + expression + x14), DV (inline + x14 cross-sheet) i Table z calculatedColumnFormula
  let s1 = await zip.file("xl/worksheets/sheet1.xml").async("string");
  s1 = s1.replace(
    "<worksheet ",
    `<worksheet xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" `,
  );
  const tail =
    `<conditionalFormatting sqref="B2:B4">` +
      `<cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"PRZETERMINOWANY"</formula></cfRule>` +
      `<cfRule type="expression" dxfId="1" priority="2"><formula>C2&gt;200</formula></cfRule>` +
    `</conditionalFormatting>` +
    `<dataValidations count="1">` +
      `<dataValidation type="list" errorStyle="warning" allowBlank="1" sqref="B2:B4"><formula1>"W trakcie,PRZETERMINOWANY,Zamknięte"</formula1></dataValidation>` +
    `</dataValidations>` +
    `<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>` +
    `<extLst>` +
      `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">` +
        `<x14:conditionalFormattings><x14:conditionalFormatting>` +
          `<x14:cfRule type="expression" priority="3"><xm:f>C2&gt;50</xm:f><x14:dxf><font><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill></x14:dxf></x14:cfRule>` +
          `<xm:sqref>C2:C4</xm:sqref>` +
        `</x14:conditionalFormatting></x14:conditionalFormattings>` +
      `</ext>` +
      `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}">` +
        `<x14:dataValidations count="1"><x14:dataValidation type="list" errorStyle="stop" allowBlank="1"><x14:formula1><xm:f>Slownik!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>D2:D4</xm:sqref></x14:dataValidation></x14:dataValidations>` +
      `</ext>` +
    `</extLst>`;
  s1 = s1.replace("</worksheet>", tail + "</worksheet>");
  zip.file("xl/worksheets/sheet1.xml", s1);

  zip.file(
    "xl/worksheets/_rels/sheet1.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdT1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>` +
      `</Relationships>`,
  );
  zip.file(
    "xl/tables/table1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="TabelaRejestr" displayName="TabelaRejestr" ref="A1:D4" totalsRowShown="0">` +
      `<tableColumns count="4">` +
        `<tableColumn id="1" name="Nr"/>` +
        `<tableColumn id="2" name="Status"/>` +
        `<tableColumn id="3" name="Kwota"/>` +
        `<tableColumn id="4" name="Premia"><calculatedColumnFormula>TabelaRejestr[[#This Row],[Kwota]]*0.1</calculatedColumnFormula></tableColumn>` +
      `</tableColumns>` +
      `<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>` +
      `</table>`,
  );

  let styles = await zip.file("xl/styles.xml").async("string");
  const dxfXml =
    `<dxfs count="2">` +
      `<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>` +
      `<dxf><font><color rgb="FF9C6500"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFEB9C"/></patternFill></fill><border><left style="thin"><color rgb="FF9C6500"/></left></border></dxf>` +
    `</dxfs>`;
  if (styles.includes("<dxfs")) styles = styles.replace(/<dxfs[^>]*\/>|<dxfs[^>]*>[\s\S]*?<\/dxfs>/, dxfXml);
  else styles = styles.replace("</styleSheet>", dxfXml + "</styleSheet>");
  zip.file("xl/styles.xml", styles);

  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

async function buildUnstyledXlsx() {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["A", "B"], ["x", 1], ["y", 2]]);
  XLSX.utils.book_append_sheet(wb, ws, "Plain");
  return new Uint8Array(XLSX.write(wb, { type: "buffer", bookType: "xlsx", compression: true }));
}

async function run() {
  const featured = await buildFeaturedXlsx();
  const unstyled = await buildUnstyledXlsx();
  const { srv, url } = await startServer();
  const browser = await (ENGINE === "webkit" ? webkit : chromium).launch({ headless: true });

  try {
    const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 860 } });
    await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(url, { waitUntil: "load" });

    const res = await page.evaluate(async ({ featuredB64, unstyledB64 }) => {
      document.getElementById("heroSplash")?.remove();
      await ensureXlsxLibs(false);

      const decode = (b64) => {
        const bin = atob(b64);
        const out = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
        return out;
      };
      const strip = (obj) => JSON.stringify(obj, (k, v) => (k === "_ast" || k === "_values" ? undefined : v));
      const snapMap = (m) => (m ? Array.from(m.entries()) : null);

      // Szpieg na JSZip.loadAsync
      const origLoad = JSZip.loadAsync.bind(JSZip);
      let jszipCalls = 0;
      JSZip.loadAsync = function (...args) {
        jszipCalls++;
        return origLoad(...args);
      };

      // 1. Otwórz plik z CF + DV + x14 + DXF + Table przez normalne handleFile (tor Rust/WASM)
      const featBytes = decode(featuredB64);
      jszipCalls = 0;
      const ok1 = await handleFile(new File([featBytes], "featured.xlsx"));
      const wasmZipCallsFeatured = jszipCalls;
      const wasmSnap = {
        dxfs: strip(currentDxfs),
        cf: strip(snapMap(currentCFRules)),
        dv: strip(snapMap(dvRulesBySheet)),
        tables: strip(currentTables),
      };

      // 2. Porównaj z legacy torem JSZip (wywołanym jawnie bez wasmMeta)
      jszipCalls = 0;
      (await buildConditionalFormatting(featBytes, workbook))();
      (await buildDataValidations(featBytes, workbook))();
      const legacyZipCalls = jszipCalls;
      const legacySnap = {
        dxfs: strip(currentDxfs),
        cf: strip(snapMap(currentCFRules)),
        dv: strip(snapMap(dvRulesBySheet)),
        tables: strip(currentTables),
      };

      // 3. Otwórz plik całkowicie bez stylów (pusta styleIndexMap) — też zero JSZip.loadAsync
      const plainBytes = decode(unstyledB64);
      jszipCalls = 0;
      const ok2 = await handleFile(new File([plainBytes], "plain.xlsx"));
      const wasmZipCallsPlain = jszipCalls;

      JSZip.loadAsync = origLoad;

      return {
        ok1,
        ok2,
        wasmZipCallsFeatured,
        wasmZipCallsPlain,
        legacyZipCalls,
        dxfsSame: wasmSnap.dxfs === legacySnap.dxfs,
        cfSame: wasmSnap.cf === legacySnap.cf,
        dvSame: wasmSnap.dv === legacySnap.dv,
        tablesSame: wasmSnap.tables === legacySnap.tables,
        wasmSnap,
        legacySnap,
      };
    }, {
      featuredB64: Buffer.from(featured).toString("base64"),
      unstyledB64: Buffer.from(unstyled).toString("base64"),
    });

    assert(res.ok1 && res.ok2, "handleFile nie powiodło się");
    assert(res.wasmZipCallsFeatured === 0, `Oczekiwano 0 wywołań JSZip.loadAsync (featured), było: ${res.wasmZipCallsFeatured}`);
    assert(res.wasmZipCallsPlain === 0, `Oczekiwano 0 wywołań JSZip.loadAsync (plain), było: ${res.wasmZipCallsPlain}`);
    assert(res.legacyZipCalls >= 1, `Legacy fallback powinien wywołać JSZip.loadAsync, było: ${res.legacyZipCalls}`);
    assert(res.dxfsSame, `Różnica currentDxfs:\nWASM: ${res.wasmSnap.dxfs}\nJSZip: ${res.legacySnap.dxfs}`);
    assert(res.cfSame, `Różnica currentCFRules:\nWASM: ${res.wasmSnap.cf}\nJSZip: ${res.legacySnap.cf}`);
    assert(res.dvSame, `Różnica dvRulesBySheet:\nWASM: ${res.wasmSnap.dv}\nJSZip: ${res.legacySnap.dv}`);
    assert(res.tablesSame, `Różnica currentTables:\nWASM: ${res.wasmSnap.tables}\nJSZip: ${res.legacySnap.tables}`);
    assert(errors.length === 0, `Błędy strony (${ENGINE}): ${errors.join("; ")}`);

    console.log(`PASS xlsx-wasm-cfdv (${ENGINE}): parytet 1:1 (DXF + CF + x14 + DV + Table) i 0 wywołań JSZip.loadAsync`);
  } finally {
    await browser.close();
    srv.close();
  }
}

run().catch((e) => {
  console.error("FAIL:", e);
  process.exit(1);
});

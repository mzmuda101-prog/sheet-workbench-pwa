// @ts-check
// Test parytetu i integracji zapisu .xlsx w Rust/WASM (Podetap 2B):
//   1. Node: parytet Rust/WASM vs JSZip na fixture'ach + walidacja schematu OOXML (scripts/ooxml-validate.js).
//   2. Przeglądarka (Chromium i WebKit): prawdziwy Web Worker (bez JSZip -> dowód braku cichego fallbacku!)
//      + podwójny cykl zapisu + test cichego fallbacku dla fmt/note/błędu WASM.
//
// Uruchom: node scripts/xlsx-patch-wasm-playwright.mjs
//          ENGINE=webkit node scripts/xlsx-patch-wasm-playwright.mjs
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const XLSX = require(path.join(root, "lib", "xlsx.full.min.js"));
const JSZip = require(path.join(root, "lib", "jszip.min.js"));
const wasmMod = require(path.join(root, "app", "xlsx-wasm.js"));

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";

class MiniDOMParser {
  parseFromString(xml) {
    return {
      getElementsByTagNameNS(_ns, localName) {
        const re = new RegExp(`<(?:[\\w-]+:)?${localName}\\b([^>]*?)\\/?>`, "g");
        const out = [];
        let m;
        while ((m = re.exec(xml))) {
          const attrs = new Map();
          const are = /([\w:.-]+)="([^"]*)"/g;
          let am;
          while ((am = are.exec(m[1]))) attrs.set(am[1], am[2]);
          out.push({
            getAttribute: (k) => (attrs.has(k) ? attrs.get(k) : null),
            getAttributeNS: (_n, k) => {
              if (attrs.has(k)) return attrs.get(k);
              for (const [ak, av] of attrs.entries()) {
                if (ak.endsWith(`:${k}`)) return av;
              }
              return null;
            },
          });
        }
        return out;
      },
    };
  }
}

function loadJsPatcher() {
  const src = fs.readFileSync(path.join(root, "app", "xlsx-patch.js"), "utf8");
  const sandbox = {
    module: { exports: {} },
    exports: {},
    JSZip,
    XLSX,
    DOMParser: MiniDOMParser,
    TextEncoder,
    TextDecoder,
    Date,
    URL,
    console,
    globalThis: {},
  };
  vm.runInNewContext(src, sandbox);
  return sandbox.module.exports.buildPatchedXlsx;
}

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

function ooxmlErrors(filePath) {
  const r = spawnSync("node", [path.join(root, "scripts", "ooxml-validate.js"), filePath], {
    encoding: "utf8",
  });
  const out = `${r.stdout || ""}\n${r.stderr || ""}`;
  return out
    .split("\n")
    .map((l) => l.trim())
    .filter((l) => l.startsWith("/"));
}

function cellSignature(c) {
  if (!c) return "MISSING";
  const v = c.v instanceof Date ? `D:${c.v.toISOString().slice(0, 10)}` : `${typeof c.v}:${String(c.v)}`;
  return `${c.t}|${v}|f=${c.f || ""}`;
}

async function runNodeParityAndOoxml() {
  const ok = await wasmMod.initWasm();
  assert(ok, "Nie udało się załadować sheet-core.wasm w Node");
  const jsPatch = loadJsPatcher();

  const fixtures = [
    "scripts/fixtures/excel-parity.xlsx",
    "scripts/fixtures/openpyxl-features.xlsx",
    "scripts/fixtures/anon-tables.xlsx",
    "scripts/stress-test-workbench.xlsx",
  ].filter((f) => fs.existsSync(path.join(root, f)));

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "swb-wasm-patch-"));
  const writtenPaths = [];

  try {
    for (const rel of fixtures) {
      const orig = new Uint8Array(fs.readFileSync(path.join(root, rel)));
      const origWb = XLSX.read(orig, { cellDates: true });
      const sh = origWb.SheetNames[0];

      const edits = {
        [sh]: {
          A2: { t: "s", v: "Żółć & <tag> \"cytat\" 🛡️" },
          B2: { t: "n", v: 12345.67 },
          C2: { t: "d", v: new Date(2025, 4, 15) },
          D2: { t: "b", v: true },
          E2: { t: "e", err: "#DIV/0!" },
          F2: { t: "n", f: "SUM(B2,10)", v: 12355.67 },
          Z99: { t: "s", v: "Nowy wiersz" },
        },
      };

      const jsBytes = await jsPatch(orig, edits, {});
      const rsBytes = wasmMod.patchXlsx(orig, edits, {});

      const wbJs = XLSX.read(jsBytes, { cellDates: true });
      const wbRs = XLSX.read(rsBytes, { cellDates: true });

      assert(
        JSON.stringify(wbJs.SheetNames) === JSON.stringify(wbRs.SheetNames),
        `Różne nazwy arkuszy w ${rel}`,
      );

      for (const ref of Object.keys(edits[sh])) {
        const sJs = cellSignature(wbJs.Sheets[sh][ref]);
        const sRs = cellSignature(wbRs.Sheets[sh][ref]);
        assert(sJs === sRs, `Rozbieżność ${rel} ${sh}!${ref}: JS=${sJs} vs Rust=${sRs}`);
      }

      // Weryfikacja, że JSZip bez problemu otwiera plik z naszego Rust ZIP-writera + CRC/Deflate
      const zOut = await JSZip.loadAsync(rsBytes);
      assert(!zOut.file("xl/calcChain.xml"), `${rel}: calcChain.xml nie został usunięty`);
      const wbXml = await zOut.file("xl/workbook.xml").async("string");
      if (/<calcPr\b/.test(wbXml)) {
        assert(/fullCalcOnLoad="1"/.test(wbXml), `${rel}: brak fullCalcOnLoad="1"`);
      }

      const outPath = path.join(tmpDir, path.basename(rel));
      fs.writeFileSync(outPath, rsBytes);
      writtenPaths.push({ origPath: path.join(root, rel), outPath, rel });
      console.log(`  OK [Node parity] ${rel} (${(rsBytes.byteLength / 1024).toFixed(0)} KB)`);
    }

    // Walidacja schematu OOXML: zero NOWYCH błędów względem pliku źródłowego
    for (const { origPath, outPath, rel } of writtenPaths) {
      const before = new Set(ooxmlErrors(origPath));
      const after = ooxmlErrors(outPath);
      const added = after.filter((e) => !before.has(e));
      assert(added.length === 0, `Nowe błędy OOXML po zapisie Rust/WASM w ${rel}:\n${added.join("\n")}`);
    }
    console.log(`  OK [OOXML] 0 nowych błędów w ${writtenPaths.length} plikach zapisanych przez Rust/WASM`);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
}

async function runBrowserWorkerTest() {
  const launcher = ENGINE === "webkit" ? webkit : chromium;
  const browser = await launcher.launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block" });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });

  try {
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.waitForFunction(
      () => typeof buildPatchedXlsx === "function" && typeof window.SWB_XLSX_WASM === "object",
    );

    const fixtureBytes = Array.from(
      fs.readFileSync(path.join(root, "scripts/fixtures/excel-parity.xlsx")),
    );

    const res = await page.evaluate(async (rawArr) => {
      const orig = new Uint8Array(rawArr);

      // 1) Dowód wykonania przez Web Worker + Rust/WASM: JSZip nie jest nawet załadowany!
      const jszipWasUndefined = typeof window.JSZip === "undefined";
      const parsed0 = await window.SWB_XLSX_WASM.parseXlsxAsync(orig);
      const sh = parsed0.workbook.SheetNames[0];

      // Cykl 1 (bez JSZip, z realistycznymi pustymi { grow: {}, layout: {} } jak w app/ui-controls.js!)
      let wasmPatchCalls = 0;
      const origPatchAsync = window.SWB_XLSX_WASM.patchXlsxAsync;
      window.SWB_XLSX_WASM.patchXlsxAsync = async (...args) => {
        wasmPatchCalls++;
        return origPatchAsync.apply(window.SWB_XLSX_WASM, args);
      };
      const p1 = await buildPatchedXlsx(orig, {
        [sh]: {
          A2: { t: "s", v: "Worker WASM 1 🛡️" },
          B2: { t: "n", v: 777.5 },
          C2: { t: "d", v: new Date(2026, 11, 6) },
          Z40: { t: "s", v: "Nowa komórka" },
        },
      }, {}, { grow: {}, layout: { [sh]: { cols: {}, rows: {} } } });

      // Cykl 2 (podwójny zapis: czyszczenie + formatowanie fmt + layout + notatka VML — nadal BEZ JSZip!)
      const p2 = await buildPatchedXlsx(p1, {
        [sh]: {
          A2: { t: "s", v: "Worker WASM 2 🔥", fmt: { b: true, fill: "#FFF3CD", h: "right" }, note: { text: "Notatka z WASM", author: "Tester" } },
          Z40: null,
        },
      }, {}, { grow: {}, layout: { [sh]: { cols: { 0: 25.5 }, rows: { 0: 28 } } } });

      // Odczyt wyniku w tym samym Workerze (Rust/WASM)
      const parsed2 = await window.SWB_XLSX_WASM.parseXlsxAsync(p2);
      const ws2 = parsed2.workbook.Sheets[sh];

      // 2) Test cichego fallbacku na JSZip przy symulowanym błędzie WASM
      await ensureXlsxLibs(false);
      window.SWB_XLSX_WASM.patchXlsxAsync = async () => { throw new Error("symulowany blad WASM"); };
      const pFallback = await buildPatchedXlsx(p2, {
        [sh]: {
          A2: { t: "s", v: "Po fallbacku JSZip" },
        },
      }, {});
      const parsedFallback = await window.SWB_XLSX_WASM.parseXlsxAsync(pFallback);
      window.SWB_XLSX_WASM.patchXlsxAsync = origPatchAsync;

      return {
        jszipWasUndefined,
        wasmPatchCalls,
        a2: ws2.A2 && ws2.A2.v,
        a2HasNote: !!(ws2.A2 && Array.isArray(ws2.A2.c) && ws2.A2.c.some((c) => /Notatka z WASM/.test(c.t))),
        a2ColWidth: ws2["!cols"] && ws2["!cols"][0] && ws2["!cols"][0].width,
        b2: ws2.B2 && ws2.B2.v,
        c2IsDate: !!(ws2.C2 && ws2.C2.t === "d"),
        z40Cleared: !ws2.Z40 || ws2.Z40.t === "z",
        fallbackVal: parsedFallback.workbook.Sheets[sh].A2 && parsedFallback.workbook.Sheets[sh].A2.v,
      };
    }, fixtureBytes);

    assert(res.jszipWasUndefined, "JSZip nie powinien być załadowany w teście czystego WASM");
    assert(res.wasmPatchCalls === 2, `Oczekiwano dokładnie 2 wywołań patchXlsxAsync, było: ${res.wasmPatchCalls}`);
    assert(res.a2 === "Worker WASM 2 🔥", `Zła wartość A2: ${res.a2}`);
    assert(res.a2HasNote, "Notatka VML z WasmZipProxy (bez JSZip) zaginęła");
    assert(Math.abs(Number(res.a2ColWidth) - 25.5) < 0.01, `Szerokość kolumny A z layout WASM zła: ${res.a2ColWidth}`);
    assert(res.b2 === 777.5, `Zła wartość B2: ${res.b2}`);
    assert(res.c2IsDate, "C2 powinno pozostać datą po zapisie WASM");
    assert(res.z40Cleared, "Z40 powinno zostać wyczyszczone w cyklu 2");
    assert(res.fallbackVal === "Po fallbacku JSZip", `Fallback przy błędzie WASM nie zadziałał: ${res.fallbackVal}`);
    assert(errors.length === 0, `Błędy konsoli (${ENGINE}): ${errors.join("; ")}`);

    console.log(`  OK [Browser Worker ${ENGINE}] podwójny zapis (wartości + fmt + layout + notatka VML) bez JSZip + fallback`);
  } finally {
    await browser.close();
  }
}

async function main() {
  console.log(`\n=== xlsx-patch-wasm-playwright (${ENGINE}) ===`);
  if (ENGINE === "chromium") {
    await runNodeParityAndOoxml();
  }
  await runBrowserWorkerTest();
  console.log(`PASS xlsx-patch-wasm (${ENGINE})`);
}

main().catch((e) => {
  console.error("FAIL:", e);
  process.exit(1);
});

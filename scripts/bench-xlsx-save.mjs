// @ts-check
// Benchmark zapisu (ZIP-patch) plików .xlsx: JS (JSZip + regex) vs Rust/WASM (raw-copy ZIP + bajtowy patch).
// Uruchom: node scripts/bench-xlsx-save.mjs
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const XLSX = require(path.join(root, "lib", "xlsx.full.min.js"));
const JSZip = require(path.join(root, "lib", "jszip.min.js"));

// Minimalny DOMParser (wystarczający dla resolveSheetPaths w app/xlsx-patch.js w Node)
class MiniDOMParser {
  parseFromString(xml) {
    return {
      getElementsByTagNameNS(_ns, localName) {
        const re = new RegExp(`<(?:[\\w-]+:)?${localName}\\b([^>]*?)\\/?>`, "g");
        const out = [];
        let m;
        while ((m = re.exec(xml))) {
          const raw = m[1];
          const attrs = new Map();
          const are = /([\w:.-]+)="([^"]*)"/g;
          let am;
          while ((am = are.exec(raw))) attrs.set(am[1], am[2]);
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

const patchSrc = fs.readFileSync(path.join(root, "app", "xlsx-patch.js"), "utf8");
const layoutSrc = fs.readFileSync(path.join(root, "app", "xlsx-layout.js"), "utf8");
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
vm.runInNewContext(layoutSrc + "\nglobalThis.swbLayout = swbLayout;", sandbox);
sandbox.swbLayout = sandbox.globalThis.swbLayout;
vm.runInNewContext(patchSrc, sandbox);
const { buildPatchedXlsx } = sandbox.module.exports;

async function benchAsync(fn, runs = 5, warmup = 1) {
  for (let i = 0; i < warmup; i++) await fn();
  const times = [];
  let last = null;
  for (let i = 0; i < runs; i++) {
    const t0 = performance.now();
    last = await fn();
    times.push(performance.now() - t0);
  }
  times.sort((a, b) => a - b);
  return { median: times[Math.floor(times.length / 2)], min: times[0], last };
}

async function buildCases() {
  const cases = [];

  const parityPath = path.join(root, "scripts/fixtures/excel-parity.xlsx");
  if (fs.existsSync(parityPath)) {
    const bytes = new Uint8Array(fs.readFileSync(parityPath));
    const wb = XLSX.read(bytes, { cellDates: true });
    const sh = wb.SheetNames[0];
    cases.push({
      label: "excel-parity.xlsx (5 edycji + data)",
      bytes,
      runs: 10,
      edits: {
        [sh]: {
          A2: { t: "s", v: "Test UTF-8 żółć" },
          B2: { t: "n", v: 12345.67 },
          C2: { t: "d", v: new Date(2025, 4, 15) },
          D2: { t: "b", v: true },
          Z99: { t: "n", v: 42 },
        },
      },
      formulaMaps: {},
    });
  }

  const openpyPath = path.join(root, "scripts/fixtures/openpyxl-features.xlsx");
  if (fs.existsSync(openpyPath)) {
    const bytes = new Uint8Array(fs.readFileSync(openpyPath));
    const wb = XLSX.read(bytes, { cellDates: true });
    const sh = wb.SheetNames[0];
    cases.push({
      label: "openpyxl-features.xlsx (3 edycje)",
      bytes,
      runs: 10,
      edits: {
        [sh]: {
          A2: { t: "s", v: "Nowa wartość" },
          B2: { t: "n", v: 999 },
          H50: { t: "s", v: "Dopisana" },
        },
      },
      formulaMaps: {},
    });
  }

  const stressPath = path.join(root, "scripts/stress-test-workbench.xlsx");
  if (fs.existsSync(stressPath)) {
    const bytes = new Uint8Array(fs.readFileSync(stressPath));
    const wb = XLSX.read(bytes, { cellDates: true });
    const sh = wb.SheetNames[0];

    // Realistyczny duży plik skompresowany Deflate (jak z Excela, ~560 KB po kompresji)
    const zip = await JSZip.loadAsync(bytes);
    const deflatedBytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });

    cases.push({
      label: "stress-test Deflate (1 edycja)",
      bytes: deflatedBytes,
      runs: 5,
      edits: {
        [sh]: {
          B2: { t: "n", v: 987654.32 },
        },
      },
      formulaMaps: {},
    });

    const bulk = {};
    for (let r = 2; r <= 51; r++) {
      bulk[`B${r}`] = { t: "n", v: r * 10.5 };
    }
    for (let r = 2; r <= 21; r++) {
      bulk[`AA${r}`] = { t: "s", v: `Nowa_${r}` };
    }
    cases.push({
      label: "stress-test Deflate (50 ed + 20 now)",
      bytes: deflatedBytes,
      runs: 5,
      edits: { [sh]: bulk },
      formulaMaps: {},
    });

    cases.push({
      label: "stress-test Stored (50 ed + 20 now)",
      bytes,
      runs: 3,
      edits: { [sh]: bulk },
      formulaMaps: {},
    });

    const fmtBulk = {};
    for (let r = 2; r <= 51; r++) {
      fmtBulk[`B${r}`] = { fmt: { b: true, fill: "#FFF3CD", color: "#1A1A1A", h: "right", numFmt: "#,##0.00" } };
    }
    cases.push({
      label: "stress-test Deflate (50x fmt)",
      bytes: deflatedBytes,
      runs: 5,
      edits: { [sh]: fmtBulk },
      formulaMaps: {},
      opts: {},
    });

    cases.push({
      label: "stress-test Deflate (layout kol+w)",
      bytes: deflatedBytes,
      runs: 5,
      edits: {},
      formulaMaps: {},
      opts: { layout: { [sh]: { cols: { 0: 24.5, 1: 18.25 }, rows: { 0: 28, 1: 22 } } } },
    });

    cases.push({
      label: "stress-test Deflate (notatka VML)",
      bytes: deflatedBytes,
      runs: 5,
      edits: { [sh]: { B2: { note: { text: "Sprawdzić kwotę", author: "Tester" } } } },
      formulaMaps: {},
      opts: {},
    });
  }

  return cases;
}

async function main() {
  let wasmMod = null;
  const wasmLoader = path.join(root, "app", "xlsx-wasm.js");
  if (fs.existsSync(wasmLoader) && process.env.NO_WASM !== "1") {
    wasmMod = require(wasmLoader);
    await wasmMod.initWasm();
  }
  const hasWasmPatch = !!(wasmMod && typeof wasmMod.patchXlsx === "function" && wasmMod.isWasmReady && wasmMod.isWasmReady());
  console.log(`\n=== Benchmark XLSX save (${hasWasmPatch ? "JSZip vs RUST/WASM" : "JSZip baseline"}) ===\n`);

  for (const c of await buildCases()) {
    const origKb = (c.bytes.byteLength / 1024).toFixed(0).padStart(4);
    const js = await benchAsync(() => buildPatchedXlsx(c.bytes, c.edits, c.formulaMaps, c.opts || {}), c.runs, 1);
    const jsKb = (js.last.byteLength / 1024).toFixed(0).padStart(4);

    if (hasWasmPatch) {
      sandbox.globalThis.SWB_XLSX_WASM = wasmMod;
      const rs = await benchAsync(() => buildPatchedXlsx(c.bytes, c.edits, c.formulaMaps, c.opts || {}), c.runs, 1);
      sandbox.globalThis.SWB_XLSX_WASM = null;
      const rsKb = (rs.last.byteLength / 1024).toFixed(0).padStart(4);
      const speedup = (js.median / rs.median).toFixed(2);
      console.log(
        `${c.label.padEnd(38)} (${origKb} KB) | JS: ${js.median.toFixed(1).padStart(6)} ms (${jsKb} KB) | Rust: ${rs.median.toFixed(1).padStart(6)} ms (${rsKb} KB) | ${speedup}x`,
      );
    } else {
      console.log(
        `${c.label.padEnd(38)} (${origKb} KB) | JS: ${js.median.toFixed(1).padStart(6)} ms (min ${js.min.toFixed(1).padStart(6)} ms, out ${jsKb} KB)`,
      );
    }
  }
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});

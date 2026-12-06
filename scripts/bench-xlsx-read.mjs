// @ts-check
// Benchmark otwierania plików .xlsx: SheetJS (JS) vs Rust/WASM.
// Uruchom: node scripts/bench-xlsx-read.mjs
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const XLSX = require(path.join(root, "lib", "xlsx.full.min.js"));

const FILES = [
  "scripts/fixtures/excel-parity.xlsx",
  "scripts/fixtures/excel-parity-styles.xlsx",
  "scripts/fixtures/openpyxl-features.xlsx",
  "scripts/fixtures/threaded-comments.xlsx",
  "scripts/stress-test-workbench.xlsx",
  "scripts/RODO Obieg terenów 2026 V5.xlsx",
].filter((f) => fs.existsSync(path.join(root, f)));

function bench(fn, runs = 5, warmup = 1) {
  for (let i = 0; i < warmup; i++) fn();
  const times = [];
  let last = null;
  for (let i = 0; i < runs; i++) {
    const t0 = performance.now();
    last = fn();
    times.push(performance.now() - t0);
  }
  times.sort((a, b) => a - b);
  return { median: times[Math.floor(times.length / 2)], min: times[0], last };
}

function countCells(wb) {
  let cells = 0;
  for (const name of wb.SheetNames || []) {
    const ws = wb.Sheets[name];
    for (const k in ws) if (k.charCodeAt(0) !== 33) cells++;
  }
  return cells;
}

async function main() {
  let wasmMod = null;
  const wasmLoader = path.join(root, "app", "xlsx-wasm.js");
  if (fs.existsSync(wasmLoader) && process.env.NO_WASM !== "1") {
    wasmMod = require(wasmLoader);
    await wasmMod.initWasm();
  }
  const hasWasm = !!(wasmMod && wasmMod.isWasmReady && wasmMod.isWasmReady());
  console.log(`\n=== Benchmark XLSX read (${hasWasm ? "SheetJS vs RUST/WASM" : "SheetJS baseline"}) ===\n`);

  for (const rel of FILES) {
    const bytes = new Uint8Array(fs.readFileSync(path.join(root, rel)));
    const kb = (bytes.length / 1024).toFixed(0).padStart(4);
    const label = path.basename(rel).slice(0, 36).padEnd(36);
    const runs = bytes.length > 200_000 ? 5 : 10;

    const js = bench(() => XLSX.read(bytes, { cellDates: true, cellStyles: true }), runs);
    const cells = countCells(js.last);
    const sheets = js.last.SheetNames.length;

    if (hasWasm) {
      const rs = bench(() => wasmMod.parseXlsx(bytes, XLSX), runs);
      const speedup = (js.median / rs.median).toFixed(2);
      console.log(
        `${label} ${kb} KB | ${String(sheets).padStart(2)} sh, ${String(cells).padStart(6)} cells | JS: ${js.median.toFixed(1).padStart(6)} ms | Rust: ${rs.median.toFixed(1).padStart(6)} ms | ${speedup}x`,
      );
    } else {
      console.log(
        `${label} ${kb} KB | ${String(sheets).padStart(2)} sh, ${String(cells).padStart(6)} cells | JS: ${js.median.toFixed(1).padStart(6)} ms (min ${js.min.toFixed(1)} ms)`,
      );
    }
  }
}

main();

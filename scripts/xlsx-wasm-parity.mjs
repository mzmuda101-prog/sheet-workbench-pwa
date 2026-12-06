// @ts-check
// Test zgodności 1:1: SheetJS vs Rust/WASM (`app/xlsx-wasm.js`) na wszystkich plikach testowych .xlsx.
// Uruchom: node scripts/xlsx-wasm-parity.mjs
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");
const XLSX = require(path.join(root, "lib", "xlsx.full.min.js"));
const wasmMod = require(path.join(root, "app", "xlsx-wasm.js"));

const FILES = [
  "scripts/fixtures/excel-parity.xlsx",
  "scripts/fixtures/excel-parity-styles.xlsx",
  "scripts/fixtures/openpyxl-features.xlsx",
  "scripts/fixtures/threaded-comments.xlsx",
  "scripts/stress-test-workbench.xlsx",
  "scripts/RODO Obieg terenów 2026 V5.xlsx",
].filter((f) => fs.existsSync(path.join(root, f)));

let pass = 0;
let fail = 0;
function ok(name, cond, detail) {
  if (cond) { pass++; return; }
  fail++;
  console.error("  ✗", name, detail === undefined ? "" : "→ " + JSON.stringify(detail));
}

function normVal(c) {
  if (!c || c.t === "z") return null;
  if (c.v instanceof Date) return "D:" + c.v.toISOString().slice(0, 19);
  if (c.t === "n") return "N:" + Number(c.v.toPrecision(12));
  if (c.t === "b") return "B:" + !!c.v;
  if (c.t === "e") return "E:" + String(c.w || c.v);
  return "S:" + String(c.v ?? "");
}

async function main() {
  const ready = await wasmMod.initWasm();
  ok("initWasm załadował app/wasm/sheet-core.wasm", ready && wasmMod.isWasmReady());
  if (!ready) process.exit(1);

  for (const rel of FILES) {
    const label = path.basename(rel);
    const bytes = new Uint8Array(fs.readFileSync(path.join(root, rel)));
    const jsWb = XLSX.read(bytes, { cellDates: true, cellStyles: true });
    const rs = wasmMod.parseXlsx(bytes, XLSX);
    const rsWb = rs.workbook;

    ok(`${label}: identyczne nazwy arkuszy`, JSON.stringify(jsWb.SheetNames) === JSON.stringify(rsWb.SheetNames), [jsWb.SheetNames, rsWb.SheetNames]);
    ok(`${label}: Styles.CellXf długość`, (jsWb.Styles?.CellXf?.length || 0) === (rsWb.Styles?.CellXf?.length || 0), [jsWb.Styles?.CellXf?.length, rsWb.Styles?.CellXf?.length]);
    ok(`${label}: Themes clrScheme długość`, (jsWb.Themes?.themeElements?.clrScheme?.length || 0) === (rsWb.Themes?.themeElements?.clrScheme?.length || 0));
    ok(`${label}: definedNames długość`, (jsWb.Workbook?.Names?.length || 0) === (rsWb.Workbook?.Names?.length || 0), [jsWb.Workbook?.Names?.length, rsWb.Workbook?.Names?.length]);

    let valMismatches = [];
    let formulaMismatches = [];
    let mergeMismatches = 0;

    for (const name of jsWb.SheetNames) {
      const jws = jsWb.Sheets[name];
      const rws = rsWb.Sheets[name];

      const jm = jws["!merges"] || [];
      const rm = rws["!merges"] || [];
      if (JSON.stringify(jm) !== JSON.stringify(rm)) mergeMismatches++;

      const allKeys = new Set([...Object.keys(jws), ...Object.keys(rws)]);
      for (const k of allKeys) {
        if (k.charCodeAt(0) === 33) continue;
        const jc = jws[k];
        const rc = rws[k];
        const jv = normVal(jc);
        const rv = normVal(rc);
        if (jv !== rv) {
          if (valMismatches.length < 5) valMismatches.push({ sheet: name, k, js: jv, rs: rv, jt: jc?.t, rt: rc?.t, jz: jc?.z, rz: rc?.z });
        }
        const jf = jc && jc.f ? String(jc.f) : "";
        const rf = rc && rc.f ? String(rc.f) : "";
        if (jf !== rf) {
          if (formulaMismatches.length < 5) formulaMismatches.push({ sheet: name, k, js: jf, rs: rf });
        }
      }
    }

    ok(`${label}: 0 różnic w scaleniach (!merges)`, mergeMismatches === 0, mergeMismatches);
    ok(`${label}: 0 różnic w wartościach komórek`, valMismatches.length === 0, valMismatches);
    ok(`${label}: 0 różnic w formułach (w tym shared formulas)`, formulaMismatches.length === 0, formulaMismatches);
  }

  console.log(fail ? `❌ xlsx-wasm-parity: ${fail} błędów (${pass} OK)` : `✅ xlsx-wasm-parity: ${pass} OK`);
  process.exit(fail ? 1 : 0);
}

main();

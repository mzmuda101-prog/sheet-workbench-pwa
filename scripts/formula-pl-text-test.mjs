// formula-pl-text-test.mjs — polski przecinek w tekście liczonym w tle (IronCalc z rust/sheet-formula/ironcalc-pl.patch).
// Wzorzec: scripts/fixtures/formula-text-excel.json = [formuła, wynik po angielsku, Excel PL (16, 2026-12-30), wynik aplikacji,
// gdy świadomie jest inny]. Świadome różnice: „2.5” to w Excelu 2 maja bieżącego roku, u nas #ARG!, a „0,00 €” nie dzieli przez 1000.
// Kilka to rzadkie braki silnika (np. „1 1/2”, „15 mar 2025”, tekst z kodem „@@”), takie same jak przed poprawką.
// Angielskie wyniki to IronCalc sprzed poprawki: tryb en ma dawać dokładnie to samo. Wyjątki: lista w ZŁĄCZ.TEKST i POŁĄCZ.TEKSTY
// (było #N/IMPL) oraz ZAOKR.DO.TEKST i KWOTA z ponad 127 miejscami (jak w Excelu błąd, a nie zatrzymany silnik).
import fs from "node:fs";
import vm from "node:vm";

const ROOT = new URL("../", import.meta.url);
const read = (/** @type {string} */ path) => fs.readFileSync(new URL(path, ROOT));
const { dane, formuly } = JSON.parse(read("scripts/fixtures/formula-text-excel.json").toString());

// Worker z aplikacji, bez przeglądarki: ten sam protokół i ten sam .wasm
/** @type {any[]} */
const out = [];
/** @type {any} */
const self = { location: { search: "" }, postMessage: (/** @type {any} */ m) => out.push(m) };
const wasm = async () => ({ ok: true, arrayBuffer: async () => read("app/wasm/sheet-formula.wasm") });
const shared = { TextDecoder, TextEncoder, Intl, Uint8Array, DataView };
vm.runInNewContext(read("app/formula-wasm-worker.js").toString(), { ...shared, self, WebAssembly, console, fetch: wasm });
class Worker {
  queue = Promise.resolve();
  /** @type {(e: { data: any }) => void} */
  onmessage = () => {};
  postMessage(/** @type {any} */ data) {
    this.queue = this.queue.then(async () => {
      out.length = 0;
      await self.onmessage({ data });
      this.onmessage({ data: out[0] });
    });
  }
  terminate() {}
}
/** @type {any} */
const page = { ...shared, Worker };
page.window = page;
vm.runInNewContext(read("app/formula-backend.js").toString(), page);
const backend = page.SwbFormulaBackend.create();

/** @param {string} locale */
async function results(locale) {
  /** @type {any[]} */
  const cells = [];
  const kind = (/** @type {any} */ v) => (typeof v === "number" ? "n" : typeof v === "boolean" ? "b" : "s");
  Object.values(dane).forEach((column, col) => column.forEach((/** @type {any} */ value, /** @type {number} */ row) => {
    if (value !== null) cells.push({ sheet: 0, row, col, kind: kind(value), value });
  }));
  formuly.forEach((/** @type {any[]} */ [formula], /** @type {number} */ row) => cells.push({ sheet: 1, row, col: 1, kind: "f", value: `=${formula}` }));
  await backend.loadWorkbook({ sheets: ["Dane", "Form"], cells, tz: "UTC", locale });
  const res = await backend.evaluate(1);
  const got = formuly.map(() => null);
  for (const [sheet, row, col, type, value, rows] of res.results) {
    if (sheet === 1 && col === 1 && rows !== -1) got[row] = type === "e" ? { err: value } : value;
  }
  return got;
}
// Excel na Macu rozdziela tysiące zwykłą spacją, aplikacja twardą
const plain = (/** @type {any} */ v) => (typeof v === "string" ? v.replace(/\u00a0/g, " ") : v);
const same = (/** @type {any} */ a, /** @type {any} */ b) => (typeof a === "number" && typeof b === "number"
  ? Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a))
  : JSON.stringify(a) === JSON.stringify(b));

let bad = 0;
// pl, en i znowu pl: zmiana języka nie może zostawić nic po poprzednim
for (const locale of ["pl", "en", "pl"]) {
  const got = await results(locale);
  let failed = 0;
  formuly.forEach((/** @type {any[]} */ row, /** @type {number} */ i) => {
    const want = locale === "en" ? row[1] : row[row.length - 1];
    if (same(plain(got[i]), want)) return;
    if (failed++ < 15) console.log(`✗ ${locale}: ${row[0]} → ${JSON.stringify(got[i])}, ma być ${JSON.stringify(want)}`);
  });
  console.log(`${failed ? "✗" : "✓"} ${locale}: ${formuly.length - failed}/${formuly.length} formuł zgodnych ze wzorcem`);
  bad += failed;
}
process.exit(bad ? 1 : 0);

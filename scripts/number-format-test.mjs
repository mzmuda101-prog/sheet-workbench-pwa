// number-format-test.mjs — wygląd liczb i =TEKST() kontra Excel. Szybki test Node, bez przeglądarki.
//   scripts/fixtures/number-format-excel.json: próbka ze Spreadsheet-Accuracy-Suite (MIT, nota w pliku), głównie pary,
//   które biblioteka SSF pokazywała inaczej niż Excel; „conditions” i przypadki =TEKST(): prawdziwy Excel 16 PL, 2026-12-26.
import fs from "node:fs";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const XLSX = require("../lib/xlsx.full.min.js");
const NF = require("../app/number-format.js");
const FE = require("../app/formula-engine.js");
const gold = JSON.parse(fs.readFileSync(new URL("./fixtures/number-format-excel.json", import.meta.url), "utf8"));

let done = 0;
const bad = [];
const same = (what, got, want) => { done += 1; if (got !== want) bad.push(`${what}: jest „${got}”, ma być „${want}”`); };
const show = (code, v) => { try { return NF.format(code, v, XLSX.SSF); } catch (e) { return `WYJĄTEK ${e.message}`; } };

for (const part of ["numbers", "dates", "conditions"]) {
  for (const [code, ...pairs] of gold[part]) for (let i = 0; i < pairs.length; i += 2) same(`${code} dla ${pairs[i]}`, show(code, pairs[i]), pairs[i + 1]);
}

// Waluta z językiem zapisanym słownie ([$€-de-DE]) i -0 bez minusa; wyrocznia: Excel 16 PL
for (const [code, want] of [["[$€-de-DE]#,##0.00", "€1,234.56"], ["[$zł-pl-PL]#,##0.00", "zł1,234.56"], ["[$PLN-pl-PL]#,##0.00", "PLN1,234.56"],
  ["[$$-en-US]#,##0.00", "$1,234.56"], ["[$-pl-PL]#,##0.00", "1,234.56"], ["[$€-407]#,##0.00", "€1,234.56"], ["#,##0.00 [$zł-pl-PL]", "1,234.56 zł"]]) same(code, show(code, 1234.56), want);
for (const v of [-0, -0.001]) same(`zaokrąglenie ${v}`, Object.is(NF.round(v, 2), 0), true);

// Trudne kwoty: 0,005–99,995 co grosz. Wynik liczymy na liczbach całkowitych, bez ułamków dwójkowych.
const money = (cents) => `${Math.floor(cents / 100)}.${String(cents % 100).padStart(2, "0")}`;
for (let k = 0; k < 10000; k++) {
  const v = Number(`${money(k)}5`); // połówka grosza idzie od zera
  same(`0.00 dla ${v}`, show("0.00", v), money(k + 1));
  same(`#,##0.00 dla ${-v}`, show("#,##0.00", -v), `-${money(k + 1)}`);
}
for (let k = 1; k <= 100000; k++) same(`0.00 dla ${k / 100}`, show("0.00", k / 100), money(k));

// Daty i godziny idą przez SSF; ani sekundy różnicy
for (const code of ["dd/mm/yyyy", "yyyy-mm-dd hh:mm:ss", "h:mm AM/PM", "[h]:mm:ss", "d mmmm yyyy", "m/d/yy", "# ?/?", "General"]) {
  for (let i = 0; i < 400; i++) { const v = i * 113.37 + i / 86400; same(`${code} dla ${v}`, show(code, v), XLSX.SSF.format(code, v)); }
}

// =TEKST() i =ZAOKR(): polskie formaty, wynik z polskiego Excela
FE.setLocale("pl");
const ctx = {
  sheetName: "S", row: 9, col: 9, depth: 0, lang: "pl", get: () => null, bounds: () => ({ r2: 1, c2: 1 }), sheetFor: (n) => n, now: () => 45900,
  formatNumber: (f, n) => { try { return NF.format(f, n, XLSX.SSF); } catch { return null; } },
};
const calc = (src) => { const v = FE.evaluate(FE.parse(src, { lang: "pl" }), ctx); return FE.isErr(v) ? v.err : v; };
for (const [src, want] of [
  ['=TEKST(1,005;"0,00")', "1,01"], ['=TEKST(8,575;"0,00")', "8,58"], ['=TEKST(1,005;"# ##0,00 zł")', "1,01 zł"], ['=TEKST(5;"# ##0,##")', "5,"],
  ['=TEKST(0,5;"#,##")', ",5"], ['=TEKST(1234,5;"# ##0,##")', "1\u00a0234,5"], ['=TEKST(-0,004;"0,00")', "0,00"], ['=TEKST(-2,5;"0")', "-3"],
  ['=TEKST(1234,56;"[$€-de-DE]# ##0,00")', "€1\u00a0234,56"], ['=TEKST(1234,56;"# ##0,00 [$zł-pl-PL]")', "1\u00a0234,56 zł"],
  ['=ZAOKR(1,005;2)', 1.01], ['=ZAOKR(-8,575;2)', -8.58], ['=ZAOKR(2,5;0)', 3],
]) same(src, calc(src), want);
for (let k = 0; k < 10000; k += 7) {
  const pl = `${money(k)}5`.replace(".", ","), want = money(k + 1);
  same(`=TEKST(${pl};"0,00")`, calc(`=TEKST(${pl};"0,00")`), want.replace(".", ","));
  same(`=ZAOKR(${pl};2)`, calc(`=ZAOKR(${pl};2)`), Number(want));
}

bad.slice(0, 20).forEach((x) => console.log(`✗ ${x}`));
console.log(bad.length ? `✗ formaty liczb: ${bad.length} z ${done} niezgodnych` : `✅ formaty liczb: ${done} sprawdzeń zgodnych z Excelem`);
process.exit(bad.length ? 1 : 0);

// cf-rows-fixture.js — reguły „całego wiersza” zapisane przez app/cf-rules.js, jeden plik dla Excela (wyrocznia) i dla aplikacji (cf-dates-playwright.js).
//   node scripts/cf-rows-fixture.js plik.xlsx      zapisuje plik; wyniki Excela są w scripts/cf-rows-excel.json
// Warunek czyta kolumnę A (różne wartości) albo AB (daty), a reguła nr k koloruje kolumnę FIRST_COL + k. pieces: reguła ma dwa kawałki; open: zakres sięga końca danych.
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const C = require("../app/cf-rules.js");

const TODAY = 46385, FIRST = 3, FIRST_COL = 30; // wtorek 29.12.2026
const f = (text, v, t = "") => ({ f: text, v, t });
const VALUES = [1000.5, 1000.51, 1001, 12.5, 5, 0, -3, -3.5, null, "Pilne", "PILNE", "pilne ", "niepilne", 'pół "etatu"', 'pół "', "abc", "", "5", "12,5", "1000,51", true, false, { e: "#N/A" }, f('""', "", "str"), f("2+3", 5), "<b>", "<b>", "a*", "ab", 1e6, "Zażółć", "ZAŻÓŁĆ", null, 1000.5];
const DATES = [-400, -70, -33, -32, -29, -28, -27, -16, -15, -10, -9, -8, -7, -6, -3, -2, -1, -0.5, 0, 0.75, 1, 1.5, 2, 3, 4, 4.99, 5, 6, 11, 12, 31, 34, null, { s: "abc" }];
const iso = (d) => new Date(Date.UTC(1899, 11, 30) + (TODAY + d) * 864e5).toISOString().slice(0, 10);
const A = [["gt", [1000.5]], ["lt", [5]], ["between", [-3, 12.5]], ["eq", [12.5]], ["eq", [0]], ["eq", ["Pilne"]], ["eq", ['pół "etatu"']], ["eq", ["5"]], ["eq", [""]], ["eq", [true]], ["eq", [false]], ["contains", ["pil"]], ["contains", ['ł "']], ["contains", ["a*"]], ["contains", ["12,5"]], ["dup", []]];
const AB = [["before", [iso(0)]], ["after", [iso(0)]], ["on", [iso(0)]], ["dbetween", [iso(-1), iso(4)]], ["past", []], ["gt", [TODAY]], ...Object.keys(C.PERIODS).map((k) => [k, []])];
const RULES = [...A.map(([kind, values]) => ({ kind, values, col: 0 })), ...AB.map(([kind, values]) => ({ kind, values, col: 27 })), { kind: "eq", values: ["Pilne"], col: 0, pieces: true },
  { kind: "dup", values: [], col: 0, pieces: true }, { kind: "dup", values: [], col: 0, open: true }, { kind: "dup", values: [], col: 0, pieces: true, open: true }, { kind: "dup", values: [], col: 27, open: true }];
const LAST = FIRST + VALUES.length - 1;

async function book() {
  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(s)}</t></is></c>`;
  const cell = (ref, v) => (v === null ? "" : typeof v === "string" ? txt(ref, v) : typeof v === "boolean" ? `<c r="${ref}" t="b"><v>${Number(v)}</v></c>` : typeof v === "number" ? `<c r="${ref}"><v>${v}</v></c>`
    : v.e ? `<c r="${ref}" t="e"><v>${v.e}</v></c>` : `<c r="${ref}"${v.t ? ` t="${v.t}"` : ""}><f>${v.f}</f><v>${v.v}</v></c>`);
  const day = (ref, d) => (d === null ? "" : d.s ? txt(ref, d.s) : `<c r="${ref}" s="1"><v>${TODAY + d}</v></c>`);
  const head = Array.from({ length: FIRST_COL + RULES.length }, (_, c) => txt(`${O.colName(c + 1)}1`, c === 0 ? "Wartość" : c === 27 ? "Data" : `k${c}`)).join("");
  const data = `<sheetData><row r="1">${head}</row><row r="2"/>${VALUES.map((v, i) => `<row r="${FIRST + i}">${cell(`A${FIRST + i}`, v)}${day(`AB${FIRST + i}`, DATES[i])}</row>`).join("")}</sheetData>`;
  const zip = await JSZip.loadAsync(await O.book([{ name: "Wiersze", tail: "", data }]));
  zip.file("xl/styles.xml", (await zip.file("xl/styles.xml").async("string")).replace(/<cellXfs[\s\S]*<\/cellXfs>/, '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'));
  for (const [k, { kind, values, col, pieces, open }] of RULES.entries()) {
    const part = (a, b) => ({ s: { r: a - 1, c: FIRST_COL + k }, e: { r: b - 1, c: FIRST_COL + k } });
    await C.apply(zip, { sheet: "Wiersze", add: { ranges: pieces ? [part(FIRST + 9, FIRST + 11), part(FIRST + 4, FIRST + 7)] : [part(FIRST, LAST)], kind, values, col, open, style: { font: "FF000000", fill: "FFFF0000" } } });
  }
  return zip.generateAsync({ type: "nodebuffer" });
}
module.exports = { book, RULES, VALUES, DATES, FIRST, LAST, FIRST_COL, TODAY };
if (require.main === module) book().then((b) => require("fs").writeFileSync(process.argv[2], b));

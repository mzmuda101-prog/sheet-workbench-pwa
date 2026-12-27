// Rozpoznanie budowy tabeli (app/table-structure.js) na stałym zestawie tabel, w Node, bez przeglądarki.
// Każda tabela ma wpisany wynik: rozpoznana (jak) albo pyta (o co). Nie poprawiaj wyniku pod kod: najpierw sprawdź,
// co z nagłówków naprawdę wynika.
//   Zapis wyniku: „osoba B E, od C F, do D -” = pole i jego kolumna w każdej grupie, „całość C D” = kolumny całego wiersza,
//   „daty C F”, „kropki B” = „1.2.24” liczone jako tekst, „pyta whole C D” = rodzaj pytania i kolumny.
const fs = require("fs");
const path = require("path");
const { recognize } = require("../app/table-structure.js");

const letter = (c) => (c > 25 ? String.fromCharCode(64 + Math.floor(c / 26)) : "") + String.fromCharCode(65 + (c % 26));
const cols = (list) => list.map(letter).join(" ");

function describe(r) {
  const fields = [...new Set(r.groups.flatMap((g) => Object.keys(g.cols)))];
  const place = (f) => r.groups.map((g) => (f in g.cols ? letter(g.cols[f]) : "-")).join(" ");
  return [
    ...r.asks.map((a) => `pyta ${a.kind} ${cols(a.cols)}${a.field ? ` = ${a.field} w grupie ${a.group}` : ""}`),
    r.asks.length ? "" : fields.map((f) => `${f} ${place(f)}`).join(", ") || "bez grup",
    r.whole.length ? `całość ${cols(r.whole)}` : "",
    r.dates.length ? `daty ${cols(r.dates)}` : "",
    r.dotted.length ? `kropki ${cols(r.dotted)}` : "",
  ].filter(Boolean).join("; ");
}

// W pliku z tabelami data to „@2026-01-05”.
const cell = (v) => (typeof v === "string" && v[0] === "@" ? new Date(`${v.slice(1)}T00:00`) : v);
const saved = fs.readFileSync(path.join(__dirname, "fixtures", "table-structure.jsonl"), "utf8").split("\n").filter(Boolean).map((l) => JSON.parse(l));
const tables = [...saved.map((x) => ({ ...x, rows: x.rows.map((r) => r.map(cell)) })), ...require("./fixtures/table-structure-new.js")];

const sets = {};
let bad = 0;
for (const x of tables) {
  const got = describe(recognize(x.head, x.rows, { labels: x.labels }));
  const s = sets[x.set] ||= { dobrze: 0, pyta: 0, źle: 0 };
  s[got !== x.want ? "źle" : got.startsWith("pyta ") ? "pyta" : "dobrze"]++;
  if (got !== x.want) { bad++; console.log(`✗ [${x.set}] ${x.name}: ${x.head.join(", ")}\n    ma być: ${x.want}\n    jest:   ${got}`); }
}
for (const [name, s] of Object.entries(sets)) console.log(`${s.źle ? "✗" : "✓"} ${name}: ${s.dobrze} rozpoznanych, ${s.pyta} pyta, ${s.źle} inaczej niż w zestawie`);
if (bad) process.exitCode = 1;

// Rozpoznanie budowy tabeli (app/table-structure.js) na stałym zestawie tabel, w Node, bez przeglądarki.
// Każda tabela ma wpisany wynik: rozpoznana (jak) albo pyta (o co). Nie poprawiaj wyniku pod kod: najpierw sprawdź,
// co z nagłówków naprawdę wynika.
//   Zapis wyniku: „osoba B E, od C F, do D -” = pole i jego kolumna w każdej grupie, „całość C D” = kolumny całego wiersza,
//   „daty C F”, „kropki B” = „1.2.24” liczone jako tekst, „pyta whole C D” = rodzaj pytania i kolumny.
const fs = require("fs");
const path = require("path");
const { recognize, arrange } = require("../app/table-structure.js");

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

// Ręczne układanie w oknie „Zmień”: kolumny dokładane do grup.
const same = (name, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${ok ? "✓" : "✗"} ${name}${ok ? "" : `\n    ma być: ${JSON.stringify(want)}\n    jest:   ${JSON.stringify(got)}`}`);
  if (!ok) process.exitCode = 1;
};
const num = "number";
same("dwie nowe grupy łączą pola po kolei", arrange(["Klient", "Netto A", "Brutto A", "Netto B", "Brutto B"], ["text", num, num, num, num], [], [{ c: 1, to: 0 }, { c: 2, to: 0 }, { c: 3, to: 1 }, { c: 4, to: 1 }]), [[1, 2], [3, 4]]);
same("Od, Do i Start, Koniec to te same pola", arrange(["Od", "Do", "Start", "Koniec"], ["date", "date", "date", "date"], [], [0, 1, 2, 3].map((c) => ({ c, to: c > 1 ? 1 : 0 }))), [[0, 1], [2, 3]]);
same("nazwa wygrywa z kolejnością", arrange(["Koszt 1", "Kwota 1", "Rabat 2", "Koszt 2"], [num, num, num, num], [[0, 1]], [{ c: 2, to: 1 }, { c: 3, to: 1 }]), [[0, 1], [3, 2]]);
same("po zamianie kolumn miejscami nie zostaje puste pole", arrange(["Osoba 1", "od 1", "Osoba 2", "od 2"], ["text", "date", "text", "date"], [[-1, 1], [-1, 3]], [{ c: 0, to: 1 }, { c: 2, to: 0 }]), [[2, 1], [0, 3]]);
same("Zaliczka 2 w grupie, która już jest, to osobne pole", arrange(["Osoba 1", "Długość 1", "Osoba 2", "Zaliczka 2"], ["text", num, "text", num], [[0, 1], [2, -1]], [{ c: 3, to: 1 }]), [[0, 1, -1], [2, -1, 3]]);
const four = recognize(["Nr", "Osoba 1", "od 1", "Osoba 2", "od 2", "Osoba 4", "od 4", "Koszt 4"], [1, 2, 3].map((i) => [i, "Ala", new Date(2026, 0, i), "Jan", new Date(2026, 1, i), "Ewa", new Date(2026, 3, i), 5]));
same("pytanie zna numer grupy z nagłówka", [four.asks[0]?.kind, four.asks[0]?.group], ["place", 4]);

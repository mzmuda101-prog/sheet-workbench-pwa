// report-layout-test.js — czysta logika układów szerokich tabel (app/report-layout.js) w Node, bez przeglądarki.
// Bloki wykrywa PRAWDZIWY detectRepeatingBlocks z app/analysis.js, więc test pilnuje obu końców naraz.
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");
const XLSX = require(path.join(__dirname, "..", "lib", "xlsx.full.min.js"));
const L = require("../app/report-layout.js");

// Z analysis.js bierzemy tylko deklaracje funkcji (reszta pliku potrzebuje DOM).
const src = fs.readFileSync(path.join(__dirname, "..", "app", "analysis.js"), "utf8");
const take = (name) => {
  const start = src.indexOf(`function ${name}(`);
  assert.ok(start >= 0, `brak funkcji ${name} w analysis.js`);
  return src.slice(start, src.indexOf("\n}\n", start) + 3);
};
const ctx = { XLSX, t: (k, v) => (v && v.n ? `${k} ${v.n}` : k), arrMin: (a) => Math.min(...a), arrMax: (a) => Math.max(...a) };
vm.runInNewContext(["cleanSectionLabel", "formatColRange", "getCellDisplayText", "parseRepeatedHeader", "buildMergedLabelMap", "buildGroupFromSignature",
  "detectSignatureRepeatingBlocks", "detectSuffixedCycleBlocks", "detectRepeatingBlocks"].map(take).join("\n"), ctx);

// Aplikacja numeruje powtórzone nagłówki (od, od2, od3…).
const dedupe = (list) => { const n = {}; return list.map((h) => { n[h] = (n[h] || 0) + 1; return n[h] > 1 ? h + n[h] : h; }); };
const base = (h) => ctx.parseRepeatedHeader(h)?.base || "";
function makeGrid({ headers, rows, labels = [], cols = headers.map((_, i) => i), merges = [], sheet = {}, headerRow = 1, complete = false }) {
  const [group] = ctx.detectRepeatingBlocks(sheet, headerRow, { headers, merges, startCol: 0 });
  const plan = group && L.planGroups({ cols, blocks: group.blocks, headers, labels, base, complete, fallback: (n) => `Grupa ${n}` });
  const grid = { names: headers.slice(), rows: rows.map((r, i) => ({ cells: r, no: String(i + 2) })), fixed: [], rest: [], groups: null, fields: [], ...(plan || {}) };
  return grid;
}
// Szerokości jak w aplikacji: krótkie wartości bez łamania, długi tekst zawija się po 35 mm.
const px = (mm) => (mm * 96) / 25.4;
const LAND = px(257);
const PORT = px(170);
const widths = (grid) => (c) => {
  if (c < 0) return { min: 40, comfy: 40, pref: 40 };
  const texts = [grid.names[c], ...grid.rows.map((r) => r.cells[c])].map(String);
  const w = (s) => s.length * 6 + 17;
  const min = Math.max(...texts.map((s) => (s.length <= 20 ? w(s) : Math.max(...s.split(/\s+/).map(w)))));
  const full = Math.max(...texts.map(w));
  return { min, comfy: Math.max(min, Math.min(full, px(35))), pref: Math.max(min, Math.min(full, px(90))) };
};
const range = (a, b) => `Kolumny ${a}–${b}`;
const labelsOf = (grid, bands) => bands.map((b) => L.bandLabel(grid, b, range));
const plain = (x) => JSON.parse(JSON.stringify(x));

// ── 1. „Obieg”: 1 stała + 8 cykli × 4 kolumny ──────────────────────────────
{
  const headers = dedupe(["Nr.", ...Array.from({ length: 8 }, () => ["Imię i Nazwisko", "od", "do", "Długość"]).flat()]);
  assert.strictEqual(headers.length, 33);
  const row = (nr, n) => [nr, ...Array.from({ length: 8 }, (_, i) => (i < n ? [`Osoba ${nr}`, "18 sty 26", "15 mar 26", "1m 25d 🛡️"] : ["", "", "", ""])).flat()];
  const rows = [row("001", 1), row("002", 2), row("003", 8), row("004", 0), row("005", 1)];
  rows[1][8] = "#ARG!";
  const labels = Array.from({ length: 8 }, (_, i) => `${i + 1} Cykl`);
  const grid = makeGrid({ headers, rows, labels });
  assert.strictEqual(grid.groups.length, 8);
  assert.deepStrictEqual(plain(grid.fixed), [0]);
  assert.deepStrictEqual(plain(grid.fields), ["Imię i Nazwisko", "od", "do", "Długość"], "pola bez numerów");
  assert.ok(grid.repeating && grid.labelled);
  assert.strictEqual(L.groupWord(grid.groups.map((g) => g.label)), "Cykl");

  const long = L.toLong(grid, { word: "Cykl" });
  assert.deepStrictEqual(plain(long.names), ["Nr.", "Cykl", "Imię i Nazwisko", "od", "do", "Długość"]);
  assert.strictEqual(long.rows.length, 1 + 2 + 8 + 1 + 1, "puste cykle pominięte, pozycja bez cyklu zostaje");
  assert.deepStrictEqual(plain(long.rows[2].cells), ["002", "2 Cykl", "Osoba 002", "18 sty 26", "15 mar 26", "#ARG!"]);
  assert.ok(long.rows[2].cont && !long.rows[1].cont && long.rows[1].more && !long.rows[2].more);
  assert.strictEqual(L.toLong(grid, { word: "Cykl", skipEmpty: false }).rows.length, 5 * 8);
  assert.strictEqual(L.toLong(grid, { word: "Cykl", accept: (_, b) => b === 0 }).rows.length, 5, "Tryby auto: tylko pasujące cykle");

  const bands = L.planBands(grid, widths(grid), LAND);
  assert.ok(bands.length >= 3 && bands.length <= 4, `pasm: ${bands.length}`);
  bands.forEach((b) => {
    assert.strictEqual(b.cols[0], 0, "Nr. po lewej w każdym paśmie");
    b.parts.forEach((p) => assert.strictEqual(p.cols.length, 4, "tylko pełne cykle"));
    assert.ok(b.widths.reduce((a, x) => a + x, 0) <= LAND + 0.01, "pasmo mieści się na kartce");
    assert.ok(b.widths.every((w, i) => w >= widths(grid)(b.cols[i]).min - 0.01), "żadna kolumna nie jest za wąska");
    assert.strictEqual(b.tight.length, 0);
  });
  assert.strictEqual(new Set(bands.flatMap((b) => b.parts.flatMap((p) => p.cols))).size, 32, "każda kolumna dokładnie raz");
  assert.strictEqual(labelsOf(grid, bands)[0], "1 Cykl – 2 Cykl".replace("2", String(bands[0].parts.length)));
  assert.ok(Math.abs(bands[0].widths[0] - bands.at(-1).widths[0]) < 0.01, "ta sama szerokość Nr. wszędzie");
  assert.ok(L.planBands(grid, widths(grid), PORT).every((b) => b.parts.length >= 1 && b.parts.length <= 2), "pionowo 1–2 cykle");
  const shown = L.blockRows(grid, bands, true);
  assert.strictEqual(shown[0].length, 5, "pierwszy blok ma wszystkie wiersze");
  assert.deepStrictEqual(plain(shown.at(-1)), [2], "dalszy blok: tylko wiersze z danymi");
  assert.strictEqual(L.blockRows(grid, bands, false).at(-1).length, 5);

  // Podsumowanie nie rozpada się na cykle.
  const total = ["Razem", ...Array.from({ length: 8 }, (_, i) => ["", "", "", i < 2 ? `${10 + i}` : ""]).flat()];
  const withTotal = makeGrid({ headers, rows: [...rows, total], labels });
  withTotal.rows[5].total = true;
  const lt = L.toLong(withTotal, { word: "Cykl" });
  assert.strictEqual(lt.rows.length, 13);
  assert.strictEqual(L.totalLine(withTotal, lt.totals[0]), "Razem · 1 Cykl: Długość 10 · 2 Cykl: Długość 11");

  // Raport: ostatni cykl bez „do” nadal jest pełnym blokiem; ucięte kolumny z Eksportu nie wracają.
  const cols = headers.map((_, i) => i).filter((i) => i !== 31);
  assert.strictEqual(makeGrid({ headers, rows, labels, cols, complete: true }).groups[7].cols[2], 31);
  assert.strictEqual(makeGrid({ headers, rows, labels, cols }).groups[7].cols[2], -1);
}

// ── 2. Kwartały: 2 stałe + Q1..Q4 × 3, scalone etykiety, zero słowa „Cykl” ──
{
  const headers = dedupe(["Region", "Opiekun", ...Array.from({ length: 4 }, () => ["Plan", "Wykonanie", "Odchylenie"]).flat()]);
  const rows = Array.from({ length: 6 }, (_, r) => [`Region ${r}`, `Opiekun ${r}`, ...Array.from({ length: 12 }, (_, i) => (i < 9 ? String(1000 + i) : ""))]);
  const grid = makeGrid({ headers, rows, labels: ["Q1", "Q2", "Q3", "Q4"] });
  assert.deepStrictEqual(plain(grid.fixed), [0, 1]);
  assert.deepStrictEqual(plain(grid.groups.map((g) => g.label)), ["Q1", "Q2", "Q3", "Q4"]);
  assert.strictEqual(L.groupWord(["Q1", "Q2", "Q3", "Q4"]), "", "nazwa ogólna, nie „Q”");
  const bands = L.planBands(grid, widths(grid), PORT);
  assert.ok(bands.length >= 2 && bands.every((b) => b.repeat.length === 2 && b.parts.every((p) => p.cols.length === 3)));
  assert.ok(!JSON.stringify([labelsOf(grid, bands), L.toLong(grid, { word: "Grupa" })]).includes("Cykl"));
  assert.strictEqual(L.toLong(grid, { word: "Grupa" }).rows.length, 6 * 3, "pusty Q4 pominięty");
  // Bez etykiet: neutralnie; nagłówki „Q1 Plan”: etykieta z nagłówka.
  assert.strictEqual(makeGrid({ headers, rows }).groups[1].label, "Grupa 2");
  const pref = makeGrid({ headers: ["Region", "Q1 Plan", "Q1 Wynik", "Q2 Plan", "Q2 Wynik"], rows: [["A", "1", "2", "3", "4"]] });
  assert.deepStrictEqual(plain([pref.groups.map((g) => g.label), pref.fields]), [["Q1", "Q2"], ["Plan", "Wynik"]]);
  // Bez kolumn stałych i z kolumną za blokami.
  const zero = makeGrid({ headers: dedupe(["Plan", "Wynik", "Plan", "Wynik", "Uwagi"]), rows: [["1", "2", "3", "4", "ok"]] });
  assert.deepStrictEqual(plain([zero.fixed, zero.rest]), [[], [4]]);
  assert.deepStrictEqual(plain(L.toLong(zero, { word: "Grupa" }).rows.map((r) => r.cells)), [["Grupa 1", "1", "2", "ok"], ["Grupa 2", "3", "4", ""]]);
  assert.strictEqual(L.planBands(zero, () => ({ min: 200, comfy: 200, pref: 200 }), 500)[1].repeat[0], L.ROW_NO, "nie ma czego powtarzać: numer wiersza");
}

// ── Scalone etykiety nad RÓŻNYMI kolumnami: grupy do cięcia, ale bez „jako wiersz” ──
{
  const headers = ["Imię", "Nazwisko", "Miasto", "Ulica"];
  const sheet = { A1: { t: "s", v: "Osoba" }, C1: { t: "s", v: "Adres" } };
  const merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 1 } }, { s: { r: 0, c: 2 }, e: { r: 0, c: 3 } }];
  const grid = makeGrid({ headers, rows: [["A", "B", "C", "D"]], merges, sheet, headerRow: 2, labels: ["Osoba", "Adres"] });
  assert.ok(grid.groups.length === 2 && !grid.repeating);
}

// ── Dwa wiersze scaleń nad tymi samymi kolumnami: każda kolumna na kartce raz ──
{
  const headers = ["Plan", "Wynik", "Koszt", "Zysk"];
  const merges = [0, 1].flatMap((r) => [0, 2].map((c) => ({ s: { r, c }, e: { r, c: c + 1 } })));
  const sheet = { A1: { t: "s", v: "Rok 2025" }, C1: { t: "s", v: "Rok 2026" }, A2: { t: "s", v: "Q1" }, C2: { t: "s", v: "Q2" } };
  const [found] = ctx.detectRepeatingBlocks(sheet, 3, { headers, merges, startCol: 0 });
  assert.strictEqual(found.blocks.length, 4, "wykrywacz widzi scalenia z obu wierszy");
  assert.deepStrictEqual(plain(L.separateBlocks(found.blocks)), [0, 2]);
  const grid = makeGrid({ headers, rows: [["1", "2", "3", "4"]], merges, sheet, headerRow: 3 });
  assert.deepStrictEqual(plain(grid.groups.map((g) => [g.block, g.label, g.cols])), [[0, "Grupa 1", [0, 1]], [2, "Grupa 2", [2, 3]]]);
  assert.deepStrictEqual(plain(L.planBands(grid, widths(grid), LAND).flatMap((b) => b.parts.flatMap((p) => p.cols))), [0, 1, 2, 3]);
  assert.strictEqual(grid.repeating, false);
}

// ── 3. Zwykła szeroka tabela: 18 różnych kolumn, bez grup ───────────────────
{
  const headers = "Kod,Klient,Miasto,Ulica,Telefon,Mail,Status,Data,Kwota,Rabat,Netto,Waluta,Opiekun,Typ,Źródło,Priorytet,Termin,Uwagi".split(",");
  const rows = Array.from({ length: 5 }, (_, r) => headers.map((h, c) => (c > 11 && r > 0 ? "" : `${h} wartość ${r}`)));
  const grid = makeGrid({ headers, rows });
  assert.strictEqual(grid.groups, null, "nie ma układu „jako wiersz”");
  const bands = L.planBands(grid, widths(grid), LAND);
  assert.ok(bands.length >= 2 && bands.every((b) => b.repeat.length === 1 && b.repeat[0] === 0));
  assert.deepStrictEqual(bands.flatMap((b) => b.parts.flatMap((p) => p.cols)), headers.map((_, i) => i).slice(1), "kolejność i komplet kolumn");
  assert.match(labelsOf(grid, bands)[0], /^Kolumny 2–\d+$/);
  assert.deepStrictEqual(plain(L.blockRows(grid, bands, true).at(-1)), [0]);
  // Gigantyczna 1. kolumna nie jest powtarzana, a słowa łamie tylko kolumna szersza niż kartka.
  const wide = (c) => (c < 0 ? { min: 40, comfy: 40, pref: 40 } : c === 0 ? { min: 500, comfy: 500, pref: 500 } : c === 5 ? { min: 1500, comfy: 1500, pref: 1500 } : { min: 90, comfy: 90, pref: 90 });
  const big = L.planBands(grid, wide, LAND);
  assert.ok(big.every((b) => b.repeat[0] === L.ROW_NO));
  assert.deepStrictEqual(plain(big.flatMap((b) => b.tight)), [5]);
  assert.ok(big.every((b) => b.widths.reduce((a, x) => a + x, 0) <= LAND + 0.01));
}

// ── 4. Wąska tabela: jedno pasmo na całą szerokość ──────────────────────────
{
  const headers = ["Nr", "Klient", "Miasto", "Kwota", "Data"];
  const grid = makeGrid({ headers, rows: [["1", "Jan Nowak", "Łódź", "10", "2026-01-01"]] });
  assert.strictEqual(grid.groups, null);
  const bands = L.planBands(grid, widths(grid), PORT);
  assert.strictEqual(bands.length, 1);
  assert.ok(Math.abs(bands[0].widths.reduce((a, x) => a + x, 0) - PORT) < 0.01);
}

// ── 5. Kartki: cięcie wierszy i kolejność „w dół, potem w prawo” ────────────
{
  assert.deepStrictEqual(plain(L.pageChunks([10, 10, 10, 10, 10], 20, 30)), [[0, 2], [2, 5]]);
  assert.deepStrictEqual(plain(L.pageChunks([10, 10], 5, 30)), [[0, 0], [0, 2]], "na 1. stronie nie mieści się nic");
  assert.deepStrictEqual(plain(L.pageChunks([10, 99, 10], 20, 30)), [[0, 1], [1, 2], [2, 3]], "wiersz wyższy niż kartka stoi sam");
  assert.deepStrictEqual(plain(L.pageChunks([99], 20, 30)), [[0, 0], [0, 1]]);
  const headers = ["Nr", "A", "B", "C"];
  const grid = makeGrid({ headers, rows: [["1", "x", "", ""], ["2", "", "", ""], ["3", "", "", ""], ["4", "x", "", "#ARG!"]] });
  const band = (cols) => ({ repeat: [0], parts: [{ label: "", cols }] });
  const bands = [band([1]), band([2]), band([3])];
  const order = (skip) => { const r = L.splitPages(grid, bands, [[0, 0], [0, 2], [2, 4]], skip); return [plain(r.pages.map((x) => [x.band, x.from])), r.skipped]; };
  assert.deepStrictEqual(order(true), [[[0, 0], [0, 2], [2, 2]], 3], "puste kartki dalszych pasm znikają, pierwsze pasmo i błąd formuły zostają");
  assert.deepStrictEqual(order(false), [[[0, 0], [0, 2], [1, 0], [1, 2], [2, 0], [2, 2]], 0]);
}
console.log("✅ report-layout: OK");

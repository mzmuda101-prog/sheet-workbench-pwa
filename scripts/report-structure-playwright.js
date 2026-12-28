// report-structure-playwright.js — Raport, panel „Podsumowanie miesięczne” i wydruk na całym stałym zestawie tabel (scripts/fixtures).
// Każda tabela: liczby przed odpowiedzią na pytanie o układ i po obu szybkich odpowiedziach. Oczekiwane wyniki liczy ten plik
// z surowych wierszy i z opisu tabeli w zestawie („od C F” = pole i jego kolumny), bez kodu aplikacji:
//   • każda kolumna z liczbami jest policzona dokładnie raz, sama albo razem ze swoim polem z innych grup,
//   • miesiące w Raporcie, w panelu i na kartce są takie same i pochodzą z tych samych kolumn,
//   • kwota idzie do osoby z tej samej grupy, a „od” ma „do” ze swojej grupy,
//   • przed odpowiedzią nic nie jest łączone.
// ENGINE=webkit, MOBILE=1 (390 px), PDF=1 (tekst prawdziwego wydruku, tylko Chromium i pdftotext), ONLY=fragment nagłówków.
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const { readWant, answered } = require("./report-structure-answers.js");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const PDF = process.env.PDF === "1";
const PAGES = Number(process.env.PAGES || 4);

const saved = fs.readFileSync(path.join(__dirname, "fixtures", "table-structure.jsonl"), "utf8").split("\n").filter(Boolean).map((l) => JSON.parse(l));
const iso = (d) => `@${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const tables = [...saved, ...require("./fixtures/table-structure-new.js").map((x) => ({ ...x, rows: x.rows.map((r) => r.map((v) => (v instanceof Date ? iso(v) : v))) }))]
  .filter((x) => !process.env.ONLY || x.head.join("|").includes(process.env.ONLY));

const day = (v) => (typeof v === "string" && /^@\d{4}-\d\d-\d\d$/.test(v) ? v.slice(1) : null);
const NAMES = ["sty jan", "lut feb", "mar mar", "kwi apr", "maj may", "cze jun", "lip jul", "sie aug", "wrz sep", "paź oct", "lis nov", "gru dec"];
/** Miesiąc z komórki: prawdziwa data, goły numer Excela w kolumnie dat albo tekst z dniem, miesiącem i rokiem. */
function month(v) {
  if (day(v)) return v.slice(1, 8);
  if (typeof v === "number") return v > 20000 && v < 60000 ? new Date(Date.UTC(1899, 11, 30 + v)).toISOString().slice(0, 7) : null;
  const text = String(v ?? "").toLowerCase();
  const word = /^(\d{1,2})[ -](\p{L}{3,})\.?[ -](\d{4}|\d\d)$/u.exec(text);
  const iso = /^(\d{4})-(\d\d)-(\d\d)$/.exec(text);
  const [d, mo, y] = iso ? [iso[3], iso[2], iso[1]] : word ? [word[1], NAMES.findIndex((n) => n.includes(word[2].slice(0, 3))) + 1, word[3]]
    : (/^(\d{1,2})[./-](\d{1,2})[./-](\d{4}|\d\d)$/.exec(text) || []).slice(1);
  return Number(mo) >= 1 && Number(mo) <= 12 && Number(d) <= 31 ? `${String(y).length === 2 ? `20${y}` : y}-${String(mo).padStart(2, "0")}` : null;
}
// Raport od dawna łączy zapisy różniące się wielkością liter i znakami („A” i „A+”), więc tu też.
const key = (v) => String(v).toLowerCase().replace(/[^\p{L}\d]/gu, "");
const sorted = (o) => JSON.stringify(Object.entries(o).filter(([, n]) => n).sort());
const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

let failed = 0;
const seen = { tables: 0, asked: 0, measures: 0, months: 0, people: 0, pairs: 0, pdf: 0 };
function fail(x, state, what, got) {
  failed += 1;
  if (failed <= 60) console.log(`✗ [${x.set}] ${x.name} (${state}): ${what} — ${JSON.stringify(got).slice(0, 300)}\n    ${x.head.join(" | ").slice(0, 260)}\n    ${x.want.slice(0, 160)}`);
}

/** Sprawdzenie jednego stanu. fields = pola, które wolno łączyć (null = dowolne spójne z odpowiedzią). */
function verify(x, state, got, fields, w) {
  const num = (r, c) => (typeof r[c] === "number" ? r[c] : 0);
  const real = (list) => list.filter((c) => c >= 0);
  const fieldOf = (c) => fields.find((f) => f.includes(c)) || null;
  const groupOf = (c) => (fieldOf(c) ? fieldOf(c).indexOf(c) : -1);
  // Seria z numerem poza grupami („Kw1_Kwota, Kw2_Kwota”) sumuje się jak dotąd i mówi o tym w nazwie „(N kol.)”.
  const asked = new Set(got.pending);
  const used = new Map();
  got.measures.forEach((m) => {
    seen.measures += 1;
    m.members.forEach((c) => used.set(c, (used.get(c) || 0) + 1));
    const sum = m.members.reduce((s, c) => s + x.rows.reduce((a, r) => a + num(r, c), 0), 0);
    if (Math.abs(sum - m.sum) > 0.005) fail(x, state, `suma „${m.name}”`, [m.sum, sum]);
    if (m.members.length < 2) return;
    const field = fieldOf(m.members[0]);
    if (field ? !m.members.every((c) => field.includes(c)) : m.members.some((c) => fieldOf(c) || asked.has(c))) fail(x, state, `„${m.name}” łączy obce kolumny`, m.members);
    if (!m.name.includes(`(${m.members.length} kol.)`)) fail(x, state, "nazwa nie mówi, ile kolumn", m.name);
  });
  fields.forEach((f) => {
    const cols = real(f).filter((c) => got.numeric.includes(c));
    if (cols.length > 1 && !got.measures.some((m) => cols.every((c) => m.members.includes(c)))) fail(x, state, "pole z grup policzone osobno", cols);
  });
  used.forEach((n, c) => { if (n > 1) fail(x, state, "kolumna policzona dwa razy", c); });
  x.head.forEach((h, c) => {
    const nums = x.rows.map((r) => r[c]).filter((v) => typeof v === "number");
    const filled = x.rows.filter((r) => r[c] !== null && r[c] !== undefined && r[c] !== "").length;
    if (!nums.length || nums.length < filled || used.has(c)) return;
    // Numery porządkowe, lata, kody i telefony to nie miary; gołe numery Excela w kolumnie dat to daty.
    const run = new Set(nums).size === nums.length && Math.max(...nums) - Math.min(...nums) + 1 === nums.length;
    if (!run && !got.dates.includes(c) && !got.skipped.includes(c)) fail(x, state, `kolumna „${h}” pominięta bez słowa`, nums.slice(0, 4));
  });
  if (got.hidden && !got.numbersNote.includes(String(got.measures.length))) fail(x, state, "kartka nie mówi, że są dalsze kolumny z liczbami", [got.hidden, got.numbersNote]);
  got.pageNumbers.forEach(([name, sum], i) => { if (!got.measures[i] || name !== got.measures[i].name || sum !== got.measures[i].shown) fail(x, state, "liczba na kartce", [name, sum, got.measures[i]]); });

  // Miesiące: Raport = panel = kartka = proste zliczenie z tych samych kolumn, a kolumny to całe pole.
  const cols = got.monthCols;
  if (cols.length) {
    seen.months += 1;
    const want = {};
    x.rows.forEach((r) => cols.forEach((c) => { const m = month(r[c]); if (m) want[m] = (want[m] || 0) + 1; }));
    if (sorted(got.months) !== sorted(want)) fail(x, state, "miesiące Raportu", [got.months, want, cols]);
    const field = fieldOf(cols[0]);
    if (field ? !cols.every((c) => field.includes(c)) || real(field).some((c) => !cols.includes(c) && x.rows.some((r) => month(r[c]))) : cols.length > 1) fail(x, state, "oś czasu z obcych kolumn", [cols, field]);
  }
  if (!same(cols.slice().sort((a, b) => a - b), got.panelCols.slice().sort((a, b) => a - b))) fail(x, state, "panel liczy inne kolumny niż Raport", [cols, got.panelCols]);
  Object.entries(got.panel).forEach(([m, n]) => { if (n !== (got.months[m] || 0)) fail(x, state, `panel, ${m}`, [n, got.months[m]]); });
  if (Object.keys(got.months).length > 1 && !got.pageMonths.every(([m, n]) => n === (got.months[m] || 0))) fail(x, state, "miesiące na kartce", [got.pageMonths, got.months]);

  // Osoba i kwota z tej samej grupy.
  if (got.byGroup) {
    const { cat, members, sums } = got.byGroup;
    const want = {};
    x.rows.forEach((r) => members.forEach((c) => {
      if (typeof r[c] !== "number") return;
      const near = fieldOf(cat) && fieldOf(c) ? fieldOf(cat)[groupOf(c)] : cat;
      const who = key((near >= 0 && r[near]) || "(puste)");
      want[who] = (want[who] || 0) + r[c];
    }));
    const low = {};
    Object.entries(sums).forEach(([k, v]) => { low[key(k)] = v; });
    const r2 = (o) => sorted(Object.fromEntries(Object.entries(o).map(([k, v]) => [k, Math.round(v * 100) / 100])));
    seen.people += 1;
    if (r2(low) !== r2(want)) fail(x, state, "suma na osobę", [low, want, cat, members]);
  }
  got.pairs.forEach(([s, e]) => {
    if (e < 0) return;
    seen.pairs += 1;
    if (fieldOf(s) && fieldOf(e) && groupOf(s) !== groupOf(e)) fail(x, state, "od i do z różnych grup", [s, e]);
    if (asked.has(s) || asked.has(e)) fail(x, state, "czas trwania przed odpowiedzią", [s, e]);
  });
}

/** Wykonuje się w stronie: otwiera Raport i panel, zwraca liczby z danych i z ekranu. */
function readPage() {
  const panel = /** @type {any} */ (document.getElementById("panel-monthly-summary"));
  panel.open = true;
  monthlySummaryState = { ...monthlySummaryState, metric: "occurrences", months: 36, anchor: "data", split: true, gap: true };
  forcingAnalysisRender = true;
  try { renderMonthlySummary(); } finally { forcingAnalysisRender = false; }
  const inPanel = {};
  document.querySelectorAll("#monthlySummary .monthly-row").forEach((r) => {
    const [abbr, y] = r.querySelector(".monthly-label").textContent.split(" ");
    inPanel[`${y}-${String(MONTH_ABBR.pl.indexOf(abbr) + 1).padStart(2, "0")}`] = Number(r.querySelector(".monthly-value").textContent.replace(/\s/g, ""));
  });
  const R = window.__report;
  if (!R.isOpen()) R.open();
  if (R.prefs().preset !== "detailed") R.setPreset("detailed");
  const d = R.data();
  const names = Array.from({ length: 12 }, (_, i) => new Date(2026, i, 1).toLocaleDateString("pl-PL", { month: "long" }));
  const all = rpNumericCols(d.cols);
  const s = swbStructure();
  const byGroup = d.aggs.find((a) => a.type === "byGroup");
  const measures = all.map((m) => ({ name: m.col.name, sum: m.sum, shown: rpVal(m.col, m.sum), members: m.col.isFamily ? m.col.members.map((c) => c.c) : [m.col.c] }));
  return {
    measures,
    numeric: d.cols.filter((c) => c.kind === "num" && measures.some((m) => m.members.includes(c.c))).map((c) => c.c),
    skipped: d.cols.filter((c) => c.nonEmpty && (rpNotAMeasure(c) || RP_ID_RE.test(c.name))).map((c) => c.c),
    dates: [...s.dates],
    pending: [...s.pending],
    question: s.question ? s.question.kind : "",
    bar: !!document.querySelector("#rpStructBar:not(.hidden)"),
    hidden: all.length > d.numericCols.length,
    numbersNote: document.querySelector('#rpPage [data-section="numbers"] .rp-note')?.textContent || "",
    pageNumbers: Array.from(document.querySelectorAll('#rpPage [data-section="numbers"] tbody tr')).map((tr) => [tr.children[0].textContent, tr.children[2].textContent]),
    pageMonths: Array.from(document.querySelectorAll('#rpPage [data-section="months"] .rp-bar-row')).filter((r) => r.querySelector(".rp-bar-label")).map((r) => {
      const [name, y] = r.querySelector(".rp-bar-label").textContent.split(" ");
      return [`${y}-${String(names.indexOf(name) + 1).padStart(2, "0")}`, Number(r.querySelector(".rp-bar-value").textContent.split("·")[0].replace(/\s/g, ""))];
    }),
    months: d.date ? Object.fromEntries(d.date.months) : {},
    monthCols: d.date ? d.date.cols.map((c) => c.c) : [],
    serial: !!d.date && d.date.cols.some((c) => c.serial),
    panel: inPanel,
    panelCols: Object.keys(inPanel).length ? monthlySummaryState.dateCols.filter((c) => baseRows.some((r) => swbDateIn(r, c))) : [],
    byGroup: byGroup && { cat: d.category.col.c, members: d.numeric.col.isFamily ? d.numeric.col.members.map((c) => c.c) : [d.numeric.col.c], sums: Object.fromEntries(byGroup.entries.map((e) => [e.label, e.sum])) },
    pairs: [...d.roles.groups.map((g) => [g.start.c, g.end ? g.end.c : -1])],
    layoutLine: document.getElementById("rpStructLine")?.textContent || "",
  };
}

let fileNo = 0;
async function load(page, x) {
  const file = `uklad-${++fileNo}.xlsx`;
  await page.evaluate(({ x, file }) => {
    if (window.__report.isOpen()) window.__report.close();
    const top = x.labels && x.labels.some(Boolean) ? [x.labels.map((l, c) => (l && l !== x.labels[c - 1] ? l : null))] : [];
    const cell = (v) => (typeof v === "string" && /^@\d{4}-/.test(v) ? new Date(`${v.slice(1)}T00:00`) : v);
    const ws = XLSX.utils.aoa_to_sheet([...top, x.head, ...x.rows.map((r) => r.map(cell))], { cellDates: true, dateNF: "d mmm yy" });
    if (top.length) {
      ws["!merges"] = [];
      x.labels.forEach((l, c) => {
        if (!l || l === x.labels[c - 1]) return;
        let e = c;
        while (x.labels[e + 1] === l) e++;
        if (e > c) ws["!merges"].push({ s: { r: 0, c }, e: { r: 0, c: e } });
      });
    }
    workbook = { SheetNames: ["Arkusz1"], Sheets: { Arkusz1: ws }, Props: {} };
    currentFileName = file;
    sheetSelect.replaceChildren(new Option("Arkusz1", "Arkusz1"));
    /** @type {any} */ (document.getElementById("autoHeaderRow")).checked = false;
    /** @type {any} */ (document.getElementById("headerRow")).value = top.length ? "2" : "1";
    window.__loaded = baseRows;
    monthlySummaryState = { dateCols: null, metric: "occurrences", measureCols: null, months: 36, anchor: "data", split: true, gap: true };
    document.getElementById("loadBtn").click();
  }, { x, file });
  await page.waitForFunction(({ file }) => baseRows !== window.__loaded && currentFileName === file && baseRows.length > 0 && currentDisplayModel?.rows[0]?.values === baseRows[0].values, { file });
}

async function pdfText(page) {
  const file = path.join(process.env.TMPDIR || "/tmp", `swb-uklad-${process.pid}-${++fileNo}.pdf`);
  await page.evaluate(() => { document.body.classList.add("rp-printing"); });
  await page.pdf({ path: file, preferCSSPageSize: true });
  await page.evaluate(() => { document.body.classList.remove("rp-printing"); });
  const text = execFileSync("pdftotext", ["-layout", file, "-"], { encoding: "utf8" });
  fs.unlinkSync(file);
  return text.replace(/[\s\u00a0\u202f]+/g, " ");
}

(async () => {
  const browser = await (process.env.ENGINE === "webkit" ? webkit : chromium).launch();
  const errors = [];
  const queue = tables.slice();
  await Promise.all(Array.from({ length: Math.min(PAGES, tables.length) }, async () => {
    // Osobny kontekst na stronę: odpowiedzi jednej tabeli nie mają wpływu na drugą nawet przy tych samych nagłówkach.
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 900 } });
    await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => ensureXlsxLibs(false));
    await page.waitForFunction(() => typeof buildRows === "function" && window.__report);
    for (let x = queue.shift(); x; x = queue.shift()) {
      seen.tables += 1;
      const w = readWant(x.want);
      await load(page, x);
      const state = w.asks.length ? "przed odpowiedzią" : "bez pytania";
      const got = await page.evaluate(readPage);
      if (got.question !== (w.asks[0]?.kind || "")) fail(x, state, "pytanie inne niż w zestawie", got.question);
      if (got.bar !== w.asks.length > 0) fail(x, state, "pasek z pytaniem", got.bar);
      verify(x, state, got, w.fields, w);
      if (PDF) {
        const text = await pdfText(page);
        seen.pdf += 1;
        const missing = got.pageNumbers.map(([, sum]) => sum.replace(/[\s\u00a0\u202f]+/g, " ")).filter((v) => !text.includes(v));
        if (missing.length) fail(x, state, "liczby nie ma w PDF", missing);
        if (text.includes("Zmień") || (w.asks.length && !text.includes("Kolumny policzone osobno"))) fail(x, state, "PDF: pasek albo brak zdania", text.slice(0, 200));
      }
      if (!w.asks.length) continue;
      seen.asked += 1;
      for (const k of [0, 1]) {
        if (!got.bar) break; // brak paska już zgłoszony wyżej
        await page.evaluate((k) => /** @type {any} */ (document.querySelectorAll("#rpStructBar [data-answer]")[k]).click(), k);
        const after = await page.evaluate(readPage);
        const label = `po odpowiedzi ${k + 1}`;
        if (after.question || after.bar || after.pending.length) fail(x, label, "pytanie wraca", after.question);
        verify(x, label, after, answered(x, w, k), w);
        await page.evaluate(() => swbSaveStructure(null));
      }
    }
    await context.close();
  }));
  if (errors.length) { failed += 1; console.log("✗ błędy w konsoli", errors.slice(0, 5)); }
  await browser.close();
  console.log(JSON.stringify(seen));
  console.log(failed ? `✗ report-structure: ${failed} błędów` : "report-structure: OK");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("✗", e); process.exit(1); });

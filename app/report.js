// @ts-check
// report.js — Raport do druku / PDF (krok 1: wersja KRÓTKA, jedna strona A4).
//
// Po co: eksport „Drukuj / PDF" drukuje samą tabelę. Raport odpowiada na pytanie
// „co jest w tych danych?" — kafelki z liczbami, kilka wniosków zdaniami i jeden
// wykres — na jednej kartce, do przeczytania albo wpięcia do segregatora.
//
// Zasady:
//  • Źródło = BIEŻĄCY widok (viewRows: filtry, szukanie), jak w eksporcie i spisywaniu.
//    Pierwsza rzecz na kartce to „jaki to wycinek” — wydruk bez informacji o filtrze
//    łatwo wziąć za pełne dane.
//  • Wnioski liczone lokalnie z prostych reguł, bez AI — plik nie opuszcza urządzenia.
//    Reguła, która nie ma podstaw w danych (za mało wierszy, brak kolumny), milczy.
//    Lepiej 2 prawdziwe zdania niż 6 naciąganych.
//  • Kolumny rozpoznajemy po WARTOŚCIACH (liczby / daty / kategorie); nazwa nagłówka
//    tylko podbija wybór („Status”, „Kwota”), nigdy go nie wymusza.
//  • Podgląd na ekranie = to, co wyjdzie z drukarki: ta sama kartka 210 mm, tylko
//    przeskalowana. PDF robi systemowy dialog druku („Zapisz jako PDF”).
//  • Wygląd (styl, kolor, wielkość tekstu) zapamiętany dla wszystkich plików.

const RP_PREFS_KEY = "swb-report-prefs";
const RP_STYLES = ["modern", "classic", "ink"];
const RP_ACCENTS = {
  green: "#2f6f5c",
  blue: "#2b5d9b",
  violet: "#6a4c93",
  orange: "#b5602a",
  graphite: "#3d4145",
};
const RP_SIZES = ["normal", "large"];
const RP_MAX_FINDINGS = 6;        // w wersji krótkiej — ma się zmieścić na jednej kartce
const RP_MAX_NUM_COLS = 8;
const RP_MAX_OTHER_CATS = 3;
const RP_WIDE_COLS = 8;           // więcej kolumn = szeroka tabela: układ do wyboru zamiast ucinania
const RP_MAX_DATA_ROWS = 500;
const RP_MAX_MONTHS = 18;         // tyle miesięcy z danymi…
const RP_MAX_MONTH_ROWS = { normal: 24, large: 20 }; // …i najwyżej tyle wierszy razem z pustymi: tyle mieści poziome A4 (szerokie marginesy: o 3 mniej)
const RP_MAX_ZERO_MONTHS = 6;     // dłuższa przerwa to jeden wiersz „N miesięcy bez danych”

// Sekcje raportu w stałej kolejności. „Zakres” (jaki to wycinek danych) NIE jest na
// liście — jest zawsze, bo wydruk bez niego łatwo wziąć za pełne dane.
// `has` = czy sekcja ma w tym arkuszu z czego powstać; bez tego pusty rozdział.
const RP_SECTIONS = [
  { id: "summary", label: "rpSecSummary" },
  { id: "tiles", label: "rpSecTiles" },
  { id: "findings", label: "rpSecFindings" },
  { id: "state", label: "rpSecState", has: (d) => !!d.state },
  { id: "compare", label: "rpSecCompare", has: (d) => !!d.compare },
  { id: "periods", label: "rpSecPeriods", has: (d) => !!d.periods },
  { id: "chart", label: "rpSecChart", has: (d) => !!d.category },
  { id: "aggAuto", label: "rpSecAggAuto", has: (d) => !!(d.aggs && d.aggs.length) },
  { id: "months", label: "rpSecMonths", has: (d) => !!(d.date && d.date.months.size >= 2) },
  { id: "numbers", label: "rpSecNumbers", has: (d) => d.numericCols.length > 0 },
  { id: "categories", label: "rpSecCategories", has: (d) => d.otherCategories.length > 0 },
  { id: "aggPanel", label: "rpSecAggPanel", has: (d) => !!d.aggPanel },
  { id: "columns", label: "rpSecColumns" },
  { id: "data", label: "rpSecData" },
];
const RP_PRESETS = {
  short: ["summary", "tiles", "findings", "chart"],
  normal: ["summary", "tiles", "findings", "chart", "aggAuto", "months", "numbers", "categories"],
  // Sekcje kątów (Stan teraz / Porównanie) dokłada wybór kąta albo ręczne zaznaczenie — długość raportu ich nie włącza.
  detailed: RP_SECTIONS.map((sec) => sec.id).filter((id) => id !== "state" && id !== "compare" && id !== "periods"),
};
const RP_MAX_BARS = 6;
// A4 w obu orientacjach. Pozioma przydaje się przy szerokich tabelach (tryb „tabela” z Eksportu).
const RP_ORIENTS = ["auto", "portrait", "landscape"];
const RP_TABLE_MODE_MAX_ROWS = 3000; // wydruk tabeli: więcej = setki stron; pełne dane daje CSV/Excel
let rpMode = "report";       // "report" | "table" (druk tabeli z okna Eksport)
let rpTableSpec = null;      // { model, cols } w trybie tabeli
let rpTableOrient = "auto";  // orientacja w trybie tabeli (na tę sesję, nie zmienia ustawień raportu)
let rpTableLayout = "split";  // układ szerokiej tabeli w trybie tabeli (też na jedno otwarcie)
let rpPageCount = 1;
let rpBusy = false;
let rpRenderNo = 0;          // rośnie przy każdej przebudowie i zamknięciu podglądu
// Wybór użytkownika („auto” też) i orientacja, która z niego wychodzi.
function rpOrientChoice() {
  return rpMode === "table" ? rpTableOrient : rpPrefs.orient;
}
function rpOrient() {
  const choice = rpOrientChoice();
  return choice === "auto" ? rpAutoOrient() : choice;
}
// Auto: szeroka tabela poziomo, reszta (także wąski układ „jako wiersz”) pionowo.
function rpAutoOrient() {
  const narrow = rpMode === "table" ? 6 : RP_WIDE_COLS;
  if (!rpGrid || (rpGrid.names.length <= narrow && rpGridFits(rpGrid, "portrait"))) return "portrait";
  const asRows = rpMode === "table" ? rpTableLayout === "rows" : rpPrefs.layout !== "blocks";
  if (rpGrid.repeating && asRows) return rpGridFits(rpLongGrid(), "portrait") ? "portrait" : "landscape";
  return "landscape";
}
function rpPageMm() {
  return rpOrient() === "landscape" ? { w: 297, h: 210 } : { w: 210, h: 297 };
}
// Bezpieczny margines druku (góra/dół KAŻDEJ strony) = @page z rpSetPrintPage. Słabsze drukarki
// nie drukują 5–6 mm od krawędzi; 15 mm to zapas z nawiązką. Boki = padding kartki (15 mm).
// Marginesy jak w Wordzie — do wyboru. v = góra/dół KAŻDEJ strony (@page), h = boki
// (padding kartki). Nawet „wąskie” (12,7 mm, jak w Wordzie) są ponad 2× szersze niż martwa
// strefa słabszej drukarki (5–6 mm), więc nic nie zostanie ucięte.
const RP_MARGINS = {
  narrow: { v: 12.7, h: 12.7 },
  normal: { v: 20, h: 20 },
  wide: { v: 25.4, h: 32 },
};
function rpMargin() {
  return RP_MARGINS[rpPrefs.margin] || RP_MARGINS.normal;
}
const RP_SHEET_GAP_MM = 8;      // szara przerwa między kartkami w podglądzie

// Podpowiedzi z nazw nagłówków (PL + EN). Tylko podbijają wynik — kolumna i tak musi
// mieć odpowiednie wartości.
// Dwa poziomy: „stan sprawy” (status, etap) mówi o danych więcej niż „gdzie/jaki” (miasto, typ),
// więc przy dwóch kandydatach głównym wykresem zostaje status.
const RP_CAT_STRONG_RE = /status|stan\b|etap|faza|priorytet|state|stage|priority/i;
const RP_CAT_RE = /typ|rodzaj|kategor|grupa|dział|dzial|miasto|region|oddział|type|category|group|city|branch/i;
const RP_NUM_RE = /kwot|cen|wart|sum|koszt|brutto|netto|ilo|liczb|godz|czas|dni|waga|wynik|amount|price|value|cost|total|qty|quantity|hours|days|score/i;
const RP_ID_RE = /^\s*(nr|lp|l\.\s*p|id|numer|no|#)(\b|\.|$)/i;

const reportBtn = document.getElementById("reportBtn");
const rpOverlayEl = document.getElementById("reportOverlay");
const rpStageEl = document.getElementById("rpStage");
const rpWrapEl = document.getElementById("rpSheetWrap");
const rpPageEl = document.getElementById("rpPage");
const rpStyleEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("rpStyle"));
const rpMarginEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("rpMargin"));
const rpOrientEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("rpOrient"));
const rpLayoutEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("rpLayout"));
const rpLayoutFieldEl = document.getElementById("rpLayoutField");
const rpSkipEmptyEl = /** @type {HTMLInputElement | null} */ (document.getElementById("rpSkipEmpty"));
const rpSkipFieldEl = document.getElementById("rpSkipField");
const rpPdfBtn = document.getElementById("rpPdfBtn");
const rpAccentsEl = document.getElementById("rpAccents");
const rpSizeBtn = document.getElementById("rpSizeBtn");
const rpPrintBtn = document.getElementById("rpPrintBtn");
const rpCloseBtn = document.getElementById("rpCloseBtn");
const rpFitNoteEl = document.getElementById("rpFitNote");
const rpContentBtn = document.getElementById("rpContentBtn");
const rpContentPanelEl = document.getElementById("rpContentPanel");
const rpPresetsEl = document.getElementById("rpPresets");
const rpSectionListEl = document.getElementById("rpSectionList");

let rpIsOpen = false;
let rpReturnFocusEl = null;
/** @type {Record<string, any> | null} */
let rpData = null;
let rpSecret = false; // podgląd zrobiony z pliku z hasłem; zostaje otwarty także po wczytaniu innego pliku
let rpTitle = "";
let rpPrefs = { style: "modern", accent: "green", size: "normal", margin: "normal", orient: "auto", layout: "rows", skipEmpty: true, preset: "short", angle: "overview", sections: RP_PRESETS.short.slice() };
let rpDocTitleBefore = "";

// ── Ustawienia wyglądu ──────────────────────────────────────────────────────

function rpLoadPrefs() {
  try {
    const p = JSON.parse(localStorage.getItem(RP_PREFS_KEY) || "{}");
    rpPrefs = {
      style: RP_STYLES.includes(p.style) ? p.style : "modern",
      accent: RP_ACCENTS[p.accent] ? p.accent : "green",
      size: RP_SIZES.includes(p.size) ? p.size : "normal",
      margin: RP_MARGINS[p.margin] ? p.margin : "normal",
      orient: RP_ORIENTS.includes(p.orient) ? p.orient : "auto",
      layout: ["rows", "blocks", "short"].includes(p.layout) ? p.layout : "rows",
      skipEmpty: p.skipEmpty !== false,
      preset: RP_PRESETS[p.preset] || p.preset === "custom" ? p.preset : "short",
      angle: ["overview", "state", "compare", "periods"].includes(p.angle) ? p.angle : "overview",
      sections: Array.isArray(p.sections)
        ? p.sections.filter((id) => RP_SECTIONS.some((sec) => sec.id === id))
        : RP_PRESETS.short.slice(),
    };
  } catch { /* prywatne okno — zostają domyślne */ }
}

function rpSavePrefs() {
  try { localStorage.setItem(RP_PREFS_KEY, JSON.stringify(rpPrefs)); } catch { /* bez pamięci */ }
}

// ── Formatowanie ────────────────────────────────────────────────────────────

function rpLocale() {
  return (typeof I18N !== "undefined" && I18N[currentLang] && I18N[currentLang].locale) || "pl-PL";
}

function rpNum(n, digits = 2) {
  if (!Number.isFinite(n)) return "—";
  return SwbNumberFormat.round(n, digits).toLocaleString(rpLocale(), { maximumFractionDigits: digits });
}

// Odmiana polska: 2–4 strony, 5–21 stron, 22–24 strony… (EN ma tylko jedną formę „many”).
function rpPluralKey(base, n) {
  let form = "other";
  try { form = new Intl.PluralRules(rpLocale()).select(n); } catch { /* stare przeglądarki */ }
  return form === "few" ? `${base}Few` : base;
}

function rpPct(part, all) {
  return all ? Math.round((part / all) * 100) : 0;
}

function rpDate(d, withYear = true) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return "";
  return d.toLocaleDateString(rpLocale(), withYear
    ? { day: "numeric", month: "short", year: "numeric" }
    : { day: "numeric", month: "short" });
}

function rpMonthLabel(key) {
  const [y, m] = key.split("-").map(Number);
  return new Date(y, m - 1, 1).toLocaleDateString(rpLocale(), { month: "long", year: "numeric" });
}

function rpColName(c) {
  return typeof exportColLabel === "function" ? exportColLabel(currentHeaders[c], c) : String(currentHeaders[c] ?? c + 1);
}

// ── Rozpoznanie kolumn po wartościach ───────────────────────────────────────
// Jeden przebieg po wierszach. Które kolumny to daty, mówi swbStructure (analysis.js), wspólne z panelem miesięcznym.
function rpProfileColumns(rows) {
  const structure = swbStructure();
  const kindOf = (c) => structure.answer?.k?.[c]; // rodzaj wybrany w oknie „Zmień” wygrywa z rozpoznanym
  const cols = currentHeaders.map((_, c) => /** @type {any} */ ({
    c,
    name: rpColName(c),
    nonEmpty: 0,
    nums: [],
    times: 0, // ile z nums to godziny (doby)
    all: [], // nums razem z liczbami wpisanymi jako tekst („12,50”); o tym, czy kolumna jest liczbowa, decydują zwykłe liczby
    dates: [],
    serial: structure.serial.has(c), // same gołe numery Excela: oś czasu tylko wtedy, gdy innej nie ma
    counts: new Map(),
    groups: new Map(),
  }));
  rows.forEach((row) => {
    cols.forEach((col) => {
      const shown = String(getDisplayValue(row, col.c) ?? "").trim();
      if (!shown) return;
      col.nonEmpty += 1;
      col.counts.set(shown, (col.counts.get(shown) || 0) + 1);
      // Warianty pisowni tej samej wartości („aktywny / Aktywny / AKTYWNY”, podwójna spacja)
      // liczymy RAZEM — tym samym kluczem co silnik agregacji (normalizeAnalysisKey), inaczej
      // kafelek mówiłby „aktywny 17%”, a zestawienie obok „AKTYWNY 48%”.
      const key = rpValueKey(shown);
      let g = col.groups.get(key);
      if (!g) { g = { n: 0, spell: new Map() }; col.groups.set(key, g); }
      g.n += 1;
      g.spell.set(shown, (g.spell.get(shown) || 0) + 1);
      const value = row.values ? row.values[col.c] : shown;
      const time = row.values ? swbTimeValue(row, col.c, value, shown) : null;
      const date = time == null && structure.dates.has(col.c) ? swbDateIn(row, col.c) : null;
      if (time != null) { col.nums.push(time); col.all.push(time); col.times += 1; }
      else if (date) col.dates.push(date);
      else if (typeof value === "number") { col.nums.push(value); col.all.push(value); }
      else if (/\d/.test(shown)) {
        const n = swbNumberIn(row, col.c);
        if (n != null) col.all.push(n);
      }
    });
  });
  cols.forEach((col) => {
    col.unique = col.counts.size;
    col.time = col.times > 0 && col.times === col.nums.length;
    col.uniqueGroups = col.groups.size;
    col.fill = rows.length ? col.nonEmpty / rows.length : 0;
    col.kind = !col.nonEmpty ? "empty"
      : structure.dates.has(col.c) ? "date"
        : kindOf(col.c) === "number" ? (col.all.length ? "num" : "text")
          : kindOf(col.c) !== "text" && col.nums.length / col.nonEmpty >= 0.8 ? "num" : "text";
  });
  // „Kwota 2” z kilkoma „brak” to dalej kwota, skoro „Kwota” nią jest: bez tego jej liczby znikałyby z sumy.
  const numeric = new Set(cols.filter((col) => col.kind === "num").flatMap((col) => swbSumCols(structure, col.c)));
  cols.forEach((col) => {
    if (col.kind === "text" && numeric.has(col.c) && col.all.length && kindOf(col.c) !== "text") col.kind = "num";
    if (col.kind === "num" && !col.time) col.nums = col.all;
  });
  return cols;
}

function rpHasDates(col) {
  return !!col && col.dates.length > 0;
}

function rpValueKey(shown) {
  const k = typeof normalizeAnalysisKey === "function" ? normalizeAnalysisKey(shown) : String(shown).toLowerCase().replace(/\s+/g, " ").trim();
  return k || shown;
}

// Grupy wariantów kolumny jako [[etykieta, liczba]] — etykieta = najczęstsza pisownia.
function rpGroupEntries(col) {
  return Array.from(col.groups.values())
    .map((g) => [Array.from(g.spell.entries()).sort((a, b) => b[1] - a[1])[0][0], g.n, g.spell.size > 1 ? Array.from(g.spell.keys()) : null])
    .sort((a, b) => b[1] - a[1]);
}

// Numer porządkowy (1, 2, 3…) to też liczby, ale ich suma nic nie mówi.
function rpLooksLikeCounter(col) {
  if (RP_ID_RE.test(col.name)) return true;
  // „Kwota”, „Ilość”… z wartościami po kolei (100, 101, 102) to nadal kwoty, nie numeracja.
  if (RP_NUM_RE.test(col.name)) return false;
  if (col.unique !== col.nonEmpty || col.nums.length < 3) return false;
  if (!col.nums.every((n) => Number.isInteger(n))) return false;
  const min = arrMin(col.nums);
  const max = arrMax(col.nums);
  return max - min + 1 === col.nums.length;
}

// Kolumny-kategorie (mało różnych wartości, zwykle wypełnione), najlepsza pierwsza.
function rpCategories(cols, rowCount) {
  if (rowCount < 3) return [];
  return cols
    .filter((col) => col.kind === "text" && col.fill >= 0.5
      && col.uniqueGroups >= 2 && col.uniqueGroups <= 12 && col.uniqueGroups <= col.nonEmpty * 0.6)
    .map((col) => {
      const grouped = rpGroupEntries(col);
      return {
        col,
        score: (RP_CAT_STRONG_RE.test(col.name) ? 10 : RP_CAT_RE.test(col.name) ? 5 : 0) + col.fill * 3 - col.uniqueGroups * 0.1,
        entries: grouped.map(([label, n]) => [label, n]),
        variants: grouped.filter((g) => g[2]).map(([label, n, spells]) => ({ label, n, spells })),
        total: col.nonEmpty,
      };
    })
    .sort((a, b) => b.score - a.score);
}

function rpMedian(sorted) {
  const n = sorted.length;
  if (!n) return NaN;
  return n % 2 ? sorted[(n - 1) / 2] : (sorted[n / 2 - 1] + sorted[n / 2]) / 2;
}

function rpNumStats(col) {
  const nums = col.nums.slice().sort((a, b) => a - b);
  const sum = nums.reduce((s, n) => s + n, 0);
  return {
    col,
    n: nums.length,
    sum,
    avg: sum / nums.length,
    min: nums[0],
    max: nums[nums.length - 1],
    median: rpMedian(nums),
  };
}

// Liczby, których suma nic nie znaczy: sumy kontrolne / hashe, rok (2022+2023+… = bzdura).
const RP_NOT_MEASURE_RE = /kontroln|checksum|hash|\bcrc\b|\bpesel\b|\bnip\b|\bregon\b|telefon|\bphone\b|kod poczt|zip/i;
const RP_YEAR_RE = /^(rok|year|lata)\b/i;
function rpNotAMeasure(col) {
  if (RP_NOT_MEASURE_RE.test(col.name) || RP_YEAR_RE.test(col.name) || (col.time && SWB_CLOCK_HEADER_RE.test(col.name.trim()))) return true;
  // Same liczby całkowite z zakresu lat i mało różnych wartości = rok, nie ilość.
  return col.nums.length >= 3 && col.unique <= 60 && col.nums.every((n) => Number.isInteger(n) && n >= 1900 && n <= 2100);
}

// Jedno pole z kilku grup („Długość, Długość2…”) i seria różniąca się tylko numerem („Kw1_Kwota, Kw2_Kwota”) to JEDNA miara:
// sumujemy wszystkie kolumny, zamiast brać pierwszą z brzegu. Przed odpowiedzią o układ kolumny zostają osobno.
function rpNumericFamilies(cols) {
  const { groups, series } = swbStructure();
  const fields = groups.length ? groups[0].map((_, f) => groups.map((g) => g[f])) : [];
  return [...fields, ...series]
    .map((list) => cols.filter((col) => list.includes(col.c)))
    .filter((members) => members.length >= 2)
    .map((members) => ({
      c: null,
      isFamily: true,
      members,
      name: t("rpFamilyName", { base: rpFieldName(members[0].c), n: members.length }),
      nums: members.flatMap((m) => m.nums),
      time: members.every((m) => m.time),
      fill: members.reduce((s2, m) => s2 + m.fill, 0) / members.length,
      unique: Infinity,
    }));
}

// Nazwa pola bez numeru grupy: „od2” → „od”, „Kw1_Kwota” → „Kwota”.
function rpFieldName(c) {
  const h = swbBareHeader(currentHeaders[c]);
  const base = parseRepeatedHeader(h)?.base || h;
  const middle = /^[A-Za-zĄąĆćĘęŁłŃńÓóŚśŹźŻż]{1,6}\d+[_\-. ]/.test(h.trim());
  return middle ? (base.split("_").slice(1).join("_") || base) : base;
}

// Miary liczbowe warte statystyk, najlepsza pierwsza: rodziny bloków + pojedyncze kolumny
// spoza rodzin. Bez numerów porządkowych, lat i sum kontrolnych.
function rpNumericCols(cols) {
  // Trzy kolejne długości (10, 11, 12) w ostatniej grupie to nie numeracja, skoro w innych grupach to zwykłe liczby. Także przed
  // odpowiedzią o układ i wtedy, gdy kolumna ma być liczona osobno: linia „Układ tabeli” ją wymienia, więc musi mieć swoją sumę.
  const { guess, answer } = swbStructure();
  const eligible = cols.filter((col) => {
    if (col.kind === "num" && answer?.k?.[col.c] === "number") return true; // tak ustawił człowiek
    if (col.kind !== "num" || rpNotAMeasure(col)) return false;
    const f = guess.map((g) => g.indexOf(col.c)).find((i) => i >= 0) ?? -1;
    return [...rpFieldCols(cols, col), ...cols.filter((x) => guess.some((g) => g[f] === x.c))].some((x) => x.kind === "num" && !rpLooksLikeCounter(x));
  });
  const families = rpNumericFamilies(eligible);
  const inFamily = new Set(families.flatMap((f) => f.members));
  return [...families, ...eligible.filter((col) => !inFamily.has(col))]
    .map((col) => ({ col, score: (RP_NUM_RE.test(col.name) ? 10 : 0) + (col.isFamily ? 3 : 0) + col.fill * 3 }))
    .sort((a, b) => b.score - a.score)
    .map(({ col }) => rpNumStats(col));
}

// Nazwa kilku kolumn tego samego pola: „od, od2, od3”, a przy wielu grupach „od, od2 … od8”.
function rpColNames(cols) {
  const names = cols.map((c) => c.name);
  return names.length > 4 ? `${names[0]}, ${names[1]} … ${names[names.length - 1]}` : names.join(", ");
}

// Kolumny tego samego pola ze wszystkich grup (jako kolumny z rpProfileColumns), także puste.
function rpFieldCols(cols, col) {
  return swbFieldCols(swbStructure(), col.c).map((c) => cols[c]).filter(Boolean);
}

// Oś czasu: dokładnie te kolumny i daty, które wybiera panel „Podsumowanie miesięczne”.
function rpPickDate(cols, rows) {
  const field = swbMonthDateCols({ headers: currentHeaders, rows, mode: "wide" }).picked.map((c) => cols[c]);
  const months = new Map();
  const seen = new Set();
  const inRows = new Set();
  let min = null;
  let max = null;
  let total = 0;
  swbEachMonthDate(rows, field.map((col) => col.c), (d, key, row, c) => {
    if (!min || d < min) min = d;
    if (!max || d > max) max = d;
    months.set(key, (months.get(key) || 0) + 1);
    total += 1;
    seen.add(c);
    inRows.add(row);
  });
  if (!total) return null;
  const used = field.filter((col) => seen.has(col.c));
  // Remis = wymieniamy wszystkie (do 3). Wybranie jednego z równych byłoby zmyśleniem.
  const peak = Math.max(...months.values());
  // Więcej niż 3 ex aequo = nie ma „najwięcej” — zdanie wtedy nie pada (pusta lista).
  const tied = Array.from(months.keys()).filter((k) => months.get(k) === peak).sort();
  const topMonths = tied.length <= 3 ? tied : [];
  return { cols: used, name: rpColNames(used), min, max, months, total, rows: inRows.size, topMonths, peak };
}

// Kolumna-identyfikator z powtórkami = możliwe duplikaty. Tylko gdy kolumna naprawdę
// wygląda na identyfikator (nazwa „Nr/ID” albo prawie same unikaty), inaczej każda
// powtarzająca się wartość byłaby „duplikatem”.
function rpPickDuplicates(cols) {
  for (const col of cols) {
    if (col.nonEmpty < 5 || col.unique === col.nonEmpty) continue;
    const idLike = RP_ID_RE.test(col.name) || (col.nonEmpty >= 10 && col.unique / col.nonEmpty >= 0.95);
    if (!idLike) continue;
    // Kwoty z groszami to nie identyfikatory — dwie równe kwoty to nie duplikat rekordu.
    if (col.kind === "num" && !RP_ID_RE.test(col.name) && col.nums.some((n) => !Number.isInteger(n))) continue;
    const dups = Array.from(col.counts.entries()).filter(([, n]) => n > 1);
    if (dups.length) return { col, dups };
  }
  return null;
}

// ── Zakres raportu ──────────────────────────────────────────────────────────
// Raport nie musi liczyć tego samego, co widać w tabeli. Zakres to jedno z:
//  • "view"  — jak w tabeli (domyślnie: filtry, szukanie, tryby auto, sortowanie),
//  • "all"   — cały arkusz (sortowanie z tabeli zostaje),
//  • "query" — zapytanie w składni szybkiego szukania z operatorami, np. Status:="W toku".
// Podpowiedzi to też zwykłe zapytania: po kliknięciu stoją w polu, więc nic nie dzieje się
// „po cichu”, a przy okazji widać składnię. Tabela zostaje nietknięta, dopóki użytkownik sam
// nie kliknie „Pokaż w tabeli”. Liczymy tym samym dopasowaniem co filtr tabeli
// (rowMatchesTextFilter), więc ten sam tekst daje te same wiersze tu i tam.

const RP_SCOPE_MAX_SUGGEST = 5;
const RP_SCOPE_MIN_ROWS = 3;       // podpowiedź na 1–2 wiersze to nie przegląd, tylko wyszukanie
const RP_SCOPE_FRESH_DAYS = 45;    // „ostatnie 30 dni” tylko, gdy w danych są świeże daty
const RP_QUERY_UNSAFE_RE = /&&|\|\||[{}"]/;
let rpScope = { kind: "view", q: "" };
const rpScopeBySheet = new Map();  // plik + arkusz → zakres (na tę sesję)
let rpSuggestCache = null;
let rpScopeCustomOpen = false;
let rpScopeMsg = "";
let rpScopeTimer = 0;

const rpScopeBarEl = document.getElementById("rpScopeBar");
const rpScopeChipsEl = document.getElementById("rpScopeChips");
const rpScopeRow2El = document.getElementById("rpScopeRow2");
const rpScopeQueryEl = /** @type {HTMLInputElement | null} */ (document.getElementById("rpScopeQuery"));
const rpScopeStatusEl = document.getElementById("rpScopeStatus");
const rpScopeApplyEl = document.getElementById("rpScopeApply");

function rpSheetId() {
  return [currentFileName || "", currentSheetName || "", currentHeaderRow || 0].join("\u001f");
}

function rpQueryRows(q) {
  const query = String(q || "").trim();
  if (!query || !Array.isArray(baseRows)) return [];
  const criteria = [{
    query: normalizeTermForMode(query, "contains"),
    mode: "contains",
    headers: currentHeaders,
    indexes: resolveIndexes(currentHeaders, new Set()),
    emptyMode: "all",
    negated: false,
    operatorsEnabled: true,
  }];
  try {
    return baseRows.filter((row) => rowMatchesTextFilter(row, criteria, false));
  } catch {
    return [];
  }
}

// Kolejność jak w tabeli (tabela danych w raporcie ma wyglądać znajomo).
function rpSortedLikeTable(rows) {
  if (typeof sortRowsForHeaders === "function") sortRowsForHeaders(rows, currentHeaders);
  return rows;
}

function rpScopeRows(scope = rpScope) {
  if (scope.kind === "all") return rpSortedLikeTable(baseRows.filter(swbRowHasData));
  if (scope.kind === "query") return rpSortedLikeTable(rpQueryRows(scope.q));
  return Array.isArray(viewRows) ? viewRows.filter(swbRowHasData) : [];
}

// Zakres jako „stan widoku” (kształt jak captureViewState) — do opisu na kartce, do porównania
// z tabelą i do „Pokaż w tabeli” (applyViewState).
function rpScopeViewState(scope = rpScope) {
  const table = typeof captureViewState === "function" ? captureViewState() : { v: 1, filter: null, sort: [] };
  if (scope.kind === "view") return table;
  const filter = scope.kind === "query"
    ? { f1: { q: scope.q, mode: "contains", neg: false, empty: "all", ops: true, cols: [], qcols: typeof vsQueryColumns === "function" ? vsQueryColumns(scope.q, true) : [] } }
    : null;
  return { v: 1, filter, sort: table.sort || [] };
}

function rpScopeDiffers() {
  if (rpScope.kind === "view" || typeof viewFilterKey !== "function") return false;
  return viewFilterKey(rpScopeViewState()) !== viewFilterKey(captureViewState());
}

// Nagłówek nadaje się do zapytania „Kolumna:…”, gdy jednoznacznie wskazuje JEDNĄ kolumnę
// i nie ma w nim znaków, które parser czyta jako operatory.
function rpQueryHeader(c) {
  const h = String(currentHeaders[c] ?? "").trim();
  if (!h || RP_QUERY_UNSAFE_RE.test(h) || /^[!@]/.test(h)) return "";
  const key = normalizeHeaderKey(h);
  return currentHeaders.filter((x) => normalizeHeaderKey(x) === key).length === 1 ? h : "";
}

function rpIsoDay(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

// Podpowiedzi zakresu — liczone z CAŁEGO arkusza (nie znikają po wybraniu jednej z nich).
// Każda musi dawać sensowny wycinek: co najmniej kilka wierszy i mniej niż wszystko.
function rpScopeSuggestions() {
  const total = Array.isArray(baseRows) ? baseRows.length : 0;
  const key = [rpSheetId(), typeof sheetDataStamp === "number" ? sheetDataStamp : 0, total, currentLang, JSON.stringify(swbReadStructure())].join("\u001f");
  if (rpSuggestCache && rpSuggestCache.key === key) return rpSuggestCache.list;
  const list = [];
  const add = (s) => {
    if (list.length >= RP_SCOPE_MAX_SUGGEST || list.some((x) => x.q === s.q)) return;
    const n = rpQueryRows(s.q).length;
    if (n < RP_SCOPE_MIN_ROWS || n >= total) return;
    list.push({ ...s, n });
  };
  if (total >= RP_SCOPE_MIN_ROWS * 2) {
    const cols = rpProfileColumns(baseRows);
    // 1) Stan sprawy (Status/Etap…) — a bez takiej kolumny najlepsza kategoria, o ile ma mało grup.
    const cats = rpCategories(cols, total);
    const cat = cats.find((c) => RP_CAT_STRONG_RE.test(c.col.name)) || (cats[0] && cats[0].col.uniqueGroups <= 6 ? cats[0] : null);
    const ch = cat ? rpQueryHeader(cat.col.c) : "";
    if (ch) {
      cat.entries.filter(([, n]) => n < total * 0.9).slice(0, 3).forEach(([label, n]) => {
        const v = String(label).trim();
        if (!v || RP_QUERY_UNSAFE_RE.test(v)) return;
        add({ kind: "cat", q: `${ch}:="${v}"`, label: v, why: t("rpScopeWhyCat", { col: ch, value: v, pct: rpPct(n, cat.total) }) });
      });
    }
    // 2) Czas: ostatnie 30 dni (tylko przy świeżych danych) i najnowszy miesiąc w danych.
    const dp = rpPickDate(cols, baseRows);
    const heads = dp ? dp.cols.map((col) => rpQueryHeader(col.c)) : [];
    const dh = heads.every(Boolean) && dp ? dp.name : "";
    // Wiersz pasuje, gdy data z KTÓREJKOLWIEK grupy jest w zakresie.
    const between = (from, to) => heads.map((h) => `${h}:>>=${rpIsoDay(from)} && ${h}:<<=${rpIsoDay(to)}`).join(" || ");
    if (dh) {
      const now = new Date();
      const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
      const from30 = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 30);
      const fresh = new Date(today.getFullYear(), today.getMonth(), today.getDate() - RP_SCOPE_FRESH_DAYS);
      if (dp.max >= fresh && dp.min < from30) {
        add({ kind: "date", q: between(from30, today), label: t("rpScopeLast30"), why: t("rpScopeWhyLast30", { col: dh }) });
      }
      if (dp.months.size >= 2) {
        const lastKey = Array.from(dp.months.keys()).sort().pop();
        const [y, m] = lastKey.split("-").map(Number);
        add({ kind: "date", q: between(new Date(y, m - 1, 1), new Date(y, m, 0)), label: rpMonthLabel(lastKey), why: t("rpScopeWhyMonth", { col: dh }) });
      }
    }
  }
  rpSuggestCache = { key, list };
  return list;
}

// Zmiana zakresu. Zapytanie bez wyników NIE zmienia raportu (pusta kartka nic nie mówi) —
// zostaje poprzedni zakres i komunikat przy polu.
function rpSetScope(scope) {
  let next = scope && scope.kind ? { kind: scope.kind, q: String(scope.q || "").trim() } : { kind: "view", q: "" };
  if (next.kind === "query" && !next.q) next = { kind: "view", q: "" };
  if (next.kind === "query") {
    if (/(^|[\s&|{!])@\S/.test(next.q)) {
      rpScopeMsg = t("rpScopeSmartOnly");
      rpRenderScopeBar();
      return false;
    }
    if (!rpQueryRows(next.q).length) {
      rpScopeMsg = t("rpScopeNoRows");
      rpRenderScopeBar();
      return false;
    }
  }
  // Zapamiętujemy ZAMIAR („jak w tabeli”), nawet gdy tabela chwilowo jest pusta i liczymy całość.
  rpScopeBySheet.set(rpSheetId(), next);
  rpScopeMsg = "";
  if (next.kind === "view" && !(Array.isArray(viewRows) && viewRows.length)) {
    next = { kind: "all", q: "" };
    rpScopeMsg = t("rpScopeViewEmpty");
  }
  rpScope = next;
  rpData = rpCollectAll();
  rpRender();
  return true;
}

function rpApplyScopeToTable() {
  if (rpScope.kind === "view" || typeof applyViewState !== "function") return;
  const res = applyViewState(rpScopeViewState());
  if (!res || !res.ok) {
    toast((res && res.problems ? res.problems.join(" ") : "") || t("rpScopeNoRows"), "warning");
    return;
  }
  rpScopeCustomOpen = false;
  rpSetScope({ kind: "view" });
  toast(t("rpScopeApplied", { rows: rpNum(res.shown, 0) }), "success");
}

/** @param {{ id: any, label: any, n?: any, why: any, active: any }} o */
function rpScopeChip({ id, label, n, why, active }) {
  const btn = rpEl("button", "rp-scope-chip");
  btn.type = "button";
  btn.dataset.scope = id;
  btn.setAttribute("aria-pressed", active ? "true" : "false");
  btn.append(rpEl("span", "rp-scope-chip-text", label));
  if (Number.isFinite(n)) btn.append(rpEl("span", "rp-scope-chip-n", rpNum(n, 0)));
  if (why) btn.setAttribute("data-hint", why);
  return btn;
}

function rpRenderScopeBar() {
  if (!rpScopeBarEl || !rpScopeChipsEl) return;
  const show = rpMode !== "table";
  rpScopeBarEl.classList.toggle("hidden", !show);
  if (!show) return;
  rpSetText("rpScopeBarLabel", t("rpScopeBarLabel"));
  const total = Array.isArray(baseRows) ? baseRows.length : 0;
  const tableFiltering = !!(typeof lastAppliedFilters !== "undefined" && lastAppliedFilters && lastAppliedFilters.filtering);
  const suggestions = rpScopeSuggestions();
  const isSuggestion = rpScope.kind === "query" && suggestions.some((s) => s.q === rpScope.q);
  const chips = [rpScopeChip({ id: "view", label: t("rpScopeView"), n: viewRows.length, why: t("rpScopeHintView"), active: rpScope.kind === "view" })];
  // Bez filtra w tabeli „cały arkusz” = „jak w tabeli” — drugi chip byłby tym samym.
  if (tableFiltering || rpScope.kind === "all") {
    chips.push(rpScopeChip({ id: "all", label: t("rpScopeWhole"), n: total, why: t("rpScopeHintWhole"), active: rpScope.kind === "all" }));
  }
  if (suggestions.length) {
    chips.push(rpEl("span", "rp-scope-sep", t("rpScopeSuggestSep")));
    suggestions.forEach((s) => chips.push(rpScopeChip({ id: `q:${s.q}`, label: s.label, n: s.n, why: `${s.why} ${t("rpScopeHintQuery", { q: s.q })}`, active: rpScope.kind === "query" && rpScope.q === s.q })));
  }
  const customActive = rpScope.kind === "query" && !isSuggestion;
  const custom = rpScopeChip({ id: "custom", label: t("rpScopeCustom"), why: t("rpScopeHintCustom"), active: customActive || (rpScopeCustomOpen && rpScope.kind !== "query") });
  custom.setAttribute("aria-expanded", rpScope.kind === "query" || rpScopeCustomOpen ? "true" : "false");
  if (rpScopeQueryEl) custom.setAttribute("aria-controls", rpScopeQueryEl.id);
  chips.push(custom);
  rpScopeChipsEl.replaceChildren(...chips);
  // Wybrany chip zawsze w polu widzenia (na telefonie pasek przewija się w bok).
  const on = rpScopeChipsEl.querySelector('[aria-pressed="true"]');
  if (on && rpScopeChipsEl.scrollWidth > rpScopeChipsEl.clientWidth + 1) {
    const box = rpScopeChipsEl.getBoundingClientRect();
    const r = on.getBoundingClientRect();
    if (r.left < box.left) rpScopeChipsEl.scrollLeft -= box.left - r.left + 12;
    else if (r.right > box.right) rpScopeChipsEl.scrollLeft += r.right - box.right + 12;
  }
  rpScopeFade();

  const row2 = rpScope.kind === "query" || rpScopeCustomOpen || !!rpScopeMsg || rpScopeDiffers();
  rpScopeRow2El.classList.toggle("hidden", !row2);
  if (rpScopeQueryEl) {
    rpScopeQueryEl.placeholder = t("rpScopeQueryPh");
    rpScopeQueryEl.setAttribute("aria-label", t("rpScopeQueryAria"));
    rpScopeQueryEl.classList.toggle("hidden", !(rpScope.kind === "query" || rpScopeCustomOpen));
    if (document.activeElement !== rpScopeQueryEl) rpScopeQueryEl.value = rpScope.kind === "query" ? rpScope.q : "";
  }
  if (rpScopeStatusEl) {
    rpScopeStatusEl.classList.toggle("is-warn", !!rpScopeMsg);
    rpScopeStatusEl.textContent = rpScopeMsg
      || (rpScopeDiffers() ? t("rpScopeDiffers", { rows: rpNum(rpData ? rpData.rows : 0, 0), total: rpNum(total, 0) }) : "");
  }
  if (rpScopeApplyEl) {
    rpScopeApplyEl.textContent = t("rpScopeApply");
    rpScopeApplyEl.setAttribute("data-hint", t("rpScopeApplyHint"));
    rpScopeApplyEl.classList.toggle("hidden", !rpScopeDiffers());
  }
}

// Zamknij pole „Własny…” i oddaj fokus przyciskowi. Przy włączonym filtrze pole zostaje, bo pokazuje, co jest wybrane.
function rpCloseScopeCustom() {
  if (!rpScopeCustomOpen || rpScope.kind === "query") return false;
  clearTimeout(rpScopeTimer);
  rpScopeCustomOpen = false;
  rpScopeMsg = "";
  const chip = () => /** @type {HTMLElement | null} */ (rpScopeChipsEl.querySelector('[data-scope="custom"]'));
  chip()?.focus(); // zanim pole zniknie, i jeszcze raz, bo pasek buduje przyciski od nowa
  rpRenderScopeBar();
  chip()?.focus();
  return true;
}

// Wygaszenie krawędzi tylko tam, gdzie jest co przewinąć (lewa / prawa osobno).
function rpScopeFade() {
  if (!rpScopeChipsEl) return;
  const el = rpScopeChipsEl;
  const over = el.scrollWidth > el.clientWidth + 1;
  el.classList.toggle("has-overflow", over);
  el.classList.toggle("fade-left", over && el.scrollLeft > 1);
  el.classList.toggle("fade-right", over && el.scrollLeft + el.clientWidth < el.scrollWidth - 1);
}

function rpSetText(id, text) {
  const el = document.getElementById(id);
  if (el && el.textContent !== text) el.textContent = text;
}

if (rpScopeChipsEl) {
  rpScopeChipsEl.addEventListener("scroll", rpScopeFade, { passive: true });
  window.addEventListener("resize", () => { if (rpIsOpen) rpScopeFade(); });
  rpScopeChipsEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-scope]"));
    if (!btn) return;
    const id = btn.dataset.scope;
    if (id === "custom") {
      if (rpCloseScopeCustom()) return;
      rpScopeCustomOpen = true;
      rpScopeMsg = "";
      rpRenderScopeBar();
      rpScopeQueryEl?.focus();
      return;
    }
    rpScopeCustomOpen = false;
    if (id === "view" || id === "all") rpSetScope({ kind: id });
    else if (id.startsWith("q:")) rpSetScope({ kind: "query", q: id.slice(2) });
  });
}
if (rpScopeQueryEl) {
  const commit = () => {
    clearTimeout(rpScopeTimer);
    const q = rpScopeQueryEl.value.trim();
    if (!q) {
      rpScopeMsg = "";
      if (rpScope.kind === "query") rpSetScope({ kind: "view" });
      else rpRenderScopeBar();
      return;
    }
    if (rpScope.kind === "query" && rpScope.q === q && !rpScopeMsg) return;
    rpSetScope({ kind: "query", q });
  };
  rpScopeQueryEl.addEventListener("input", () => {
    clearTimeout(rpScopeTimer);
    rpScopeTimer = setTimeout(commit, 400);
  });
  rpScopeQueryEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); commit(); }
  });
}
rpScopeApplyEl?.addEventListener("click", rpApplyScopeToTable);

// Agregacje (silnik apki) czytają wiersze z globalnego viewRows — na czas liczenia podstawiamy
// wiersze zakresu raportu i zaraz oddajemy (wszystko synchronicznie, tabela tego nie widzi).
function rpWithScopeRows(rows, fn) {
  if (rows === viewRows) return fn();
  const saved = viewRows;
  viewRows = rows;
  try {
    return fn();
  } finally {
    viewRows = saved;
  }
}

function rpCollect() {
  const rows = rpScopeRows();
  const total = Array.isArray(baseRows) ? baseRows.filter(swbRowHasData).length : rows.length;
  const view = rpScopeViewState();
  const filtering = rpScope.kind === "view"
    ? !!(typeof lastAppliedFilters !== "undefined" && lastAppliedFilters && lastAppliedFilters.filtering)
    : !!(view && view.filter);
  const cols = rpProfileColumns(rows);
  const used = cols.filter((c) => c.nonEmpty > 0);
  const emptyCols = cols.filter((c) => c.nonEmpty === 0);
  const filled = used.reduce((s, c) => s + c.nonEmpty, 0);
  const cats = rpCategories(cols, rows.length);
  const numericCols = rpNumericCols(cols);
  return {
    roles: rpDateRoles(cols, rows),
    rowsList: rows,
    rows: rows.length,
    total,
    filtering,
    scopeKind: rpScope.kind,
    viewText: view && typeof describeViewState === "function" ? describeViewState(view) : "",
    cols,
    used,
    emptyCols,
    completeness: used.length && rows.length ? rpPct(filled, used.length * rows.length) : 0,
    category: cats[0] || null,
    otherCategories: cats.slice(1, 1 + RP_MAX_OTHER_CATS),
    numeric: numericCols[0] || null,
    numericCols: numericCols.slice(0, RP_MAX_NUM_COLS),
    numericTotal: numericCols.length,
    date: rpPickDate(cols, rows),
    dups: rpPickDuplicates(cols),
    at: new Date(),
  };
}

// Agregacje dokładamy PO zebraniu podstaw (potrzebują wybranej kategorii i liczby).
function rpCollectAll() {
  const d = rpCollect();
  d.state = rpStateModel(d);
  d.compare = rpCompareModel(d);
  d.periods = rpPeriodModel(d);
  rpWithScopeRows(d.rowsList, () => {
    d.aggs = rpAutoAggregations(d);
    d.aggPanel = rpPanelAggregation();
  });
  return d;
}

// ── Agregacje z silnika apki ────────────────────────────────────────────────
// Raport nie liczy grup sam — pożycza silnik panelu „Agregacje” (buildAggregationWorkbenchResult).
// Silnik czyta ustawienia z globalnego aggregationWorkbenchState i po drodze je normalizuje,
// więc: kopia stanu → nasze ustawienia → wynik → przywrócenie KAŻDEGO pola. Panel użytkownika
// zostaje dokładnie taki, jaki był (test to pilnuje).
// Zawsze: bieżący widok (scopeMode "filtered"), wiersz nagłówka = ten z tabeli (bez
// autodetekcji — inaczej grupy mogłyby wyjść z innych kolumn niż reszta raportu),
// układ szeroki, bez scalania grup i progów.

const RP_AGG_MAX_GROUPS = 8;
const RP_AGG_MAX_CROSS_COLS = 5;
const RP_AGG_PANEL_MAX = 15;

function rpAggAvailable() {
  return typeof buildAggregationWorkbenchResult === "function" && typeof aggregationWorkbenchState !== "undefined";
}

function rpWithAggState(override, fn) {
  if (!rpAggAvailable()) return null;
  const saved = JSON.parse(JSON.stringify(aggregationWorkbenchState));
  try {
    Object.assign(aggregationWorkbenchState, override);
    return fn();
  } catch {
    return null; // raport ma się otworzyć nawet, gdy agregacja na tym arkuszu się wyłoży
  } finally {
    Object.keys(aggregationWorkbenchState).forEach((k) => { if (!(k in saved)) delete aggregationWorkbenchState[k]; });
    Object.assign(aggregationWorkbenchState, saved);
  }
}

function rpAggBase() {
  return {
    sourceMode: "wide",
    scopeMode: "filtered",
    headerRowChoice: "custom",
    customHeaderRow: currentHeaderRow,
    groupBy: "",
    groupBy2: "",
    groupBy3: "",
    groupMode: "exact",
    groupPattern: "=*",
    havingMode: "all",
    measureFilterMode: "all",
    measureFilterValue: "",
  };
}

// Uruchom silnik i sprawdź, czy policzył TO, o co prosiliśmy (silnik po cichu podmienia
// niepasujące ustawienia na domyślne — wtedy wynik byłby o czymś innym niż tytuł sekcji).
function rpAggRun(override) {
  return rpWithAggState({ ...rpAggBase(), ...override }, () => {
    const res = buildAggregationWorkbenchResult();
    const st = aggregationWorkbenchState;
    const asked = (k) => override[k] === undefined || JSON.stringify(override[k]) === JSON.stringify(st[k]);
    if (!res || res.status !== "ok" || !["groupBy", "groupBy2", "measures", "aggregation"].every(asked)) return null;
    return res;
  });
}

function rpAggProbe() {
  return rpWithAggState({ ...rpAggBase(), measures: ["count_rows"], aggregation: "count" }, () => {
    const res = buildAggregationWorkbenchResult();
    return res ? { measures: res.measures || [] } : null;
  });
}

// Miara w swojej formie: kolumna godzin jako 31:00, reszta jako liczba.
const rpVal = (/** @type {any} */ col, /** @type {number} */ n, digits = 2) => (col.time ? swbTimeText(n) : rpNum(n, digits));

function rpFmtKind(value, kind) {
  if (kind === "time") return swbTimeText(value);
  if (kind === "duration" && typeof formatDurationDays === "function") return formatDurationDays(value);
  return rpNum(value);
}

// Etykieta kategorii dla wartości z kolumny `near`: osoba z TEJ SAMEJ grupy co wartość (30 dni Marka z 8. cyklu nie
// trafia do Ali z 1. cyklu), a kategoria wspólna dla wiersza (Region) obejmuje wszystkie grupy. Pusta, gdy grupa nie ma osoby.
function rpCategoryShown(row, catC, near) {
  return String(getDisplayValue(row, swbGroupPeer(swbStructure(), catC, near)) ?? "").trim();
}

// Wartości zebrane wg głównej kategorii, tym samym kluczem co reszta raportu. valuesOf(wiersz) → [wartość, jej kolumna][].
function rpGroupByCategory(d, valuesOf) {
  const groups = new Map();
  d.rowsList.forEach((row) => {
    valuesOf(row).forEach(([value, near]) => {
      const shown = rpCategoryShown(row, d.category.col.c, near) || t("rpEmptyGroup");
      const key = rpValueKey(shown);
      let g = groups.get(key);
      if (!g) { g = { spell: new Map(), values: [] }; groups.set(key, g); }
      g.spell.set(shown, (g.spell.get(shown) || 0) + 1);
      g.values.push(value);
    });
  });
  return Array.from(groups.values()).map((g) => {
    const values = g.values.sort((a, b) => a - b);
    const sum = values.reduce((s, v) => s + v, 0);
    return {
      label: Array.from(g.spell.entries()).sort((a, b) => b[1] - a[1])[0][0],
      count: values.length,
      sum,
      average: sum / values.length,
      median: rpMedian(values),
      max: values[values.length - 1],
    };
  });
}

// Czy „od” i „do” wolno odjąć: z tej samej grupy albo koniec wspólny dla całego wiersza. Nigdy „od” z „do” innej grupy.
function rpIsPair(start, end) {
  const { at, pending } = swbStructure();
  if (pending.has(start) || pending.has(end)) return false;
  return !at.has(end) || at.get(start)?.g === at.get(end).g;
}

// Ta sama miara czasu we wszystkich grupach: [kolumna, odczyt(wiersz)] dla od→do, od2→do2… albo Długość, Długość2…
function rpSameDurations(measures, dur) {
  const s = swbStructure();
  if (dur.measureType === "column") {
    const field = swbFieldCols(s, dur.colIdx);
    return measures.filter((m) => m.measureType === "column" && field.includes(m.colIdx)).map((m) => [m.colIdx, m.getValue]);
  }
  if (!s.at.has(dur.endIdx)) return []; // koniec wspólny dla wiersza liczy się raz
  return swbFieldCols(s, dur.startIdx).map((c) => [c, swbGroupPeer(s, dur.endIdx, c)])
    .filter(([, e]) => e >= 0).map(([c, e]) => [c, (row) => diffDays(rpCellDate(row, c), rpCellDate(row, e))]);
}

function rpAutoAggregations(d) {
  if (!rpAggAvailable() || !d.category || d.rows < 3) return [];
  const probe = rpAggProbe();
  if (!probe) return [];
  const out = [];
  const catHeader = currentHeaders[d.category.col.c];
  const { at, pending } = swbStructure();
  if (pending.has(d.category.col.c)) return []; // zestawienia na osobę z niepewnej grupy czekają na odpowiedź

  // 1. Główna liczba wg głównej kategorii: suma, średnia, udział.
  // Rodzina bloków (Kw1…Kw4_Kwota) to nie jedna kolumna silnika — tu liczymy sami:
  // suma bloków w wierszu, grupy po tym samym kluczu co reszta raportu.
  if (d.numeric && pending.has(d.numeric.col.c)) { /* kwota z niepewnej grupy też czeka: nie wiadomo, czyja jest */ }
  else if (d.numeric && d.numeric.col.isFamily) {
    const fam = d.numeric.col;
    // Osoba w grupach: każda kwota idzie do osoby ze swojej grupy. Kategoria wiersza: suma bloków z wiersza.
    const perGroup = at.has(d.category.col.c) && at.has(fam.members[0].c);
    const entries = rpGroupByCategory(d, (row) => (perGroup ? fam.members : [fam])
      .map((m) => [rpCellNum(row, m), perGroup ? m.c : d.category.col.c]).filter(([v]) => v != null)).sort((a, b) => b.sum - a.sum);
    if (entries.length) {
      const total = entries.reduce((s2, e) => s2 + e.sum, 0);
      out.push({ type: "byGroup", title: t("rpAggByGroup", { measure: fam.name, group: d.category.col.name }), kind: fam.time ? "time" : "number", entries, total, measureName: fam.name });
    }
  } else if (d.numeric) {
    const m = probe.measures.find((x) => x.measureType === "column" && x.colIdx === d.numeric.col.c);
    const res = m && rpAggRun({ groupBy: catHeader, measures: [m.key], aggregation: "sum" });
    if (res) {
      const total = res.entries.reduce((sum, e) => sum + (e.sum || 0), 0);
      out.push({ type: "byGroup", title: t("rpAggByGroup", { measure: d.numeric.col.name, group: d.category.col.name }), kind: m.kind, entries: res.entries, total, measureName: d.numeric.col.name });
    }
  }

  // 2. Czas trwania start → koniec (para kolumn, którą wykrywa silnik) wg kategorii.
  // „Dopłata od klienta” i „Do zapłaty” to kwoty, a nie początek i koniec.
  const dur = probe.measures.find((x) => x.measureType === "date_range" && rpHasDates(d.cols[x.startIdx]) && rpHasDates(d.cols[x.endIdx]) && rpIsPair(x.startIdx, x.endIdx))
    || probe.measures.find((x) => x.kind === "duration" && x.measureType === "column" && !pending.has(x.colIdx));
  const durs = dur ? rpSameDurations(probe.measures, dur) : [];
  if (durs.length > 1) {
    const entries = rpGroupByCategory(d, (row) => durs.map(([c, read]) => [read(row), c]).filter(([v]) => Number.isFinite(v)));
    const measureName = rpAllGroupsName(dur.label.replace("->", "→"), durs.length);
    if (entries.length) out.push({ type: "duration", title: t("rpAggDuration", { measure: measureName, group: d.category.col.name }), entries, measureName });
  } else if (dur) {
    const res = rpAggRun({ groupBy: catHeader, measures: [dur.key], aggregation: "avg" });
    if (res && res.entries.some((e) => Number.isFinite(e.average))) {
      out.push({ type: "duration", title: t("rpAggDuration", { measure: dur.label.replace("->", "→"), group: d.category.col.name }), entries: res.entries.filter((e) => Number.isFinite(e.average)), measureName: dur.label.replace("->", "→") });
    }
  }

  // 3. Tabela krzyżowa: główna kategoria × druga kategoria (liczba wierszy).
  const second = d.otherCategories[0];
  if (second) {
    const res = rpAggRun({ groupBy: catHeader, groupBy2: currentHeaders[second.col.c], measures: ["count_rows"], aggregation: "count" });
    if (res) {
      out.push({ type: "cross", title: t("rpAggCross", { a: d.category.col.name, b: second.col.name }), entries: res.entries, rowsName: d.category.col.name });
    }
  }
  return out;
}

const RP_AGG_METHODS = ["count", "sum", "avg", "median", "min", "max", "distinct", "earliest", "latest"];

// Agregacja dokładnie tak, jak ustawiona w panelu — to „skąd ma brać” w rękach użytkownika.
function rpPanelAggregation() {
  if (!rpAggAvailable()) return null;
  return rpWithAggState({}, () => {
    const res = buildAggregationWorkbenchResult();
    if (!res || res.status !== "ok") return null;
    const st = aggregationWorkbenchState;
    const measures = res.selectedMeasures && res.selectedMeasures.length ? res.selectedMeasures : [res.measure].filter(Boolean);
    const kind = typeof getPrimaryAggregationValueKind === "function" ? getPrimaryAggregationValueKind(measures, st.aggregation) : "number";
    return {
      entries: res.entries,
      kind,
      method: RP_AGG_METHODS.includes(st.aggregation) ? st.aggregation : "count",
      measureNames: measures.map((m) => m.label),
      groups: [st.groupBy, st.groupBy2, st.groupBy3].filter(Boolean),
      wholeSheet: st.scopeMode === "all",
    };
  });
}

function rpAggFindings(d) {
  const out = [];
  (d.aggs || []).forEach((a) => {
    if (a.type === "byGroup" && a.entries.length >= 2 && a.total > 0) {
      const top = a.entries[0];
      out.push({ text: t("rpFindAggShare", { measure: a.measureName, group: top.label, pct: rpPct(top.sum, a.total), value: rpFmtKind(top.sum, a.kind) }) });
      const solid = a.entries.filter((e) => e.count >= 3 && Number.isFinite(e.average) && e.average > 0);
      if (solid.length >= 2) {
        const hi = solid.reduce((x, y) => (y.average > x.average ? y : x));
        const lo = solid.reduce((x, y) => (y.average < x.average ? y : x));
        if (hi !== lo && hi.average >= lo.average * 1.5) {
          out.push({ text: t("rpFindAggSpread", { measure: a.measureName, hi: hi.label, hiV: rpFmtKind(hi.average, a.kind), x: rpNum(hi.average / lo.average, 1), lo: lo.label, loV: rpFmtKind(lo.average, a.kind) }) });
        }
      }
    }
    if (a.type === "duration") {
      const solid = a.entries.filter((e) => e.count >= 3);
      const n = a.entries.reduce((s2, e) => s2 + e.count, 0);
      const overall = n ? a.entries.reduce((s2, e) => s2 + e.average * e.count, 0) / n : NaN;
      if (solid.length >= 2 && Number.isFinite(overall)) {
        const hi = solid.reduce((x, y) => (y.average > x.average ? y : x));
        out.push({ text: t("rpFindAggLongest", { group: hi.label, measure: a.measureName, avg: rpFmtKind(hi.average, "duration"), all: rpFmtKind(overall, "duration") }) });
      }
    }
  });
  return out;
}

// ── Wnioski zdaniami ────────────────────────────────────────────────────────
// Kolejność = przydatność. Każda reguła zwraca zdanie albo nic.

function rpFindings(d) {
  const out = rpAngleFindings(d);
  if (d.category) {
    const { col, entries, total } = d.category;
    const [v1, n1] = entries[0];
    let text = t("rpFindTop", { col: col.name, value: v1, pct: rpPct(n1, total), n: n1, all: total });
    if (entries[1]) text += ` ${t("rpFindNext", { value: entries[1][0], pct: rpPct(entries[1][1], total) })}`;
    out.push({ text });
    // Ta sama wartość zapisana różnie — policzone razem, ale warto o tym wiedzieć (i poprawić).
    const v = d.category.variants || [];
    if (v.length) {
      const list = v.slice(0, 2).map((g) => g.spells.slice(0, 4).map((x) => `„${x}”`).join(" / ")).join("; ");
      out.push({ text: t("rpFindVariants", { col: col.name, list, n: v.length }), tone: "warn" });
    }
  }
  if (d.numeric) {
    const s = d.numeric;
    out.push({ text: t("rpFindSum", { col: s.col.name, sum: rpVal(s.col, s.sum), avg: rpVal(s.col, s.avg), min: rpVal(s.col, s.min), max: rpVal(s.col, s.max) }) });
  }
  out.push(...rpAggFindings(d));
  if (d.date) {
    const dt = d.date;
    let text = t("rpFindDates", { col: dt.name, from: rpDate(dt.min), to: rpDate(dt.max) });
    if (dt.months.size >= 2 && dt.topMonths.length && dt.topMonths.length < dt.months.size) {
      text += ` ${dt.topMonths.length > 1
        ? t("rpFindTopMonths", { months: dt.topMonths.map(rpMonthLabel).join(", "), n: dt.peak })
        : t("rpFindTopMonth", { month: rpMonthLabel(dt.topMonths[0]), n: dt.peak })}`;
    }
    out.push({ text });
  }
  if (d.numeric && d.numeric.n >= 5 && d.numeric.median > 0 && d.numeric.max >= 3 * d.numeric.median) {
    const s = d.numeric;
    out.push({ text: t("rpFindOutlier", { col: s.col.name, max: rpVal(s.col, s.max), x: rpNum(s.max / s.median, 1), median: rpVal(s.col, s.median) }), tone: "warn" });
  }
  if (d.dups) {
    const { col, dups } = d.dups;
    const ex = dups.slice(0, 3).map(([v, n]) => `${v} ×${n}`).join(", ");
    out.push({ text: t("rpFindDups", { col: col.name, n: dups.length, ex }), tone: "warn" });
  }
  const gaps = d.used
    .map((c) => ({ c, pct: 100 - Math.round(c.fill * 100) }))
    .filter((g) => g.pct >= 20)
    .sort((a, b) => b.pct - a.pct)
    .slice(0, 3);
  if (gaps.length && d.rows >= 3) {
    out.push({ text: t("rpFindGaps", { list: gaps.map((g) => t("rpFindGapItem", { col: g.c.name, pct: g.pct })).join(", ") }), tone: "warn" });
  }
  if (d.emptyCols.length) out.push({ text: t("rpFindEmptyCols", { n: d.emptyCols.length }) });
  if (!out.length) out.push({ text: t("rpFindNone") });
  return out;
}

// ── Kąty raportu: „Stan teraz” i „Porównanie grup” ─────────────────────────
// Kąt = pytanie, na które raport ma odpowiedzieć. Preset (krótki/normalny/szczegółowy)
// mówi „ile”, kąt mówi „o czym”. Kąt dokłada swoją sekcję i swoje wnioski na początek listy.
// Jak wszędzie w raporcie: zgadujemy z danych, ale każde zgadnięcie jest napisane na kartce
// („otwarte = W toku, Nowe”), a reguła bez podstaw milczy.

const RP_ANGLES = ["overview", "state", "compare", "periods"];
const RP_ANGLE_SECTION = { state: "state", compare: "compare", periods: "periods" };
const RP_DAY_MS = 86400000;
const RP_STATE_MAX_ROWS = 5;
const RP_COMPARE_MAX_GROUPS = 6;
const RP_COMPARE_MIN_ROWS = 3;     // grupa mniejsza nie wchodzi do wniosków (2 wiersze to nie trend)

// Stan z NAZWY wartości. „niezakończone” to otwarte, choć zawiera „zakończ” — negacja pierwsza.
const RP_NEG_CLOSED_RE = /\bnie\s*-?\s*(zako|zamk|wykon|zreal|zrob|gotow|rozlicz|zap[łl]ac|odebr|oddan)|\bnot\s+(done|closed|finished|completed|paid)|\bun(paid|resolved|finished)/i;
const RP_CLOSED_RE = /zako[nń]cz|zamkni|zamkn|gotow|wykonan|zrealizow|zrobion|odebran|rozliczon|zap[łl]acon|oddan|anulow|odrzuc|wycofan|\bdone\b|closed|finished|complete|cancel|reject|resolved|\bpaid\b/i;
const RP_OPEN_RE = /w toku|otwart|planow|\bnow[eay]\b|oczekuj|wstrzym|realizac|w trakcie|do zrobienia|zaplanow|rozpocz|aktywn|w przygot|w drodze|\bopen\b|progress|pending|\bnew\b|to ?do|planned|active|on hold|waiting|draft/i;
// Role kolumn z datami — z nazwy; bez podpowiedzi w nazwie decydują dane (patrz rpDateRoles).
const RP_DUE_RE = /termin|deadline|\bdue\b|do kiedy|planowan|wymagan/i;
const RP_END_RE = /koniec|zako[nń]cz|zamkn|wykonan|zwrot|oddan|\bdo\b|\bend\b|closed|finish|complet|resolved|\bto\b/i;
const RP_START_RE = /start|rozpocz|pocz[aą]t|zg[łl]osz|utworz|przyj[eę]|otwar|wp[łl]yn|\bod\b|created|opened|received|begin|\bfrom\b/i;
const RP_LABEL_RE = /nazw|klient|tytu|temat|teren|obiekt|projekt|osoba|kontrahent|firma|zadanie|sprawa|name|title|client|customer|subject|task|project/i;

let rpCompareBy = "";                    // wybór w panelu (na tę sesję); "" = automatycznie
const rpCompareBySheet = new Map();

function rpStateKind(label) {
  const v = String(label || "");
  if (RP_NEG_CLOSED_RE.test(v)) return "open";
  if (RP_CLOSED_RE.test(v)) return "closed";
  if (RP_OPEN_RE.test(v)) return "open";
  return "other";
}

function rpDaysLabel(n, digits = 0) {
  return t(n === 1 ? "rpDay1" : "rpDays", { n: rpNum(n, digits) });
}

function rpToday() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

function rpDaysBetween(a, b) {
  return Math.round((b - a) / RP_DAY_MS);
}

// Nazwa pola bez numeru grupy: „do 2”, „do2” i „C2_do” to „do”; podkreślnik skleiłby słowa dla wzorców.
function rpRoleName(header) {
  return (parseRepeatedHeader(swbBareHeader(header))?.base || "").replace(/_/g, " ");
}

// Czy nazwa kolumny mówi o dacie. Samo „od” albo „do” w środku nie wystarcza: „Do zapłaty”, „Dopłata od klienta” to kwoty.
function rpDateName(header) {
  const h = rpRoleName(header).replace(/\b(od|do|from|to)\b/gi, " ");
  return swbTimeName(header) || [RP_DATEISH_RE, RP_START_RE, RP_END_RE, RP_DUE_RE].some((re) => re.test(h));
}

// Dzień z komórki; tylko w kolumnie z datami.
function rpCellDate(row, c) {
  if (c == null || c < 0 || !swbStructure().dates.has(c)) return null;
  const d = swbDateIn(row, c);
  return d && new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

// Liczba z komórki (albo suma bloków rodziny Kw1…Kw4).
function rpCellNum(row, col) {
  const one = (c) => (col.time ? swbTimeValue(row, c, row.values?.[c], getDisplayValue(row, c)) : swbNumberIn(row, c));
  if (col.isFamily) {
    let sum = 0;
    let has = false;
    col.members.forEach((m) => { const v = one(m.c); if (v != null) { sum += v; has = true; } });
    return has ? sum : null;
  }
  return one(col.c);
}

// Role kolumn z datami: start (od kiedy), koniec (kiedy zamknięte), termin (do kiedy ma być).
// Najpierw nazwy; dwie daty bez podpowiedzi w nazwie → para start→koniec, jeśli w danych
// druga prawie zawsze jest ≥ pierwszej.
// Daty „z życia”: mediana roku 1971…dziś+5. Kwoty albo numery wyświetlane jako daty (1900–1926)
// nie mogą udawać „od kiedy czeka” — wychodziło „czeka 44 296 dni”.
function rpPlausibleDates(col) {
  const years = col.dates.map((d) => d.getFullYear()).sort((a, b) => a - b);
  const mid = years[Math.floor(years.length / 2)];
  return mid >= 1971 && mid <= new Date().getFullYear() + 5;
}

function rpDateRoles(cols, rows) {
  const { pending } = swbStructure(); // przed odpowiedzią nie wiadomo, które „od” ma które „do”
  // Gołe numery Excela (46023) też, gdy nazwa mówi o dacie: „od”, „Data zwrotu”.
  const dates = cols.filter((c) => c.kind === "date" && (!c.serial || swbTimeName(currentHeaders[c.c])) && !pending.has(c.c) && c.dates.length >= 2 && rpPlausibleDates(c));
  const says = (re, c) => re.test(rpRoleName(c.name));
  const due = dates.find((c) => says(RP_DUE_RE, c)) || null;
  const dues = due ? rpFieldCols(cols, due) : []; // Termin 2 to termin następnej grupy, a nie początek
  const rest = dates.filter((c) => !dues.includes(c));
  let end = rest.find((c) => says(RP_END_RE, c) && !says(RP_START_RE, c)) || null;
  let start = rest.find((c) => c !== end && says(RP_START_RE, c))
    || rest.find((c) => c !== end && !says(RP_END_RE, c))
    || null;
  // Nikt jeszcze niczego nie oddał: kolumny „do” są puste we wszystkich grupach, ale to dalej koniec cyklu, a cykle są otwarte.
  if (start && !end) {
    const group = swbStructure().at.get(start.c)?.g;
    end = cols.find((c) => group !== undefined && c !== start && swbStructure().at.get(c.c)?.g === group && says(RP_END_RE, c) && !says(RP_START_RE, c) && !dues.includes(c)
      && rpFieldCols(cols, c).every((x) => x.kind === "empty" || x.kind === "date")) || null;
  }
  if (start && !end) {
    const same = rpFieldCols(cols, start); // od2 to początek następnej grupy, a nie koniec tej
    const others = rest.filter((c) => !same.includes(c));
    if (others.length === 1 && !says(RP_START_RE, others[0])) {
      let both = 0;
      let ordered = 0;
      rows.forEach((row) => {
        const a = rpCellDate(row, start.c);
        const b = rpCellDate(row, others[0].c);
        if (a && b) { both += 1; if (b >= a) ordered += 1; }
      });
      if (both >= 3 && ordered / both >= 0.9) end = others[0];
    }
  }
  if (start && end && start.c > end.c && !says(RP_START_RE, start)) [start, end] = [end, start];
  return { start, end, due, groups: rpRoleGroups(cols, start, end, due) };
}

// Start, koniec i termin z każdej powtórzonej grupy (od–do, od2–do2…); w zwykłej tabeli jedna pozycja.
// Koniec wspólny dla całego wiersza też daje jedną pozycję, bo inaczej liczyłby się tyle razy, ile jest początków.
function rpRoleGroups(cols, start, end, due) {
  if (!start) return [];
  const s = swbStructure();
  if (!s.at.has(start.c) || (end && !s.at.has(end.c))) return [{ start, end, due }];
  const peer = (col, x) => (col && cols[swbGroupPeer(s, col.c, x.c)]) || null;
  return rpFieldCols(cols, start).map((x) => ({ start: x, end: peer(end, x), due: peer(due, x) }));
}

// Kolumna, po której człowiek rozpozna wiersz („Klient”, „Nazwa”, „Teren”…).
function rpLabelCol(cols, exclude = []) {
  const skip = new Set(exclude.filter(Boolean).map((c) => c.c));
  const text = cols.filter((c) => c.kind === "text" && c.fill >= 0.6 && !skip.has(c.c));
  return text.find((c) => RP_LABEL_RE.test(c.name) && c.unique >= c.nonEmpty * 0.3)
    || text.filter((c) => c.unique >= c.nonEmpty * 0.5).sort((a, b) => b.unique - a.unique)[0]
    || cols.find((c) => RP_ID_RE.test(c.name))
    || null;
}

function rpRowLabel(row, col) {
  if (!col) return t("rpRowN", { n: (row.rowIndex0 ?? 0) + 1 });
  return afShortSafe(String(getDisplayValue(row, col.c) ?? "").trim() || "—", 36);
}

function rpStatusCol(cols, rows) {
  const cats = rpCategories(cols, rows.length);
  for (const cat of cats) {
    const groups = cat.entries.map(([label, n]) => ({ label, n, kind: rpStateKind(label) }));
    const hasOpen = groups.some((g) => g.kind === "open");
    const hasClosed = groups.some((g) => g.kind === "closed");
    if ((hasOpen && hasClosed) || (RP_CAT_STRONG_RE.test(cat.col.name) && (hasOpen || hasClosed))) {
      return { col: cat.col, groups };
    }
  }
  return null;
}

// Osoba albo inna nazwa z powtarzającej się grupy („kto” przy otwartym cyklu): pierwsze pole tekstowe, najlepiej nazwane jak osoba.
function rpGroupWho(d) {
  const { groups } = swbStructure();
  if (!groups.length) return null;
  const text = groups[0].map((_, f) => groups.map((g) => d.cols[g[f]]).find((c) => c && c.kind === "text")).filter(Boolean);
  return text.find((c) => classifyAggregationHeader(currentHeaders[c.c]) === "person") || text[0] || null;
}

function rpStateModel(d) {
  const rows = d.rowsList;
  if (rows.length < 3) return null;
  const roles = d.roles;
  const status = rpStatusCol(d.cols, rows);
  // Powtarzające się grupy: stan wiersza = stan jego cykli (otwarty cykl = zaczęty, nieskończony).
  const grouped = roles.groups.length > 1;
  const mode = status ? "status" : roles.start && roles.end ? (grouped ? "records" : "dates") : roles.start ? "activity" : null;
  if (!mode) return null;
  const whoCol = mode === "records" ? rpGroupWho(d) : null;
  const has = (row, col) => !!col && String(getDisplayValue(row, col.c) ?? "").trim() !== "";
  const kindByKey = status ? new Map(status.groups.map((g) => [rpValueKey(g.label), g.kind])) : null;
  const today = rpToday();
  const labelCol = rpLabelCol(d.cols, [status && status.col, roles.start, roles.end, roles.due]);
  const counts = { open: 0, closed: 0, other: 0 };
  const open = [];
  const overdue = [];
  let lastDate = null;
  let last30 = 0;
  rows.forEach((row) => {
    let kind = "other";
    const spans = roles.groups.map((g) => ({ g, start: rpCellDate(row, g.start.c), end: g.end ? rpCellDate(row, g.end.c) : null })).filter((x) => x.start || x.end);
    // Wiersz z kilkoma grupami: liczy się ostatnia otwarta, a bez otwartej ostatnia wypełniona.
    const span = spans.filter((x) => x.start && !x.end).pop() || spans[spans.length - 1] || null;
    if (mode === "status") {
      const shown = String(getDisplayValue(row, status.col.c) ?? "").trim();
      kind = shown ? kindByKey.get(rpValueKey(shown)) || "other" : "other";
    } else if (mode === "dates") {
      kind = !span ? "other" : span.end ? "closed" : "open";
    }
    let start = span ? span.start : null;
    let who = "";
    let dueCol = grouped && span ? span.g.due : roles.due;
    const seen = spans.flatMap((x) => [x.start, x.end]);
    if (!roles.start && roles.end) seen.push(rpCellDate(row, roles.end.c));
    if (mode === "records") {
      // Cykl bez daty końca, ale z wpisem („oddane”), jest zamknięty; z początkiem bez daty („jutro”) otwarty, tylko bez wieku.
      const recs = roles.groups.filter((g) => has(row, g.start) || has(row, g.end));
      const openRec = recs.filter((g) => has(row, g.start) && !has(row, g.end)).pop();
      kind = openRec ? "open" : recs.some((g) => has(row, g.start) && has(row, g.end)) ? "closed" : "other";
      start = openRec ? rpCellDate(row, openRec.start.c) : null;
      if (openRec) {
        dueCol = openRec.due;
        // „Kto” z otwartego cyklu — w arkuszu obiegu to najważniejsza informacja.
        const c = whoCol ? swbGroupPeer(swbStructure(), whoCol.c, openRec.start.c) : -1;
        if (c >= 0) who = String(getDisplayValue(row, c) ?? "").trim();
      }
    }
    counts[kind] += 1;
    seen.forEach((dt) => {
      if (dt && dt <= today && (!lastDate || dt > lastDate)) lastDate = dt;
    });
    const newest = seen.filter(Boolean).filter((dt) => dt <= today).sort((a, b) => /** @type {any} */ (b) - /** @type {any} */ (a))[0];
    if (newest && newest <= today && rpDaysBetween(newest, today) <= 30) last30 += 1;
    if (kind === "open") {
      open.push({ row, start, who, age: start && start <= today ? rpDaysBetween(start, today) : null });
      const due = dueCol ? rpCellDate(row, dueCol.c) : null;
      if (due && due < today) overdue.push({ row, due, late: rpDaysBetween(due, today) });
    }
  });
  const ages = open.map((o) => o.age).filter((a) => a != null).sort((a, b) => a - b);
  const buckets = ages.length ? [
    [t("rpAgeB1"), ages.filter((a) => a <= 7).length],
    [t("rpAgeB2"), ages.filter((a) => a > 7 && a <= 30).length],
    [t("rpAgeB3"), ages.filter((a) => a > 30 && a <= 90).length],
    [t("rpAgeB4"), ages.filter((a) => a > 90).length],
  ] : null;
  return {
    mode,
    status,
    roles,
    whoName: whoCol ? whoCol.name : "",
    labelCol,
    counts,
    total: rows.length,
    openList: open.filter((o) => o.age != null).sort((a, b) => b.age - a.age).slice(0, RP_STATE_MAX_ROWS),
    openCount: open.length,
    recent: mode === "activity"
      ? rows.flatMap((row) => roles.groups.map((g) => ({ row, date: rpCellDate(row, g.start.c) }))).filter((o) => o.date && o.date <= today).sort((a, b) => b.date - a.date).slice(0, RP_STATE_MAX_ROWS)
      : [],
    ages,
    medianAge: ages.length ? Math.round(rpMedian(ages)) : null,
    buckets,
    overdue: overdue.sort((a, b) => b.late - a.late),
    lastDate,
    lastAgo: lastDate ? rpDaysBetween(lastDate, today) : null,
    last30,
    openLabels: status ? status.groups.filter((g) => g.kind === "open").map((g) => g.label) : [],
    closedLabels: status ? status.groups.filter((g) => g.kind === "closed").map((g) => g.label) : [],
  };
}

// Kolumny, z których naprawdę liczymy: „od, od2”, a termin wspólny dla wiersza raz.
function rpRoleNames(roles, role) {
  const cols = Array.from(new Set(roles.groups.map((g) => g[role]).filter(Boolean)));
  return rpColNames(cols.length ? cols : [roles[role]]);
}

// Opis „co uznaliśmy za otwarte” — na kartce i w panelu, żeby zgadnięcie dało się sprawdzić.
function rpStateRuleText(s) {
  if (s.mode === "status") {
    const list = (arr) => arr.slice(0, 4).map((x) => `„${x}”`).join(", ") + (arr.length > 4 ? "…" : "");
    const parts = [];
    if (s.openLabels.length) parts.push(t("rpStateRuleOpen", { list: list(s.openLabels) }));
    if (s.closedLabels.length) parts.push(t("rpStateRuleClosed", { list: list(s.closedLabels) }));
    return t("rpStateRuleStatus", { col: s.status.col.name, parts: parts.join(" · ") });
  }
  if (s.mode === "dates") return t("rpStateRuleDates", { start: rpRoleNames(s.roles, "start"), end: rpRoleNames(s.roles, "end") });
  if (s.mode === "records") return t("rpStateRuleRecords", { start: s.roles.start.name, end: s.roles.end.name });
  return t("rpStateRuleActivity", { col: rpRoleNames(s.roles, "start") });
}

function rpStateFindings(s) {
  const out = [];
  if (s.mode !== "activity") {
    let text = t("rpFindStateOpen", { n: rpNum(s.openCount, 0), all: rpNum(s.total, 0), pct: rpPct(s.openCount, s.total) });
    const oldest = s.openList[0];
    if (oldest) {
      const who = oldest.who ? ` (${oldest.who})` : "";
      text += ` ${t("rpFindStateOldest", { days: rpDaysLabel(oldest.age), label: rpRowLabel(oldest.row, s.labelCol), who })}`;
    }
    out.push({ text });
    if (s.ages.length >= 5 && s.medianAge > 0) out.push({ text: t("rpFindStateMedian", { days: rpDaysLabel(s.medianAge) }) });
  }
  if (s.overdue.length) {
    const top = s.overdue[0];
    out.push({ text: t("rpFindStateOverdue", { n: rpNum(s.overdue.length, 0), col: rpRoleNames(s.roles, "due"), days: rpDaysLabel(top.late), label: rpRowLabel(top.row, s.labelCol) }), tone: "warn" });
  }
  if (s.lastDate) {
    if (s.lastAgo > 60 && (s.openCount > 0 || s.mode === "activity")) {
      out.push({ text: t("rpFindStateStale", { date: rpDate(s.lastDate), days: rpDaysLabel(s.lastAgo) }), tone: "warn" });
    } else if (s.lastAgo <= 60) {
      out.push({ text: t("rpFindStateFresh", { date: rpDate(s.lastDate), n: rpNum(s.last30, 0) }) });
    }
  }
  return out;
}

// ── Porównanie grup ──

function rpCompareOptions(d) {
  const opts = [];
  // Zakres vs reszta: wystarczy, że po obu stronach coś jest (mały zakres też da się porównać z resztą).
  if (d.filtering && d.rows > 0 && d.rows < d.total) opts.push({ id: "scope", label: t("rpCompareScopeOpt") });
  // Grupy w obrębie zakresu: dopiero od kilku wierszy (inaczej każda „grupa” to 1–2 wiersze).
  if (d.rows < RP_COMPARE_MIN_ROWS * 2) return opts;
  const { pending } = swbStructure();
  rpCategories(d.cols, d.rows).filter((cat) => !pending.has(cat.col.c)).forEach((cat) => {
    const h = String(currentHeaders[cat.col.c] ?? "");
    if (h) opts.push({ id: `col:${h}`, label: t("rpCompareColOpt", { col: cat.col.name }), col: cat.col });
  });
  return opts;
}

// „od → do (wszystkie grupy)”, gdy liczymy z więcej niż jednej grupy.
function rpAllGroupsName(name, n) {
  return n > 1 ? t("rpAllGroups", { name }) : name;
}

// Osoba z powtarzających się grup: liczby i czas zbieramy ze wszystkich grup, w których stoi właśnie ta osoba.
function rpCompareGroupStats(rows, d, ctx, label) {
  const n = rows.length;
  const stat = { n };
  stat.measures = ctx.measures.map((m) => {
    const own = m.perGroup ? (row) => m.col.members.filter((x) => ctx.isOwn(row, x.c, label)).map((x) => rpCellNum(row, x)) : (row) => [rpCellNum(row, m.col)];
    const vals = (m.perGroup ? d.rowsList : rows).flatMap(own).filter((v) => v != null).sort((a, b) => a - b);
    return vals.length ? { n: vals.length, avg: vals.reduce((a, b) => a + b, 0) / vals.length, median: rpMedian(vals) } : null;
  });
  if (ctx.duration) {
    const days = [];
    (ctx.duration.perGroup ? d.rowsList : rows).forEach((row) => {
      ctx.duration.groups.forEach((g) => {
        if (ctx.duration.perGroup && !ctx.isOwn(row, g.start.c, label)) return;
        const a = rpCellDate(row, g.start.c);
        const b = g.end ? rpCellDate(row, g.end.c) : null;
        if (a && b && b >= a) days.push(rpDaysBetween(a, b));
      });
    });
    stat.duration = days.length ? { n: days.length, avg: days.reduce((x, y) => x + y, 0) / days.length } : null;
  }
  if (ctx.state) {
    let open = 0;
    rows.forEach((row) => {
      const shown = String(getDisplayValue(row, ctx.state.col.c) ?? "").trim();
      if (shown && ctx.state.kindByKey.get(rpValueKey(shown)) === "open") open += 1;
    });
    stat.openPct = n ? rpPct(open, n) : 0;
  }
  if (ctx.usedCols.length && n) {
    let filled = 0;
    rows.forEach((row) => ctx.usedCols.forEach((c) => { if (String(getDisplayValue(row, c.c) ?? "").trim()) filled += 1; }));
    stat.complete = rpPct(filled, ctx.usedCols.length * n);
  }
  if (ctx.second) {
    const counts = new Map();
    let nonEmpty = 0;
    rows.forEach((row) => {
      const shown = String(getDisplayValue(row, ctx.second.c) ?? "").trim();
      if (!shown) return;
      nonEmpty += 1;
      const key = rpValueKey(shown);
      const g = counts.get(key) || { n: 0, label: shown };
      g.n += 1;
      counts.set(key, g);
    });
    stat.second = { nonEmpty, counts };
  }
  return stat;
}

function rpCompareModel(d) {
  const opts = rpCompareOptions(d);
  if (!opts.length) return null;
  const want = rpCompareBy || rpCompareBySheet.get(rpSheetId()) || "";
  const opt = opts.find((o) => o.id === want) || opts[0];
  let groups;
  let groupCol = null;
  let skipped = 0;
  if (opt.id === "scope") {
    const inScope = new Set(d.rowsList.map((r) => r.rowIndex0));
    const rest = baseRows.filter((r) => !inScope.has(r.rowIndex0));
    groups = [{ label: t("rpCompareScope"), rows: d.rowsList }, { label: t("rpCompareRest"), rows: rest }];
  } else {
    groupCol = opt.col;
    const map = new Map();
    d.rowsList.forEach((row) => {
      const shown = String(getDisplayValue(row, groupCol.c) ?? "").trim();
      if (!shown) return;
      const key = rpValueKey(shown);
      let g = map.get(key);
      if (!g) { g = { spell: new Map(), rows: [] }; map.set(key, g); }
      g.spell.set(shown, (g.spell.get(shown) || 0) + 1);
      g.rows.push(row);
    });
    const all = Array.from(map.values())
      .map((g) => ({ label: Array.from(g.spell.entries()).sort((a, b) => b[1] - a[1])[0][0], rows: g.rows }))
      .sort((a, b) => b.rows.length - a.rows.length);
    groups = all.slice(0, RP_COMPARE_MAX_GROUPS);
    skipped = all.length - groups.length;
  }
  if (groups.length < 2 || groups.filter((g) => g.rows.length).length < 2) return null;
  const inGroups = (col) => !!col && swbStructure().at.has(col.c);
  const isOwn = (row, near, label) => rpValueKey(rpCategoryShown(row, groupCol.c, near) || "") === rpValueKey(label);
  // Miary: najwyżej 2 liczby + czas trwania + % otwartych + kompletność + najczęstsza wartość innej kategorii.
  const measures = d.numericCols.filter((s) => !groupCol || s.col.c !== groupCol.c).slice(0, 2)
    .map((s) => ({ col: s.col, name: s.col.name, perGroup: inGroups(groupCol) && s.col.isFamily && inGroups(s.col.members[0]) }));
  const roles = d.roles;
  const duration = roles.start && roles.end ? { groups: roles.groups, perGroup: inGroups(groupCol) && roles.groups.length > 1, name: rpAllGroupsName(`${roles.start.name} → ${roles.end.name}`, roles.groups.length) } : null;
  const st = d.state && d.state.mode === "status" && (!groupCol || d.state.status.col.c !== groupCol.c)
    ? { col: d.state.status.col, kindByKey: new Map(d.state.status.groups.map((g) => [rpValueKey(g.label), g.kind])) }
    : null;
  const second = rpCategories(d.cols, d.rows).map((c) => c.col).find((c) => (!groupCol || c.c !== groupCol.c) && (!st || c.c !== st.col.c)) || null;
  const ctx = { measures, duration, isOwn, state: st, second, usedCols: d.used };
  const total = groups.reduce((s2, g) => s2 + g.rows.length, 0);
  const stats = groups.map((g) => ({ label: g.label, ...rpCompareGroupStats(g.rows, d, ctx, g.label) }));
  return { mode: opt.id === "scope" ? "scope" : "column", optId: opt.id, options: opts, groupCol, groups: stats, total, ctx, skipped };
}

function rpCompareFindings(c) {
  const out = [];
  const solid = c.groups.filter((g) => g.n >= RP_COMPARE_MIN_ROWS);
  if (solid.length < 2) return out;
  const scope = c.mode === "scope";
  const ratio = (name, pick, fmt) => {
    const vals = solid.map((g) => ({ g, v: pick(g) })).filter((x) => Number.isFinite(x.v) && x.v > 0);
    if (vals.length < 2) return;
    const hi = vals.reduce((a, b) => (b.v > a.v ? b : a));
    const lo = vals.reduce((a, b) => (b.v < a.v ? b : a));
    if (hi === lo || hi.v < lo.v * 1.5) return;
    const x = rpNum(hi.v / lo.v, 1);
    if (scope) {
      const inScope = vals.find((v) => v.g === c.groups[0]);
      const rest = vals.find((v) => v.g === c.groups[1]);
      if (!inScope || !rest) return;
      out.push({ text: t(inScope === hi ? "rpFindCmpScopeMore" : "rpFindCmpScopeLess", { name, v: fmt(inScope.v), x, rest: fmt(rest.v) }) });
    } else {
      out.push({ text: t("rpFindCmpSpread", { name, hi: hi.g.label, hiV: fmt(hi.v), lo: lo.g.label, loV: fmt(lo.v), x }) });
    }
  };
  c.ctx.measures.forEach((m, i) => ratio(t("rpCmpAvgOf", { col: m.name }), (g) => g.measures[i] && g.measures[i].avg, (v) => rpVal(m.col, v)));
  if (c.ctx.duration) ratio(t("rpCmpDurationOf", { col: c.ctx.duration.name }), (g) => g.duration && g.duration.avg, (v) => rpDaysLabel(v, 1));
  if (c.ctx.state) {
    const hi = solid.reduce((a, b) => (b.openPct > a.openPct ? b : a));
    const lo = solid.reduce((a, b) => (b.openPct < a.openPct ? b : a));
    if (hi.openPct - lo.openPct >= 20) out.push({ text: t("rpFindCmpOpen", { hi: hi.label, hiP: hi.openPct, lo: lo.label, loP: lo.openPct }) });
  }
  // Skład wg innej kategorii: największa różnica udziału jednej wartości (grupy ≥ 5 wierszy).
  if (c.ctx.second) {
    const big = solid.filter((g) => g.second && g.second.nonEmpty >= 5);
    let best = null;
    const keys = new Set(big.flatMap((g) => Array.from(g.second.counts.keys())));
    keys.forEach((k) => {
      const shares = big.map((g) => ({ g, p: rpPct((g.second.counts.get(k) || { n: 0 }).n, g.second.nonEmpty), label: (g.second.counts.get(k) || {}).label }));
      if (shares.length < 2) return;
      const hi = shares.reduce((a, b) => (b.p > a.p ? b : a));
      const lo = shares.reduce((a, b) => (b.p < a.p ? b : a));
      if (hi.p - lo.p >= 15 && (!best || hi.p - lo.p > best.diff)) best = { diff: hi.p - lo.p, hi, lo, value: hi.label || shares.find((s) => s.label).label };
    });
    if (best) out.push({ text: t("rpFindCmpMix", { col: c.ctx.second.name, value: best.value, hi: best.hi.g.label, hiP: best.hi.p, lo: best.lo.g.label, loP: best.lo.p }) });
  }
  const comp = solid.filter((g) => Number.isFinite(g.complete));
  if (comp.length >= 2) {
    const hi = comp.reduce((a, b) => (b.complete > a.complete ? b : a));
    const lo = comp.reduce((a, b) => (b.complete < a.complete ? b : a));
    if (hi.complete - lo.complete >= 15) out.push({ text: t("rpFindCmpComplete", { lo: lo.label, loP: lo.complete, hi: hi.label, hiP: hi.complete }), tone: "warn" });
  }
  if (!out.length) out.push({ text: t("rpFindCmpNone") });
  return out;
}

// Wnioski kątów idą NA POCZĄTEK listy — to odpowiedź na pytanie, które zadał użytkownik.
function rpAngleFindings(d) {
  const active = rpActiveSections();
  const out = [];
  if (active.includes("state") && d.state) out.push(...rpStateFindings(d.state));
  if (active.includes("compare") && d.compare) out.push(...rpCompareFindings(d.compare));
  if (active.includes("periods") && d.periods) out.push(...rpPeriodFindings(d.periods));
  return out;
}

function rpSetAngle(angle) {
  if (!RP_ANGLES.includes(angle)) return;
  rpPrefs.angle = angle;
  rpSavePrefs();
  rpRender();
}

function rpSetCompareBy(id) {
  rpCompareBy = id || "";
  rpCompareBySheet.set(rpSheetId(), rpCompareBy);
  if (rpData) rpData.compare = rpCompareModel(rpData);
  rpRender();
}

// ── Kąt „Porównanie okresów” ────────────────────────────────────────────────
// „Jak ten okres wypada wobec poprzednich?” Czas bywa zapisany na wiele sposobów, więc
// najpierw szukamy ŹRÓDŁA czasu (każde ma funkcję: wiersz → lista dat):
//  • kolumna z datą (także tekst „01 sty 26”),
//  • cykle z Trybów auto — daty startu ze WSZYSTKICH bloków (od, od2, od3…),
//  • para kolumn Rok + Miesiąc (liczba albo nazwa miesiąca),
//  • liczby Excela (45872) — TYLKO w kolumnie o nazwie „Data/Start/Koniec…” i gdy prawie
//    wszystkie wartości to całe liczby z zakresu 1970–2100 (inaczej kwota stałaby się datą),
//  • sam Rok (wtedy tylko porównanie lat).
// Potem okres (tydzień/miesiąc/kwartał/rok) dobrany do rozpiętości danych, okres do porównania
// (najnowszy z danymi, nie z przyszłości) i uczciwe porównanie: trwający okres porównujemy
// „do tego samego dnia”, a świeżo zaczęty (<25%) domyślnie zastępujemy ostatnim pełnym.
// Wszystko to można zmienić ręcznie w panelu (Data / Okres / Porównaj).

const RP_GRANS = ["week", "month", "quarter", "year"];
const RP_PERIOD_MIN_EVENTS = 6;       // mniej wpisów łącznie = nie ma czego porównywać
const RP_PERIOD_TREND = 12;           // ile okresów na wykresie
const RP_DATEISH_RE = /data|date|dzie[nń]|start|koniec|pocz|zako|termin|\bod\b|\bdo\b|\bend\b|deadline|created|updated/i;
const RP_MONTH_COL_RE = /miesi|month|\bmies\b/i;
const RP_YEAR_COL_RE = /^(rok|year|lata)\b|\brok\b/i;
const RP_MONTH_NAMES = [
  ["sty", "jan"], ["lut", "feb"], ["mar"], ["kwi", "apr"], ["maj", "may"], ["cze", "jun"],
  ["lip", "jul"], ["sie", "aug"], ["wrz", "sep"], ["pa[zź]", "oct"], ["lis", "nov"], ["gru", "dec"],
];
// Ręczny wybór (Czas wg / Okres / Porównaj) — TYLKO dla danego arkusza, na tę sesję.
// Wspólny „ostatni wybór” przenosił okres z innego pliku (RODO dostawało czerwiec 2025).
const rpPeriodPickBySheet = new Map();

function rpMonthFromText(v) {
  if (typeof v === "number") return Number.isInteger(v) && v >= 1 && v <= 12 ? v : null;
  const s = String(v ?? "").trim().toLowerCase();
  if (!s) return null;
  if (/^\d{1,2}$/.test(s)) { const n = Number(s); return n >= 1 && n <= 12 ? n : null; }
  const i = RP_MONTH_NAMES.findIndex((alts) => alts.some((a) => new RegExp(`^${a}`).test(s)));
  return i >= 0 ? i + 1 : null;
}

function rpYearFromValue(v) {
  const n = typeof v === "number" ? v : Number(String(v ?? "").trim());
  return Number.isInteger(n) && n >= 1971 && n <= 2100 ? n : null;
}

// Wszystkie źródła czasu w arkuszu, najlepsze pierwsze.
function rpPeriodSources(d) {
  const rows = d.rowsList;
  const out = [];
  const share = (col, fn) => {
    let ok = 0;
    let n = 0;
    rows.forEach((row) => {
      const v = row.values ? row.values[col.c] : undefined;
      if (v === undefined || v === null || String(v).trim() === "") return;
      n += 1;
      if (fn(v)) ok += 1;
    });
    return n ? { ok, n, r: ok / n } : { ok: 0, n: 0, r: 0 };
  };
  // Cykle: starty z każdej grupy.
  const { groups } = d.roles;
  if (groups.length > 1) {
    const datesIn = (list) => (row) => list.map((x) => x && rpCellDate(row, x.c)).filter(Boolean);
    out.push({
      id: "records",
      label: t("rpPerSrcCol", { col: rpColNames(groups.map((g) => g.start)) }),
      what: "cycles",
      datesOf: datesIn(groups.map((g) => g.start)),
      endsOf: d.roles.end ? datesIn(groups.map((g) => g.end)) : null,
    });
  }
  // Kolumny z datą (sensowne lata). Termin na końcu — bywa w przyszłości.
  const dateCols = d.cols.filter((c) => c.kind === "date" && !c.serial && c.dates.length >= 3 && rpPlausibleDates(c))
    .sort((a, b) => (/** @type {any} */ (RP_DUE_RE.test(a.name)) - /** @type {any} */ (RP_DUE_RE.test(b.name))) || (/** @type {any} */ (d.roles.start === b) - /** @type {any} */ (d.roles.start === a)) || (b.dates.length - a.dates.length));
  // Starty cykli stoją już na liście jako „cykle”; pozostałe pola grup (od, od2…) to jedno źródło, nie kilka.
  const listed = new Set(out.length ? groups.map((g) => g.start.c) : []);
  const addField = (/** @type {any} */ col, /** @type {string} */ id, /** @type {string} */ label) => {
    if (listed.has(col.c)) return;
    const field = rpFieldCols(d.cols, col).filter((x) => x.dates.length);
    field.forEach((x) => listed.add(x.c));
    const isStart = !!d.roles.start && field.includes(d.roles.start);
    const ends = isStart ? d.roles.groups.map((g) => g.end).filter(Boolean) : [];
    const datesIn = (list) => (row) => list.map((x) => rpCellDate(row, x.c)).filter(Boolean);
    out.push({
      id: `${id}:${col.c}`,
      label: t(label, { col: rpColNames(field) }),
      what: field.length > 1 ? "dates" : "rows",
      col,
      datesOf: datesIn(field),
      endsOf: ends.length ? datesIn(ends) : null,
      endName: rpColNames(ends),
    });
  };
  dateCols.forEach((col) => addField(col, "date", "rpPerSrcCol"));
  // Rok + Miesiąc w osobnych kolumnach.
  const yearCol = d.cols.find((c) => RP_YEAR_COL_RE.test(c.name) && share(c, (v) => rpYearFromValue(v) != null).r >= 0.8);
  const monthCol = d.cols.find((c) => c !== yearCol && RP_MONTH_COL_RE.test(c.name) && share(c, (v) => rpMonthFromText(v) != null).r >= 0.8);
  if (yearCol && monthCol) {
    out.push({
      id: "ym",
      label: t("rpPerSrcYm", { y: yearCol.name, m: monthCol.name }),
      what: "rows",
      coarse: "month",
      cols: [yearCol, monthCol],
      datesOf: (row) => {
        const y = rpYearFromValue(row.values ? row.values[yearCol.c] : null);
        const m = rpMonthFromText(row.values ? row.values[monthCol.c] : null) || rpMonthFromText(getDisplayValue(row, monthCol.c));
        return y && m ? [new Date(y, m - 1, 1)] : [];
      },
    });
  }
  // Liczby Excela w kolumnie „Data/Start…”.
  d.cols.filter((c) => c.serial && c.dates.length >= 3).forEach((col) => addField(col, "serial", "rpPerSrcSerial"));
  if (yearCol && !monthCol) {
    out.push({
      id: "year",
      label: t("rpPerSrcYear", { col: yearCol.name }),
      what: "rows",
      coarse: "year",
      cols: [yearCol],
      datesOf: (row) => { const y = rpYearFromValue(row.values ? row.values[yearCol.c] : null); return y ? [new Date(y, 0, 1)] : []; },
    });
  }
  return out;
}

function rpPeriodStart(dt, gran) {
  const y = dt.getFullYear();
  const m = dt.getMonth();
  if (gran === "year") return new Date(y, 0, 1);
  if (gran === "quarter") return new Date(y, m - (m % 3), 1);
  if (gran === "month") return new Date(y, m, 1);
  return new Date(y, m, dt.getDate() - ((dt.getDay() + 6) % 7)); // tydzień od poniedziałku
}

function rpPeriodShift(start, gran, k) {
  const y = start.getFullYear();
  const m = start.getMonth();
  if (gran === "year") return new Date(y + k, 0, 1);
  if (gran === "quarter") return new Date(y, m + 3 * k, 1);
  if (gran === "month") return new Date(y, m + k, 1);
  return new Date(y, m, start.getDate() + 7 * k);
}

function rpPeriodLabel(start, gran) {
  if (gran === "year") return String(start.getFullYear());
  if (gran === "quarter") return t("rpPerQuarter", { q: Math.floor(start.getMonth() / 3) + 1, y: start.getFullYear() });
  if (gran === "month") return start.toLocaleDateString(rpLocale(), { month: "long", year: "numeric" });
  const end = rpPeriodShift(start, "week", 1);
  end.setDate(end.getDate() - 1);
  return t("rpPerWeek", { from: rpDate(start, false), to: rpDate(end, start.getFullYear() !== new Date().getFullYear()) });
}

// Okres dobrany do danych: krótkie dane → tygodnie; długie i rzadkie → kwartały / lata.
function rpAutoGran(dates, src) {
  if (src.coarse === "year") return "year";
  const sorted = dates.map((x) => x.getTime()).sort((a, b) => a - b);
  const span = (sorted[sorted.length - 1] - sorted[0]) / RP_DAY_MS;
  let gran = src.coarse === "month" || span > 70 ? "month" : "week";
  const perPeriod = (g) => {
    const counts = new Map();
    dates.forEach((x) => { const k = rpPeriodStart(x, g).getTime(); counts.set(k, (counts.get(k) || 0) + 1); });
    const vals = Array.from(counts.values()).sort((a, b) => a - b);
    return vals[Math.floor(vals.length / 2)];
  };
  if (gran === "month" && span > 730 && perPeriod("month") < 2) gran = "quarter";
  if (gran === "quarter" && span > 2190 && perPeriod("quarter") < 2) gran = "year";
  return gran;
}

function rpPeriodModel(d) {
  if (d.rows < 3) return null;
  const sources = rpPeriodSources(d);
  if (!sources.length) return null;
  const pick = rpPeriodPickBySheet.get(rpSheetId()) || {};
  const today = rpToday();
  // Zdarzenia dla źródła: [{ date, row }] + zamknięcia (przepływ).
  const eventsFor = (src) => {
    const ev = [];
    const ends = [];
    d.rowsList.forEach((row) => {
      src.datesOf(row).forEach((date) => { if (date <= today) ev.push({ date, row }); });
      if (src.endsOf) src.endsOf(row).forEach((date) => { if (date <= today) ends.push(date); });
    });
    return { ev, ends };
  };
  // Na liście zostają tylko źródła, które dają dość dat (np. „cykle” z bloków kwot — nie).
  const usable = sources.map((s) => ({ s, x: eventsFor(s) })).filter((u) => u.x.ev.length >= RP_PERIOD_MIN_EVENTS);
  if (!usable.length) return null;
  const chosen = usable.find((u) => u.s.id === pick.src) || usable[0];
  const src = chosen.s;
  const { ev, ends } = chosen.x;
  const autoGran = rpAutoGran(ev.map((e) => e.date), src);
  const allowed = RP_GRANS.filter((g) => (src.coarse === "year" ? g === "year" : src.coarse === "month" ? g !== "week" : true))
    .filter((g) => new Set(ev.map((e) => rpPeriodStart(e.date, g).getTime())).size >= 2);
  if (!allowed.length) return null;
  const gran = allowed.includes(pick.gran) ? pick.gran : allowed.includes(autoGran) ? autoGran : allowed[0];

  // Okresy od pierwszego do najnowszego z danymi; puste okresy w środku liczą się jako 0.
  const byKey = new Map();
  ev.forEach((e) => {
    const k = rpPeriodStart(e.date, gran).getTime();
    if (!byKey.has(k)) byKey.set(k, []);
    byKey.get(k).push(e);
  });
  const keys = Array.from(byKey.keys()).sort((a, b) => a - b);
  const first = new Date(keys[0]);
  const last = new Date(keys[keys.length - 1]);
  const periods = [];
  for (let p = first; p <= last; p = rpPeriodShift(p, gran, 1)) periods.push(p);
  if (periods.length < 2) return null;

  // Okres do porównania: wybrany ręcznie albo najnowszy; świeżo zaczęty (<25% okresu)
  // zastępujemy ostatnim pełnym — 2 dni października vs cały wrzesień to nie porównanie.
  const periodLen = (p) => (/** @type {any} */ (rpPeriodShift(p, gran, 1)) - /** @type {any} */ (p)) / RP_DAY_MS;
  // Dzień odniesienia = dziś albo ostatni wpis, jeśli dane kończą się wcześniej (RODO: 3 maja).
  // Okres, w którym dane się urywają, jest NIEPEŁNY tak samo jak trwający — 3 dni maja vs cały
  // kwiecień dawały „−90%”. Liczymy więc „do tego samego dnia” w każdym okresie.
  const dataEnd = new Date(Math.max(...ev.map((e) => e.date.getTime())));
  const refDay = dataEnd < today ? dataEnd : today;
  const lastDay = (p) => { const x = rpPeriodShift(p, gran, 1); x.setDate(x.getDate() - 1); return x; };
  const isRunning = (p) => p <= refDay && refDay < lastDay(p);
  let anchorIdx = periods.findIndex((p) => String(p.getTime()) === String(pick.anchor));
  let autoNote = "";
  if (anchorIdx < 0) {
    anchorIdx = periods.length - 1;
    const p = periods[anchorIdx];
    // Okres z niecałą ćwiercią dni (dopiero zaczęty ALBO dane się w nim urywają) → domyślnie
    // ostatni pełny. RODO: 3 dni maja vs 3 dni kwietnia = „9 wobec 0”, nic z tego nie wynika.
    if (!src.coarse && isRunning(p) && rpDaysBetween(p, refDay) + 1 < periodLen(p) * 0.25 && anchorIdx > 0) {
      autoNote = t(refDay === today ? "rpPerJustStarted" : "rpPerDataStops", { period: rpPeriodLabel(p, gran), prev: rpPeriodLabel(periods[anchorIdx - 1], gran), day: rpDate(refDay) });
      anchorIdx -= 1;
    }
  }
  if (anchorIdx < 1) anchorIdx = Math.max(1, anchorIdx);
  const anchor = periods[anchorIdx];
  // Trwający okres: porównujemy „do tego samego dnia” (dzień N okresu vs dzień N poprzednich).
  const partial = !src.coarse && isRunning(anchor);
  const cutoffDays = partial ? rpDaysBetween(anchor, refDay) : Infinity;
  const inPeriod = (p) => (byKey.get(p.getTime()) || []).filter((e) => rpDaysBetween(p, e.date) <= cutoffDays);
  const endsIn = (p) => {
    const next = rpPeriodShift(p, gran, 1);
    return ends.filter((x) => x >= p && x < next && rpDaysBetween(p, x) <= cutoffDays).length;
  };
  const measures = src.what === "rows"
    ? d.numericCols.filter((s) => !(src.cols || []).includes(s.col) && s.col !== src.col).slice(0, 2).map((s) => s.col)
    : [];
  const statOf = (p) => {
    const evs = inPeriod(p);
    const rowsSet = Array.from(new Set(evs.map((e) => e.row)));
    return {
      p,
      label: rpPeriodLabel(p, gran),
      n: evs.length,
      rows: rowsSet,
      ends: src.endsOf ? endsIn(p) : null,
      sums: measures.map((col) => rowsSet.reduce((s2, row) => { const v = rpCellNum(row, col); return v == null ? s2 : s2 + v; }, 0)),
    };
  };
  const cur = statOf(anchor);
  const prev = statOf(periods[anchorIdx - 1]);
  const prevN = periods.slice(Math.max(0, anchorIdx - 3), anchorIdx).map(statOf);
  const avg = prevN.length >= 3 ? {
    label: t("rpPerAvgLabel", { n: prevN.length }),
    n: prevN.reduce((s2, x) => s2 + x.n, 0) / prevN.length,
    ends: src.endsOf ? prevN.reduce((s2, x) => s2 + x.ends, 0) / prevN.length : null,
    sums: measures.map((_, i) => prevN.reduce((s2, x) => s2 + x.sums[i], 0) / prevN.length),
  } : null;
  // Rok wcześniej — tylko gdy dane go obejmują (inaczej „0” byłoby zmyślone).
  const yearsBack = { week: 52, month: 12, quarter: 4, year: 1 }[gran];
  const yoyP = rpPeriodShift(anchor, gran, -yearsBack);
  const yoy = gran !== "year" && yoyP >= first ? statOf(gran === "week" ? rpPeriodStart(new Date(anchor.getFullYear() - 1, anchor.getMonth(), anchor.getDate()), "week") : yoyP) : null;
  const trend = periods.slice(Math.max(0, anchorIdx - RP_PERIOD_TREND + 1), anchorIdx + 1)
    .map((p) => ({ label: rpPeriodLabel(p, gran), n: (byKey.get(p.getTime()) || []).length, hl: p === anchor }));

  // Zakres raportu mógł obciąć przeszłość (np. zakres „maj 2026”) — wtedy mówimy o tym wprost.
  // Mówimy o tym zawsze, gdy arkusz ma dane SPRZED początku zakresu (nie tylko gdy poprzedni okres wyszedł pusty).
  let scopeCut = "";
  if (d.filtering && src.what !== "cycles") {
    const firstInScope = Math.min(...ev.map((e) => e.date.getTime()));
    const earlier = baseRows.some((row) => src.datesOf(row).some((x) => x.getTime() < firstInScope));
    if (earlier) scopeCut = rpDate(new Date(firstInScope));
  }
  return {
    sources: usable.map((u) => ({ id: u.s.id, label: u.s.label })),
    src: { id: src.id, label: src.label, what: src.what, endName: src.endName || "" },
    gran,
    autoGran,
    allowed,
    periods: periods.map((p) => ({ key: String(p.getTime()), label: rpPeriodLabel(p, gran) })).slice(-24).reverse(),
    anchorKey: String(anchor.getTime()),
    partial,
    partialDay: partial ? rpDate(refDay, refDay.getFullYear() !== today.getFullYear()) : "",
    partialByData: partial && refDay !== today,
    autoNote,
    cur,
    prev,
    avg,
    yoy,
    trend,
    measures: measures.map((col) => ({ name: col.name, time: col.time })),
    mix: src.what === "rows" ? rpPeriodMix(d, cur.rows, prev.rows) : null,
    fresh: src.what === "rows" ? rpPeriodNewValues(d, cur.rows, periods.slice(0, anchorIdx).flatMap((p) => inPeriodAll(byKey, p))) : null,
    scopeCut,
  };
}

function inPeriodAll(byKey, p) {
  return (byKey.get(p.getTime()) || []).map((e) => e.row);
}

// Skład wg głównej kategorii: która wartość najbardziej zmieniła udział (grupy ≥ 5 wierszy).
function rpPeriodMix(d, curRows, prevRows) {
  if (!d.category || curRows.length < 5 || prevRows.length < 5) return null;
  const c = d.category.col.c;
  const shares = (rows) => {
    const m = new Map();
    let n = 0;
    rows.forEach((row) => {
      const shown = String(getDisplayValue(row, c) ?? "").trim();
      if (!shown) return;
      n += 1;
      const k = rpValueKey(shown);
      const g = m.get(k) || { n: 0, label: shown };
      g.n += 1;
      m.set(k, g);
    });
    return { m, n };
  };
  const a = shares(curRows);
  const b = shares(prevRows);
  if (a.n < 5 || b.n < 5) return null;
  let best = null;
  new Set([...a.m.keys(), ...b.m.keys()]).forEach((k) => {
    const pa = rpPct((a.m.get(k) || { n: 0 }).n, a.n);
    const pb = rpPct((b.m.get(k) || { n: 0 }).n, b.n);
    if (Math.abs(pa - pb) >= 10 && (!best || Math.abs(pa - pb) > Math.abs(best.pa - best.pb))) {
      best = { label: (a.m.get(k) || b.m.get(k)).label, pa, pb };
    }
  });
  return best ? { col: d.category.col.name, ...best } : null;
}

// Nowe wartości (np. nowi klienci): w tym okresie, a nigdy wcześniej. Tylko dla kolumn,
// w których wartości się POWTARZAJĄ (numer/ID jest nowy zawsze — to nic nie mówi).
function rpPeriodNewValues(d, curRows, earlierRows) {
  if (curRows.length < 3 || earlierRows.length < 10) return null;
  const col = d.cols.find((c) => c.kind === "text" && c.fill >= 0.6 && c.unique <= c.nonEmpty * 0.7 && c.unique >= 5 && RP_LABEL_RE.test(c.name));
  if (!col) return null;
  const seen = new Set(earlierRows.map((row) => rpValueKey(String(getDisplayValue(row, col.c) ?? "").trim())).filter(Boolean));
  const fresh = new Map();
  curRows.forEach((row) => {
    const shown = String(getDisplayValue(row, col.c) ?? "").trim();
    const k = rpValueKey(shown);
    if (shown && !seen.has(k) && !fresh.has(k)) fresh.set(k, shown);
  });
  return fresh.size ? { col: col.name, n: fresh.size, ex: Array.from(fresh.values()).slice(0, 4) } : null;
}

function rpChangeText(a, b, digits = 0, col = {}) {
  if (!Number.isFinite(a) || !Number.isFinite(b)) return "—";
  if (b === 0) return a === 0 ? "0" : t("rpPerNew");
  const diff = a - b;
  const pct = Math.round((diff / Math.abs(b)) * 100);
  const sign = (x) => (x > 0 ? "+" : x < 0 ? "−" : "");
  return `${sign(diff)}${rpVal(col, Math.abs(diff), digits)} (${sign(pct)}${Math.abs(pct)}%)`;
}

function rpPeriodFindings(m) {
  const out = [];
  const what = t({ cycles: "rpPerWhatCycles", dates: "rpPerWhatDates" }[m.src.what] || "rpPerWhatRows");
  if (m.partial) out.push({ text: t(m.partialByData ? "rpPerPartialData" : "rpPerPartial", { period: m.cur.label, day: m.partialDay }) });
  if (m.cur.n < 3 && m.prev.n < 3) {
    out.push({ text: t("rpPerTooFew", { a: m.cur.n, b: m.prev.n }) });
    return out;
  }
  // Kilka wpisów to za mało na procenty („2 wobec 7 = −71%” brzmi groźnie, a nic nie znaczy).
  if (Math.min(m.cur.n, m.prev.n) < 5) {
    out.push({ text: t("rpPerMainSmall", { period: m.cur.label, n: rpNum(m.cur.n, 0), what, prev: m.prev.label, b: rpNum(m.prev.n, 0) }) });
    return out;
  }
  const pct = m.prev.n ? Math.round(((m.cur.n - m.prev.n) / m.prev.n) * 100) : null;
  let text = pct == null
    ? t("rpPerMainNew", { period: m.cur.label, n: rpNum(m.cur.n, 0), what, prev: m.prev.label })
    : Math.abs(pct) < 10
      ? t("rpPerMainSame", { period: m.cur.label, n: rpNum(m.cur.n, 0), what, prev: m.prev.label, b: rpNum(m.prev.n, 0) })
      : t(pct > 0 ? "rpPerMainUp" : "rpPerMainDown", { period: m.cur.label, n: rpNum(m.cur.n, 0), what, prev: m.prev.label, b: rpNum(m.prev.n, 0), pct: Math.abs(pct) });
  if (m.avg && m.avg.n > 0) {
    const x = m.cur.n / m.avg.n;
    if (x >= 1.3 || x <= 0.77) text += ` ${t("rpPerVsAvg", { x: rpNum(x, 1), avg: rpNum(m.avg.n, 1), n: m.avg.label })}`;
  }
  out.push({ text });
  if (m.yoy && m.yoy.n >= 3) out.push({ text: t("rpPerYoy", { period: m.yoy.label, b: rpNum(m.yoy.n, 0), change: rpChangeText(m.cur.n, m.yoy.n) }) });
  m.measures.forEach((col, i) => {
    const a = m.cur.sums[i];
    const b = m.prev.sums[i];
    if (b && Math.abs((a - b) / b) >= 0.15) out.push({ text: t("rpPerSum", { col: col.name, a: rpVal(col, a), b: rpVal(col, b), prev: m.prev.label, change: rpChangeText(a, b, 0, col) }) });
  });
  if (m.cur.ends != null && (m.cur.n || m.cur.ends)) {
    const net = m.cur.n - m.cur.ends;
    out.push({
      text: t(net > 0 ? "rpPerFlowUp" : net < 0 ? "rpPerFlowDown" : "rpPerFlowEven", { a: rpNum(m.cur.n, 0), b: rpNum(m.cur.ends, 0), net: rpNum(Math.abs(net), 0) }),
      tone: net > 0 && m.cur.ends < m.cur.n * 0.5 ? "warn" : undefined,
    });
  }
  if (m.mix) out.push({ text: t("rpPerMix", { col: m.mix.col, value: m.mix.label, a: m.mix.pa, b: m.mix.pb, prev: m.prev.label }) });
  if (m.fresh) out.push({ text: t("rpPerFresh", { col: m.fresh.col, n: rpNum(m.fresh.n, 0), ex: m.fresh.ex.map((x) => `„${x}”`).join(", ") }) });
  return out;
}

function rpSetPeriodPick(patch) {
  const next = { ...(rpPeriodPickBySheet.get(rpSheetId()) || {}), ...patch };
  if (patch.src !== undefined || patch.gran !== undefined) next.anchor = patch.anchor || "";
  if (patch.src !== undefined) next.gran = patch.gran || "";
  rpPeriodPickBySheet.set(rpSheetId(), next);
  if (rpData) rpData.periods = rpPeriodModel(rpData);
  rpRender();
}

// ── Kafelki ─────────────────────────────────────────────────────────────────

function rpTiles(d) {
  const tiles = [];
  tiles.push({
    label: t("rpTileRows"),
    value: rpNum(d.rows, 0),
    sub: d.filtering ? t("rpTileRowsOf", { total: rpNum(d.total, 0) }) : t("rpTileRowsAll"),
  });
  tiles.push({
    label: t("rpTileCols"),
    value: rpNum(d.used.length, 0),
    sub: d.emptyCols.length ? t("rpTileColsEmpty", { n: d.emptyCols.length }) : "",
  });
  tiles.push({ label: t("rpTileComplete"), value: `${d.completeness}%`, sub: t("rpTileCompleteSub") });
  if (d.numeric) {
    tiles.push({ label: t("rpTileSum", { col: d.numeric.col.name }), value: rpVal(d.numeric.col, d.numeric.sum), sub: t("rpTileAvg", { avg: rpVal(d.numeric.col, d.numeric.avg) }) });
  }
  if (d.category) {
    const [v, n] = d.category.entries[0];
    tiles.push({ label: t("rpTileTop", { col: d.category.col.name }), value: v, sub: `${rpPct(n, d.category.total)}% (${rpNum(n, 0)})`, text: true });
  }
  if (d.date) {
    const sameYear = d.date.min.getFullYear() === d.date.max.getFullYear();
    tiles.push({
      label: t("rpTileDates", { col: d.date.name }),
      value: `${rpDate(d.date.min, !sameYear)} – ${rpDate(d.date.max)}`,
      sub: "",
      text: true,
    });
  }
  return tiles.slice(0, 6);
}

// ── Budowa kartki ───────────────────────────────────────────────────────────

function rpEl(tag, cls, text) {
  const el = document.createElement(tag);
  if (cls) el.className = cls;
  if (text != null) el.textContent = text;
  return el;
}

function rpDefaultTitle() {
  const base = currentFileName ? currentFileName.replace(/\.[^.]+$/, "") : t("rpTitleFallback");
  return t("rpTitleDefault", { name: base });
}

function rpRender() {
  if (!rpPageEl || !rpData) return;
  rpRenderNo++;
  const d = rpData;
  rpPageEl.dataset.style = rpPrefs.style;
  rpPageEl.dataset.size = rpPrefs.size;
  rpGrid = rpBuildGrid(d); // przed orientacją: „Auto” zależy od szerokości tabeli
  rpSkipUseful = false;
  rpSplit = null;
  rpPageEl.dataset.margin = RP_MARGINS[rpPrefs.margin] ? rpPrefs.margin : "normal";
  rpPageEl.dataset.orient = rpOrient();
  rpSetPrintPage();
  rpPageEl.style.setProperty("--rp-pw", `${rpPageMm().w}mm`);
  rpPageEl.style.setProperty("--rp-mv", `${rpMargin().v}mm`);
  rpPageEl.style.setProperty("--rp-mh", `${rpMargin().h}mm`);
  // Styl „Oszczędny” = czerń. Akcent ustawiany tu inline wygrywał z regułą CSS [data-style="ink"],
  // więc cz-b drukowało zielone nagłówki — kolor wybieramy więc już tutaj.
  const accent = rpPrefs.style === "ink" ? "#000000" : (RP_ACCENTS[rpPrefs.accent] || RP_ACCENTS.green);
  rpPageEl.style.setProperty("--rp-accent", accent);
  // Odcienie akcentu jako zwykłe rgb (nie color-mix) — patrz komentarz przy --rp-tint w CSS.
  const [ar, ag, ab] = [1, 3, 5].map((i) => parseInt(accent.slice(i, i + 2), 16));
  const mixWhite = (c, a) => Math.round(255 + (c - 255) * a);
  rpPageEl.style.setProperty("--rp-tint", `rgb(${mixWhite(ar, 0.09)}, ${mixWhite(ag, 0.09)}, ${mixWhite(ab, 0.09)})`);
  rpPageEl.style.setProperty("--rp-accent-soft", `rgba(${ar}, ${ag}, ${ab}, 0.08)`);
  rpPageEl.style.setProperty("--rp-accent-ring", `rgba(${ar}, ${ag}, ${ab}, 0.4)`);
  rpPageEl.replaceChildren();

  // Nagłówek: tytuł edytowalny wprost na kartce (to raport dla siebie — szybciej
  // poprawić w miejscu niż szukać pola w ustawieniach).
  const head = rpEl("header", "rp-head");
  const title = rpEl("h1", "rp-title", rpTitle);
  title.contentEditable = "plaintext-only";
  if (title.contentEditable !== "plaintext-only") title.contentEditable = "true";
  title.spellcheck = false;
  title.setAttribute("role", "textbox");
  title.setAttribute("aria-label", t("rpTitleAria"));
  title.addEventListener("input", () => { rpTitle = title.textContent.trim(); });
  title.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); title.blur(); } });
  const sheet = (typeof sheetSelect !== "undefined" && sheetSelect?.value) || "";
  const meta = rpEl("div", "rp-meta", [currentFileName || "", sheet, t("rpGenerated", { when: d.at.toLocaleString(rpLocale(), { dateStyle: "medium", timeStyle: "short" }) })].filter(Boolean).join(" · "));
  head.append(title, meta);

  // Zakres: co dokładnie jest na tej kartce.
  const scope = rpEl("section", `rp-scope${d.filtering ? " is-filtered" : ""}`);
  scope.append(
    rpEl("span", "rp-scope-label", t("rpScopeLabel")),
    rpEl("span", "rp-scope-text", d.filtering
      ? t("rpScopeFiltered", { view: d.viewText, rows: rpNum(d.rows, 0), total: rpNum(d.total, 0) })
      : t("rpScopeAll", { rows: rpNum(d.rows, 0), view: d.viewText })),
  );

  const parts = [head, scope];
  const { question, pending } = swbStructure();
  if (rpMode !== "table" && question) parts.push(rpEl("p", "rp-note rp-struct-note", t("rpStructPageNote", { cols: rpStructureNames([...pending].sort((a, b) => a - b), Infinity) })));
  if (rpMode === "table") {
    parts.push(rpBuildTableModeSection());
  }
  const active = rpMode === "table" ? [] : rpActiveSections();
  RP_SECTIONS.forEach((sec) => {
    if (!active.includes(sec.id) || !rpSectionAvailable(sec, d)) return;
    const el = RP_BUILDERS[sec.id](d);
    if (el) {
      el.dataset.section = sec.id;
      parts.push(el);
    }
  });
  if (rpMode !== "table") rpPickedCharts().forEach((c) => parts.push(rpChartBlock(c, d)));
  parts.push(rpEl("footer", "rp-foot", t("rpFooter")));
  rpPageEl.append(...parts);
  rpCutPages();
  rpFitTables();
  rpSyncControls();
  rpRenderScopeBar();
  if (rpMode !== "table") rpRenderContentPanel();
  rpRenderStructure();
  rpFit();
}

// ── Wykresy z arkusza ──
// Te same, które pokazuje panel „Wykresy”, do wyboru w „Zawartości”. Wybór pamiętany do zamknięcia pliku (swbFileId, bo nazwy plików się powtarzają), bez wpływu na długość raportu.
/** @type {{ file: number, paths: Set<string> }} */
let rpChartPicks = { file: -1, paths: new Set() };
function rpPickedPaths() {
  if (rpChartPicks.file !== swbFileId) rpChartPicks = { file: swbFileId, paths: new Set() };
  return rpChartPicks.paths;
}
/** Nowy wykres dostaje pierwszą wolną ścieżkę, czasem po usuniętym: nie dziedziczy jego zaznaczenia. @param {string} path */
function rpForgetChart(path) { rpPickedPaths().delete(path); }
/** @type {(SwbChart | SwbChartOther)[]} */
let rpCharts = [];
let rpChartsFailed = false;
let rpChartsNo = 0;
/** @type {Promise<void> | null} */
let rpChartsReady = null; // null = nic się nie czyta: druk i PDF ruszają od razu, w tym samym stuknięciu
function rpLoadCharts() {
  const no = ++rpChartsNo;
  rpCharts = [];
  rpChartsFailed = false;
  rpChartsReady = null;
  if (rpMode === "table") return;
  rpChartsReady = swbChartsUi.list().then((list) => list, (err) => { log(`Raport: nie udało się odczytać wykresów (${err?.message || err})`, "error"); return null; }).then((list) => {
    if (no !== rpChartsNo || !rpIsOpen) return;
    rpChartsReady = null;
    rpChartsFailed = !list;
    rpCharts = list || [];
    if (rpPickedCharts().length) rpRender();
    else rpRenderChartPick();
  });
}
/** Wybrane wcześniej wykresy mogą się jeszcze czytać z pliku; false = Raport w tym czasie zamknięto albo otwarto na nowo. */
async function rpWaitForCharts() {
  const no = rpChartsNo;
  await rpChartsReady;
  return no === rpChartsNo;
}
/** @returns {SwbChart[]} */
function rpPickedCharts() {
  const picked = rpPickedPaths();
  return /** @type {SwbChart[]} */ (rpCharts.filter((c) => !("other" in c) && picked.has(c.path || "")));
}
function rpChartBlock(c, d) {
  const name = swbChartsUi.nameOf(c);
  const sec = rpSection(name, "rp-sheet-chart");
  const rows = d.filtering ? new Set(d.rowsList.map((row) => row.rowIndex0)) : null;
  const { svg, problem } = swbChartsUi.paper(c, { width: Math.floor(rpAvailPx(rpOrient())), gray: rpPrefs.style === "ink", rows });
  if (problem) { sec.appendChild(rpEl("p", "rp-note", problem)); return sec; }
  const box = rpEl("div");
  box.innerHTML = svg; // teksty i kolory z pliku zabezpiecza charts-draw.js (esc, hexOf)
  box.setAttribute("role", "img");
  box.setAttribute("aria-label", name);
  sec.appendChild(box);
  return sec;
}
function rpRenderChartPick() {
  const box = document.getElementById("rpChartPick");
  if (!box) return;
  box.classList.toggle("rp-chart-pick", rpCharts.length > 0 || rpChartsFailed);
  if (rpChartsFailed) { box.replaceChildren(rpEl("p", "rp-angle-info", t("chReadFail"))); return; }
  if (!rpCharts.length) { box.replaceChildren(); return; }
  const picked = rpPickedPaths();
  const list = rpEl("div", "rp-section-list");
  list.setAttribute("role", "group");
  list.setAttribute("aria-label", t("rpSheetCharts"));
  rpCharts.forEach((c) => {
    const drawn = !("other" in c), path = c.path || "";
    const label = rpEl("label", `rp-sec${drawn ? "" : " is-unavailable"}`);
    const cb = /** @type {HTMLInputElement} */ (rpEl("input"));
    cb.type = "checkbox";
    cb.value = path;
    cb.disabled = !drawn;
    cb.checked = drawn && picked.has(path);
    cb.addEventListener("change", () => {
      if (cb.checked) picked.add(path); else picked.delete(path);
      rpRender();
      /** @type {HTMLElement | undefined} */ ([...box.querySelectorAll("input")].find((x) => x.value === path))?.focus({ preventScroll: true }); // lista powstała od nowa
    });
    label.append(cb, rpEl("span", "rp-sec-text", swbChartsUi.nameOf(c)));
    if (!drawn) label.appendChild(rpEl("span", "rp-sec-why", t("rpSheetChartNo")));
    list.appendChild(label);
  });
  box.replaceChildren(rpEl("div", "rp-angle-label", t("rpSheetCharts")), list);
}

// ── Tryb „tabela” (druk z okna Eksport) ──
// Stary „Drukuj / PDF” z Eksportu budował gołą tabelę bez marginesów, bez orientacji i bez
// informacji o filtrze. Teraz idzie przez ten sam podgląd co raport: te same marginesy,
// łamanie stron, powtórzony nagłówek, dopasowanie szerokości i pobieranie PDF.
function rpBuildTableModeSection() {
  const sec = rpEl("section", "rp-block rp-data");
  const shown = rpGrid.rows.length;
  const all = rpTableSpec.model.rows.length;
  if (all > shown) sec.appendChild(rpEl("p", "rp-note", t("rpTableModeCut", { shown: rpNum(shown, 0), all: rpNum(all, 0) })));
  const layout = rpLayout();
  if (layout === "rows") rpAppendLong(sec);
  else if (layout === "split" && !rpGridFits(rpGrid, rpOrient())) rpAppendSplit(sec, rpGrid);
  else {
    const table = rpGridTable(rpGrid);
    if (layout === "fit") table.dataset.fit = "1"; // świadomy wybór: rpFitTables może zejść niżej z czcionką
    sec.appendChild(table);
  }
  return sec;
}

function rpCollectScope(model) {
  const view = typeof captureViewState === "function" ? captureViewState() : null;
  return {
    rows: model.rows.length,
    total: Array.isArray(baseRows) ? baseRows.length : model.rows.length,
    filtering: !!(typeof lastAppliedFilters !== "undefined" && lastAppliedFilters && lastAppliedFilters.filtering),
    viewText: view && typeof describeViewState === "function" ? describeViewState(view) : "",
    at: new Date(),
  };
}

// ── Sekcje ──────────────────────────────────────────────────────────────────

function rpSection(titleText, cls = "") {
  const sec = rpEl("section", `rp-block${cls ? ` ${cls}` : ""}`);
  if (titleText) sec.append(rpEl("h2", "rp-h2", titleText));
  return sec;
}

function rpBars(sec, items, total, { highlight = -1, plain = false } = {}) {
  const maxN = Math.max(1, ...items.map(([, n]) => n));
  items.forEach(([label, n], i) => {
    if (n === null) { sec.appendChild(rpEl("div", "rp-bar-row rp-bar-gap", label)); return; }
    const row = rpEl("div", `rp-bar-row${i === highlight ? " is-hl" : ""}`);
    const bar = rpEl("div", "rp-bar");
    const fill = rpEl("div", "rp-bar-fill");
    // Zero = pusty pasek (minimalna kreska sugerowałaby, że coś tam jest).
    fill.style.width = n > 0 ? `${Math.max(2, Math.round((n / maxN) * 100))}%` : "0";
    bar.appendChild(fill);
    row.append(rpEl("div", "rp-bar-label", label), bar, rpEl("div", "rp-bar-value", plain ? rpNum(n, 0) : `${rpNum(n, 0)} · ${rpPct(n, total)}%`));
    sec.appendChild(row);
  });
}

// Wiersze wykresu miesięcy: ostatnie miesiące z danymi, krótka przerwa jako zera, długa jako jeden wiersz (n = null).
// Gdy to za dużo na kartkę, skracamy coraz krótsze przerwy, a na końcu zostają same miesiące z danymi (skipped = ile pustych pominięto).
function rpMonthRows(months) {
  const known = Array.from(months.keys()).sort();
  const keys = known.slice(-RP_MAX_MONTHS);
  const index = (k) => Number(k.slice(0, 4)) * 12 + Number(k.slice(5)) - 1;
  const keyAt = (i) => `${Math.floor(i / 12)}-${String((i % 12) + 1).padStart(2, "0")}`;
  const gaps = keys.map((k, i) => (i ? index(k) - index(keys[i - 1]) - 1 : 0));
  const build = (maxZeros) => keys.flatMap((k, i) => {
    const empty = gaps[i] > maxZeros
      ? [[t(rpPluralKey("rpMonthsGap", gaps[i]), { n: gaps[i] }), null]]
      : Array.from({ length: gaps[i] }, (_, j) => [rpMonthLabel(keyAt(index(k) - gaps[i] + j)), 0]);
    return [...empty, [rpMonthLabel(k), months.get(k)]];
  });
  const most = (RP_MAX_MONTH_ROWS[rpPrefs.size] || RP_MAX_MONTH_ROWS.normal) - (rpMargin() === RP_MARGINS.wide ? 3 : 0);
  for (let zeros = RP_MAX_ZERO_MONTHS; zeros >= 1; zeros--) {
    const items = build(zeros);
    if (items.length <= most) return { known, shown: keys.length, items, skipped: 0 };
  }
  return { known, shown: keys.length, items: keys.map((k) => [rpMonthLabel(k), months.get(k)]), skipped: gaps.reduce((x, y) => x + y, 0) };
}

function rpTopWithRest(entries, max) {
  const shown = entries.slice(0, max);
  const rest = entries.slice(max).reduce((sum, [, n]) => sum + n, 0);
  if (rest) shown.push([t("rpChartOther"), rest]);
  return shown;
}

function rpTable(headers, rows, { numCols = [] } = {}) {
  const isNum = (i) => numCols.includes(i);
  const table = rpEl("table", "rp-table");
  const thead = rpEl("thead");
  const htr = rpEl("tr");
  headers.forEach((h, i) => htr.appendChild(rpEl("th", isNum(i) ? "is-num" : "", h)));
  thead.appendChild(htr);
  const tbody = rpEl("tbody");
  rows.forEach((cells) => {
    const tr = rpEl("tr");
    cells.forEach((c, i) => {
      // Nierozdzielne: jedno słowo/data/kod albo krótka wartość („Klient 7”, „W toku”).
      // Dłuższe opisy zawijają się normalnie na spacjach.
      tr.appendChild(rpEl("td", [isNum(i) ? "is-num" : "", rpIsToken(c) ? "is-token" : ""].filter(Boolean).join(" "), c));
    });
    tbody.appendChild(tr);
  });
  table.append(thead, tbody);
  return table;
}

// ── Szeroka tabela: siatka, układy, tabele z ustalonymi szerokościami ───────
// Podział na grupy i pasma liczy report-layout.js (czysta logika, test w Node); tu są pomiary
// czcionki, etykiety z arkusza i budowa DOM.
const RP_MIN_PT = 8;             // mniejszej czcionki sami nie wybieramy
const RP_DATA_EM = 0.78;         // = .rp-data .rp-table w app.css
const RP_TOKEN_CHARS = 20;       // krótsza wartość („18 sty 26”, „Klient 7”) nie łamie się wcale
let rpGrid = null;               // siatka tabeli danych bieżącego podglądu (null = nie ma jej na kartce)
let rpSkipUseful = false;        // czy „Pomijaj puste” coś zmienia w tym układzie

function rpIsToken(text) {
  const s = String(text ?? "").trim();
  return s.length <= RP_TOKEN_CHARS || !/\s/.test(s);
}

// Prawdziwe etykiety grup z wierszy nad nagłówkiem: scalone („1 Cykl” nad czterema kolumnami) albo
// wpisane nad pierwszą kolumną bloku, gdy reszta wiersza nad blokiem jest pusta. Tytuł scalony nad
// całą tabelą etykietą nie jest.
function rpGroupLabels(group) {
  const ws = workbook && workbook.Sheets[currentSheetName];
  const top = (currentHeaderRow || 1) - 1;
  const kept = new Set(SwbReportLayout.separateBlocks(group.blocks));
  for (let r = top - 1; ws && r >= Math.max(0, top - 4); r--) {
    const labels = group.blocks.map((b, i) => {
      if (!kept.has(i)) return "";
      const m = currentMerges.find((x) => x.s.r <= r && x.e.r >= r && x.s.c <= b.startAbs && x.e.c >= b.startAbs);
      if (m && (m.s.c !== b.startAbs || m.e.c > b.endAbs)) return "";
      // Reszta wiersza nad blokiem musi być pusta, inaczej to podtytuł części bloku, a nie jego nazwa.
      for (let c = (m ? m.e.c : b.startAbs) + 1; c <= b.endAbs; c++) if (getCellDisplayText(ws, r, c)) return "";
      return m ? getCellDisplayText(ws, m.s.r, m.s.c) : getCellDisplayText(ws, r, b.startAbs);
    });
    const real = labels.filter(Boolean);
    if (real.length >= 2 && new Set(real).size === real.length) return labels;
  }
  return [];
}

function rpMakeGrid({ headers, rows, cols, group, complete = false, smart = false }) {
  const labels = group ? rpGroupLabels(group) : [];
  // Bez etykiet nad grupami numerujemy je sami; „Cykl” tylko wtedy, gdy to słowo jest w arkuszu.
  const numbered = [...headers, ...labels].some((h) => /cykl|cycle/i.test(String(h ?? ""))) ? "rpCycleN" : "rpGroupN";
  const plan = group ? SwbReportLayout.planGroups({
    cols,
    blocks: group.blocks,
    headers,
    labels,
    base: (h) => parseRepeatedHeader(swbBareHeader(h))?.base || "",
    fallback: (n) => t(numbered, { n }),
    complete,
  }) : null;
  const need = plan
    ? [...plan.fixed, ...plan.groups.flatMap((g) => g.cols.filter((c) => c >= 0)), ...plan.rest].sort((a, b) => a - b)
    : cols;
  const at = new Map(need.map((c, i) => [c, i]));
  const map = (list) => list.map((c) => (at.has(c) ? at.get(c) : -1));
  const names = need.map((c) => (typeof exportColLabel === "function" ? exportColLabel(headers[c], c) : String(headers[c] ?? "")));
  const short = names.slice(); // nazwa pod etykietą grupy: „od”, a nie „od3”
  const groups = plan ? plan.groups.map((g) => ({ ...g, cols: map(g.cols) })) : null;
  // Tylko przy powtarzającym się bloku: grupy z różnymi kolumnami („Osoba” / „Adres”) mają własne nazwy.
  if (groups && plan.repeating) groups.forEach((g) => g.cols.forEach((c, i) => { if (c >= 0 && plan.fields[i]) short[c] = plan.fields[i]; }));
  // Podsumowania („Razem”) to pojedyncze wiersze; gdy „jest nimi” spora część tabeli, to są zwykłe dane.
  let totals = plan && typeof swbIsTotalRow === "function" ? rows.map((row) => swbIsTotalRow(row)) : [];
  if (totals.filter(Boolean).length > Math.max(3, rows.length / 10)) totals = [];
  const accept = smart && plan && typeof smartFilterIsActive === "function" && smartFilterIsActive()
    ? (row, block) => (group.filter ? group.filter[block] < 0 || smartRecordAccepted(row.source, group.filter[block]) : smartRecordAccepted(row.source, block)) : null;
  // kolory z reguł jak w tabeli: tylko zwykły widok i gdy są tam włączone (table.js cfMapForRender)
  const cf = cellStyleShowConditionalFormatting && !rows[0]?.isLongViewRow ? getSheetCFMap(currentSheetName) : null;
  // Tła z pliku i pasków tabeli Raport nie drukuje, więc jasny tekst z samej reguły zniknąłby na białej kartce.
  const onPaper = (/** @type {any} */ look, /** @type {any} */ row, /** @type {number} */ c) => (look?.fontColor && !look.fillColor && isLightColor(look.fontColor)
    && (row.cellStyles?.[c]?.hasCustomFill || tableBandColorAt(row.rowIndex0, currentStartCol + c)) ? { ...look, fontColor: null } : look);
  return {
    names,
    short,
    rows: rows.map((row, i) => ({
      look: cf && need.map((c) => onPaper(cf.at(row.rowIndex0, currentStartCol + c), row, c)),
      cells: need.map((c) => String(getDisplayValue(row, c) ?? "")),
      no: String((row.rowIndex0 ?? i) + 1),
      total: !!totals[i],
      source: row,
    })),
    fixed: plan ? map(plan.fixed) : [],
    rest: plan ? map(plan.rest) : [],
    groups,
    fields: plan ? plan.fields : [],
    repeating: !!(plan && plan.repeating),
    labelled: !!(plan && plan.labelled),
    accept,
  };
}

// Bloki do układów „Cykl jako wiersz” i „Bloki pod spodem”. Rozpoznane grupy albo odpowiedź użytkownika; gdy ich nie ma, bloki, które
// arkusz ma tylko dla wyglądu (różne kolumny pod scalonymi etykietami) — one nie łączą żadnych liczb.
function rpSheetGroups() {
  const s = swbStructure();
  const sheet = getActiveRepeatingGroup();
  const rows = s.groups.length ? s.groups : s.answer || sheet ? [] : s.guess;
  if (rows.length < 2) return s.answer ? null : sheet;
  const blocks = rows.map((g, i) => {
    const real = g.filter((c) => c >= 0);
    const startIndex = Math.min(...real);
    const endIndex = Math.max(...real);
    return { startIndex, endIndex, startAbs: currentStartCol + startIndex, endAbs: currentStartCol + endIndex, order: s.ids[i] ?? i + 1, valueIndexes: g };
  });
  // Filtr „Trybów auto” liczy bloki po swojemu, więc każda grupa wskazuje swój blok (-1 = filtr jej nie zna).
  return { blocks, filter: blocks.map((b) => (sheet?.blocks || []).findIndex((x) => b.valueIndexes.includes(x.startIndex) || (x.startIndex <= b.startIndex && x.endIndex >= b.startIndex))) };
}

function rpBuildGrid(d) {
  if (rpMode === "table") {
    const { model, cols } = rpTableSpec;
    rpTableSpec.grid = rpTableSpec.grid || rpMakeGrid({
      headers: model.headers,
      rows: model.rows.slice(0, RP_TABLE_MODE_MAX_ROWS), // limit w pozycjach arkusza, nie w cyklach
      cols,
      group: model.mode === "long" ? null : rpSheetGroups(),
      smart: true,
    });
    return rpTableSpec.grid;
  }
  if (!rpActiveSections().includes("data")) return null;
  return rpMakeGrid({
    headers: currentHeaders,
    rows: d.rowsList.slice(0, RP_MAX_DATA_ROWS), // limit w pozycjach arkusza, nie w cyklach
    cols: d.used.map((c) => c.c),
    group: rpSheetGroups(),
    complete: true,
    smart: rpScope.kind === "view",
  });
}

function rpGroupWord() {
  return (rpGrid && rpGrid.groups && SwbReportLayout.groupWord(rpGrid.groups.map((g) => g.label))) || t("rpGroupWord");
}

// „Grupa jako wiersz” z bieżącej siatki (liczone raz na ustawienie „Pomijaj puste”).
function rpLongGrid() {
  if (!rpGrid.long || rpGrid.long.skip !== rpPrefs.skipEmpty) {
    const long = SwbReportLayout.toLong(rpGrid, { word: rpGroupWord(), skipEmpty: rpPrefs.skipEmpty, accept: rpGrid.accept });
    rpGrid.long = { ...long, short: long.names, skip: rpPrefs.skipEmpty };
  }
  return rpGrid.long;
}

// Szerokości kolumn mierzone tą samą czcionką, którą rysuje je kartka: min = najdłuższa wartość,
// której nie wolno łamać, comfy = wygodna (długi opis zawija się w ok. 35–60 mm), pref = gdy jest miejsce.
const rpMeasureCtx = document.createElement("canvas").getContext("2d");
function rpDataPt() {
  return (rpPrefs.size === "large" ? 12.5 : 10.5) * RP_DATA_EM;
}
function rpWidthOf(grid, scale = 1) {
  const family = getComputedStyle(rpPageEl).fontFamily;
  const px = (rpDataPt() * 96) / 72;
  const key = `${px}|${family}`;
  if (!grid.measured || grid.measured.key !== key) {
    const textW = (s) => rpMeasureCtx.measureText(s).width;
    const wordW = (s) => Math.max(0, ...String(s).split(/\s+/).map(textW));
    rpMeasureCtx.font = `700 ${px}px ${family}`;
    const cols = grid.names.map((name, c) => ({ min: Math.max(wordW(name), wordW(grid.short[c])), full: textW(name) }));
    // pogrubienie z reguły kolorów jest szersze, więc takie teksty mierzymy pogrubione
    for (const bold of [false, true]) {
      rpMeasureCtx.font = `${bold ? 700 : 400} ${px}px ${family}`;
      cols.forEach((col, c) => {
        new Set(grid.rows.filter((row) => !!row.look?.[c]?.bold === bold).map((row) => row.cells[c].trim())).forEach((s) => {
          const w = textW(s);
          col.full = Math.max(col.full, w);
          col.min = Math.max(col.min, rpIsToken(s) ? w : wordW(s));
        });
      });
    }
    rpMeasureCtx.font = `400 ${px}px ${family}`;
    grid.measured = { key, cols, no: Math.max(textW("00000"), wordW(t("rpRowNo")) * 1.1) };
  }
  const mm = rpMmToPx;
  const pad = mm(4) + 2;
  return (c) => {
    if (c < 0) { const w = grid.measured.no * scale + pad; return { min: w, comfy: w, pref: w }; }
    const col = grid.measured.cols[c];
    const min = col.min * scale + pad;
    const full = col.full * scale + pad;
    return { min, comfy: Math.max(min, Math.min(full, mm(full > mm(250) ? 60 : 35))), pref: Math.max(min, Math.min(full, mm(90))) };
  };
}
function rpAvailPx(orient) {
  return rpMmToPx((orient === "landscape" ? 297 : 210) - 2 * rpMargin().h);
}
// Czy cała szerokość mieści się czytelnie: bez łamania krótkich wartości i nie mniejszą czcionką niż 8 pt.
function rpGridFits(grid, orient) {
  const width = rpWidthOf(grid, Math.min(1, RP_MIN_PT / rpDataPt()));
  return grid.names.reduce((sum, _, c) => sum + width(c).min, 0) <= rpAvailPx(orient);
}

// Układy do wyboru dla bieżącej tabeli; pusta lista = zwykła, wąska tabela i nic do wybierania.
// Przy „Auto” kartkę obraca sam wybór układu, więc lista nie może zależeć od tego, jak leży teraz:
// inaczej „Bloki pod spodem” obracały ją poziomo, tam wszystko się mieściło i wybór układu znikał.
function rpWholeFits() {
  return rpGridFits(rpGrid, rpOrientChoice() === "auto" ? "landscape" : rpOrient());
}
function rpLayouts() {
  if (!rpGrid) return [];
  const fits = rpWholeFits();
  const asRows = rpGrid.repeating && (rpGrid.names.length > RP_WIDE_COLS
    || !rpGridFits(rpGrid, rpOrientChoice() === "auto" ? "portrait" : rpOrient()));
  if (rpMode === "table") {
    if (fits) return asRows ? ["split", "rows"] : [];
    return asRows ? ["split", "rows", "fit"] : ["split", "fit"];
  }
  if (asRows) return ["rows", "blocks"];
  return fits ? [] : ["blocks", "short"];
}
function rpLayout() {
  const list = rpLayouts();
  const choice = rpMode === "table" ? rpTableLayout : rpPrefs.layout;
  return list.includes(choice) ? choice : list[0] || "plain";
}

function rpColRange(a, b) {
  return a === b ? t("rpColsOne", { a }) : t("rpColsRange", { a, b });
}

// Tabela z siatki. `band` = pasmo z planBands (ustalone szerokości) albo null = wszystkie kolumny
// (szerokości dobiera przeglądarka, jak w zwykłej tabeli).
function rpGridTable(grid, band = null, rowIdx = null) {
  const parts = band ? band.parts : grid.groups && grid.labelled
    ? rpWholeParts(grid)
    : [{ label: "", cols: grid.names.map((_, c) => c) }];
  const cols = [...(band ? band.repeat : []), ...parts.flatMap((p) => p.cols)];
  const table = rpEl("table", `rp-table${band ? " is-sized" : ""}`);
  if (band) {
    const group = rpEl("colgroup");
    band.widths.forEach((w) => { const col = rpEl("col"); col.style.width = `${w}px`; group.appendChild(col); });
    table.style.width = `${band.widths.reduce((a, w) => a + w, 0)}px`;
    table.appendChild(group);
  }
  const thead = rpEl("thead");
  const grouped = parts.some((p) => p.label);
  if (grouped) {
    const top = rpEl("tr", "rp-group-head");
    const cell = (label, span) => { const th = rpEl("th", label ? "rp-group" : "", label); th.colSpan = span; top.appendChild(th); };
    if (band) cell("", band.repeat.length);
    parts.forEach((p) => cell(p.label, p.cols.length));
    thead.appendChild(top);
  }
  const hrow = rpEl("tr");
  cols.forEach((c) => hrow.appendChild(rpEl("th", "", c < 0 ? t("rpRowNo") : (grouped ? grid.short : grid.names)[c])));
  thead.appendChild(hrow);
  const tight = new Set(band ? band.tight : []);
  const own = new Set(grid.fixed);
  const tbody = rpEl("tbody");
  (rowIdx || grid.rows.map((_, i) => i)).forEach((i) => {
    const row = grid.rows[i];
    const tr = rpEl("tr", row.more ? "has-more" : "");
    cols.forEach((c) => {
      const text = c < 0 ? row.no : row.cells[c];
      const cls = [tight.has(c) ? "is-break" : rpIsToken(text) ? "is-token" : ""];
      if (c === grid.groupCol) cls.push("rp-grp");
      else if (row.cont && own.has(c)) cls.push("rp-cont");
      const td = rpEl("td", cls.filter(Boolean).join(" "), text);
      if (c >= 0 && row.look && row.look[c]) { applyCfToCell(td, row.look[c]); td.classList.remove("cell-has-fill", "cell-light-text"); td.classList.add("rp-cf"); } // tamte klasy zmieniają odstępy w tabeli na ekranie
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  table.append(thead, tbody);
  return table;
}
// Cała szerokość z etykietami grup nad kolumnami; kolumny zostają w kolejności z arkusza.
function rpWholeParts(grid) {
  const of = new Map();
  grid.groups.forEach((g) => g.cols.forEach((c) => of.set(c, g.label)));
  const parts = [];
  grid.names.forEach((_, c) => {
    const label = of.get(c) || "";
    if (parts.length && parts[parts.length - 1].label === label) parts[parts.length - 1].cols.push(c);
    else parts.push({ label, cols: [c] });
  });
  return parts;
}

// „Bloki pod spodem”: kolejne sekcje z pełnymi grupami (albo kolejnymi kolumnami).
function rpAppendBlocks(sec, grid, { onlyFirst = false } = {}) {
  let bands = SwbReportLayout.planBands(grid, rpWidthOf(grid), rpAvailPx(rpOrient()));
  if (onlyFirst) {
    const shown = bands[0].cols.filter((c) => c >= 0).length;
    sec.appendChild(rpEl("p", "rp-note", t("rpDataColsCut", { shown, all: grid.names.length })));
    bands = bands.slice(0, 1);
  }
  const rows = SwbReportLayout.blockRows(grid, bands, rpPrefs.skipEmpty);
  if (bands.length > 1) rpSkipUseful = true;
  const skipped = [];
  bands.forEach((band, b) => {
    const label = SwbReportLayout.bandLabel(grid, band, rpColRange);
    if (b > 0 && !rows[b].length) { skipped.push(label); return; }
    if (bands.length > 1) {
      const h = rpEl("h3", "rp-h3 rp-band-title", label);
      if (rows[b].length < grid.rows.length) {
        h.appendChild(rpEl("span", "rp-band-info", t("rpBlockRows", { shown: rpNum(rows[b].length, 0), all: rpNum(grid.rows.length, 0) })));
      }
      sec.appendChild(h);
    }
    sec.appendChild(rpGridTable(grid, band, rows[b]));
  });
  if (skipped.length) sec.appendChild(rpEl("p", "rp-note", t("rpBlocksSkipped", { list: skipped.join(", ") })));
}

// „Podziel na strony”: każda kartka to osobna tabela — jedno pasmo kolumn i jeden zakres wierszy.
// Najpierw powstają pełne pasma (pomiar wysokości wierszy), potem rpCutPages tnie je na kartki.
// Druk, podgląd i „Pobierz PDF” dostają te same kartki, więc nie mogą się rozjechać.
let rpSplit = null; // { sec, grid, bands, note } — czeka na pocięcie po wstawieniu na kartkę
function rpAppendSplit(sec, grid) {
  const bands = SwbReportLayout.planBands(grid, rpWidthOf(grid), rpAvailPx(rpOrient()));
  const note = rpEl("p", "rp-note", rpSplitNote(bands.length, 999));
  sec.appendChild(note);
  bands.forEach((band, b) => {
    const page = rpEl("div", "rp-band-page");
    const n = grid.rows.length;
    const title = rpEl("p", "rp-band-title", SwbReportLayout.bandLabel(grid, band, rpColRange));
    title.appendChild(rpEl("span", "rp-band-info", rpSplitInfo(b, bands.length, n, n, n)));
    page.append(title, rpGridTable(grid, band));
    sec.appendChild(page);
  });
  rpSkipUseful = bands.length > 1 || rpSkipUseful;
  rpSplit = { sec, grid, bands, note };
}
function rpSplitNote(parts, skipped) {
  return `${t("rpSplitParts", { parts })}${skipped ? ` ${t("rpSplitSkipped", { n: skipped })}` : ""}`;
}
function rpSplitInfo(band, parts, from, to, all) {
  return t("rpSplitInfo", { part: band + 1, parts, from: rpNum(from, 0), to: rpNum(to, 0), all: rpNum(all, 0) });
}

function rpCutPages() {
  if (!rpSplit) return;
  const { sec, grid, bands, note } = rpSplit;
  rpSplit = null;
  const spare = rpMmToPx(1.5); // zapas: druk liczy ułamki pikseli trochę inaczej niż ekran
  const P = rpMmToPx(rpPageMm().h);
  const M = rpMmToPx(rpMargin().v);
  const full = Array.from(sec.querySelectorAll(".rp-band-page")).map((page) => {
    const table = page.querySelector("table");
    const rows = Array.from(table.tBodies[0].rows);
    return { page, table, rows, tall: rows.map(rpHeight), head: rows.length ? rpRelTop(rows[0]) - rpRelTop(page) : 0 };
  });
  // Wiersz ma tę samą wysokość w każdym paśmie, żeby kartki dało się położyć obok siebie.
  const heights = grid.rows.map((_, i) => Math.max(...full.map((f) => f.tall[i])));
  const head = Math.max(...full.map((f) => f.head));
  const room = P - 2 * M - head - spare;
  const chunks = SwbReportLayout.pageChunks(heights, P - M - rpRelTop(full[0].page) - head - spare, room);
  const { pages, skipped } = SwbReportLayout.splitPages(grid, bands, chunks, rpPrefs.skipEmpty);
  note.textContent = rpSplitNote(bands.length, skipped);
  const cut = pages.flatMap(({ band, from, to }) => {
    const { page, table, rows, tall } = full[band];
    const sheet = (list) => {
      const el = rpEl("div", "rp-band-page is-new");
      const title = page.firstElementChild.cloneNode(true);
      title.lastChild.textContent = rpSplitInfo(band, bands.length, from + 1, to, grid.rows.length);
      const part = /** @type {HTMLTableElement} */ (table.cloneNode(false));
      Array.from(table.children).forEach((ch) => { if (ch !== table.tBodies[0]) part.appendChild(ch.cloneNode(true)); });
      const body = rpEl("tbody");
      body.append(...list);
      part.appendChild(body);
      el.append(title, part);
      return el;
    };
    // Wiersz wyższy niż kartka (olbrzymi opis) stoi sam: jego tekst dzielimy na kolejne kartki.
    if (tall[from] > room) return rpSliceRow(rows[from], Math.ceil(tall[from] / (room * 0.9))).map((row) => sheet([row]));
    // Wyrównanie do olbrzyma z innego pasma dałoby tu puste strony, więc taki wiersz zostaje przy swojej wysokości.
    for (let r = from; r < to; r++) if (heights[r] <= room) rows[r].style.height = `${heights[r]}px`;
    return [sheet(rows.slice(from, to))];
  });
  if (chunks[0][1] > 0) cut[0].classList.remove("is-new");
  full.forEach((f) => f.page.remove());
  note.after(...cut);
}

// Jeden wiersz tabeli jako `n` wierszy: komórki wyższe niż n-ta część wiersza cięte równo, na spacjach,
// reszta tylko w pierwszym. Liczy się zmierzona wysokość, bo w wąskiej kolumnie i krótszy tekst jest wysoki.
function rpSliceRow(row, n) {
  const texts = Array.from(row.cells).map((c) => c.textContent);
  const range = document.createRange();
  const tall = Array.from(row.cells).map((c) => { range.selectNodeContents(c); return range.getBoundingClientRect().height; });
  const part1 = Math.max(...tall) / n;
  return Array.from({ length: n }, (_, k) => {
    const part = row.cloneNode(true);
    Array.from(part.cells).forEach((cell, c) => {
      const text = texts[c];
      const at = (i) => {
        if (i <= 0 || i >= n) return i <= 0 ? 0 : text.length;
        const raw = Math.round((text.length * i) / n);
        const space = text.lastIndexOf(" ", raw);
        return space > raw - 40 ? Math.max(0, space) : raw;
      };
      cell.textContent = tall[c] > part1 ? text.slice(at(k), at(k + 1)).trim() : k ? "" : text;
    });
    return part;
  });
}

function rpAppendLong(sec) {
  const long = rpLongGrid();
  rpSkipUseful = true;
  if (rpGridFits(long, rpOrient())) sec.appendChild(rpGridTable(long));
  else if (rpMode === "table") rpAppendSplit(sec, long);
  else rpAppendBlocks(sec, long);
  long.totals.forEach((row) => sec.appendChild(rpEl("p", "rp-total-line", SwbReportLayout.totalLine(rpGrid, row))));
}

const RP_KIND_LABEL = { num: "rpKindNum", date: "rpKindDate", text: "rpKindText", empty: "rpKindEmpty" };

// ── Podsumowanie: akapit z wniosków ─────────────────────────────────────────
// Bez AI: zakres + 3 pierwsze wnioski + ile uwag do sprawdzenia — te same zdania, co niżej,
// tylko jako akapit na górze kartki. Z AI (local-ai.js, przycisk na ekranie): asystent pisze
// płynniej z TYCH SAMYCH faktów; tekst wchodzi na kartkę tylko, gdy każda jego liczba
// występuje w faktach — inaczej zostaje wersja z reguł.
let rpSummaryAi = null; // { key, text }

function rpSummaryFacts(d) {
  const findings = rpFindings(d);
  const main = findings.filter((f) => !f.tone).slice(0, 3).map((f) => f.text);
  const warns = findings.filter((f) => f.tone === "warn");
  const scope = d.filtering
    ? t("rpSummaryScopeFiltered", { rows: rpNum(d.rows, 0), total: rpNum(d.total, 0) })
    : t("rpSummaryScope", { rows: rpNum(d.rows, 0) });
  return { scope, main, warns: warns.map((f) => f.text), key: [scope, ...main, ...warns.map((f) => f.text)].join("\n") };
}

function rpSummaryRuleText(facts) {
  const parts = [facts.scope, ...facts.main];
  if (facts.warns.length) parts.push(t("rpSummaryWarns", { n: facts.warns.length }));
  return parts.map((p) => p.trim().replace(/[.]?$/, ".")).join(" ");
}

function rpNumbersIn(text) {
  return (String(text).match(/\d[\d\s\u00a0.,]*\d|\d/g) || [])
    .map((n) => n.replace(/[\s\u00a0]/g, "").replace(/[.,]0+$/, "").replace(/[.,]$/, ""))
    .filter(Boolean);
}

async function rpSummaryWriteAi() {
  if (!rpData || typeof LocalAI === "undefined") return;
  if (!(await LocalAI.ensure({ reason: t("rpSummaryAiReason") }))) return;
  const facts = rpSummaryFacts(rpData);
  const factsText = [facts.scope, ...facts.main, ...facts.warns].join("\n");
  const btn = /** @type {HTMLButtonElement | null} */ (document.querySelector(".rp-summary-ai"));
  if (btn) { btn.disabled = true; btn.textContent = t("rpSummaryAiWorking"); }
  try {
    const text = (await LocalAI.generate({
      // dostrojone pod małe modele (docs/llm-bench/prompts.html, 2026-10-17: 0.8B 1/2 → 2/2)
      system: "Streszczasz podane fakty w 2–3 zdaniach po polsku. Przepisujesz liczby dokładnie tak, jak w faktach; nie dodajesz innych liczb, ocen ani przyczyn.",
      user: `Fakty:\n${factsText}\n\nStreszczenie:`,
      maxTokens: 220,
    })).trim();
    const known = new Set(rpNumbersIn(factsText));
    const unknown = rpNumbersIn(text).filter((n) => !known.has(n));
    if (!text || unknown.length) {
      rpSummaryAi = null;
      toast(t("rpSummaryAiRejected", { nums: unknown.join(", ") || "—" }), "warning");
    } else {
      rpSummaryAi = { key: facts.key, text };
    }
  } catch (err) {
    toast(t("aiFailed", { msg: err.message || err }), "warning");
  }
  rpRender();
}

const RP_BUILDERS = {
  summary(d) {
    const facts = rpSummaryFacts(d);
    const ai = rpSummaryAi && rpSummaryAi.key === facts.key ? rpSummaryAi.text : "";
    const sec = rpSection(t("rpSummaryTitle"), "rp-summary");
    sec.append(rpEl("p", "rp-summary-text", ai || rpSummaryRuleText(facts)));
    if (ai) sec.append(rpEl("p", "rp-summary-note", t("rpSummaryAiNote")));
    // przyciski tylko na ekranie (nie na wydruku)
    if (typeof LocalAI !== "undefined") {
      const row = rpEl("div", "rp-summary-actions rp-screen-only");
      const b = rpEl("button", "btn btn-sm ghost rp-summary-ai", ai ? t("rpSummaryRuleBtn") : t("rpSummaryAiBtn"));
      b.type = "button";
      b.addEventListener("click", () => {
        if (ai) { rpSummaryAi = null; rpRender(); } else rpSummaryWriteAi();
      });
      row.append(b);
      sec.append(row);
    }
    return sec;
  },
  tiles(d) {
    const el = rpEl("section", "rp-tiles");
    rpTiles(d).forEach((tile) => {
      // Długa liczba (np. „349 653 101,54”) nie może się łamać w środku — zamiast tego mniejsza czcionka.
      const len = String(tile.value ?? "").length;
      const long = tile.text ? "" : len > 15 ? " is-xlong" : len > 11 ? " is-long" : "";
      const box = rpEl("div", `rp-tile${tile.text ? " is-text" : ""}${long}`);
      box.append(rpEl("div", "rp-tile-label", tile.label), rpEl("div", "rp-tile-value", tile.value));
      if (tile.sub) box.append(rpEl("div", "rp-tile-sub", tile.sub));
      el.appendChild(box);
    });
    return el;
  },
  findings(d) {
    const sec = rpSection(t("rpFindingsTitle"), "rp-findings");
    const list = rpEl("ul", "rp-list");
    // Krótki raport ma się zmieścić na kartce — tam limit; w dłuższych wszystkie wnioski.
    const all = rpFindings(d);
    const shown = rpPrefs.preset === "short" ? all.slice(0, RP_MAX_FINDINGS) : all;
    shown.forEach((f) => list.appendChild(rpEl("li", f.tone ? `is-${f.tone}` : "", f.text)));
    sec.appendChild(list);
    return sec;
  },
  state(d) {
    const s = d.state;
    // Klasa rp-aggs = łamanie MIĘDZY częściami (każda .rp-agg w całości), jak w zestawieniach.
    const sec = rpSection(t("rpStateTitle"), "rp-aggs rp-state");
    sec.appendChild(rpEl("p", "rp-note", rpStateRuleText(s)));
    if (s.mode !== "activity") {
      const box = rpEl("div", "rp-agg");
      const parts = [["open", s.counts.open], ["closed", s.counts.closed], ["other", s.counts.other]].filter(([, n]) => n > 0);
      const bar = rpEl("div", "rp-stack");
      bar.setAttribute("aria-hidden", "true");
      parts.forEach(([k, n]) => {
        const seg = rpEl("div", `rp-stack-seg is-${k}`);
        seg.style.width = `${(n / s.total) * 100}%`;
        bar.appendChild(seg);
      });
      const legend = rpEl("div", "rp-stack-legend");
      parts.forEach(([k, n]) => {
        const item = rpEl("span", `rp-stack-key is-${k}`);
        item.append(rpEl("i", "rp-stack-dot"), rpEl("span", "", `${t(`rpState_${k}`)}: ${rpNum(n, 0)} (${rpPct(n, s.total)}%)`));
        legend.appendChild(item);
      });
      box.append(bar, legend);
      sec.appendChild(box);
    }
    if (s.buckets && s.ages.length >= 3) {
      const box = rpEl("div", "rp-agg");
      box.appendChild(rpEl("h3", "rp-h3", t("rpStateAges", { col: rpRoleNames(s.roles, "start") })));
      rpBars(box, s.buckets, s.ages.length);
      sec.appendChild(box);
    }
    const label = s.labelCol ? s.labelCol.name : t("rpColRow");
    // Bez pojęcia „otwarte” (sama kolumna daty) pokazujemy przynajmniej najnowsze wpisy.
    if (s.mode === "activity" && s.recent.length) {
      const box = rpEl("div", "rp-agg");
      box.appendChild(rpEl("h3", "rp-h3", t("rpStateRecent", { col: rpRoleNames(s.roles, "start") })));
      box.appendChild(rpTable([label, s.roles.start.name], s.recent.map((o) => [rpRowLabel(o.row, s.labelCol), rpDate(o.date)])));
      sec.appendChild(box);
    }
    if (s.openList.length) {
      const box = rpEl("div", "rp-agg");
      box.appendChild(rpEl("h3", "rp-h3", t("rpStateOldest")));
      const withStatus = s.mode === "status";
      const withWho = !!s.whoName;
      box.appendChild(rpTable(
        [label, ...(withStatus ? [s.status.col.name] : []), ...(withWho ? [s.whoName] : []), s.roles.start.name, t("rpColWaiting")],
        s.openList.map((o) => [
          rpRowLabel(o.row, s.labelCol),
          ...(withStatus ? [String(getDisplayValue(o.row, s.status.col.c) ?? "")] : []),
          ...(withWho ? [afShortSafe(o.who || "—", 30)] : []),
          rpDate(o.start),
          rpDaysLabel(o.age, 0),
        ]),
        { numCols: [2 + (withStatus ? 1 : 0) + (withWho ? 1 : 0)] },
      ));
      sec.appendChild(box);
    }
    if (s.overdue.length) {
      const box = rpEl("div", "rp-agg");
      box.appendChild(rpEl("h3", "rp-h3", t("rpStateOverdue", { col: rpRoleNames(s.roles, "due"), n: rpNum(s.overdue.length, 0) })));
      box.appendChild(rpTable(
        [label, s.roles.due.name, t("rpColLate")],
        s.overdue.slice(0, RP_STATE_MAX_ROWS).map((o) => [rpRowLabel(o.row, s.labelCol), rpDate(o.due), rpDaysLabel(o.late, 0)]),
        { numCols: [2] },
      ));
      sec.appendChild(box);
    }
    return sec;
  },
  compare(d) {
    const c = d.compare;
    const sec = rpSection(c.mode === "scope" ? t("rpCompareTitleScope") : t("rpCompareTitleCol", { col: c.groupCol.name }), "rp-aggs rp-compare");
    const note = c.mode === "scope"
      ? t("rpCompareNoteScope", { view: d.viewText, rows: rpNum(d.rows, 0), rest: rpNum(c.groups[1].n, 0) })
      : t("rpCompareNoteCol", { n: c.groups.length }) + (c.skipped ? ` ${t("rpCompareSkipped", { n: c.skipped })}` : "");
    sec.appendChild(rpEl("p", "rp-note", note));
    const ctx = c.ctx;
    const cols = [
      { h: c.mode === "scope" ? t("rpColGroup") : c.groupCol.name, v: (g) => g.label },
      { h: t("rpColRows"), v: (g) => rpNum(g.n, 0), num: true },
      { h: t("rpColShare"), v: (g) => `${rpPct(g.n, c.total)}%`, num: true },
      ...ctx.measures.map((m, i) => ({ h: t("rpCmpAvgOf", { col: m.name }), v: (g) => (g.measures[i] ? rpVal(m.col, g.measures[i].avg) : "—"), num: true })),
      ...(ctx.duration ? [{ h: t("rpCmpDurationShort"), v: (g) => (g.duration ? rpDaysLabel(g.duration.avg, 1) : "—"), num: true }] : []),
      ...(ctx.state ? [{ h: t("rpCmpOpenShort"), v: (g) => `${g.openPct}%`, num: true }] : []),
      { h: t("rpColComplete"), v: (g) => (Number.isFinite(g.complete) ? `${g.complete}%` : "—"), num: true, optional: true },
      ...(ctx.second ? [{ h: t("rpCmpTopOf", { col: ctx.second.name }), v: (g) => {
        if (!g.second || !g.second.nonEmpty) return "—";
        const top = Array.from(g.second.counts.values()).sort((a, b) => b.n - a.n)[0];
        return `${afShortSafe(top.label, 22)} (${rpPct(top.n, g.second.nonEmpty)}%)`;
      } }] : []),
    ];
    // Za dużo kolumn na pionowym A4 → najpierw wypada „Kompletność”.
    const shown = cols.length > 8 ? cols.filter((col) => !col.optional) : cols;
    const box = rpEl("div", "rp-agg");
    box.appendChild(rpTable(
      shown.map((col) => col.h),
      c.groups.map((g) => shown.map((col) => col.v(g))),
      { numCols: shown.map((col, i) => (col.num ? i : -1)).filter((i) => i >= 0) },
    ));
    sec.appendChild(box);
    return sec;
  },
  periods(d) {
    const m = d.periods;
    const sec = rpSection(t("rpPerTitle", { period: m.cur.label }), "rp-aggs rp-periods");
    const notes = [t("rpPerNote", { src: m.src.label, gran: t(`rpGran_${m.gran}`).toLowerCase() })];
    if (m.partial) notes.push(t(m.partialByData ? "rpPerPartialDataNote" : "rpPerPartialNote", { day: m.partialDay }));
    if (m.autoNote) notes.push(m.autoNote);
    sec.appendChild(rpEl("p", "rp-note", notes.join(" ")));
    // Tabela: miary × (ten okres, poprzedni, zmiana, średnia z 3, zmiana, rok wcześniej).
    const headers = [t("rpPerColMeasure"), m.cur.label, m.prev.label, t("rpPerColChange")];
    if (m.avg) headers.push(m.avg.label, t("rpPerColChange"));
    if (m.yoy) headers.push(m.yoy.label);
    const rowOf = (name, get, digits = 0, col = {}) => {
      const r = [name, rpVal(col, get(m.cur), digits), rpVal(col, get(m.prev), digits), rpChangeText(get(m.cur), get(m.prev), digits, col)];
      if (m.avg) r.push(rpVal(col, get(m.avg), 1), rpChangeText(get(m.cur), get(m.avg), 1, col));
      if (m.yoy) r.push(rpVal(col, get(m.yoy), digits));
      return r;
    };
    const body = [rowOf(t({ cycles: "rpPerRowCycles", dates: "rpPerRowDates" }[m.src.what] || "rpPerRowRows"), (x) => x.n)];
    if (m.cur.ends != null) body.push(rowOf(t("rpPerRowEnded", { col: m.src.endName || t("rpPerEndCycles") }), (x) => x.ends));
    m.measures.forEach((col, i) => body.push(rowOf(t("rpPerRowSum", { col: col.name }), (x) => x.sums[i], 2, col)));
    const box = rpEl("div", "rp-agg");
    box.appendChild(rpTable(headers, body, { numCols: headers.map((_, i) => i).filter((i) => i > 0) }));
    sec.appendChild(box);
    // Trend: ostatnie okresy, bieżący wyróżniony.
    if (m.trend.length >= 3) {
      const tb = rpEl("div", "rp-agg rp-trend");
      tb.appendChild(rpEl("h3", "rp-h3", t("rpPerTrend", { n: m.trend.length, gran: t(`rpGranPl_${m.gran}`) })));
      const total = m.trend.reduce((s2, x) => s2 + x.n, 0) || 1;
      rpBars(tb, m.trend.map((x) => [x.label, x.n]), total, { highlight: m.trend.findIndex((x) => x.hl), plain: true });
      sec.appendChild(tb);
    }
    return sec;
  },
  chart(d) {
    const { col, entries, total } = d.category;
    const sec = rpSection(t("rpChartTitle", { col: col.name }), "rp-chart");
    rpBars(sec, rpTopWithRest(entries, RP_MAX_BARS), total);
    return sec;
  },
  aggAuto(d) {
    const sec = rpSection(t("rpAggTitle"), "rp-aggs");
    d.aggs.forEach((a) => {
      const box = rpEl("div", "rp-agg");
      box.appendChild(rpEl("h3", "rp-h3", a.title));
      if (a.type === "byGroup") {
        const shown = a.entries.slice(0, RP_AGG_MAX_GROUPS);
        box.appendChild(rpTable(
          [t("rpColGroup"), t("rpColCount"), t("rpColSum"), t("rpColAvg"), t("rpColShare")],
          shown.map((e) => [e.label, rpNum(e.count, 0), rpFmtKind(e.sum, a.kind), rpFmtKind(e.average, a.kind), `${rpPct(e.sum, a.total)}%`]),
          { numCols: [1, 2, 3, 4] },
        ));
        if (a.entries.length > shown.length) box.appendChild(rpEl("p", "rp-note", t("rpAggMore", { n: a.entries.length - shown.length })));
      } else if (a.type === "duration") {
        const shown = a.entries.slice().sort((x, y) => y.average - x.average).slice(0, RP_AGG_MAX_GROUPS);
        box.appendChild(rpTable(
          [t("rpColGroup"), t("rpColCount"), t("rpColAvg"), t("rpColMedian"), t("rpColMax")],
          shown.map((e) => [e.label, rpNum(e.count, 0), rpFmtKind(e.average, "duration"), rpFmtKind(e.median, "duration"), rpFmtKind(e.max, "duration")]),
          { numCols: [1, 2, 3, 4] },
        ));
      } else if (a.type === "cross") {
        box.appendChild(rpCrossTable(a));
      }
      sec.appendChild(box);
    });
    return sec;
  },
  aggPanel(d) {
    const a = d.aggPanel;
    // Jeden wykres = jeden blok, który się nie łamie (inaczej tytuł z opisem zostaje sam na dole strony).
    const sec = rpSection(t("rpAggPanelTitle"), "rp-agg-panel");
    const how = t("rpAggPanelHow", {
      method: t(`rpAggMethod_${a.method}`),
      measure: a.measureNames.join(", "),
      groups: a.groups.join(" / "),
    });
    sec.appendChild(rpEl("p", "rp-note", a.wholeSheet && d.filtering ? `${how} ${t("rpAggPanelWhole")}` : how));
    const shown = a.entries.slice(0, RP_AGG_PANEL_MAX);
    const maxV = Math.max(1e-9, ...shown.map((e) => Math.abs(Number(e.primary) || 0)));
    shown.forEach((e) => {
      const row = rpEl("div", "rp-bar-row");
      const bar = rpEl("div", "rp-bar");
      const fill = rpEl("div", "rp-bar-fill");
      const v = Number(e.primary) || 0;
      // Daty (najwcześniej/najpóźniej) nie mają sensownej długości paska.
      fill.style.width = a.kind === "date" ? "0" : `${Math.max(2, Math.round((Math.abs(v) / maxV) * 100))}%`;
      bar.appendChild(fill);
      const value = typeof formatAggregationMetricValue === "function" ? formatAggregationMetricValue(v, a.kind) : rpNum(v);
      row.append(rpEl("div", "rp-bar-label", e.label), bar, rpEl("div", "rp-bar-value", value));
      sec.appendChild(row);
    });
    if (a.entries.length > shown.length) sec.appendChild(rpEl("p", "rp-note", t("rpAggMore", { n: a.entries.length - shown.length })));
    return sec;
  },
  months(d) {
    const dt = d.date;
    const grouped = dt.cols.length > 1;
    const sec = rpSection(t(grouped ? "rpMonthsTitleDates" : "rpMonthsTitle", { col: dt.name }), "rp-chart");
    const { known, shown, items, skipped } = rpMonthRows(dt.months);
    const notes = [];
    if (grouped) notes.push(t("rpMonthsHow", { n: rpNum(dt.total, 0), rows: rpNum(dt.rows, 0) }));
    if (shown < known.length) {
      const before = known.slice(0, -shown).reduce((sum, k) => sum + dt.months.get(k), 0);
      notes.push(t("rpMonthsLast", { n: shown, before: rpNum(before, 0) }));
    }
    if (skipped) notes.push(t("rpMonthsSkipped", { n: skipped }));
    if (notes.length) sec.appendChild(rpEl("p", "rp-note", notes.join(" ")));
    rpBars(sec, items, dt.total);
    return sec;
  },
  numbers(d) {
    const sec = rpSection(t("rpNumbersTitle"));
    if (d.numericTotal > d.numericCols.length) sec.appendChild(rpEl("p", "rp-note", t("rpNumbersMore", { shown: d.numericCols.length, all: d.numericTotal })));
    sec.appendChild(rpTable(
      [t("rpColColumn"), t("rpColCount"), t("rpColSum"), t("rpColAvg"), t("rpColMedian"), t("rpColMin"), t("rpColMax")],
      d.numericCols.map((s) => [s.col.name, rpNum(s.n, 0), ...[s.sum, s.avg, s.median, s.min, s.max].map((n) => rpVal(s.col, n))]),
      { numCols: [1, 2, 3, 4, 5, 6] },
    ));
    return sec;
  },
  categories(d) {
    const sec = rpSection(t("rpCategoriesTitle"), "rp-cats");
    const grid = rpEl("div", "rp-cat-grid");
    d.otherCategories.forEach(({ col, entries, total }) => {
      const box = rpEl("div", "rp-cat");
      box.appendChild(rpEl("h3", "rp-h3", col.name));
      rpBars(box, rpTopWithRest(entries, 5), total);
      grid.appendChild(box);
    });
    sec.appendChild(grid);
    return sec;
  },
  columns(d) {
    const sec = rpSection(t("rpColumnsTitle"));
    sec.appendChild(rpTable(
      [t("rpColColumn"), t("rpColKind"), t("rpColFill"), t("rpColUnique"), t("rpColTopValue")],
      d.cols.map((col) => {
        const top = col.groups.size ? rpGroupEntries(col)[0] : null;
        return [
          col.name,
          t(RP_KIND_LABEL[col.kind]),
          `${Math.round(col.fill * 100)}%`,
          rpNum(col.unique, 0),
          // Każda wartość raz (np. „Nr”) → „najczęstsza” nic nie znaczy.
          !top ? "—" : top[1] === 1 ? t("rpAllDistinct") : `${afShortSafe(top[0], 28)} (${rpNum(top[1], 0)})`,
        ];
      }),
      { numCols: [2, 3] },
    ));
    return sec;
  },
  data(d) {
    const sec = rpSection(t("rpDataTitle"), "rp-data");
    const shown = rpGrid.rows.length;
    if (d.rowsList.length > shown) sec.appendChild(rpEl("p", "rp-note", t("rpDataRowsCut", { shown: rpNum(shown, 0), all: rpNum(d.rowsList.length, 0) })));
    const layout = rpLayout();
    if (layout === "rows") rpAppendLong(sec);
    else if (layout === "plain") sec.appendChild(rpGridTable(rpGrid));
    else rpAppendBlocks(sec, rpGrid, { onlyFirst: layout === "short" });
    return sec;
  },
};

// Tabela krzyżowa z wyniku silnika grupującego po dwóch kolumnach („A / B”).
// Wiersze i kolumny: najliczniejsze, reszta zbiorczo w „inne”.
function rpCrossTable(a) {
  const rowsTot = new Map();
  const colsTot = new Map();
  const cell = new Map();
  a.entries.forEach((e) => {
    const [r, c] = e.groupLabels || [e.label, ""];
    rowsTot.set(r, (rowsTot.get(r) || 0) + e.count);
    colsTot.set(c, (colsTot.get(c) || 0) + e.count);
    cell.set(`${r}\u0000${c}`, e.count);
  });
  const top = (m, n) => Array.from(m.entries()).sort((x, y) => y[1] - x[1]).slice(0, n).map(([k]) => k);
  const rows = top(rowsTot, RP_AGG_MAX_GROUPS);
  const cols = top(colsTot, RP_AGG_MAX_CROSS_COLS);
  const colOther = colsTot.size > cols.length;
  const headers = [a.rowsName, ...cols, ...(colOther ? [t("rpChartOther")] : []), t("rpColTotal")];
  const body = rows.map((r) => {
    const vals = cols.map((c) => cell.get(`${r}\u0000${c}`) || 0);
    const other = rowsTot.get(r) - vals.reduce((x, y) => x + y, 0);
    return [r, ...vals.map((v) => (v ? rpNum(v, 0) : "·")), ...(colOther ? [other ? rpNum(other, 0) : "·"] : []), rpNum(rowsTot.get(r), 0)];
  });
  const numCols = headers.map((_, i) => i).filter((i) => i > 0);
  return rpTable(headers, body, { numCols });
}

function afShortSafe(text, max) {
  const str = String(text || "").replace(/\s+/g, " ").trim();
  return str.length > max ? `${str.slice(0, max - 1)}…` : str;
}

function rpSectionAvailable(sec, d) {
  return !sec.has || sec.has(d);
}

// Sekcje wybrane presetem albo ręcznie (bez dokładki z kąta).
function rpBaseSections() {
  return rpPrefs.preset !== "custom" && RP_PRESETS[rpPrefs.preset]
    ? RP_PRESETS[rpPrefs.preset]
    : rpPrefs.sections;
}

// + sekcja kąta (Stan teraz / Porównanie) — zawsze, niezależnie od długości raportu.
function rpActiveSections() {
  const base = rpBaseSections();
  const extra = RP_ANGLE_SECTION[rpPrefs.angle];
  if (!extra || base.includes(extra)) return base;
  const set = new Set([...base, extra]);
  return RP_SECTIONS.map((sec) => sec.id).filter((id) => set.has(id));
}

// ── Panel „Zawartość”: presety + lista sekcji ───────────────────────────────

function rpRenderContentPanel() {
  if (!rpPresetsEl || !rpSectionListEl || !rpData) return;
  rpPresetsEl.querySelectorAll("[data-preset]").forEach((/** @type {HTMLElement} */ btn) => {
    btn.setAttribute("aria-pressed", btn.dataset.preset === rpPrefs.preset ? "true" : "false");
  });
  const customEl = document.getElementById("rpPresetCustom");
  if (customEl) customEl.classList.toggle("hidden", rpPrefs.preset !== "custom");
  if (rpContentBtn) {
    const name = rpPrefs.preset === "custom" ? t("rpPresetCustom") : t(`rpPreset_${rpPrefs.preset}`);
    const angle = rpPrefs.angle !== "overview" ? `${t(`rpAngle_${rpPrefs.angle}`)} · ` : "";
    rpContentBtn.textContent = t("rpContentBtn", { preset: `${angle}${name}` });
  }
  rpRenderAnglePanel();
  const active = rpActiveSections();
  const forced = RP_ANGLE_SECTION[rpPrefs.angle];
  rpSectionListEl.replaceChildren();
  RP_SECTIONS.forEach((sec) => {
    const available = rpSectionAvailable(sec, rpData);
    const label = rpEl("label", `rp-sec${available ? "" : " is-unavailable"}`);
    const cb = rpEl("input");
    cb.type = "checkbox";
    cb.value = sec.id;
    cb.checked = available && active.includes(sec.id); // „brak w tym arkuszu” nie może wyglądać na zaznaczone
    cb.disabled = !available || sec.id === forced;
    cb.addEventListener("change", () => rpToggleSection(sec.id, cb.checked));
    const text = rpEl("span", "rp-sec-text", t(sec.label));
    label.append(cb, text);
    if (available && sec.id === forced) label.appendChild(rpEl("span", "rp-sec-why", t("rpSecFromAngle")));
    // Sekcja bez danych zostaje na liście (żeby było wiadomo, że istnieje), ale mówi czemu jej nie ma.
    if (!available) label.appendChild(rpEl("span", "rp-sec-why", t("rpSecUnavailable")));
    rpSectionListEl.appendChild(label);
  });
  rpRenderChartPick();
}

// Wybór kąta + (dla porównania) „co z czym”. Każdy kąt mówi, co wykrył albo czemu go nie ma.
function rpRenderAnglePanel() {
  const box = document.getElementById("rpAngles");
  if (!box || !rpData) return;
  const d = rpData;
  const head = rpEl("div", "rp-angle-row");
  head.appendChild(rpEl("span", "rp-angle-label", t("rpAngleLabel")));
  const chips = rpEl("div", "rp-presets");
  chips.setAttribute("role", "group");
  chips.setAttribute("aria-label", t("rpAngleLabel"));
  const avail = { overview: true, state: !!d.state, compare: !!d.compare, periods: !!d.periods };
  RP_ANGLES.forEach((a) => {
    const btn = rpEl("button", "rp-preset", t(`rpAngle_${a}`));
    btn.type = "button";
    btn.dataset.angle = a;
    btn.setAttribute("aria-pressed", rpPrefs.angle === a ? "true" : "false");
    btn.setAttribute("data-hint", t(`rpAngleHint_${a}`));
    if (!avail[a]) {
      btn.disabled = true;
      btn.setAttribute("data-hint", t(a === "state" && swbStructure().question ? "rpAngleNoStructure" : `rpAngleNo_${a}`));
    }
    btn.addEventListener("click", () => rpSetAngle(a));
    chips.appendChild(btn);
  });
  head.appendChild(chips);
  const parts = [head];
  let info = "";
  if (rpPrefs.angle === "state") info = d.state ? rpStateRuleText(d.state) : t(swbStructure().question ? "rpAngleNoStructure" : "rpAngleNo_state");
  if (rpPrefs.angle === "compare") {
    if (!d.compare) info = t("rpAngleNo_compare");
    else {
      const row = rpEl("label", "rp-field rp-compare-pick");
      row.appendChild(rpEl("span", "", t("rpComparePick")));
      const sel = rpEl("select");
      sel.id = "rpCompareBy";
      d.compare.options.forEach((o) => {
        const opt = rpEl("option", "", o.label);
        opt.value = o.id;
        sel.appendChild(opt);
      });
      sel.value = d.compare.optId;
      sel.addEventListener("change", () => rpSetCompareBy(sel.value));
      row.appendChild(sel);
      parts.push(row);
    }
  }
  if (rpPrefs.angle === "periods") {
    const m = d.periods;
    if (!m) info = t("rpAngleNo_periods");
    else {
      // Trzy ręczne poprawki zgadnięcia: skąd czas, jaki okres, który okres porównać.
      const pickRow = rpEl("div", "rp-angle-row rp-period-picks");
      const addSelect = (labelKey, id, options, value, onChange) => {
        const lab = rpEl("label", "rp-field");
        lab.appendChild(rpEl("span", "", t(labelKey)));
        const sel = rpEl("select");
        sel.id = id;
        options.forEach(([v, text]) => { const o = rpEl("option", "", text); o.value = v; sel.appendChild(o); });
        sel.value = value;
        sel.addEventListener("change", () => onChange(sel.value));
        lab.appendChild(sel);
        pickRow.appendChild(lab);
      };
      addSelect("rpPerPickSrc", "rpPeriodSrc", m.sources.map((x) => [x.id, x.label]), m.src.id, (v) => rpSetPeriodPick({ src: v }));
      addSelect("rpPerPickGran", "rpPeriodGran", m.allowed.map((g) => [g, t(`rpGran_${g}`) + (g === m.autoGran ? ` ${t("rpPerAuto")}` : "")]), m.gran, (v) => rpSetPeriodPick({ gran: v }));
      addSelect("rpPerPickAnchor", "rpPeriodAnchor", m.periods.map((x) => [x.key, x.label]), m.anchorKey, (v) => rpSetPeriodPick({ anchor: v }));
      parts.push(pickRow);
      const notes = [];
      if (m.autoNote) notes.push(`${m.autoNote} ${t("rpPerPickAnother")}`);
      if (m.scopeCut) notes.push(t("rpPerScopeCut", { day: m.scopeCut }));
      info = notes.join(" ");
    }
  }
  if (info) parts.push(rpEl("p", `rp-angle-info${d.periods && d.periods.scopeCut && rpPrefs.angle === "periods" ? " is-warn" : ""}`, info));
  box.replaceChildren(...parts);
}

function rpSetPreset(preset) {
  if (!RP_PRESETS[preset]) return;
  rpPrefs.preset = preset;
  rpPrefs.sections = RP_PRESETS[preset].slice();
  rpSavePrefs();
  rpRender();
}

// Ręczna zmiana = „Własny”. Startujemy od tego, co było widać, więc nic nie przeskakuje.
function rpToggleSection(id, on) {
  const next = new Set(rpBaseSections());
  if (on) next.add(id);
  else next.delete(id);
  rpPrefs.sections = RP_SECTIONS.map((sec) => sec.id).filter((x) => next.has(x));
  const match = Object.keys(RP_PRESETS).find((k) => RP_PRESETS[k].join() === rpPrefs.sections.join());
  rpPrefs.preset = match || "custom";
  rpSavePrefs();
  rpRender();
}

function rpToggleContentPanel(force) {
  if (!rpContentPanelEl) return;
  const open = typeof force === "boolean" ? force : rpContentPanelEl.classList.contains("hidden");
  rpContentPanelEl.classList.toggle("hidden", !open);
  if (rpContentBtn) rpContentBtn.setAttribute("aria-expanded", open ? "true" : "false");
  if (open && rpLookBtn?.offsetParent) rpToggleLook(false); // telefon: jeden panel naraz, inaczej nie widać kartki
  if (open) rpFit();
}

// ── Podgląd: skalowanie kartki do okna + „czy mieści się na 1 stronie” ──────

function rpMmToPx(mm) {
  return (mm * 96) / 25.4;
}

function rpFit() {
  if (!rpIsOpen || !rpPageEl || !rpWrapEl || !rpStageEl) return;
  const pageW = rpMmToPx(rpPageMm().w);
  const avail = Math.max(200, rpStageEl.clientWidth - 24);
  const scale = Math.min(1, avail / pageW);
  rpPageEl.style.transform = scale < 1 ? `scale(${scale})` : "";
  rpMeasureScale = scale;
  const pages = rpPaginate();
  const h = rpPageEl.offsetHeight;
  rpWrapEl.style.width = `${Math.round(pageW * scale)}px`;
  rpWrapEl.style.height = `${Math.round(h * scale)}px`;
  if (rpFitNoteEl) {
    rpFitNoteEl.textContent = pages > 1 ? t(rpPluralKey("rpFitPages", pages), { n: pages }) : t("rpFitOne");
    rpFitNoteEl.classList.toggle("is-warn", pages > 1);
  }
}

// ── Tabele za szerokie na kartkę → pomniejszenie (jak „dopasuj do strony” w Excelu) ──
// Słowa łamią się tylko na spacjach. Gdy tabela i tak nie mieści się w szerokości kartki
// (dużo kolumn + szerokie marginesy + duży tekst), pomniejszamy czcionkę TEJ tabeli krokami
// po 5% jej zwykłej czcionki, zamiast łamać słowa w środku („Zakończon-e”). Dopiero gdy nawet
// najmniejsza (0,65 tekstu kartki, ok. 6,8 pt) nie pomoże (bardzo długie słowa/adresy),
// dopuszczamy łamanie w środku słowa (.is-tight).
const RP_TABLE_MIN_EM = 0.65;
const RP_FIT_MIN_EM = 0.38; // „Zmieść na szerokość” w PDF: ok. 4 pt, bo to świadomy wybór całej szerokości

function rpFitTables() {
  rpPageEl.querySelectorAll("table.rp-table").forEach((/** @type {HTMLElement} */ table) => {
    const box = table.parentElement;
    const avail = box.clientWidth;
    table.classList.remove("is-tight");
    table.style.fontSize = "";
    box.querySelectorAll(":scope > .rp-shrunk-note").forEach((n) => n.remove());
    if (table.dataset.fit) { table.classList.remove("is-sized"); table.querySelector("colgroup")?.remove(); }
    if (!avail || table.offsetWidth <= avail + 0.5) return;
    // Procent w notce liczymy od zwykłej czcionki tej tabeli, a nie od tekstu kartki.
    const base = parseFloat(getComputedStyle(table).fontSize);
    const minScale = Math.min(1, (parseFloat(getComputedStyle(box).fontSize) * (table.dataset.fit ? RP_FIT_MIN_EM : RP_TABLE_MIN_EM)) / base);
    // Szerokość maleje najwyżej proporcjonalnie do czcionki, więc większych kroków nie ma po co mierzyć.
    let scale = Math.max(minScale, 1 - 0.05 * Math.floor((1 - avail / table.offsetWidth) / 0.05));
    if (scale < 1) table.style.fontSize = `${base * scale}px`;
    while (table.offsetWidth > avail + 0.5 && scale > minScale + 0.001) {
      scale = Math.max(minScale, scale - 0.05);
      table.style.fontSize = `${base * scale}px`;
    }
    if (table.offsetWidth > avail + 0.5) table.classList.add("is-tight");
    const note = document.createElement("p");
    note.className = "rp-note rp-shrunk-note";
    note.textContent = t("rpTableShrunk", { pct: Math.round(scale * 100) });
    table.after(note);
    if (table.dataset.fit) rpFreezeCols(/** @type {HTMLTableElement} */ (table));
  });
}

// Zamraża zmierzone szerokości kolumn: bez tego każda przekładka strony liczyłaby od nowa
// szerokości całej tabeli (563 wiersze × 33 kolumny = 10 s na podgląd).
function rpFreezeCols(table) {
  const row = table.tBodies[0]?.rows[0];
  if (!row) return;
  const total = row.getBoundingClientRect().width;
  const group = document.createElement("colgroup");
  Array.from(row.cells).forEach((cell) => {
    const col = document.createElement("col");
    col.style.width = `${(cell.getBoundingClientRect().width / total) * 100}%`;
    group.appendChild(col);
  });
  table.prepend(group);
  table.classList.add("is-sized");
}

// ── Podgląd stronami (= wydruk) ──
// Drukarka nie drukuje przy samej krawędzi kartki (słabsze nawet 5–6 mm), więc każda
// strona ma bezpieczny margines (rpMargin().v) u góry i u dołu (@page) oraz
// 15 mm po bokach (padding kartki). Podgląd pokazuje DOKŁADNIE te strony: łamiemy treść
// tak, jak zrobi to przeglądarka przy druku, i w miejscach podziału wstawiamy przekładki
// (tylko na ekranie) — koniec strony z marginesem, szara przerwa między kartkami,
// margines nowej strony. Dzięki temu widać, że nic nie leży przy krawędzi.
// Zasady łamania (jak w druku): bloki z break-inside: avoid przechodzą w całości na
// następną stronę; zestawienia łamią się między tabelami; tabela danych między wierszami,
// z powtórzonym nagłówkiem. Liczba stron wychodzi przy okazji (test porównuje ją z PDF).

// Pomiary UŁAMKOWE (getBoundingClientRect). offsetTop/offsetHeight zaokrąglają do pełnych
// pikseli — przy 40 wierszach tabeli na stronę błąd sumował się do ~1 wiersza i podgląd
// łamał stronę w innym miejscu niż druk. Dzielimy przez skalę podglądu (transform).
let rpMeasureScale = 1;
function rpRelTop(el) {
  return (el.getBoundingClientRect().top - rpPageEl.getBoundingClientRect().top) / rpMeasureScale;
}
function rpHeight(el) {
  return el.getBoundingClientRect().height / rpMeasureScale;
}

// Jednostki, których druk nie rozetnie, w kolejności. `start` = od czego zaczyna się nowa
// strona (tytuł sekcji jedzie razem z pierwszym elementem), `row` = wiersz tabeli danych.
function rpPrintUnits() {
  const units = [];
  const isGap = (el) => el.classList.contains("rp-sheet-gap") || el.classList.contains("rp-gap-row") || el.classList.contains("rp-head-repeat") || el.classList.contains("rp-sheet-band");
  Array.from(rpPageEl.children).forEach((el) => {
    if (isGap(el)) return;
    if (!el.matches(".rp-aggs, .rp-data")) { units.push({ start: el, end: el }); return; }
    let lead = null;
    let leadEnd = null;
    Array.from(el.children).forEach((ch) => {
      if (isGap(ch)) return;
      if (ch.matches(".rp-h2, .rp-h3, .rp-note")) { lead = lead || ch; leadEnd = ch; return; }
      if (ch.matches("table") && el.matches(".rp-data") && ch.tBodies[0]) {
        Array.from(ch.tBodies[0].rows).forEach((tr, i) => {
          if (isGap(tr)) return;
          units.push(i === 0 ? { start: lead || ch, end: tr } : { start: tr, end: tr, row: tr, table: ch });
        });
      } else {
        const newPage = ch.classList.contains("is-new");
        // Kartka wymuszona od nowej strony nie zabiera ze sobą notki: w druku notka zostaje przed nią.
        if (newPage && lead) { units.push({ start: lead, end: leadEnd }); lead = null; }
        units.push({ start: lead || ch, end: ch, newPage });
      }
      lead = null;
    });
    // Notka PO tabeli (np. „tabela pomniejszona…”) też musi zmieścić się na stronie.
    if (lead) units.push({ start: lead, end: leadEnd });
  });
  return units;
}

function rpClearSheetGaps() {
  rpPageEl.querySelectorAll(".rp-sheet-gap, .rp-gap-row, .rp-head-repeat, .rp-sheet-band").forEach((el) => el.remove());
  rpPageEl.style.minHeight = "";
}

// Szara przerwa między kartkami = osobna warstwa na KARTCE (nie w przekładce): zawsze na
// całą szerokość, także gdy podział wypada w środku tabeli (komórka tabeli przycinała
// pasek do szerokości tabeli i dawała mu tło wiersza).
function rpGapBand(boundary, gapH, nextPage) {
  const band = document.createElement("div");
  band.className = "rp-sheet-band";
  band.setAttribute("aria-hidden", "true");
  band.style.top = `${boundary}px`;
  band.style.height = `${gapH}px`;
  band.dataset.label = t("rpPageGuide", { n: nextPage });
  return band;
}

// Ustaw wysokości przekładek tak, żeby każdy `target` zaczynał się DOKŁADNIE na górze obszaru druku.
// Dwa przebiegi: pierwszy zgrubnie, drugi koryguje ułamki (zaokrąglenia układu, marginesy).
// Wszystkie naraz (najpierw pomiary, potem zapis): osobno każda przekładka przeliczała układ całej
// tabeli i 3000 wierszy liczyło się pół minuty.
function rpSettle(gaps) {
  for (let pass = 0; pass < 2; pass++) {
    const miss = gaps.map((g) => g.want - rpRelTop(g.target));
    gaps.forEach((g, i) => {
      g.h = Math.max(0, g.h + miss[i] - (i ? miss[i - 1] : 0));
      g.spacer.style.height = `${g.h}px`;
    });
  }
}

function rpPaginate() {
  rpClearSheetGaps();
  const px = rpMmToPx;
  const P = px(rpPageMm().h);
  const G = px(RP_SHEET_GAP_MM);
  const M = px(rpMargin().v);
  const pageEnd = (k) => k * (P + G) + P - M;      // dół obszaru druku strony k
  const contentTop = (k) => k * (P + G) + M;       // góra obszaru druku strony k
  let k = 0;
  const bands = [];
  const foot = rpPageEl.querySelector(".rp-foot");
  if (foot) foot.classList.remove("is-dropped");
  // Pomiary raz, przed wstawianiem; `shift` = o ile przekładki zsunęły dalszą treść.
  const units = rpPrintUnits().map((u) => ({ u, top0: rpRelTop(u.start), bottom0: rpRelTop(u.end) + rpHeight(u.end) }));
  const heads = new Map(units.filter((x) => x.u.table?.tHead).map((x) => [x.u.table, null]));
  heads.forEach((_, table) => heads.set(table, { all: rpHeight(table.tHead), rows: Array.from(table.tHead.rows).map(rpHeight) }));
  const gaps = [];
  let shift = 0;
  units.forEach(({ u, top0, bottom0 }) => {
    const top = top0 + shift;
    const bottom = bottom0 + shift;
    // Bez tolerancji „na plus”: blok kończący się ułamek piksela za granicą druk przenosi dalej
    // (tak wylądowała sama stopka na nowej stronie, choć podgląd mówił, że się mieści).
    if (!u.newPage && bottom <= pageEnd(k) - 0.5) return;
    // Stopka (jedna linijka „raport policzony na tym urządzeniu”) nie jest warta osobnej
    // kartki papieru — gdy nie mieści się na ostatniej stronie, po prostu jej nie ma
    // (także w druku i w PDF: klasa działa wszędzie).
    if (u.start === foot) {
      foot.classList.add("is-dropped");
      return;
    }
    if (!u.newPage && top <= contentTop(k) + 1) {
      // Blok wyższy niż strona, już stoi na górze strony — druk i tak go potnie.
      while (bottom > pageEnd(k) + 0.5) k += 1;
      return;
    }
    k += 1;
    const boundary = (k - 1) * (P + G) + P;
    if (u.row) {
      // Wiersz tabeli: przekładka-wiersz + powtórzony nagłówek (jak thead w druku).
      const cols = u.row.cells.length || 1;
      const gapRow = document.createElement("tr");
      gapRow.className = "rp-gap-row";
      gapRow.setAttribute("aria-hidden", "true");
      const td = document.createElement("td");
      td.colSpan = cols;
      const filler = document.createElement("div");
      filler.className = "rp-gap-filler";
      td.appendChild(filler);
      gapRow.appendChild(td);
      u.row.parentNode.insertBefore(gapRow, u.row);
      const head = heads.get(u.table);
      Array.from(u.table.tHead ? u.table.tHead.rows : []).forEach((headRow, i) => {
        // Kopia nagłówka ze ZWYKŁYCH komórek (td.rp-th): ogólne style apki dla <th> w <tbody>
        // (numery wierszy głównej tabeli) rozciągały kopię z <th> do ~47 px zamiast 28 px —
        // i podgląd mieścił na stronie o wiersz mniej niż druk. Wysokość = prawdziwy thead.
        const clone = document.createElement("tr");
        clone.className = `rp-head-repeat ${headRow.className}`.trim();
        clone.setAttribute("aria-hidden", "true");
        Array.from(headRow.cells).forEach((th) => {
          const td = document.createElement("td");
          td.className = `rp-th ${th.className}`.trim();
          td.colSpan = th.colSpan;
          td.textContent = th.textContent;
          clone.appendChild(td);
        });
        clone.style.height = `${head.rows[i]}px`;
        u.row.parentNode.insertBefore(clone, u.row);
      });
      // Mierzymy do WIERSZA, nie do kopii nagłówka: kopie są o ułamek piksela wyższe od thead, a na
      // stronie z 23 wierszami „na styk” ten ułamek wypychał ostatni wiersz inaczej niż w druku.
      gaps.push({ spacer: filler, target: u.row, want: contentTop(k) + (head ? head.all : 0), h: 0 });
      bands.push(rpGapBand(boundary, G, k + 1));
    } else {
      const gap = document.createElement("div");
      gap.className = "rp-sheet-gap";
      gap.setAttribute("aria-hidden", "true");
      u.start.parentNode.insertBefore(gap, u.start);
      gaps.push({ spacer: gap, target: u.start, want: contentTop(k), h: 0 });
      bands.push(rpGapBand(boundary, G, k + 1));
    }
    // Wyższy niż cała kartka (olbrzymi opis): druk potnie go na kolejne strony, więc liczymy je też tutaj.
    shift = gaps[gaps.length - 1].want - top0;
    while (bottom0 + shift > pageEnd(k) + 0.5) k += 1;
  });
  rpSettle(gaps);
  // Warstwy dopiero na końcu — absolutne, nie ruszają układu, więc pomiary wyżej są czyste.
  bands.forEach((b) => rpPageEl.appendChild(b));
  const pages = k + 1;
  rpPageCount = pages;
  rpPageEl.style.minHeight = `${Math.round(pages * (P + G) - G)}px`;
  return pages;
}

// ── Kontrolki wyglądu ───────────────────────────────────────────────────────

function rpSyncControls() {
  if (rpStyleEl) rpStyleEl.value = rpPrefs.style;
  if (rpMarginEl) rpMarginEl.value = rpPrefs.margin;
  if (rpOrientEl) rpOrientEl.value = rpOrientChoice();
  rpSyncLayoutControls();
  // W trybie tabeli nie ma sekcji do wybierania.
  if (rpContentBtn) rpContentBtn.classList.toggle("hidden", rpMode === "table");
  if (rpAccentsEl) {
    rpAccentsEl.querySelectorAll("[data-accent]").forEach((/** @type {HTMLButtonElement} */ btn) => {
      const on = btn.dataset.accent === rpPrefs.accent;
      btn.setAttribute("aria-pressed", on ? "true" : "false");
      // Styl „Oszczędny” drukuje w czerni — kolor nic by nie zmienił, więc go wyłączamy
      // zamiast udawać, że działa.
      btn.disabled = rpPrefs.style === "ink";
    });
  }
  if (rpSizeBtn) {
    rpSizeBtn.textContent = rpPrefs.size === "large" ? "A+" : "A";
    rpSizeBtn.setAttribute("aria-pressed", rpPrefs.size === "large" ? "true" : "false");
  }
}

// „Układ” i „Pomijaj puste” widać tylko wtedy, gdy mają co zmieniać (szeroka tabela na kartce).
function rpSyncLayoutControls() {
  const list = rpLayouts();
  const labels = {
    rows: () => t("rpLayoutRows", { word: rpGroupWord() }),
    blocks: () => t("rpLayoutBlocks"),
    split: () => t(rpWholeFits() ? "rpLayoutWhole" : "rpLayoutSplit"),
    fit: () => t("rpLayoutFit"),
    short: () => t("rpLayoutShort"),
  };
  if (rpLayoutEl) {
    rpLayoutEl.replaceChildren(...list.map((id) => new Option(labels[id](), id)));
    rpLayoutEl.value = rpLayout();
  }
  if (rpLayoutFieldEl) rpLayoutFieldEl.classList.toggle("hidden", !list.length);
  if (rpSkipEmptyEl) rpSkipEmptyEl.checked = rpPrefs.skipEmpty;
  if (rpSkipFieldEl) rpSkipFieldEl.classList.toggle("hidden", !rpSkipUseful);
}

// Nasłuchy przycisków paska — rejestrowane RAZ. Dawniej stały w środku rpSyncControls
// (wołanego przy każdym renderze), więc po N odświeżeniach klik przełączał panel N razy:
// „Zawartość” / „Wygląd” czasem nic nie robiły, a preset przeliczał raport N razy.
if (rpContentBtn) rpContentBtn.addEventListener("click", () => rpToggleContentPanel());
const rpLookBtn = document.getElementById("rpLookBtn");
function rpToggleLook(open = !rpOverlayEl.classList.contains("look-open")) {
  rpOverlayEl.classList.toggle("look-open", open);
  rpLookBtn?.setAttribute("aria-expanded", open ? "true" : "false");
  if (open) rpToggleContentPanel(false);
}
rpLookBtn?.addEventListener("click", () => { rpToggleLook(); rpFit(); });
if (rpPresetsEl) {
  rpPresetsEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-preset]"));
    if (btn) rpSetPreset(btn.dataset.preset);
  });
}

function rpSetPref(key, value) {
  rpPrefs[key] = value;
  rpSavePrefs();
  rpRender();
}

// ── Otwarcie / zamknięcie / druk ────────────────────────────────────────────

function rpBackgroundInert(on) {
  document.querySelectorAll(".app, .hero-overlay").forEach((el) => {
    if (on) el.setAttribute("inert", "");
    else el.removeAttribute("inert");
  });
}

// Podgląd albo powód, dlaczego go nie ma: bez tego błąd w liczeniu wyglądał jak przycisk, który nic nie robi.
function rpTryOpen(build) {
  try {
    build();
    rpShowOverlay();
  } catch (e) {
    closeReport();
    console.warn("Raport", e);
    toast(t("rpOpenFailed", { sheet: currentSheetName || "" }), "error", { details: e?.message });
  }
}

function openReport() {
  if (!rpOverlayEl) return;
  if (!workbook || !Array.isArray(currentHeaders) || !currentHeaders.length) {
    toast(t("rpOpenNoFile"), "warning");
    return;
  }
  if (!Array.isArray(baseRows) || !baseRows.some(swbRowHasData)) {
    toast(t("rpOpenNoRows", { sheet: currentSheetName || "" }), "warning");
    return;
  }
  rpTryOpen(rpBuildReport);
}

function rpBuildReport() {
  rpLoadPrefs();
  rpMode = "report";
  rpTableSpec = null;
  // Zakres pamiętany dla tego arkusza (na tę sesję). Zapytanie, które po zmianach w danych nic
  // nie łapie, i pusta tabela → raport liczy cały arkusz i mówi o tym przy pasku zakresu.
  rpScopeMsg = "";
  rpScopeCustomOpen = false;
  rpScope = rpScopeBySheet.get(rpSheetId()) || { kind: "view", q: "" };
  if (rpScope.kind === "query" && !rpQueryRows(rpScope.q).length) rpScope = { kind: "view", q: "" };
  if (rpScope.kind === "view" && !viewRows.length) {
    rpScope = { kind: "all", q: "" };
    rpScopeMsg = t("rpScopeViewEmpty");
  }
  rpData = rpCollectAll();
  rpTitle = rpDefaultTitle();
}

// Druk / PDF tabeli z okna Eksport: wybrane kolumny, wszystkie wiersze widoku.
function openReportTable({ cols } = /** @type {any} */ ({})) {
  if (!rpOverlayEl) return;
  const model = (typeof currentDisplayModel !== "undefined" && currentDisplayModel) || getDisplayModel();
  if (!model?.headers?.length || !model?.rows?.length) {
    toast(t("noDataForExport"), "warning");
    return;
  }
  const useCols = Array.isArray(cols) && cols.length ? cols : model.headers.map((_, i) => i);
  rpTryOpen(() => {
    rpLoadPrefs();
    rpMode = "table";
    rpTableSpec = { model, cols: useCols };
    rpTableOrient = "auto";
    rpTableLayout = "split";
    rpData = rpCollectScope(model);
    const base = currentFileName ? currentFileName.replace(/\.[^.]+$/, "") : t("rpTitleFallback");
    rpTitle = t("rpTableTitleDefault", { name: base });
  });
}

function rpShowOverlay() {
  rpReturnFocusEl = document.activeElement;
  rpOverlayEl.classList.remove("hidden");
  document.body.classList.add("rp-active");
  rpBackgroundInert(true);
  rpIsOpen = true;
  rpSecret = swbFilePassword !== null;
  rpLoadCharts();
  rpRender();
  if (rpPrintBtn) rpPrintBtn.focus();
}

function closeReport() {
  if (!rpOverlayEl || !rpIsOpen) return;
  rpAfterPrint();
  rpToggleContentPanel(false);
  rpToggleLook(false);
  rpOpenedForPrint = false;
  rpIsOpen = false;
  rpChartsNo++;
  rpRenderNo++;
  document.getElementById("rpPrintPage")?.remove();
  rpOverlayEl.classList.add("hidden");
  document.body.classList.remove("rp-active");
  rpBackgroundInert(false);
  const back = rpReturnFocusEl;
  rpReturnFocusEl = null;
  if (back && document.contains(back) && !back.closest("[inert]")) back.focus();
  else if (reportBtn) reportBtn.focus();
  cfRepaintAfterEdit(); // Raport otwarty przez północ: tabela pod nim ma wczorajsze „dziś”
}

// Orientacja i marginesy druku: jedna zwykła (nienazwana) reguła @page, podmieniana przy każdej
// zmianie podglądu. Nazwane strony (page: …) Safari pomijało i wydruk poziomej tabeli wychodził
// pionowo, ściśnięty. Po zamknięciu podglądu reguła znika — zostaje @page z app.css.
function rpSetPrintPage() {
  let el = document.getElementById("rpPrintPage");
  if (!el) {
    el = document.createElement("style");
    el.id = "rpPrintPage";
    document.head.appendChild(el);
  }
  el.textContent = `@page { size: A4 ${rpOrient()}; margin: ${rpMargin().v}mm 0; }`;
}

function rpAfterPrint() {
  document.body.classList.remove("rp-printing");
  if (rpDocTitleBefore) document.title = rpDocTitleBefore;
  rpDocTitleBefore = "";
}

// Tytuł dokumentu = domyślna nazwa pliku PDF w dialogu „Zapisz jako PDF”.
function rpPreparePrint() {
  if (!rpDocTitleBefore) rpDocTitleBefore = document.title;
  document.title = rpTitle || rpDefaultTitle();
  document.body.classList.add("rp-printing");
}

// iPhone/iPad (iPadOS udaje Maca — stąd maxTouchPoints).
function rpIsIos() {
  const ua = navigator.userAgent || "";
  return /iPad|iPhone|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
}

let rpPrintStarted = false;
// Zwykłe ⌘P / Ctrl+P (albo Plik → Drukuj): drukuje się to, co w podglądzie. Bez otwartego podglądu
// najpierw otwieramy podgląd całej bieżącej tabeli i zamykamy go po druku. Bez pliku drukuje się strona.
let rpOpenedForPrint = false;
// Z okna druku też zapisuje się PDF bez hasła. ⌘P da się zatrzymać i najpierw zapytać; „Plik → Drukuj” w przeglądarce
// nie, bo okna aplikacji już się wtedy nie pokażą, więc zostaje uwaga widoczna po zamknięciu druku.
let rpPlainAgreed = false;
const rpFromSecret = () => (rpIsOpen && rpSecret) || swbFilePassword !== null;
window.addEventListener("keydown", async (e) => {
  if (!swbMod(e) || e.shiftKey || e.altKey || e.key.toLowerCase() !== "p") return;
  const wait = rpIsOpen && !!rpChartsReady;
  if (!wait && !rpFromSecret()) return;
  e.preventDefault();
  if (wait) { if (!document.querySelector(".app-dialog")) printReport(); return; }
  if (document.querySelector(".app-dialog") || !(await swbConfirmPlainCopy(true))) return;
  rpPlainAgreed = true;
  window.print();
}, true);
window.addEventListener("beforeprint", () => {
  rpPrintStarted = true;
  if (!rpIsOpen) {
    const model = typeof currentDisplayModel !== "undefined" && currentDisplayModel;
    if (!model || !model.headers?.length || !model.rows?.length) return;
    openReportTable();
    rpOpenedForPrint = rpIsOpen;
  }
  if (rpIsOpen) rpPreparePrint();
  if (rpFromSecret() && !rpPlainAgreed) toast(t("plainPrintNote"), "warning", { duration: 12000 });
  rpPlainAgreed = false;
});

async function printReport() {
  if (rpChartsReady && !(await rpWaitForCharts())) return;
  if (!rpIsOpen || !(await swbConfirmPlainCopy(rpSecret)) || !rpIsOpen) return; // z okna druku też zapisuje się PDF
  // Klasa zostaje aż do „afterprint” albo zamknięcia raportu. NIE zdejmujemy jej zaraz po
  // print(): na iPadzie print() wraca natychmiast, a stronę do druku bierze CHWILĘ później —
  // bez klasy szła pusta kartka. Na ekranie ta klasa nic nie zmienia (działa tylko w @media print).
  rpPreparePrint();
  rpPrintStarted = false;
  rpPlainAgreed = true;
  window.print();
  // W apce dodanej do ekranu początkowego iOS potrafi zignorować print() — okno druku się
  // nie otwiera i „nic się nie dzieje”. Wtedy robimy PDF i dajemy arkusz „Udostępnij”
  // (jest w nim „Drukuj”). Tylko na iOS i tylko gdy druk faktycznie nie ruszył.
  if (rpIsIos()) {
    setTimeout(() => {
      if (rpPrintStarted || !rpIsOpen) return;
      toast(t("rpPrintIosFallback"), "info");
      rpDownloadPdf({ intent: "print" });
    }, 1200);
  }
}

// ── Pobierz PDF (bez okna drukowania) ──────────────────────────────────────
// „Drukuj / PDF” otwiera systemowe okno druku — na iPadzie to kilka kroków, zanim powstanie
// plik. Tu dostajesz gotowy plik .pdf do zapisania/wysłania i wydrukowania później.
// Jak: każda strona z podglądu (który już jest pocięty dokładnie jak wydruk, z marginesami)
// jest renderowana do obrazu (html2canvas, ładowane dopiero przy pierwszym użyciu), a z obrazów
// składamy PDF ręcznie — to kilkadziesiąt bajtów struktury, nie potrzeba 400 KB biblioteki.
// Uczciwie: tekst w takim PDF to obraz (nie da się go zaznaczyć). Do PDF z zaznaczalnym
// tekstem zostaje „Drukuj / PDF” → „Zapisz jako PDF”.
const RP_PDF_SCALE = 2;          // ~190 dpi na A4 — ostro na wydruku, rozsądny rozmiar pliku
const RP_PDF_JPEG_QUALITY = 0.9;
const RP_PDF_ASK_PAGES = 60;     // więcej stron-obrazów = długo i dużo pamięci: najpierw pytamy
const RP_PDF_ASK_PAGES_IOS = 30; // iPad potrafi zamknąć kartę przeglądarki, gdy zabraknie pamięci
let rpH2cPromise = null;

function rpEnsureHtml2canvas() {
  if (typeof window.html2canvas === "function") return Promise.resolve();
  if (rpH2cPromise) return rpH2cPromise;
  rpH2cPromise = new Promise((/** @type {(v?: any) => void} */ resolve, reject) => {
    const sc = document.createElement("script");
    // Bez ?v= — tak samo jak xlsx/jszip: service worker trzyma go w cache „ciężkich” (offline).
    sc.src = "lib/html2canvas.min.js";
    sc.async = true;
    sc.onload = () => resolve();
    sc.onerror = () => { rpH2cPromise = null; reject(new Error("html2canvas")); };
    document.head.appendChild(sc);
  });
  return rpH2cPromise;
}

function rpCanvasToJpeg(canvas) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (!blob) { reject(new Error("toBlob")); return; }
      blob.arrayBuffer().then((buf) => resolve(new Uint8Array(buf)), reject);
    }, "image/jpeg", RP_PDF_JPEG_QUALITY);
  });
}

// Minimalny PDF 1.4: każda strona = jeden obraz JPEG (DCTDecode) na całą stronę.
function rpBuildPdf(images, wPt, hPt) {
  const enc = new TextEncoder();
  const chunks = [];
  const offsets = [];
  let len = 0;
  const push = (data) => {
    const bytes = typeof data === "string" ? enc.encode(data) : data;
    chunks.push(bytes);
    len += bytes.length;
  };
  const obj = (n, write) => {
    offsets[n] = len;
    push(`${n} 0 obj\n`);
    write();
    push("\nendobj\n");
  };
  const W = wPt.toFixed(2);
  const H = hPt.toFixed(2);
  push("%PDF-1.4\n%âãÏÓ\n");
  obj(1, () => push("<< /Type /Catalog /Pages 2 0 R >>"));
  const kids = images.map((_, i) => `${3 + i * 3} 0 R`).join(" ");
  obj(2, () => push(`<< /Type /Pages /Kids [${kids}] /Count ${images.length} >>`));
  images.forEach((im, i) => {
    const pageN = 3 + i * 3;
    obj(pageN, () => push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${W} ${H}] /Resources << /XObject << /Im${i} ${pageN + 2} 0 R >> >> /Contents ${pageN + 1} 0 R >>`));
    const content = `q ${W} 0 0 ${H} 0 0 cm /Im${i} Do Q`;
    obj(pageN + 1, () => { push(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`); });
    obj(pageN + 2, () => {
      push(`<< /Type /XObject /Subtype /Image /Width ${im.w} /Height ${im.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${im.bytes.length} >>\nstream\n`);
      push(im.bytes);
      push("\nendstream");
    });
  });
  const size = 3 + images.length * 3;
  const xref = len;
  let table = `xref\n0 ${size}\n0000000000 65535 f \n`;
  for (let n = 1; n < size; n++) table += `${String(offsets[n]).padStart(10, "0")} 00000 n \n`;
  push(table);
  push(`trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return new Blob(chunks, { type: "application/pdf" });
}

function rpSafeFileName(name, ext) {
  const base = String(name || "raport").replace(/[\\/:*?"<>|\u0000-\u001f]+/g, "-").replace(/\s+/g, " ").trim().slice(0, 90) || "raport";
  return `${base}.${ext}`;
}

// Pobranie pliku. iPad/iPhone jako zainstalowana apka (standalone) często nie obsługuje
// zwykłego „pobierz” — tam arkusz udostępniania („Zapisz w Plikach”, „Drukuj”, AirDrop).
// Na iPhonie/iPadzie arkusz „Udostępnij” (Zachowaj w Plikach, Drukuj, AirDrop) zamiast
// „pobierz” — w apce z ekranu początkowego zwykłe pobieranie często NIC nie robi.
// Arkusz wolno otworzyć tylko tuż po dotknięciu. Gdy plik powstawał dłużej (PDF z kilku stron,
// ładowanie biblioteki Excela), iOS odrzuca share() — wtedy pasek „Plik gotowy” z przyciskiem:
// świeże dotknięcie = arkusz się otworzy.
let rpReadyEl = null;
let rpReadyUrl = "";

function rpHideReady() {
  if (rpReadyEl) rpReadyEl.classList.add("hidden");
  if (rpReadyUrl) { URL.revokeObjectURL(rpReadyUrl); rpReadyUrl = ""; }
}

function rpShowReady(file, label) {
  if (!rpReadyEl) {
    rpReadyEl = document.createElement("div");
    rpReadyEl.className = "file-ready hidden";
    rpReadyEl.setAttribute("role", "status");
    const text = document.createElement("span");
    text.className = "file-ready-text";
    const go = document.createElement("button");
    go.type = "button";
    go.className = "btn btn-sm file-ready-go";
    const x = document.createElement("button");
    x.type = "button";
    x.className = "btn btn-sm ghost file-ready-x";
    x.textContent = "✕";
    x.setAttribute("aria-label", t("rpReadyClose"));
    x.addEventListener("click", rpHideReady);
    rpReadyEl.append(text, go, x);
    document.body.appendChild(rpReadyEl);
  }
  rpReadyEl.querySelector(".file-ready-text").textContent = t("rpReadyText", { name: file.name });
  const go = rpReadyEl.querySelector(".file-ready-go");
  go.textContent = label || t("rpReadySave");
  go.onclick = async () => {
    try {
      await navigator.share({ files: [file], title: file.name });
      rpHideReady();
    } catch (e) {
      if (e && e.name === "AbortError") return;
      // Ostatnia deska: otwórz plik (PDF otworzy się w przeglądarce z własnym „Udostępnij”).
      if (rpReadyUrl) URL.revokeObjectURL(rpReadyUrl);
      rpReadyUrl = URL.createObjectURL(file);
      window.open(rpReadyUrl, "_blank");
    }
  };
  rpReadyEl.classList.remove("hidden");
  go.focus();
}

async function rpDeliverFile(blob, fileName, { label } = /** @type {any} */ ({})) {
  if (rpIsIos() && typeof File === "function" && navigator.canShare) {
    const file = new File([blob], fileName, { type: blob.type });
    if (navigator.canShare({ files: [file] })) {
      const fresh = navigator.userActivation ? navigator.userActivation.isActive : false;
      if (fresh) {
        try {
          await navigator.share({ files: [file], title: fileName });
          return "shared";
        } catch (e) {
          if (e && e.name === "AbortError") return "aborted";
        }
      }
      rpShowReady(file, label);
      return "ready";
    }
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
  return "downloaded";
}

async function rpDownloadPdf({ deliver = true, intent = "save" } = {}) {
  if (rpChartsReady && !(await rpWaitForCharts())) return null;
  if (!rpIsOpen || rpBusy) return null;
  if (deliver && rpPageCount > (rpIsIos() ? RP_PDF_ASK_PAGES_IOS : RP_PDF_ASK_PAGES)) {
    const how = await appDialog({
      title: t(rpPluralKey("rpPdfBigTitle", rpPageCount), { n: rpNum(rpPageCount, 0) }),
      message: t("rpPdfBigText"),
      actions: [
        // Gdy PDF jest zastępstwem za okno druku, które się nie otworzyło, nie odsyłamy z powrotem do niego.
        ...(intent === "print" ? [] : [{ label: t("exportActionPrint"), value: "print", kind: "primary" }]),
        { label: t("rpPdfBigGo"), value: "pdf", kind: "secondary" },
        { label: t("dlgCancel"), value: null, kind: "secondary" },
      ],
    });
    if (how === "print") printReport();
    if (how !== "pdf" || !rpIsOpen || rpBusy) return null;
  }
  // PDF zamiast okna druku: pytanie padło już przy „Drukuj”
  if (deliver && intent !== "print" && (!(await swbConfirmPlainCopy(rpSecret)) || !rpIsOpen || rpBusy)) return null;
  rpBusy = true;
  const buttons = /** @type {HTMLButtonElement[]} */ ([rpPdfBtn, rpPrintBtn].filter(Boolean));
  buttons.forEach((b) => { b.disabled = true; });
  // Strony powstają po kolei z podglądu, więc do końca zapisu nie wolno go przebudować. Zostaje tylko
  // „Zamknij” (i Esc): przerywa zapis.
  const locked = [rpContentBtn, document.getElementById("rpLook"), rpScopeBarEl, rpContentPanelEl, document.getElementById("rpStructBar")].filter(Boolean);
  locked.forEach((el) => { el.inert = true; });
  const render = rpRenderNo;
  const transformBefore = rpPageEl.style.transform;
  // Kartki z „Podziel na strony”: przy obrazie jednej strony treść pozostałych pomijamy (stała wysokość
  // trzyma układ). Bez tego każda strona kopiowała całą tabelę i czas rósł z kwadratem liczby stron.
  const sheets = /** @type {HTMLElement[]} */ (Array.from(rpPageEl.querySelectorAll(".rp-band-page")))
    .map((el) => ({ el, top: rpRelTop(el), h: rpHeight(el) }));
  sheets.forEach((s) => { s.el.style.height = `${s.h}px`; });
  try {
    if (rpFitNoteEl) rpFitNoteEl.textContent = t("rpPdfLoading");
    await rpEnsureHtml2canvas();
    const { w, h } = rpPageMm();
    const px = rpMmToPx;
    const P = px(h);
    const G = px(RP_SHEET_GAP_MM);
    const W = px(w);
    // Render bez skali podglądu; reszty apki nie klonujemy (szybciej i mniej pamięci na iPadzie),
    // ale arkusze stylów zostają.
    rpPageEl.style.transform = "";
    const keep = (el) => el === rpOverlayEl || rpOverlayEl.contains(el) || el.contains(rpOverlayEl)
      || /^(HEAD|LINK|STYLE|META|TITLE)$/.test(el.tagName) || !!el.closest?.("head");
    const images = [];
    for (let k = 0; k < rpPageCount; k++) {
      if (rpFitNoteEl) rpFitNoteEl.textContent = t("rpPdfProgress", { n: k + 1, all: rpPageCount });
      await new Promise((r) => setTimeout(r, 0)); // oddaj wątek — pasek postępu ma się odświeżyć
      if (!rpIsOpen || render !== rpRenderNo) return null;
      const from = k * (P + G);
      const away = new Set(sheets.filter((s) => s.top + s.h <= from || s.top >= from + P).map((s) => s.el));
      const canvas = await window.html2canvas(rpPageEl, {
        scale: RP_PDF_SCALE,
        backgroundColor: "#ffffff",
        x: 0,
        y: Math.round(from),
        width: Math.round(W),
        height: Math.round(P),
        logging: false,
        ignoreElements: (el) => !keep(el) || away.has(el.parentElement) || el.classList?.contains("rp-sheet-band") || el.classList?.contains("rp-screen-only"),
      });
      images.push({ bytes: await rpCanvasToJpeg(canvas), w: canvas.width, h: canvas.height });
      canvas.width = 0; // zwolnij pamięć od razu (iPad)
      canvas.height = 0;
    }
    if (!rpIsOpen || render !== rpRenderNo) return null;
    const mmToPt = (mm) => (mm / 25.4) * 72;
    const blob = rpBuildPdf(images, mmToPt(w), mmToPt(h));
    const name = rpSafeFileName(rpTitle || rpDefaultTitle(), "pdf");
    if (deliver) {
      const how = await rpDeliverFile(blob, name, { label: intent === "print" ? t("rpReadyPrint") : "" });
      if (how === "shared" || how === "downloaded") toast(t("rpPdfDone", { n: images.length, name }), "success");
    }
    return { blob, name, pages: images.length };
  } catch (e) {
    if (!rpIsOpen || render !== rpRenderNo) return null; // zamknięty w trakcie: to nie jest błąd
    console.warn("PDF", e);
    toast(t("rpPdfFailed"), "error", { details: e?.message });
    return null;
  } finally {
    rpPageEl.style.transform = transformBefore; // zgodnie z rpMeasureScale, także gdy podgląd już zamknięto
    sheets.forEach((s) => { s.el.style.height = ""; });
    locked.forEach((el) => { el.inert = false; });
    buttons.forEach((b) => { b.disabled = false; });
    rpBusy = false;
    rpFit(); // skala i liczba stron od nowa, bo w trakcie mógł zmienić się rozmiar okna
  }
}

window.addEventListener("afterprint", () => {
  if (rpOpenedForPrint) closeReport();
  else rpAfterPrint();
});

if (reportBtn) reportBtn.addEventListener("click", openReport);
if (rpCloseBtn) rpCloseBtn.addEventListener("click", closeReport);
if (rpPrintBtn) rpPrintBtn.addEventListener("click", printReport);
if (rpStyleEl) rpStyleEl.addEventListener("change", () => rpSetPref("style", RP_STYLES.includes(rpStyleEl.value) ? rpStyleEl.value : "modern"));
if (rpOrientEl) {
  rpOrientEl.addEventListener("change", () => {
    const v = RP_ORIENTS.includes(rpOrientEl.value) ? rpOrientEl.value : "auto";
    if (rpMode === "table") { rpTableOrient = v; rpRender(); } else rpSetPref("orient", v);
  });
}
if (rpLayoutEl) {
  rpLayoutEl.addEventListener("change", () => {
    if (rpMode === "table") { rpTableLayout = rpLayoutEl.value; rpRender(); } else rpSetPref("layout", rpLayoutEl.value);
  });
}
if (rpSkipEmptyEl) rpSkipEmptyEl.addEventListener("change", () => rpSetPref("skipEmpty", rpSkipEmptyEl.checked));
if (rpPdfBtn) rpPdfBtn.addEventListener("click", () => rpDownloadPdf());
if (rpMarginEl) rpMarginEl.addEventListener("change", () => rpSetPref("margin", RP_MARGINS[rpMarginEl.value] ? rpMarginEl.value : "normal"));
if (rpSizeBtn) rpSizeBtn.addEventListener("click", () => rpSetPref("size", rpPrefs.size === "large" ? "normal" : "large"));
if (rpAccentsEl) {
  rpAccentsEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLInputElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-accent]"));
    if (btn && !btn.disabled && RP_ACCENTS[btn.dataset.accent]) rpSetPref("accent", btn.dataset.accent);
  });
}
if (rpOverlayEl) {
  // Capture: Esc nie może dotrzeć do globalnych skrótów tabeli pod spodem. Esc w trakcie
  // edycji tytułu tylko kończy edycję.
  document.addEventListener("keydown", (e) => {
    if (!rpIsOpen || e.key !== "Escape" || appDialogStack.length) return; // Esc najpierw zamyka okno nad podglądem
    e.preventDefault();
    e.stopPropagation();
    if (document.activeElement && document.activeElement.classList?.contains("rp-title")) {
      /** @type {HTMLElement} */ (document.activeElement).blur();
      return;
    }
    if (rpContentPanelEl && !rpContentPanelEl.classList.contains("hidden")) {
      rpToggleContentPanel(false);
      if (rpContentBtn) rpContentBtn.focus();
      return;
    }
    if (document.activeElement === rpScopeQueryEl && rpCloseScopeCustom()) return;
    if (rpOverlayEl.classList.contains("look-open") && rpLookBtn?.offsetParent) { // na komputerze te opcje są zawsze na wierzchu
      rpToggleLook(false);
      rpFit();
      rpLookBtn.focus();
      return;
    }
    if (rpCloseScopeCustom()) return;
    closeReport();
  }, true);
}
window.addEventListener("resize", () => { if (rpIsOpen && !rpBusy) rpFit(); });

// Hook testowy.
window.__report = {
  open: openReport,
  close: closeReport,
  print: printReport,
  openTable: openReportTable,
  downloadPdf: (opts) => rpDownloadPdf(opts),
  mode: () => rpMode,
  pageCount: () => rpPageCount,
  data: () => rpData,
  setAngle: rpSetAngle,
  setCompareBy: rpSetCompareBy,
  setPeriodPick: rpSetPeriodPick,
  findings: () => (rpData ? rpFindings(rpData).map((f) => f.text) : []),
  prefs: () => ({ ...rpPrefs, sections: rpPrefs.sections.slice() }),
  sections: () => Array.from(document.querySelectorAll("#rpPage [data-section]")).map((el) => /** @type {HTMLElement} */ (el).dataset.section),
  setPreset: rpSetPreset,
  // Strażnik marginesu: każda jednostka treści leży w całości w obszarze druku swojej strony
  // (≥ margines strony od górnej i dolnej krawędzi kartki). Zwraca listę naruszeń.
  marginViolations: () => {
    const P = rpMmToPx(rpPageMm().h);
    const G = rpMmToPx(RP_SHEET_GAP_MM);
    const M = rpMmToPx(rpMargin().v);
    return rpPrintUnits().filter((u) => !u.start.classList.contains("is-dropped")).map((u) => {
      const top = rpRelTop(u.start);
      const bottom = rpRelTop(u.end) + rpHeight(u.end);
      const k = Math.floor(top / (P + G));
      const ok = top >= k * (P + G) + M - 1 && bottom <= k * (P + G) + P - M + 1;
      return ok ? null : { page: k + 1, top: Math.round(top), bottom: Math.round(bottom), text: u.start.textContent.slice(0, 40) };
    }).filter(Boolean);
  },
  aggState: () => (typeof aggregationWorkbenchState !== "undefined" ? JSON.stringify(aggregationWorkbenchState) : ""),
  toggleSection: rpToggleSection,
  isOpen: () => rpIsOpen,
  scope: () => ({ ...rpScope }),
  setScope: rpSetScope,
  suggestions: () => rpScopeSuggestions().map((x) => ({ ...x })),
};

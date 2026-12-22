// @ts-check
// csv-import.js — CSV/TSV → skoroszyt SheetJS. Zasada: gdy zapis jest niejednoznaczny, komórka
// zostaje TEKSTEM z pliku (nic nie ginie). Liczby i daty rozpoznaje ten sam parser, co przy
// wpisywaniu (parseInputValue w workbook.js); tu są tylko dodatkowe hamulce dla plików.
//
// Tekstem zostają: zera na początku (kody, „007”), ponad 15 cyfr, 11+ cyfr bez separatorów
// (PESEL, konto, telefon), „+” i 7+ cyfr, „1-2”, „3/4”, „1 1/2”, „1E5”, „(100)”, „=…” (nigdy
// formuła), „16:9” i „1:2” (godzina ma dwucyfrowe minuty 00–59), data z błędną godziną.
// Znak dziesiętny oceniany jest KOLUMNAMI (patrz swbCsvDotOk / swbCsvCommaOk); kolumna z datą
// ukośnikową w układzie amerykańskim (12/31/2026) zostaje w całości tekstem.

/** UTF-8 (z BOM i bez), UTF-16 z BOM („Tekst Unicode” z Excela), inaczej Windows-1250. */
function swbCsvDecode(/** @type {Uint8Array} */ bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes);
  try { return new TextDecoder("utf-8", { fatal: true }).decode(bytes); }
  catch { return new TextDecoder("windows-1250").decode(bytes); }
}

/** RFC 4180: cudzysłów tylko na początku pola, „""” = cudzysłów, w środku wolno łamać wiersz. */
function swbCsvRows(/** @type {string} */ text, /** @type {string} */ sep) {
  /** @type {string[][]} */
  const rows = [];
  /** @type {string[]} */
  let row = [];
  const n = text.length;
  let i = 0;
  while (i < n) {
    let field = "";
    if (text[i] === '"') {
      i += 1;
      for (;;) {
        const q = text.indexOf('"', i);
        if (q < 0) { field += text.slice(i); i = n; break; }
        field += text.slice(i, q);
        if (text[q + 1] !== '"') { i = q + 1; break; }
        field += '"';
        i = q + 2;
      }
      field = field.replace(/\r\n?/g, "\n");
    }
    let j = i;
    while (j < n && text[j] !== sep && text[j] !== "\n" && text[j] !== "\r") j += 1;
    row.push(field + text.slice(i, j));
    i = j;
    if (text[i] === sep) {
      i += 1;
      if (i >= n) row.push("");
      continue;
    }
    if (text[i] === "\r") i += 1;
    if (text[i] === "\n") i += 1;
    rows.push(row);
    row = [];
  }
  if (row.length) rows.push(row);
  return rows;
}

/**
 * Separator kolumn. Najpierw ten, który dzieli KAŻDY niepusty wiersz na tyle samo (≥2) pól —
 * z takich wygrywa ten z większą liczbą kolumn. Bez takiego (wiersze wstępne nad tabelą): ten,
 * który daje najwięcej cięć w powtarzalnych wierszach (wiersze × (pola − 1)). Remis: ; tab ,
 * Przecinek występujący tylko między cyframi („-50,00”) bywa znakiem dziesiętnym, nie separatorem.
 */
function swbCsvSeparator(/** @type {string} */ text) {
  const sample = text.slice(0, 20000);
  const tables = [";", "\t", ","].map((sep) => {
    let rows = swbCsvRows(sample, sep);
    if (sample.length < text.length) rows.pop(); // ucięty w połowie
    rows = rows.filter((r) => r.length > 1 || r[0].trim()).slice(0, 50);
    /** @type {Map<number, number>} */
    const counts = new Map();
    rows.forEach((r) => { if (r.length > 1) counts.set(r.length, (counts.get(r.length) || 0) + 1); });
    let score = 0;
    let perfect = 0;
    counts.forEach((n, k) => {
      score = Math.max(score, n * (k - 1));
      if (n === rows.length) perfect = k;
    });
    return { sep, rows, score, perfect };
  });
  const [semi, tab, comma] = tables;
  const onlyInNumbers = comma.rows.every((r) => r.every((f, i) => i === 0 || (/\d$/.test(r[i - 1]) && /^\d/.test(f))));
  // „1,100” / „2,200” to dwie kolumny; „-50,00” / „0,5” (albo z nagłówkiem bez przecinka) to jedna
  const decimalComma = onlyInNumbers && (semi.perfect > 0 || tab.perfect > 0 || (comma.rows.every((r) => r.length <= 2)
    && (comma.rows.some((r) => r.length === 1) || comma.rows.every((r) => /^\d{1,2}(?!\d)/.test(r[1])))));
  const usable = decimalComma ? [semi, tab] : tables;
  const best = (/** @type {"perfect" | "score"} */ key) => usable.reduce((a, b) => (b[key] > a[key] ? b : a));
  const whole = best("perfect");
  if (whole.perfect) return whole.sep;
  const most = best("score");
  return most.score ? most.sep : ";";
}

const SWB_CSV_DATE_RE = /^(?:\d{1,2}([./-])\d{1,2}\1\d{4}|\d{4}([./-])\d{1,2}\2\d{1,2}|\d{1,2}\.? [a-ząćęłńóśźż]+\.? \d{4})(?:(?:\s+|T)\d{1,2}:[0-5]\d(?::[0-5]\d)?)?$/i;
const SWB_CSV_SLASH_RE = /^(\d{1,2})\/(\d{1,2})\/\d{4}/;
const SWB_CSV_TIME_RE = /^\d{1,2}:[0-5]\d(?::[0-5]\d)?(?:\s?[ap]m)?$/i;
// kształt liczby (po zdjęciu znaku, %, waluty, nawiasów i spacji)
const SWB_CSV_COMMA_RE = /^\d+(?:\.\d{3})*,\d*$/; // 0,5  1.234,56
const SWB_CSV_DOT_RE = /^\d*\.\d+$/; // 0.5
const SWB_CSV_EN_RE = /^\d{1,3}(?:,\d{3})+\.\d+$/; // 1,234.56
const SWB_CSV_AMBIGUOUS_RE = /^[1-9]\d{0,2}[.,]\d{3}$/; // „1.234” / „1,234”: ułamek czy tysiąc?

const swbCsvBody = (/** @type {string} */ s) => s.trim().replace(/^\((.*)\)$/, "$1").replace(/\s?(%|zł|PLN|€)$/i, "").replace(/^([+-]?)€/, "$1").replace(/\s/g, "").replace(/^[+-]/, "");

/** @typedef {{ comma: boolean, dot: boolean, us: boolean }} SwbCsvColumn — co kolumna mówi o sobie */
/** @typedef {{ sep: string, col: SwbCsvColumn, nComma: number, nDot: number }} SwbCsvContext */

/** Kropka dziesiętna: nigdy w kolumnie z przecinkami; przy „;” i tab tylko gdy kolumna sama to pokazuje. */
function swbCsvDotOk(/** @type {SwbCsvContext} */ { sep, col, nComma, nDot }) {
  return !col.comma && (sep === "," || (col.dot && nDot > nComma));
}

/** Przecinek dziesiętny: nigdy w kolumnie z kropkami; przy „,” tylko w pliku bez kropek. */
function swbCsvCommaOk(/** @type {SwbCsvContext} */ { sep, col, nComma, nDot }, /** @type {boolean} */ ambiguous) {
  if (col.dot) return false;
  if (sep === ",") return col.comma && nDot === 0;
  return !ambiguous || col.comma || (nDot === 0 && (sep !== "\t" || nComma > 0));
}

/**
 * Jedno pole pliku → komórka SheetJS albo null dla pustego. Tekst komórki (w) powstaje z formatu
 * jak dla xlsx (widok sam zamienia zapis angielski na polski — surowy napis z pliku by popsuł).
 * @param {string} raw
 * @param {SwbCsvContext} ctx
 */
function swbCsvCell(raw, ctx) {
  if (raw === "") return null;
  const asText = (v = raw) => ({ t: "s", v });
  // apostrof, którym eksport zabezpiecza „=…” przed wykonaniem jako formuła
  if (/^'[=+\-@\t\r]/.test(raw)) return asText(raw.slice(1));
  const s = raw.trim();
  if (!s) return asText();
  // szybka droga dla zwykłego tekstu: liczba i data zaczynają się od cyfry, znaku albo nawiasu
  if (!/^[\d+\-.,(€]/.test(s)) {
    if (/^(prawda|true)$/i.test(s)) return { t: "b", v: true };
    return /^(fałsz|false)$/i.test(s) ? { t: "b", v: false } : asText();
  }

  if (SWB_CSV_DATE_RE.test(s)) {
    if (ctx.col.us && SWB_CSV_SLASH_RE.test(s)) return asText();
    const p = parseInputValue(s);
    if (!p || p.type !== "date" || p.value.getFullYear() < 1900) return asText();
    // godzina wchodzi cała albo nic: parser umie ją po cichu pominąć („1 gru 2026 14:30”, „25:30”)
    const time = /(\d{1,2}):(\d\d)(?::\d\d)?$/.exec(s);
    if (time && (p.value.getHours() !== Number(time[1]) || p.value.getMinutes() !== Number(time[2]))) return asText();
    const z = p.numFmt || (s.includes(".") && /^\d+\./.test(s) ? "dd.mm.yyyy"
      : s.includes("/") ? "dd/mm/yyyy"
        : /^\d{4}-/.test(s) ? "yyyy-mm-dd" : /^\d+-/.test(s) ? "dd-mm-yyyy" : "d mmm yyyy");
    // „w” tylko gdy napis z pliku to dokładnie wynik formatu — formatowanie dat po wczytaniu jest
    // drogie (SSF rzuca wyjątek na kropce), a w dużym wyciągu to tysiące komórek
    return /^(\d\d\.\d\d\.\d{4}|\d{4}-\d\d-\d\d|\d\d\/\d\d\/\d{4})$/.test(s) ? { t: "d", v: p.value, z, w: s } : { t: "d", v: p.value, z };
  }

  if (s.includes(":")) {
    const p = SWB_CSV_TIME_RE.test(s) ? parseInputValue(s) : null;
    return p && p.type === "number" ? { t: "n", v: p.value, z: p.numFmt } : asText();
  }

  const body = swbCsvBody(s);
  if (/^0\d/.test(body)                                        // zera na początku
    || body.replace(/\D/g, "").replace(/^0+/, "").length > 15  // więcej niż udźwignie liczba
    || /^\d{11,}$/.test(body) || /^\+\s?\d{7,}$/.test(s.replace(/(\d)\s(?=\d)/g, "$1")) // identyfikatory, telefony
    || /^\(\d+\)$/.test(s) || /\d[eE][+-]?\d/.test(s) || s.includes("/")) return asText();

  const en = SWB_CSV_EN_RE.test(body);
  const comma = !en && SWB_CSV_COMMA_RE.test(body);
  if ((en || SWB_CSV_DOT_RE.test(body)) && !swbCsvDotOk(ctx)) return asText();
  if (comma && !swbCsvCommaOk(ctx, SWB_CSV_AMBIGUOUS_RE.test(body))) return asText();

  const p = parseInputValue(en ? s.replace(/,/g, "") : s, { dot: true });
  if (!p || p.type !== "number") return asText();
  // format pokazuje tyle miejsc, ile jest w pliku — inaczej eksport i ponowne otwarcie gubią cyfry
  const decimals = comma || en || body.includes(".") ? (/[.,](\d*)$/.exec(body)?.[1].length ?? 0) : 0;
  if (decimals > 15) return asText();
  let z = p.numFmt || (en ? "#,##0.00" : null);
  if (decimals >= 2) z = z ? z.replace(".00", `.${"0".repeat(decimals)}`) : `0.${"0".repeat(decimals)}`;
  if (!z) return { t: "n", v: p.value };
  // jak wyżej; „w” w zapisie angielskim, bo widok sam zamienia kropkę na przecinek
  return z === "0.00" && /^-?\d+[.,]\d\d$/.test(s) ? { t: "n", v: p.value, z, w: s.replace(",", ".") } : { t: "n", v: p.value, z };
}

/** Kolumny: czy mają dowód przecinka / kropki dziesiętnej (nie „1,234”) i daty po amerykańsku. */
function swbCsvColumns(/** @type {string[][]} */ rows) {
  /** @type {SwbCsvColumn[]} */
  const cols = [];
  for (const row of rows) {
    row.forEach((f, c) => {
      const col = cols[c] || (cols[c] = { comma: false, dot: false, us: false });
      if (!/^\s*[+\-\d(.,€]/.test(f)) return;
      const m = SWB_CSV_SLASH_RE.exec(f.trim());
      if (m && Number(m[2]) > 12 && Number(m[1]) <= 12) col.us = true;
      const body = swbCsvBody(f);
      if (SWB_CSV_AMBIGUOUS_RE.test(body)) return;
      if (SWB_CSV_EN_RE.test(body) || SWB_CSV_DOT_RE.test(body)) col.dot = true;
      else if (SWB_CSV_COMMA_RE.test(body)) col.comma = true;
    });
  }
  return cols;
}

/** @returns {any} skoroszyt jak z XLSX.read: jeden arkusz „Sheet1” */
function swbCsvWorkbook(/** @type {Uint8Array} */ bytes, fileName = "") {
  let text = swbCsvDecode(bytes);
  const hint = /^sep=(.)\r?\n/i.exec(text); // podpowiedź separatora, którą rozumie Excel
  if (hint) text = text.slice(hint[0].length);
  const sep = hint ? hint[1] : /\.tsv$/i.test(fileName) ? "\t" : swbCsvSeparator(text);
  const rows = swbCsvRows(text, sep);

  const cols = swbCsvColumns(rows);
  const nComma = cols.filter((c) => c && c.comma && !c.dot).length;
  const nDot = cols.filter((c) => c && c.dot && !c.comma).length;

  /** @type {any} */
  const sheet = {};
  let width = 1;
  rows.forEach((row, r) => {
    width = Math.max(width, row.length);
    row.forEach((f, c) => {
      const cell = swbCsvCell(f, { sep, col: cols[c], nComma, nDot });
      if (cell) sheet[XLSX.utils.encode_cell({ r, c })] = cell;
    });
  });
  sheet["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows.length - 1), c: width - 1 } });
  return { SheetNames: ["Sheet1"], Sheets: { Sheet1: sheet } };
}

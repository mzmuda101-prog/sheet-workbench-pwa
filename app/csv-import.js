// @ts-check
// csv-import.js — CSV/TSV → skoroszyt SheetJS. Zasada: gdy zapis jest niejednoznaczny, komórka
// zostaje TEKSTEM z pliku (nic nie ginie). Liczby i daty rozpoznaje ten sam parser, co przy
// wpisywaniu (parseInputValue w workbook.js); tu są tylko dodatkowe hamulce dla plików.
//
// Tekstem zostają: zera na początku (kody, „007”), ponad 15 cyfr, 11+ cyfr bez separatorów
// (PESEL, konto, telefon), „+” i 9+ cyfr, „1-2”, „3/4”, „1 1/2”, „12.03”, „1E5”, „(100)”,
// „=…” (nigdy formuła). Kropka jako znak dziesiętny liczy się tylko w pliku, który nie ma
// przecinków dziesiętnych („1.234” obok „-50,00” to może być tysiąc dwieście). Kolumna z datą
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

// Separator = ten, przy którym najwięcej wierszy ma tyle samo pól; remis: średnik, tab, przecinek.
// Sam przecinek między cyframi („-50,00” w pliku z jedną kolumną) to nie separator.
function swbCsvSeparator(/** @type {string} */ text) {
  const sample = text.slice(0, 20000);
  let best = ";";
  let bestScore = 0;
  for (const sep of [";", "\t", ","]) {
    const rows = swbCsvRows(sample, sep).slice(0, 50);
    if (sep === "," && !rows.some((r) => r.length > 2
      || r.some((f, i) => i > 0 && !(/\d$/.test(r[i - 1]) && /^\d/.test(f))))) continue;
    /** @type {Map<number, number>} */
    const counts = new Map();
    rows.forEach((r) => { if (r.length > 1) counts.set(r.length, (counts.get(r.length) || 0) + 1); });
    const score = Math.max(0, ...counts.values());
    if (score > bestScore) { best = sep; bestScore = score; }
  }
  return best;
}

const SWB_CSV_DATE_RE = /^(?:\d{1,2}([./-])\d{1,2}\1\d{4}|\d{4}([./-])\d{1,2}\2\d{1,2}|\d{1,2}\.? [a-ząćęłńóśźż]+\.? \d{4})(?:(?:\s+|T)\d{1,2}:\d{2}(?::\d{2})?)?$/i;
const SWB_CSV_SLASH_RE = /^(\d{1,2})\/(\d{1,2})\/\d{4}/;

/**
 * Jedno pole pliku → komórka SheetJS albo null dla pustego. Liczby i daty bez „w”: tekst powstaje
 * z formatu jak dla xlsx (widok sam zamienia zapis angielski na polski — napis z pliku by popsuł).
 * @param {string} raw
 * @param {{ dotDecimal: boolean, usDates: boolean }} ctx
 */
function swbCsvCell(raw, ctx) {
  if (raw === "") return null;
  const asText = (v = raw) => ({ t: "s", v });
  // apostrof, którym eksport zabezpiecza „=…” przed wykonaniem jako formuła
  if (/^'[=+\-@\t\r]/.test(raw)) return asText(raw.slice(1));
  const s = raw.trim();
  if (!s) return asText();
  // szybka droga dla zwykłego tekstu: liczba i data zaczynają się od cyfry, znaku albo nawiasu
  if (!/^[\d+\-.,(]/.test(s)) {
    const b = /^(prawda|fałsz|true|false)$/i.test(s) ? parseInputValue(s) : null;
    return b && b.type === "boolean" ? { t: "b", v: b.value } : asText();
  }

  if (SWB_CSV_DATE_RE.test(s)) {
    if (ctx.usDates && SWB_CSV_SLASH_RE.test(s)) return asText();
    const p = parseInputValue(s);
    if (!p || p.type !== "date" || p.value.getFullYear() < 1900) return asText();
    const z = p.numFmt || (s.includes(".") && /^\d+\./.test(s) ? "dd.mm.yyyy"
      : s.includes("/") ? "dd/mm/yyyy"
        : /^\d{4}-/.test(s) ? "yyyy-mm-dd" : /^\d+-/.test(s) ? "dd-mm-yyyy" : "d mmm yyyy");
    return { t: "d", v: p.value, z };
  }

  const body = s.replace(/^\((.*)\)$/, "$1").replace(/\s?(%|zł)$/i, "").replace(/\s/g, "");
  if (/^[+-]?0\d/.test(body)                                   // zera na początku
    || body.replace(/\D/g, "").replace(/^0+/, "").length > 15  // więcej niż udźwignie liczba
    || /^[+-]?\d{11,}$/.test(body) || /^\+\d{9,}$/.test(body)  // identyfikatory i telefony
    || /^\(\d+\)$/.test(s) || /\d[eE][+-]?\d/.test(s) || s.includes("/")) return asText();
  if (ctx.dotDecimal ? /^[+-]?\d{1,3}(,\d{3})+$/.test(body) : /^[+-]?\d*\.\d+$/.test(body)) return asText();

  const p = parseInputValue(s);
  if (!p || p.type !== "number") return asText();
  const z = p.numFmt || (/[.,]\d\d$/.test(s) ? "0.00" : null);
  return z ? { t: "n", v: p.value, z } : { t: "n", v: p.value };
}

/** @returns {any} skoroszyt jak z XLSX.read: jeden arkusz „Sheet1” */
function swbCsvWorkbook(/** @type {Uint8Array} */ bytes, fileName = "") {
  let text = swbCsvDecode(bytes);
  const hint = /^sep=(.)\r?\n/i.exec(text); // podpowiedź separatora, którą rozumie Excel
  if (hint) text = text.slice(hint[0].length);
  const sep = hint ? hint[1] : /\.tsv$/i.test(fileName) ? "\t" : swbCsvSeparator(text);
  const rows = swbCsvRows(text, sep);

  // co plik mówi o sobie: jaki ma znak dziesiętny i które kolumny mają daty po amerykańsku
  let comma = false;
  let dot = false;
  const usCols = new Set();
  for (const row of rows) {
    row.forEach((f, c) => {
      if (!/^\s*[+\-\d]/.test(f)) return;
      if (!comma && /^\s*[+-]?[\d\s.]*\d,\d{1,2}(\s?(zł|%))?\s*$/i.test(f)) comma = true;
      else if (!dot && /^\s*[+-]?\d+\.(\d{1,2}|\d{4,})(\s?(zł|%))?\s*$/i.test(f)) dot = true;
      const m = SWB_CSV_SLASH_RE.exec(f.trim());
      if (m && Number(m[2]) > 12 && Number(m[1]) <= 12) usCols.add(c);
    });
  }
  const dotDecimal = !comma && (dot || sep === ",");

  /** @type {any} */
  const sheet = {};
  let width = 1;
  rows.forEach((row, r) => {
    width = Math.max(width, row.length);
    row.forEach((f, c) => {
      const cell = swbCsvCell(f, { dotDecimal, usDates: usCols.has(c) });
      if (cell) sheet[XLSX.utils.encode_cell({ r, c })] = cell;
    });
  });
  sheet["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, rows.length - 1), c: width - 1 } });
  return { SheetNames: ["Sheet1"], Sheets: { Sheet1: sheet } };
}

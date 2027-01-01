// @ts-check
// app/conditional-formatting.js
// Odczyt i ewaluacja formatowania warunkowego (CF) z surowego .xlsx:
//  - parsuje <dxfs> (style różnicowe) i <conditionalFormatting> (reguły),
//  - ewaluuje reguły expression/cellIs własnym mini-silnikiem formuł (podzbiór Excela),
//  - oraz containsText/top10/aboveAverage/duplicate/colorScale.
// Stan globalny (currentDxfs, currentCFRules, cfEvalCache) jest w core.js.
// Reużywa colorFromStyleNode() i decodeXmlEntities() z table.js (funkcje globalne).

/* ===================== Formatowanie warunkowe (CF) =====================
   Excel zmienia kolory czcionek/teł przez reguły conditionalFormatting (dxf).
   Biblioteka tego nie parsuje, więc czytamy z surowego .xlsx, a reguły typu
   `expression`/`cellIs` ewaluujemy własnym mini-silnikiem formuł (podzbiór). */

function cfDateToSerial(d) {
  return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
}
function cfUtcToSerial(ms) { return Math.round((ms - Date.UTC(1899, 11, 30)) / 86400000); }
function cfToday() { return cfDateToSerial(new Date()); }
function cfSerialToDate(s) { return new Date(Date.UTC(1899, 11, 30) + s * 86400000); }

const CF_ERR = { __cfError: true };
/** @type {Record<string, { __cfError: boolean }>} */
const cfErrs = {}; // osobny obiekt na każdy kod: „powtórzone” odróżnia #N/D! od #DZIEL/0!
function cfIsErr(x) { return !!(x && x.__cfError); }

function cfCellValue(sheet, r, c) {
  if (r < 0 || c < 0) return null;
  const cell = sheet[XLSX.utils.encode_cell({ r, c })];
  if (!cell || cell.v == null) return null;
  const v = cell.v;
  if (cell.t === "e") return (cfErrs[cell.w || v] ||= { __cfError: true });
  if (v === "" && !cell.f) return null; // pusty wynik formuły to dla Excela tekst, nie pusta komórka
  if (v instanceof Date) return cfDateToSerial(v);
  if (typeof v === "boolean" || typeof v === "number") return v;
  return String(v);
}

// Wartość komórki dla reguł: data z godziną to ułamek doby, a godzina „8:30” nie jest zerem (cfCellValue zna same dni).
function cfRuleValue(sheet, r, c) {
  const cell = sheet[XLSX.utils.encode_cell({ r, c })];
  return cell && cell.v instanceof Date && typeof fcDateSerial === "function" ? fcDateSerial(cell) : cfCellValue(sheet, r, c);
}
// Plik z datami od 1904: Date liczymy w systemie 1900, a liczba w regule („mniejsze niż 44923”) jest w systemie pliku.
function cfDateShift(sheet, r, c) {
  if (typeof fcIs1904 !== "function" || !fcIs1904()) return 0;
  const cell = sheet[XLSX.utils.encode_cell({ r, c })];
  return cell && cell.v instanceof Date ? 1462 - fcDurationShift(cell.z) : 0;
}
// To samo w formule: $D2<44923 albo $D2<+44923 obok daty (ast z formula-engine.js, już przesunięty do tej komórki).
const cfLiteral = (n) => (n.t === "num" ? n.v : n.t === "paren" ? cfLiteral(n.a) : n.t === "un" && cfLiteral(n.a) !== null ? cfLiteral(n.a) * (n.op === "-" ? -1 : 1) : null);
function cfShiftLiterals(n, sheet) {
  if (n.t === "bin" && /^[<>=]/.test(n.op)) {
    for (const [lit, ref] of [["a", "b"], ["b", "a"]]) {
      const v = cfLiteral(n[lit]);
      if (v !== null && n[ref].t === "ref" && !n[ref].sheet) return { ...n, [lit]: { t: "num", v: v + cfDateShift(sheet, n[ref].r, n[ref].c) } };
    }
  }
  if (n.t === "bin") return { ...n, a: cfShiftLiterals(n.a, sheet), b: cfShiftLiterals(n.b, sheet) };
  if (n.t === "paren" || n.t === "un") return { ...n, a: cfShiftLiterals(n.a, sheet) };
  return n.t === "call" ? { ...n, args: n.args.map((x) => (x ? cfShiftLiterals(x, sheet) : x)) } : n;
}
// „Dziś”, „w tym tygodniu”… Excel czyta tylko nazwę okresu (formuły obok nie), a tydzień liczy od niedzieli (wyrocznia 2026-12-29).
function cfInPeriod(/** @type {string} */ period, v) {
  const n = typeof v === "string" && typeof FormulaEngine !== "undefined" ? FormulaEngine.parseNumberText(v) : v;
  if (typeof n !== "number" || n < 0) return false;
  const now = new Date(), day = Math.floor(n), today = cfDateToSerial(now);
  const week = Math.floor((day - today + now.getDay()) / 7);
  const month = (/** @type {number} */ s) => { const d = cfSerialToDate(s); return d.getUTCFullYear() * 12 + d.getUTCMonth(); };
  switch (period) {
    case "today": return day === today;
    case "yesterday": return day === today - 1;
    case "tomorrow": return day === today + 1;
    case "last7Days": return day <= today && day > today - 7;
    case "lastWeek": return week === -1;
    case "thisWeek": return week === 0;
    case "nextWeek": return week === 1;
    case "lastMonth": return month(day) === month(today) - 1;
    case "thisMonth": return month(day) === month(today);
    case "nextMonth": return month(day) === month(today) + 1;
  }
  return false;
}

function cfNum(v) {
  if (v === null) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "string") { if (v.trim() === "") return 0; const n = Number(v); return isNaN(n) ? NaN : n; }
  return NaN;
}
function cfStr(v) {
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return String(v);
}
function cfBool(v) {
  if (cfIsErr(v)) return v;
  if (typeof v === "boolean") return v;
  if (v === null) return false;
  if (typeof v === "number") return v !== 0;
  const s = String(v).toLowerCase();
  if (s === "true") return true;
  if (s === "false" || s === "") return false;
  return CF_ERR;
}
// Excel porównuje i pokazuje liczby z 15 cyframi znaczącymi: 1,1*3 to 3,3 (jak compare w formula-engine.js)
const cf15 = (/** @type {number} */ n) => (Number.isInteger(n) && Math.abs(n) < 1e15 ? n : Number(n.toPrecision(15)));
function cfEquals(a, b) {
  const ea = a === null, eb = b === null;
  if (ea && eb) return true;
  if (ea) return b === 0 || b === "" || b === false;
  if (eb) return a === 0 || a === "" || a === false;
  if (typeof a !== typeof b) return false; // „5” wpisane jako tekst nie równa się 5
  if (typeof a === "number") return cf15(a) === cf15(b);
  return typeof a === "string" ? a.toLowerCase() === b.toLowerCase() : a === b;
}
// Porównanie jak w Excelu (wyrocznia 2026-12-28, scripts/cf-rules-excel.json): każdy tekst jest większy od każdej liczby, a PRAWDA i FAŁSZ od
// tekstu; pusta liczy się jak 0 albo pusty tekst, zależnie od drugiej strony.
const CF_RANK = { number: 0, string: 1, boolean: 2 };
function cfCompare(op, a, b) {
  if (op === "=") return cfEquals(a, b);
  if (op === "<>") return !cfEquals(a, b);
  let cmp = (CF_RANK[typeof (a ?? b)] ?? 0) - (CF_RANK[typeof (b ?? a)] ?? 0);
  if (cmp) { /* różne rodzaje: rozstrzyga sam rodzaj */ }
  else if (typeof (a ?? b) !== "string") cmp = cf15(cfNum(a)) - cf15(cfNum(b));
  else cmp = cfStr(a).toLowerCase().localeCompare(cfStr(b).toLowerCase());
  if (op === "<") return cmp < 0;
  if (op === ">") return cmp > 0;
  if (op === "<=") return cmp <= 0;
  if (op === ">=") return cmp >= 0;
  return false;
}

// ---- tokenizer / parser ----
const CF_BINPREC = { "=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5 };
function cfTokenize(s) {
  const toks = [];
  const re = /\s*(?:(\$?[A-Za-z]{1,3}\$?\d+)|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|"((?:[^"]|"")*)"|(<=|>=|<>|[-+*/^&=<>(),:])|([A-Za-z_][A-Za-z0-9_.]*))/g;
  let m;
  while ((m = re.exec(s)) !== null) {
    if (m[0].trim() === "") { if (re.lastIndex === m.index) re.lastIndex++; continue; }
    if (m[1] !== undefined) toks.push({ t: "ref", v: m[1] });
    else if (m[2] !== undefined) toks.push({ t: "num", v: parseFloat(m[2]) });
    else if (m[3] !== undefined) toks.push({ t: "str", v: m[3].replace(/""/g, '"') });
    else if (m[4] !== undefined) toks.push({ t: "op", v: m[4] });
    else if (m[5] !== undefined) {
      const up = m[5].toUpperCase();
      if (up === "TRUE") toks.push({ t: "bool", v: true });
      else if (up === "FALSE") toks.push({ t: "bool", v: false });
      else toks.push({ t: "name", v: up });
    }
  }
  return toks;
}
function cfParse(tokens) {
  let pos = 0;
  const peek = () => tokens[pos];
  const next = () => tokens[pos++];
  function parseExpr(minPrec) {
    let left = parseUnary();
    while (true) {
      const tk = peek();
      if (!tk || tk.t !== "op") break;
      const prec = CF_BINPREC[tk.v];
      if (prec == null || prec < minPrec) break;
      next();
      const right = parseExpr(tk.v === "^" ? prec : prec + 1);
      left = { k: "bin", op: tk.v, a: left, b: right };
    }
    return left;
  }
  function parseUnary() {
    const tk = peek();
    if (tk && tk.t === "op" && (tk.v === "-" || tk.v === "+")) { next(); return { k: "un", op: tk.v, a: parseUnary() }; }
    return parsePrimary();
  }
  function parsePrimary() {
    const tk = next();
    if (!tk) throw 0;
    if (tk.t === "num") return { k: "num", v: tk.v };
    if (tk.t === "str") return { k: "str", v: tk.v };
    if (tk.t === "bool") return { k: "bool", v: tk.v };
    if (tk.t === "ref") {
      if (peek() && peek().t === "op" && peek().v === ":") { next(); const r2 = next(); return { k: "range", a: tk.v, b: r2 && r2.v }; }
      return { k: "ref", v: tk.v };
    }
    if (tk.t === "name") {
      if (peek() && peek().t === "op" && peek().v === "(") {
        next();
        const args = [];
        if (!(peek() && peek().t === "op" && peek().v === ")")) {
          args.push(parseExpr(0));
          while (peek() && peek().t === "op" && peek().v === ",") { next(); args.push(parseExpr(0)); }
        }
        const cl = next();
        if (!cl || cl.v !== ")") throw 0;
        return { k: "call", name: tk.v, args };
      }
      throw 0;
    }
    if (tk.t === "op" && tk.v === "(") { const e = parseExpr(0); const c = next(); if (!c || c.v !== ")") throw 0; return e; }
    throw 0;
  }
  const ast = parseExpr(0);
  if (pos < tokens.length) throw 0;
  return ast;
}
function cfRefToRC(ref, dr, dc) {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(ref);
  if (!m) return null;
  let col = 0;
  const letters = m[2].toUpperCase();
  for (let i = 0; i < letters.length; i++) col = col * 26 + (letters.charCodeAt(i) - 64);
  col -= 1;
  let row = parseInt(m[4], 10) - 1;
  if (!m[1]) col = (col + dc) % 16384; // za krawędzią arkusza zawija się jak w Excelu
  if (!m[3]) row = (row + dr) % 1048576;
  return { r: row, c: col };
}
function cfEval(node, ctx) {
  if (!node) return CF_ERR;
  switch (node.k) {
    case "num": case "str": case "bool": return node.v;
    case "ref": { const rc = cfRefToRC(node.v, ctx.dr, ctx.dc); return rc ? cfCellValue(ctx.sheet, rc.r, rc.c) : CF_ERR; }
    case "range": return cfRangeValues(node, ctx);
    case "un": { const a = cfEval(node.a, ctx); if (cfIsErr(a)) return a; const n = cfNum(a); return isNaN(n) ? CF_ERR : (node.op === "-" ? -n : n); }
    case "bin": return cfEvalBin(node, ctx);
    case "call": return cfEvalCall(node, ctx);
  }
  return CF_ERR;
}
function cfRangeValues(node, ctx) {
  const a = cfRefToRC(node.a, ctx.dr, ctx.dc);
  const b = cfRefToRC(node.b, ctx.dr, ctx.dc);
  if (!a || !b) return CF_ERR;
  const out = [];
  // jeden koniec zawinięty za krawędź arkusza: czytamy tylko do końca danych (jak FormulaEngine.shift)
  const used = cfDecodeRange(ctx.sheet["!ref"]);
  if (used && a.r - b.r > 524288) a.r = Math.max(b.r, used.e.r);
  if (used && a.c - b.c > 8192) a.c = Math.max(b.c, used.e.c);
  for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++)
    for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++)
      out.push(cfCellValue(ctx.sheet, r, c));
  return out;
}
function cfEvalBin(node, ctx) {
  const a = cfEval(node.a, ctx); if (cfIsErr(a)) return a;
  const b = cfEval(node.b, ctx); if (cfIsErr(b)) return b;
  const op = node.op;
  if (op === "&") return cfStr(a) + cfStr(b);
  if (["=", "<>", "<", ">", "<=", ">="].includes(op)) return cfCompare(op, a, b);
  const x = cfNum(a), y = cfNum(b);
  if (isNaN(x) || isNaN(y)) return CF_ERR;
  if (op === "+") return x + y;
  if (op === "-") return x - y;
  if (op === "*") return x * y;
  if (op === "/") return y === 0 ? CF_ERR : x / y;
  if (op === "^") return Math.pow(x, y);
  return CF_ERR;
}
function cfFlat(args) {
  const out = [];
  for (const a of args) { if (Array.isArray(a)) out.push(...a); else out.push(a); }
  return out;
}
function cfEvalCall(node, ctx) {
  const name = node.name, A = node.args;
  if (name === "IF") { const c = cfBool(cfEval(A[0], ctx)); if (cfIsErr(c)) return c; return c ? cfEval(A[1], ctx) : (A[2] !== undefined ? cfEval(A[2], ctx) : false); }
  if (name === "AND") { for (const a of A) { const v = cfBool(cfEval(a, ctx)); if (cfIsErr(v)) return v; if (!v) return false; } return true; }
  if (name === "OR") { for (const a of A) { const v = cfBool(cfEval(a, ctx)); if (cfIsErr(v)) return v; if (v) return true; } return false; }
  if (name === "NOT") { const v = cfBool(cfEval(A[0], ctx)); if (cfIsErr(v)) return v; return !v; }
  if (name === "IFERROR") { const v = cfEval(A[0], ctx); return cfIsErr(v) ? cfEval(A[1], ctx) : v; }
  if (name === "TODAY" || name === "NOW") return cfToday();
  const args = A.map((a) => cfEval(a, ctx));
  const tolerant = name === "ISERROR" || name === "ISERR" || name === "ISNA";
  if (!tolerant) for (const a of args) if (cfIsErr(a)) return a;
  return cfFunc(name, args);
}
function cfFunc(name, args) {
  const a0 = args[0];
  const s = (i) => cfStr(args[i]);
  const n = (i) => cfNum(args[i]);
  switch (name) {
    case "ISERROR": case "ISERR": case "ISNA": return cfIsErr(a0);
    case "ISBLANK": return a0 === null;
    case "ISNUMBER": return typeof a0 === "number";
    case "ISTEXT": return typeof a0 === "string";
    case "ISLOGICAL": return typeof a0 === "boolean";
    case "ISNONTEXT": return typeof a0 !== "string";
    case "LEN": return s(0).length;
    case "LEFT": return s(0).slice(0, args[1] === undefined ? 1 : n(1));
    case "RIGHT": { const k = args[1] === undefined ? 1 : n(1); return k <= 0 ? "" : s(0).slice(-k); }
    case "MID": return s(0).substr(Math.max(0, n(1) - 1), n(2));
    case "UPPER": return s(0).toUpperCase();
    case "LOWER": return s(0).toLowerCase();
    case "TRIM": return s(0).trim().replace(/\s+/g, " ");
    // \b\w to tylko ASCII: „łódź” dawało „łóDź” — litera po nie-literze wielka, reszta mała (jak Excel)
    case "PROPER": return s(0).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());
    case "EXACT": return s(0) === s(1);
    case "CONCATENATE": case "CONCAT": return cfFlat(args).map(cfStr).join("");
    case "SEARCH": { const p = s(0).toLowerCase(), w = s(1).toLowerCase(); const st = args[2] === undefined ? 0 : n(2) - 1; const i = w.indexOf(p, st); return i < 0 ? CF_ERR : i + 1; }
    case "FIND": { const p = s(0), w = s(1); const st = args[2] === undefined ? 0 : n(2) - 1; const i = w.indexOf(p, st); return i < 0 ? CF_ERR : i + 1; }
    case "ABS": return Math.abs(n(0));
    case "INT": return Math.floor(n(0));
    // połówki od zera jak Excel (Math.round: −2,5 → −2); EPSILON łata 1,005 → 1,01
    case "ROUND": { const f = Math.pow(10, n(1) || 0), x = n(0); return Math.sign(x) * Math.round(Math.abs(x) * f * (1 + Number.EPSILON)) / f; }
    case "ROUNDDOWN": { const f = Math.pow(10, n(1) || 0); return Math.trunc(n(0) * f) / f; }
    case "MOD": { const y = n(1); return y === 0 ? CF_ERR : ((n(0) % y) + y) % y; }
    case "SQRT": return Math.sqrt(n(0));
    case "POWER": return Math.pow(n(0), n(1));
    case "MIN": { const v = cfFlat(args).map(cfNum).filter((x) => !isNaN(x)); return v.length ? arrMin(v) : 0; }
    case "MAX": { const v = cfFlat(args).map(cfNum).filter((x) => !isNaN(x)); return v.length ? arrMax(v) : 0; }
    case "SUM": return cfFlat(args).reduce((acc, x) => acc + (isNaN(cfNum(x)) ? 0 : cfNum(x)), 0);
    case "COUNT": return cfFlat(args).filter((x) => typeof x === "number").length;
    // kryteria jak w formułach komórek (formula-engine.js): „>5”, „Jan*”, pusta komórka = 0…
    // (np. „=LICZ.JEŻELI($W$4:$W$23;F4)=0” — podświetl, czego nie ma na liście)
    case "COUNTIF": case "COUNTIFS": case "SUMIF": {
      if (typeof FormulaEngine === "undefined") return CF_ERR;
      const pairs = [];
      if (name === "SUMIF") pairs.push([args[0], args[1]]);
      else for (let i = 0; i + 1 < args.length; i += 2) pairs.push([args[i], args[i + 1]]);
      const lists = pairs.map(([rg]) => (Array.isArray(rg) ? rg : [rg]));
      const len = lists[0].length;
      if (lists.some((l) => l.length !== len)) return CF_ERR;
      const tests = pairs.map(([, crit]) => FormulaEngine.makeCriterion(crit));
      const sumList = name === "SUMIF" ? (args[2] === undefined ? lists[0] : (Array.isArray(args[2]) ? args[2] : [args[2]])) : null;
      let acc = 0;
      for (let i = 0; i < len; i++) {
        if (!tests.every((t, k) => t(lists[k][i]))) continue;
        if (sumList) { const x = sumList[i]; if (typeof x === "number") acc += x; } else acc++;
      }
      return acc;
    }
    case "COUNTA": return cfFlat(args).filter((x) => x !== null && x !== "").length;
    case "AVERAGE": { const v = cfFlat(args).filter((x) => typeof x === "number"); return v.length ? v.reduce((a, b) => a + b, 0) / v.length : CF_ERR; }
    case "VALUE": { const x = Number(s(0).replace(/\s/g, "").replace(",", ".")); return isNaN(x) ? CF_ERR : x; }
    case "YEAR": return cfSerialToDate(n(0)).getUTCFullYear();
    case "MONTH": return cfSerialToDate(n(0)).getUTCMonth() + 1;
    case "DAY": return cfSerialToDate(n(0)).getUTCDate();
    // jak Excel: typ 1 (domyślny) niedziela=1…sobota=7, typ 2 poniedziałek=1…7, typ 3 poniedziałek=0…6
    // (dawniej zawsze poniedziałek=1 — reguła „=DZIEŃ.TYG(A1)=1” barwiła poniedziałki zamiast niedziel)
    case "WEEKDAY": {
      const wd = cfSerialToDate(n(0)).getUTCDay();
      const type = args[1] === undefined ? 1 : n(1);
      if (type === 2) return wd === 0 ? 7 : wd;
      if (type === 3) return (wd + 6) % 7;
      return wd + 1;
    }
    // daty z Date.UTC liczone też w UTC (cfDateToSerial czyta czas lokalny — w strefach UTC− dzień wstecz)
    case "DATE": return cfUtcToSerial(Date.UTC(n(0), n(1) - 1, n(2)));
    case "EDATE": {
      const d = cfSerialToDate(n(0));
      const y = d.getUTCFullYear(), m = d.getUTCMonth() + n(1);
      const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate(); // 31.01 + 1 mies. = 28/29.02, nie 2/3.03
      return cfUtcToSerial(Date.UTC(y, m, Math.min(d.getUTCDate(), last)));
    }
    case "DATEDIF": {
      const a = n(0), b = n(1);
      if (isNaN(a) || isNaN(b) || b < a) return CF_ERR;
      const d1 = cfSerialToDate(a), d2 = cfSerialToDate(b);
      const y1 = d1.getUTCFullYear(), m1 = d1.getUTCMonth(), day1 = d1.getUTCDate();
      const y2 = d2.getUTCFullYear(), m2 = d2.getUTCMonth(), day2 = d2.getUTCDate();
      const unit = String(s(2)).toLowerCase();
      if (unit === "d") return Math.round(b - a);
      if (unit === "m") { let mo = (y2 - y1) * 12 + (m2 - m1); if (day2 < day1) mo--; return mo; }
      if (unit === "y") { let yr = y2 - y1; if (m2 < m1 || (m2 === m1 && day2 < day1)) yr--; return yr; }
      if (unit === "ym") { let mo = (y2 - y1) * 12 + (m2 - m1); if (day2 < day1) mo--; return ((mo % 12) + 12) % 12; }
      if (unit === "md") { let dd = day2 - day1; if (dd < 0) dd += new Date(Date.UTC(y2, m2, 0)).getUTCDate(); return dd; }
      if (unit === "yd") {
        let start = Date.UTC(y2, m1, day1);
        if (start > Date.UTC(y2, m2, day2)) start = Date.UTC(y2 - 1, m1, day1);
        return Math.round((Date.UTC(y2, m2, day2) - start) / 86400000);
      }
      return CF_ERR;
    }
    case "ROUNDUP": { const f = Math.pow(10, n(1) || 0); const x = n(0) * f; return (x < 0 ? Math.floor(x) : Math.ceil(x)) / f; }
  }
  return CF_ERR;
}

// ---- parsowanie dxf + reguł CF z XML ----
// `wb` (skoroszyt z motywem) podaje się przy wczytywaniu; bez niego: otwarty plik.
function cfColorFromEl(el, wb) {
  if (!el) return null;
  const node = {};
  if (el.hasAttribute("rgb")) node.rgb = el.getAttribute("rgb");
  if (el.hasAttribute("theme")) node.theme = parseInt(el.getAttribute("theme"), 10);
  if (el.hasAttribute("tint")) node.tint = parseFloat(el.getAttribute("tint"));
  if (el.hasAttribute("indexed")) node.indexed = parseInt(el.getAttribute("indexed"), 10);
  if (el.hasAttribute("auto")) node.auto = el.getAttribute("auto");
  return colorFromStyleNode(node, true, wb);
}
const cfEl = (el, name) => el.getElementsByTagNameNS("*", name)[0];
function parseDxfEl(dxf, wb) {
  let fontColor = null;
  /** @type {(boolean | null)[]} */ let [bold, italic] = [null, null]; // null = reguła o tym nie mówi, false = zdejmuje pogrubienie komórki
  const fontEl = cfEl(dxf, "font");
  if (fontEl) {
    fontColor = cfColorFromEl(cfEl(fontEl, "color"), wb);
    const on = (/** @type {Element | undefined} */ el) => (el ? !/^(?:0|false)$/.test(el.getAttribute("val") || "") : null);
    bold = on(cfEl(fontEl, "b"));
    italic = on(cfEl(fontEl, "i"));
  }
  let fillColor = null;
  const pf = cfEl(dxf, "patternFill");
  if (pf && pf.getAttribute("patternType") !== "none") fillColor = cfColorFromEl(cfEl(pf, "bgColor"), wb) || cfColorFromEl(cfEl(pf, "fgColor"), wb);
  // ramka reguły („podświetl osobę z wyszukiwarki” obwódką): kolor pierwszego boku ze stylem
  let borderColor = null;
  const border = cfEl(dxf, "border");
  if (border) {
    for (const side of ["left", "right", "top", "bottom"]) {
      const el = cfEl(border, side);
      if (el && el.getAttribute("style") && el.getAttribute("style") !== "none") {
        borderColor = cfColorFromEl(cfEl(el, "color"), wb) || "#000000";
        break;
      }
    }
  }
  return { fontColor, fillColor, borderColor, bold, italic };
}
function parseDxfs(stylesXml, wb) {
  const out = [];
  let doc;
  try { doc = new DOMParser().parseFromString(stylesXml, "application/xml"); } catch { return out; }
  const dxfs = doc.getElementsByTagNameNS("*", "dxf"); // także <x:dxf>: inaczej kolory reguł z takiego pliku znikały
  for (let i = 0; i < dxfs.length; i++) out.push(parseDxfEl(dxfs[i], wb));
  return out;
}
function cfDecodeRange(ref) {
  try { return XLSX.utils.decode_range(ref); } catch { return null; }
}
function parseSheetCF(sheetXml, wb) {
  const blocks = [];
  const flag = (/** @type {Element} */ el, /** @type {string} */ name) => /^(?:1|true)$/.test(el.getAttribute(name) || "");
  let doc;
  try { doc = new DOMParser().parseFromString(sheetXml, "application/xml"); } catch { return blocks; }
  // Excel 2010+ zapisuje część reguł (np. odwołania do innego arkusza) w <extLst> jako
  // <x14:conditionalFormatting>: zakres w <xm:sqref>, formuła w <xm:f>, styl w <x14:dxf>.
  const cfs = doc.getElementsByTagNameNS("*", "conditionalFormatting");
  let pos = 0; // który to <cfRule> w arkuszu: po tym numerze zmienia regułę cf-rules.js
  for (let i = 0; i < cfs.length; i++) {
    const cf = cfs[i];
    const sqEl = Array.from(cf.children).find((el) => el.localName === "sqref");
    const sqref = cf.getAttribute("sqref") || (sqEl ? sqEl.textContent : "");
    const ranges = sqref.trim().split(/\s+/).filter(Boolean).map(cfDecodeRange).filter(Boolean);
    const ruleEls = cf.getElementsByTagNameNS("*", "cfRule");
    if (!ranges.length) { pos += ruleEls.length; continue; }
    const x14 = !cf.hasAttribute("sqref"); // z <extLst>
    // Formuła reguły jest zapisana względem lewego górnego rogu CAŁEGO obszaru (wszystkich
    // zakresów sqref), nie pierwszego zakresu: „V6:V25 P6:P31” z formułą „…P6” liczy się od P6.
    // Dawniej kotwica V6 przesuwała odwołania o 6 kolumn (wyszukiwarka barwiła złe osoby).
    const anchor = { r: Math.min(...ranges.map((g) => g.s.r)), c: Math.min(...ranges.map((g) => g.s.c)) };
    const rules = [];
    for (let j = 0; j < ruleEls.length; j++) {
      const re = ruleEls[j];
      const rule = {
        pos: pos++,
        x14,
        pivot: flag(cf, "pivot"),
        link: x14 ? re.getAttribute("id") : cfEl(re, "id")?.textContent || null, // pasek danych: ta sama reguła w <extLst>
        type: re.getAttribute("type"),
        dxfId: re.hasAttribute("dxfId") ? parseInt(re.getAttribute("dxfId"), 10) : null,
        priority: re.hasAttribute("priority") ? parseInt(re.getAttribute("priority"), 10) : 0,
        operator: re.getAttribute("operator") || "",
        text: re.getAttribute("text") || "",
        timePeriod: re.getAttribute("timePeriod") || "",
        stopIfTrue: flag(re, "stopIfTrue"),
        formulas: Array.from(re.children).filter((el) => el.localName === "formula" || el.localName === "f").map((f) => f.textContent),
        dxf: cfEl(re, "dxf") ? parseDxfEl(cfEl(re, "dxf"), wb) : null,
        rank: re.hasAttribute("rank") ? parseInt(re.getAttribute("rank"), 10) : 10,
        percent: flag(re, "percent"),
        bottom: flag(re, "bottom"),
        aboveAverage: !re.hasAttribute("aboveAverage") || flag(re, "aboveAverage"),
        equalAverage: flag(re, "equalAverage"),
        colorScale: /** @type {{ cfvos: any[], colors: any[] } | null} */ (null),
        _ast: {},
      };
      const cs = cfEl(re, "colorScale");
      if (cs) {
        const cfvos = Array.from(cs.getElementsByTagNameNS("*", "cfvo")).map((v) => ({ type: v.getAttribute("type"), val: v.getAttribute("val") }));
        const colors = Array.from(cs.getElementsByTagNameNS("*", "color")).map((el) => cfColorFromEl(el, wb));
        rule.colorScale = { cfvos, colors };
      }
      rules.push(rule);
    }
    rules.sort((a, b) => a.priority - b.priority);
    blocks.push({ ranges, anchor, rules });
  }
  return blocks;
}
function cfSheetPathsFromRels(relsXml) {
  const map = new Map();
  parseRelationshipTargets(relsXml).forEach((target, id) => {
    if (!/worksheets\//.test(target)) return;
    let path = decodeXmlEntities(target);
    if (path.startsWith("/")) path = path.slice(1);
    else if (!path.startsWith("xl/")) path = "xl/" + path.replace(/^\.\//, "");
    map.set(id, path);
  });
  return map;
}
/** Czyta reguły i niczego nie zmienia: oddaje funkcję, która podmienia je w aplikacji (razem ze skoroszytem, gdy otwieranie jest nadal aktualne).
 * @param {any} bytes @param {any} wb @param {Record<string, any> | null} [wasmMeta] @returns {Promise<() => void>} */
async function buildConditionalFormatting(bytes, wb, wasmMeta = null) {
  let dxfs = /** @type {any[]} */ ([]);
  let sheets = /** @type {Map<string, any[]> | null} */ (null);
  let tables = {};
  const apply = () => {
    currentDxfs = dxfs;
    currentCFRules = sheets;
    cfEvalCache = new Map();
    currentTables = tables;
    cfClearFormulaAstCache();
  };
  if (!wb) return apply;
  // Szybki tor z jednego przebiegu Rust/WASM (bez ponownego JSZip.loadAsync na głównym wątku).
  if (wasmMeta && typeof wasmMeta === "object") {
    try {
      if (Array.isArray(wasmMeta.tables) && wasmMeta.tables.length) {
        tables = parseTablesFromEntries(
          wasmMeta.tables.map((t) => ({ path: t.p, sheetName: t.s || null, xml: t.x }))
        );
      }
      if (wasmMeta.dxfsXml) dxfs = parseDxfs(wasmMeta.dxfsXml, wb);
      const rules = new Map();
      const tails = wasmMeta.sheetTailXml;
      if (tails && typeof tails.forEach === "function") {
        tails.forEach((xml, name) => {
          if (!xml || xml.indexOf("conditionalFormatting") === -1) return;
          const blocks = parseSheetCF(xml, wb);
          if (blocks.length) rules.set(name, blocks);
        });
      }
      sheets = rules.size ? rules : null;
      return apply;
    } catch {
      dxfs = [];
      tables = {};
    }
  }
  if (typeof JSZip === "undefined" || !bytes) return apply;
  try {
    const zip = await getSharedWorkbookZip(bytes);
    if (!zip) return apply;
    tables = await parseTables(zip);
    const stylesXml = await readSharedZipText(zip, "xl/styles.xml");
    if (stylesXml) dxfs = parseDxfs(stylesXml, wb);
    const wbXml = await readSharedZipText(zip, "xl/workbook.xml");
    const relsXml = await readSharedZipText(zip, "xl/_rels/workbook.xml.rels");
    if (!wbXml || !relsXml) return apply;
    const ridToPath = cfSheetPathsFromRels(relsXml);
    const rules = new Map();
    const sheetRe = /<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"[^>]*?\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml))) {
      const name = decodeXmlEntities(sm[1]);
      const path = ridToPath.get(sm[2]);
      const xml = path ? await readSharedZipText(zip, path) : undefined;
      if (xml == null) continue;
      if (xml.indexOf("conditionalFormatting") === -1) continue;
      const blocks = parseSheetCF(sheetXmlWithoutData(xml), wb);
      if (blocks.length) rules.set(name, blocks);
    }
    sheets = rules.size ? rules : null;
  } catch { /* uszkodzony ZIP albo XML: bez kolorów z reguł */ }
  return apply;
}

// ---- ewaluacja CF per arkusz (z cache) ----
// Kolory liczymy dla komórek, które tabela właśnie rysuje (cfSheetColors niżej), a nie z góry dla całego arkusza:
// dlatego nie ma limitu komórek (dawniej po 400 tys. kolory urywały się bez słowa).
function getSheetCFMap(sheetName) {
  if (!currentCFRules || !currentCFRules.has(sheetName)) { cfEvalCache.clear(); return null; }
  // każda zmiana danych (wpis, przeliczenie formuł, Cofnij, wklejenie) podbija sheetDataStamp —
  // kolory liczymy wtedy od nowa, jak Excel (dawniej zostawały te z otwarcia pliku)
  const hit = cfEvalCache.get(sheetName);
  if (hit && hit.current()) return hit;
  cfEvalCache.clear(); // tylko otwarty arkusz: sumy i zakresy dużego arkusza nie zalegają w pamięci
  const colors = cfSheetColors(sheetName);
  cfEvalCache.set(sheetName, colors);
  return colors;
}
// Po zmianie wartości (wpis, wklejenie, Delete, Cofnij…) — wołane z formula-calc.js po
// przeliczeniu formuł. Edytor zmienia tylko tekst jednej komórki, a reguła może barwić
// zupełnie inne (wyszukiwarka „=D2=$G$2”), więc gdy zmienił się kolor narysowanej komórki, rysujemy tabelę.
// Przy otwartym edytorze czekamy: ponowne rysowanie zamknęłoby pole. Porównujemy tylko wiersze w tabeli; odłączone
// (pula przewijania, virt-rows.js) wyrzucamy, więc po przewinięciu zbudują się od nowa z aktualnym kolorem.
let cfShownDay = 0; // dzień, dla którego stoją kolory w tabeli (renderActiveTable); Raport i filtr liczą kolory od nowa bez niej
function cfRepaintAfterEdit() {
  if (typeof currentSheetName === "undefined" || !cellStyleShowConditionalFormatting) return;
  const hit = cfEvalCache.get(currentSheetName);
  if (!hit || (hit.current() && cfShownDay === cfToday())) return; // nic nie narysowano albo już aktualne
  _rowNodeCache.forEach((tr, key) => { if (!tr.isConnected) _rowNodeCache.delete(key); });
  if (typeof activeCellEditor !== "undefined" && activeCellEditor) return;
  if (typeof swbEntry !== "undefined" && swbEntry.tableLater()) return; // Wpisywanie zasłania tabelę: narysuje ją po wyjściu
  cfShownDay = cfToday();
  if (hit.drawnChanged([...theadEl.rows, ..._rowNodeCache.values()])) renderActiveTable();
}
if (typeof document !== "undefined") document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") cfRepaintAfterEdit(); });
const CF_LOOK = ["fontColor", "fillColor", "borderColor", "bold", "italic"];
const cfSameColors = (a, b) => CF_LOOK.every((k) => (a?.[k] ?? null) === (b?.[k] ?? null));
// „Powtórzone” liczy jak LICZ.JEŻELI: 5 i tekst „5” to to samo, * i ? w tekście pasują do innych wartości, a pusty wynik formuły do pustych.
function cfCountKey(v) {
  if (typeof v === "number") return cf15(v);
  if (typeof v !== "string") return v;
  const n = typeof FormulaEngine === "undefined" ? null : FormulaEngine.parseNumberText(v); // „1,5” i „5%”, ale nie „0x10”
  return n === null ? v.toLowerCase() : cf15(n);
}
function cfCountOf(counts, v) {
  const key = cfCountKey(v);
  if (typeof key !== "string" || !/[*?]/.test(key)) return counts.get(key) || 0;
  let n = 0;
  const test = cfWildcard(key, true);
  counts.forEach((k, x) => { if (typeof x === "string" && test(x)) n += k; });
  return n;
}
// * = dowolny ciąg, ? = jeden znak, ~ przed nimi = zwykły znak. Szukamy kawałków między gwiazdkami po kolei, bez cofania:
// wyrażenie regularne na wzorcu z cudzego pliku (*a*a*a…) potrafiło zawiesić aplikację.
// whole = cały tekst (LICZ.JEŻELI: ~ przed innym znakiem zostaje znakiem); inaczej fragment (SZUKAJ.TEKST: takie ~ przepada).
function cfWildcard(/** @type {string} */ text, /** @type {boolean} */ whole) {
  /** @type {(string | null)[][]} */
  const parts = whole ? [[]] : [[], []];
  const put = (/** @type {string | null} */ ch) => parts[parts.length - 1].push(ch);
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "*") parts.push([]);
    else if (ch === "?") put(null);
    else if (ch !== "~") put(ch);
    else if (/[*?~]/.test(text[i + 1] || "")) put(text[++i]);
    else if (whole) put(ch);
  }
  if (!whole) parts.push([]);
  const first = parts[0], last = parts[parts.length - 1], middle = parts.slice(1, -1);
  return (/** @type {string} */ s) => {
    const at = (/** @type {(string | null)[]} */ part, /** @type {number} */ from) => part.every((ch, k) => ch === null || s[from + k] === ch);
    if (parts.length === 1) return s.length === first.length && at(first, 0);
    const end = s.length - last.length;
    let pos = first.length;
    if (pos > end || !at(first, 0) || !at(last, end)) return false;
    return middle.every((part) => {
      while (pos + part.length <= end && !at(part, pos)) pos++;
      pos += part.length;
      return pos <= end;
    });
  };
}
// Tekst, w którym szuka „zawiera”: liczby i PRAWDA zapisane jak na ekranie (po polsku „12,5”, po angielsku „12.5”)
function cfShownText(v) {
  if (cfIsErr(v)) return "";
  const pl = typeof currentLang !== "undefined" && currentLang === "pl";
  if (typeof v === "boolean") return pl ? (v ? "PRAWDA" : "FAŁSZ") : cfStr(v);
  if (typeof v === "number") return pl ? String(cf15(v)).replace(".", ",") : String(cf15(v));
  return cfStr(v);
}
function cfBlockStats(sheet, block, used) {
  const needs = (...types) => block.rules.some((x) => types.includes(x.type));
  const nums = [];
  let blanks = 0;
  const counts = needs("duplicateValues", "uniqueValues") ? new Map() : null; // przy skali 500 tys. liczb zbędna mapa = pół sekundy
  if (counts && typeof FormulaEngine !== "undefined") FormulaEngine.setLocale(typeof currentLang === "string" ? currentLang : "pl");
  for (const range of block.ranges) {
    const r1 = used ? Math.max(range.s.r, used.s.r) : range.s.r;
    const r2 = used ? Math.min(range.e.r, used.e.r) : range.e.r;
    const c1 = used ? Math.max(range.s.c, used.s.c) : range.s.c;
    const c2 = used ? Math.min(range.e.c, used.e.c) : range.e.c;
    blanks += (range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1);
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const v = cfRuleValue(sheet, r, c);
      if (v === null) continue;
      blanks--;
      if (typeof v === "number") nums.push(v);
      if (!counts) continue;
      const key = cfCountKey(v);
      counts.set(key, (counts.get(key) || 0) + 1);
    }
  }
  if (counts && counts.has("")) counts.set("", counts.get("") + blanks);
  const n = nums.length;
  const avg = n ? nums.reduce((a, b) => a + b, 0) / n : 0;
  // posortowane raz na blok, progi skali raz na regułę (dawniej dla każdej komórki: 10 tys. komórek = kilkanaście sekund)
  const sorted = needs("top10", "colorScale") ? Float64Array.from(nums).sort() : null;
  return { sorted, avg, n, counts, stops: new Map() };
}
function cfLerpColor(h1, h2, t) {
  const p = (h) => { const m = /^#?([0-9a-f]{6})$/i.exec(h || ""); if (!m) return null; const x = parseInt(m[1], 16); return [(x >> 16) & 255, (x >> 8) & 255, x & 255]; };
  const a = p(h1), b = p(h2);
  if (!a || !b) return h1 || h2;
  const c = a.map((v, i) => Math.round(v + (b[i] - v) * t));
  return `#${c.map((v) => v.toString(16).padStart(2, "0")).join("")}`;
}
function cfScaleStops(rule, sorted) {
  const { cfvos, colors } = rule.colorScale;
  if (colors.length < 2 || !sorted.length) return [];
  const lo = sorted[0], hi = sorted[sorted.length - 1];
  const valFor = (cv) => {
    if (cv.type === "min") return lo;
    if (cv.type === "max") return hi;
    if (cv.type === "percentile") return sorted[Math.round((sorted.length - 1) * parseFloat(cv.val) / 100)];
    if (cv.type === "percent") return lo + (hi - lo) * parseFloat(cv.val) / 100;
    return parseFloat(cv.val);
  };
  return cfvos.map((cv, i) => ({ v: valFor(cv), color: colors[i] })).filter((st) => st.color != null && !isNaN(st.v));
}
function cfColorScaleColor(rule, v, stats) {
  if (typeof v !== "number" || !rule.colorScale) return null;
  let stops = stats.stops.get(rule);
  if (!stops) stats.stops.set(rule, stops = cfScaleStops(rule, stats.sorted));
  if (stops.length < 2) return null;
  if (v <= stops[0].v) return stops[0].color;
  if (v >= stops[stops.length - 1].v) return stops[stops.length - 1].color;
  for (let i = 0; i < stops.length - 1; i++) {
    if (v >= stops[i].v && v <= stops[i + 1].v) {
      const span = stops[i + 1].v - stops[i].v || 1;
      return cfLerpColor(stops[i].color, stops[i + 1].color, (v - stops[i].v) / span);
    }
  }
  return null;
}
// Formuła reguły pełnym silnikiem (formula-engine.js — ten sam co w komórkach: PODAJ.POZYCJĘ,
// WYSZUKAJ.PIONOWO, całe kolumny $A:$A, inne arkusze, nazwy…). AST parsowany raz dla komórki
// zakotwiczenia, dla kolejnych przesuwany o (dr, dc) jak przy kopiowaniu formuły.
// Zwraca wartość albo undefined (brak silnika / nieobsługiwana funkcja → mini-silnik niżej).
function cfEvalFull(rule, i, ctx) {
  if (typeof FormulaEngine === "undefined" || typeof fcContext !== "function" || !ctx.sheetName) return undefined;
  const FE = FormulaEngine;
  if (!rule._fc) rule._fc = {};
  let ast = rule._fc[i];
  if (ast === undefined) {
    ast = null;
    try {
      const a = FE.parse(rule.formulas[i] || "", { lang: "en" });
      if ([...FE.functionsOf(a)].every((n) => FE.isSupported(n))) ast = a;
    } catch { /* zostaje mini-silnik */ }
    rule._fc[i] = ast;
  }
  if (!ast) return undefined;
  let v;
  try {
    const here = FE.shift(ast, ctx.dr, ctx.dc, true);
    v = FE.evaluate(fcIs1904() ? cfShiftLiterals(here, ctx.sheet) : here, fcContext(ctx.sheetName, ctx.r, ctx.c));
  } catch { return undefined; }
  if (v === FE.UNSUPPORTED) return undefined;
  return FE.isErr(v) ? CF_ERR : v;
}
function cfRuleFormula(rule, i, ctx) {
  const full = cfEvalFull(rule, i, ctx);
  if (full !== undefined) return full;
  let ast = rule._ast[i];
  if (ast === undefined) { try { ast = cfParse(cfTokenize(rule.formulas[i] || "")); } catch { ast = null; } rule._ast[i] = ast; }
  return ast ? cfEval(ast, ctx) : CF_ERR;
}
function cfRuleResult(rule, sheet, r, c, dr, dc, stats, sheetName) {
  const t = rule.type;
  if (t === "colorScale") {
    const col = cfColorScaleColor(rule, cfRuleValue(sheet, r, c), stats);
    return col ? { fillColor: col } : null;
  }
  let matched = false;
  if (t === "expression") {
    // tekst jako wynik reguły Excel traktuje jak FAŁSZ (bez błędu)
    const v = cfRuleFormula(rule, 0, { sheet, sheetName, r, c, dr, dc });
    matched = typeof v !== "string" && cfBool(v) === true;
  } else if (t === "cellIs") {
    matched = cfCellIs(rule, sheet, r, c, dr, dc, sheetName);
  } else if (t === "timePeriod") {
    matched = cfInPeriod(rule.timePeriod, cfRuleValue(sheet, r, c));
  } else if (t === "containsText" || t === "notContainsText" || t === "beginsWith" || t === "endsWith") {
    const val = cfCellValue(sheet, r, c);
    const str = cfShownText(val).toLowerCase();
    const needle = (rule.text || "").toLowerCase();
    if (needle) {
      // Excel szuka jak SZUKAJ.TEKST: ze znakami * ? ~
      if (t === "containsText" || t === "notContainsText") {
        const has = /[*?~]/.test(needle) ? !!str && (rule._test ||= cfWildcard(needle, false))(str) : str.includes(needle);
        matched = has === (t === "containsText");
      }
      else if (t === "beginsWith") matched = str.startsWith(needle);
      else matched = str.endsWith(needle);
    }
  } else if (t === "top10") {
    const v = cfRuleValue(sheet, r, c);
    const len = stats.sorted.length;
    if (typeof v === "number" && len) {
      let k = rule.rank || 10;
      if (rule.percent) k = Math.max(1, Math.round(stats.n * k / 100));
      const i = Math.min(k, len);
      const th = stats.sorted[rule.bottom ? i - 1 : len - i];
      matched = th != null && (rule.bottom ? v <= th : v >= th);
    }
  } else if (t === "aboveAverage") {
    const v = cfRuleValue(sheet, r, c);
    if (typeof v === "number") {
      const above = rule.aboveAverage !== false;
      if (rule.equalAverage) matched = above ? v >= stats.avg : v <= stats.avg;
      else matched = above ? v > stats.avg : v < stats.avg;
    }
  } else if (t === "duplicateValues" || t === "uniqueValues") {
    const v = cfRuleValue(sheet, r, c);
    if (v !== null) {
      const cnt = cfCountOf(stats.counts, v);
      matched = t === "duplicateValues" ? cnt > 1 : cnt === 1;
    }
  } else {
    return null;
  }
  if (!matched) return null;
  const dxf = rule.dxf || (rule.dxfId != null ? currentDxfs[rule.dxfId] : null);
  if (!dxf) return {}; // „nie formatuj”: bez koloru, ale „zatrzymaj” dalej działa
  return dxf;
}
function cfCellIs(rule, sheet, r, c, dr, dc, sheetName) {
  const val = cfRuleValue(sheet, r, c);
  if (cfIsErr(val)) return false;
  const shift = cfDateShift(sheet, r, c);
  const ev = (i) => {
    const v = cfRuleFormula(rule, i, { sheet, sheetName, r, c, dr, dc });
    return shift && /^\s*[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[-+]?\d+)?\s*$/i.test(rule.formulas[i] || "") ? v + shift : v;
  };
  const v1 = ev(0);
  if (cfIsErr(v1)) return false;
  const op = rule.operator;
  if (op === "between" || op === "notBetween") {
    const v2 = ev(1);
    if (cfIsErr(v2)) return false;
    const [lo, hi] = cfCompare("<=", v1, v2) ? [v1, v2] : [v2, v1];
    const inside = cfCompare(">=", val, lo) && cfCompare("<=", val, hi);
    return op === "between" ? inside : !inside;
  }
  const opMap = { greaterThan: ">", lessThan: "<", equal: "=", notEqual: "<>", greaterThanOrEqual: ">=", lessThanOrEqual: "<=" };
  const o = opMap[op];
  return o ? cfCompare(o, val, v1) === true : false;
}
const CF_STATS_TYPES = new Set(["top10", "aboveAverage", "colorScale", "duplicateValues", "uniqueValues"]);
// Wygląd z reguł jednego arkusza: at(r, c) → { fontColor, fillColor, borderColor, bold, italic } albo null. Progi i sumy reguł liczą się raz, przy
// pierwszej komórce, która ich potrzebuje; po zmianie danych (sheetDataStamp) wszystko od nowa, także dla wierszy dorysowanych
// przy przewijaniu. Narysowane kolory pamięta sam wiersz (tr._swbCf), więc znikają razem z nim: pamięć nie rośnie przy przewijaniu.
function cfSheetColors(sheetName) {
  let stamp = -1;
  /** @type {Record<string, any> | null} */
  let sheet = null;
  /** @type {{ s: { r: number, c: number }, e: { r: number, c: number } } | null} */
  let used = null;
  let ordered = [], stats = new Map(), matrixCache = null;
  let rowOf = -1, rowRules = [];
  let checked = sheetDataStamp; // stan danych, dla którego narysowane wiersze mają aktualne kolory (nowy obiekt = pełne rysowanie)
  let day = cfToday(); // „dziś” zmienia się też bez zmiany danych: aplikacja bywa otwarta przez noc

  function refresh() {
    if (stamp === sheetDataStamp) return;
    stamp = sheetDataStamp;
    stats = new Map();
    rowOf = -1;
    matrixCache = null;
    sheet = workbook?.Sheets[sheetName];
    used = sheet ? cfDecodeRange(sheet["!ref"]) : null;
    // Priorytet reguł jest wspólny dla całego arkusza (także między blokami i regułami x14), więc układamy reguły, nie bloki;
    // komórka bierze kolor z PIERWSZEJ pasującej. Przy równym priorytecie zostaje kolejność z pliku.
    ordered = (sheet && currentCFRules && currentCFRules.get(sheetName) || [])
      .flatMap((/** @type {any} */ block) => block.rules.map((/** @type {any} */ rule) => ({ block, rule }))).sort((a, b) => a.rule.priority - b.rule.priority);
  }
  function statsOf(block) {
    let st = stats.get(block);
    if (st === undefined) {
      st = block.rules.some((r) => CF_STATS_TYPES.has(r.type)) ? cfBlockStats(sheet, block, used) : null;
      stats.set(block, st);
    }
    return st;
  }
  function compute(r, c) {
    if (used && (r < used.s.r || r > used.e.r || c < used.s.c || c > used.e.c)) return null;
    // tabela pyta wierszami: reguły spoza wiersza odpadają raz (pliki z setkami pociętych reguł)
    if (rowOf !== r) { rowOf = r; rowRules = ordered.filter((x) => x.block.ranges.some((g) => r >= g.s.r && r <= g.e.r)); }
    /** @type {Record<string, any>} */
    const look = { fontColor: null, fillColor: null, borderColor: null, bold: null, italic: null };
    let left = CF_LOOK.length;
    for (const { block, rule } of rowRules) {
      if (!block.ranges.some((g) => r >= g.s.r && r <= g.e.r && c >= g.s.c && c <= g.e.c)) continue;
      const res = cfRuleResult(rule, sheet, r, c, r - block.anchor.r, c - block.anchor.c, statsOf(block), sheetName);
      if (!res) continue;
      for (const k of CF_LOOK) if (look[k] === null && res[k] != null) { look[k] = res[k]; left--; }
      if (rule.stopIfTrue || !left) break;
    }
    return left < CF_LOOK.length ? look : null;
  }
  function at(r, c) {
    refresh();
    // wspólna pamięć zakresów dla pełnego silnika (LICZ.JEŻELI($A:$A;A1) w każdej komórce)
    const fcReady = typeof fcContext === "function" && typeof FormulaEngine !== "undefined" && FormulaEngine.makeMatrixCache;
    if (fcReady) {
      fcContext(sheetName, 0, 0); // odświeża fcBaseCtx po zmianie skoroszytu albo tabel
      if (!matrixCache) matrixCache = FormulaEngine.makeMatrixCache();
      if (fcBaseCtx) fcBaseCtx.matrixCache = matrixCache;
    }
    try { return compute(r, c); } catch { return null; } finally { if (fcReady && fcBaseCtx) fcBaseCtx.matrixCache = null; }
  }
  return {
    at,
    // kolor komórki rysowanej w wierszu tr, zapamiętany w nim do porównania
    draw(tr, r, c) {
      const color = at(r, c);
      if (!tr._swbCf) tr._swbCf = { r, cols: [] };
      tr._swbCf.cols[c] = color;
      return color;
    },
    current: () => checked === sheetDataStamp && day === cfToday(),
    // czy po zmianie danych któraś komórka narysowanych wierszy ma inny kolor
    drawnChanged(rows) {
      checked = sheetDataStamp;
      day = cfToday();
      for (const { _swbCf: row } of rows) {
        if (row && row.cols.some((old, c) => !cfSameColors(old, at(row.r, c)))) return true;
      }
      return false;
    },
  };
}

function parseTablesFromEntries(entries) {
  const tables = {};
  for (const entry of entries || []) {
    const f = entry.path;
    const xml = entry.xml;
    if (!xml) continue;
    const refM = xml.match(/\bref="([A-Z]+\d+:[A-Z]+\d+|[A-Z]+\d+)"/);
    if (!refM) continue;
    let startCol;
    try { startCol = XLSX.utils.decode_range(refM[1]).s.c; } catch { continue; }
    const cols = {};
    let cm, idx = 0;
    const colRe = /<tableColumn\b[^>]*\bname="([^"]+)"/g;
    while ((cm = colRe.exec(xml))) { cols[decodeXmlEntities(cm[1]).toLowerCase()] = startCol + idx; idx++; }
    const colNames = [];
    const colNameRe = /<tableColumn\b[^>]*\bname="([^"]+)"/g;
    let cn;
    while ((cn = colNameRe.exec(xml))) colNames.push(decodeXmlEntities(cn[1]).replace(/_x000a_/gi, "\n"));
    const meta = {
      columns: cols,
      colNames, // kolejność kolumn — do odwołań Tabela[Kolumna] w silniku formuł
      ref: refM[1],
      sheetName: entry.sheetName || null,
      totalsRowShown: /\btotalsRowShown="1"/.test(xml),
      headerRows: Number((xml.match(/\bheaderRowCount="(\d+)"/) || [])[1] ?? 1),
      totalsRows: Number((xml.match(/\btotalsRowCount="(\d+)"/) || [])[1] ?? 0),
      filtered: /<filterColumn\b/.test(xml), // filtr z warunkiem: ukryte wiersze pomija też SUBTOTAL(1–11)
      // styl tabeli (paski wierszy) — table.js tableBandColorAt
      styleName: ((xml.match(/<tableStyleInfo\b[^>]*\bname="([^"]+)"/) || [])[1]) || "",
      rowStripes: /<tableStyleInfo\b[^>]*\bshowRowStripes="1"/.test(xml),
      // formuły kolumn obliczeniowych (w kolejności kolumn; null = zwykła kolumna) — zapis jak Excel:
      // tekst formuły dla PIERWSZEGO wiersza danych, angielskie nazwy (row-grow.js: nowe wiersze, zapis)
      calc: Array.from(xml.matchAll(/<tableColumn\b[^>]*?(?:\/>|>([\s\S]*?)<\/tableColumn>)/g)).map((m) => {
        const fc = m[1] && /<calculatedColumnFormula\b[^>]*>([\s\S]*?)<\/calculatedColumnFormula>/.exec(m[1]);
        return fc ? decodeXmlEntities(fc[1]) : null;
      }),
      path: f,
    };
    const nameM = xml.match(/<table\b[^>]*\bname="([^"]+)"/);
    const dispM = xml.match(/\bdisplayName="([^"]+)"/);
    meta.displayName = decodeXmlEntities((dispM || nameM || [])[1] || ""); // z wielkością liter (anonimizacja: opis kolumn)
    if (nameM) tables[decodeXmlEntities(nameM[1]).toLowerCase()] = meta;
    if (dispM) tables[decodeXmlEntities(dispM[1]).toLowerCase()] = meta;
  }
  return tables;
}

// Parsuje xl/tables/*.xml → currentTables: nazwa/displayName(lower) ->
// { columns: {kol(lower): absColIndex}, ref, sheetName, totalsRowShown }.
// sheetName potrzebny m.in. do DV list ze structured ref (Tabela[Kolumna]).
async function parseTables(zip) {
  const wbXml = await readSharedZipText(zip, "xl/workbook.xml");
  const relsXml = await readSharedZipText(zip, "xl/_rels/workbook.xml.rels");
  const pathToSheetName = {};
  if (wbXml && relsXml) {
    const ridToPath = cfSheetPathsFromRels(relsXml);
    const sheetRe = /<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"[^>]*?\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml))) {
      const name = decodeXmlEntities(sm[1]);
      const path = ridToPath.get(sm[2]);
      if (!path) continue;
      pathToSheetName[path] = name;
      pathToSheetName[path.replace(/^xl\//, "")] = name;
    }
  }
  const tableToSheet = {};
  const relFiles = Object.keys(zip.files).filter((f) => /xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/i.test(f));
  for (const rf of relFiles) {
    const sheetFile = rf.replace("/_rels/", "/").replace(/\.rels$/i, "");
    const sheetName = pathToSheetName[sheetFile] || pathToSheetName[sheetFile.replace(/^xl\//, "")];
    if (!sheetName) continue;
    let rxml;
    try { rxml = await zip.file(rf).async("string"); } catch { continue; }
    const tRe = /Target="([^"]*tables\/table\d+\.xml)"/gi;
    let tm;
    while ((tm = tRe.exec(rxml))) {
      let tpath = tm[1].replace(/\\/g, "/");
      if (tpath.startsWith("../")) tpath = "xl/" + tpath.replace(/^\.\.\//, "");
      else if (!tpath.startsWith("xl/")) tpath = "xl/tables/" + tpath.split("/").pop();
      tableToSheet[tpath] = sheetName;
    }
  }
  const files = Object.keys(zip.files).filter((f) => /xl\/tables\/table\d+\.xml$/i.test(f));
  const entries = [];
  for (const f of files) {
    let xml;
    try { xml = await zip.file(f).async("string"); } catch { continue; }
    entries.push({ path: f, sheetName: tableToSheet[f] || null, xml });
  }
  return parseTablesFromEntries(entries);
}

// Zamienia odwołania strukturalne dla BIEŻĄCEGO wiersza na zwykłe A1, np.
// `Tabela[[#This Row],[od]]` / `Tabela[@od]` / `Tabela[@[od]]` → "C5".
// Odwołania do całej kolumny (bez #This Row/@) zostają nietknięte (nieobsługiwane w przeliczeniu wiersza).
function resolveStructuredRefs(formula, thisRow) {
  if (!formula || formula.indexOf("[") < 0) return formula;
  return String(formula).replace(
    /([A-Za-z_À-ɏ][\w.À-ɏ]*)\[((?:[^\[\]]|\[[^\]]*\])*)\]/g,
    (whole, tname, inner) => {
      const t = currentTables[tname.toLowerCase()];
      if (!t) return whole;
      const innerS = inner.trim();
      if (!/#This Row/i.test(innerS) && innerS.indexOf("@") < 0) return whole; // tylko bieżący wiersz
      /** @type {string | null} */
      let col = null;
      const lastBracket = innerS.match(/\[([^\[\]]+)\]\s*$/);
      if (lastBracket && lastBracket[1].trim()[0] !== "#") col = lastBracket[1].trim();
      if (!col) { const at = innerS.match(/@\s*\[?\s*([^\[\]@]+?)\s*\]?$/); if (at) col = at[1].trim(); }
      if (!col) return whole;
      const colIdx = t.columns[col.toLowerCase()];
      if (colIdx == null) return whole;
      return XLSX.utils.encode_cell({ r: thisRow, c: colIdx });
    }
  );
}

// Przelicza formułę komórki (cell.f) używając silnika CF — do ODŚWIEŻANIA wartości
// zależnych od TODAY()/NOW() (np. „Długość dni" do dzisiaj) bez wchodzenia do Excela.
// thisRow = absolutny wiersz komórki (dla odwołań strukturalnych [#This Row]/@).
// Zwraca number|string|boolean albo null, gdy formuła jest nieobsługiwana/błędna → zostaje wartość z pliku.
// Cache sparsowanych formuł. Kolumna wyliczana w arkuszu ma zwykle DOKŁADNIE ten sam
// tekst formuły w każdym wierszu (referencje strukturalne `[#This Row]` albo formuły
// dzielone) — w pliku testowym 4504 komórki z TODAY() to tylko 8 różnych formuł.
// Wcześniej każda z 4504 komórek przechodziła pełne resolveStructuredRefs + tokenize
// + parse: 527 ms z ~1 s wczytywania arkusza (profil CPU, Chromium ×6).
//
// Klucz to sam tekst formuły; AST parsujemy RAZ dla wiersza bazowego, a dla kolejnych
// wierszy podajemy silnikowi przesunięcie `dr`. To jest dokładnie semantyka referencji
// względnych — cfRefToRC przesuwa tylko refy bez `$`, więc `$B$1` zostaje na miejscu,
// a `C3` jedzie z wierszem. Nieudane parsowania zapamiętujemy jako null, żeby nie
// próbować ich ponownie w każdym wierszu.
let _cfFormulaAstCache = new Map();

function cfClearFormulaAstCache() {
  _cfFormulaAstCache = new Map();
}

function cfRecomputeCellFormula(sheet, formulaText, thisRow) {
  if (!sheet || !formulaText) return null;
  const row = thisRow || 0;
  // Zwykłe adresy (B5) w tekście formuły są już bezwzględne dla tej komórki — ta sama treść
  // w innym wierszu znaczy TEN SAM adres, więc bez przesuwania (dawniej =DZIŚ()-B5 w wierszu 9
  // czytało B9). Przesuwamy tylko formuły z odwołaniami strukturalnymi [@Kol], rozwiązanymi
  // dla wiersza, w którym je sparsowano.
  const structured = formulaText.includes("[");
  let entry = _cfFormulaAstCache.get(formulaText);
  if (entry === undefined) {
    const resolved = resolveStructuredRefs(formulaText, row);
    try {
      entry = { ast: cfParse(cfTokenize(resolved)), baseRow: row };
    } catch {
      entry = null;
    }
    _cfFormulaAstCache.set(formulaText, entry);
  }
  if (!entry) return null;
  let v;
  try { v = cfEval(entry.ast, { sheet, dr: structured ? row - entry.baseRow : 0, dc: 0 }); } catch { return null; }
  if (cfIsErr(v) || v === undefined) return null;
  if (typeof v === "number" && !isFinite(v)) return null;
  return v;
}

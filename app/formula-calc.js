// @ts-check
// formula-calc.js — formuły w aplikacji: wpisywanie, przeliczanie zależnych, zapis.
//
// Silnik (app/formula-engine.js) jest czysty; tu jest klej z resztą aplikacji:
// - kontekst liczenia na żywym skoroszycie (workbook.Sheets — te same obiekty, które
//   zmienia edycja), z tabelami Excela i nazwami zdefiniowanymi,
// - indeks zależności: która formuła czyta którą komórkę (budowany leniwie przy pierwszej
//   zmianie — plik bez formuł nic nie kosztuje),
// - przeliczenie po każdej zmianie wartości (edytor, wklejanie, wypełnianie, Delete,
//   Cofnij…): zbieramy zmienione komórki w jednym zadaniu i liczymy RAZ, w mikrozadaniu,
// - wpisanie formuły (swbFormulaCommit) i wypełnianie formułą z przesunięciem odwołań.
//
// Wynik przeliczenia trafia do komórek w pamięci (tabela pokazuje aktualne liczby).
// Do pliku trafiają te same wyniki: swbFormulaSaveEdits dokłada do edycji użytkownika wynik każdej
// formuły policzonej w tej sesji (xlsx-patch.js / sheet-core podmieniają samo <v>, tekst formuły zostaje).

const FC = typeof FormulaEngine !== "undefined" ? FormulaEngine : null;

// ── kontekst liczenia ────────────────────────────────────────────────────────
let fcTablesCache = { src: null, out: null };
function fcTables() {
  const src = typeof currentTables !== "undefined" ? currentTables : null;
  if (fcTablesCache.src === src) return fcTablesCache.out;
  const out = {};
  Object.entries(src || {}).forEach(([key, t]) => {
    if (!t || !t.ref || !t.sheetName) return;
    let rng;
    try { rng = XLSX.utils.decode_range(t.ref); } catch { return; }
    const names = Array.isArray(t.colNames) && t.colNames.length
      ? t.colNames
      : Object.entries(t.columns || {}).sort((a, b) => a[1] - b[1]).map(([n]) => n);
    out[key] = { sheet: t.sheetName, r1: rng.s.r, c1: rng.s.c, r2: rng.e.r, c2: rng.e.c, columns: names, headerRows: t.headerRows ?? 1, totalsRows: t.totalsRows || 0, filtered: !!t.filtered };
  });
  fcTablesCache = { src, out };
  return out;
}

function fcCellValue(cell) {
  if (!cell || cell.t === "z") return null;
  if (cell.t === "e") return FC.ERR[cell.w] || FC.ERR[cell.v] || { err: String(cell.w || "#VALUE!") };
  if (cell.v instanceof Date) return fcDateSerial(cell);
  if (cell.t === "b") return !!cell.v;
  if (cell.t === "n" || cell.t === "d") return typeof cell.v === "number" ? cell.v : (cell.v == null ? null : Number(cell.v));
  if (cell.v === undefined || cell.v === null) return null;
  return String(cell.v);
}

let fcSheetLookup = { wb: null, map: null };
function fcSheetFor(name) {
  if (fcSheetLookup.wb !== workbook) fcSheetLookup = { wb: workbook, map: new Map(workbook.SheetNames.map((n) => [n.toLowerCase(), n])) };
  return fcSheetLookup.map.get(String(name).toLowerCase()) ?? null;
}

let fcBaseCtx = null;
function fcContext(sheetName, r, c) {
  if (!fcBaseCtx || fcBaseCtx.wb !== workbook || fcBaseCtx.tablesSrc !== (typeof currentTables !== "undefined" ? currentTables : null)) {
    const boundsCache = new Map();
    fcBaseCtx = {
      wb: workbook,
      tablesSrc: typeof currentTables !== "undefined" ? currentTables : null,
      depth: 0,
      get: (sh, rr, cc) => {
        const ws = workbook.Sheets[sh];
        return ws ? fcCellValue(ws[XLSX.utils.encode_cell({ r: rr, c: cc })]) : null;
      },
      // tekst formuły komórki (SUMY.CZĘŚCIOWE pomija komórki z własnym SUBTOTAL)
      formula: (sh, rr, cc) => {
        const ws = workbook.Sheets[sh];
        const cell = ws && ws[XLSX.utils.encode_cell({ r: rr, c: cc })];
        return cell && cell.f ? String(cell.f) : "";
      },
      bounds: (sh) => {
        const ws = workbook.Sheets[sh];
        const ref = ws && ws["!ref"];
        let b = boundsCache.get(sh);
        if (!b || b.ref !== ref) {
          const d = ref ? XLSX.utils.decode_range(ref) : { e: { r: 0, c: 0 } };
          b = { ref, r2: d.e.r, c2: d.e.c };
          boundsCache.set(sh, b);
        }
        return b;
      },
      // SUMY.CZĘŚCIOWE / AGREGUJ: 0 widoczny, 1 ukryty ręcznie, 2 ukryty filtrem. Wyrocznia Excela (2026-12-22): przy
      // filtrze z warunkiem, także w tabeli, ręcznie ukryty wiersz jego zakresu liczy się jak odfiltrowany.
      rowHidden: (sh, rr) => {
        const ws = workbook.Sheets[sh];
        const row = ws && ws["!rows"] && ws["!rows"][rr];
        const hidden = !!(row && row.hidden);
        const own = fcFilterOff || fcFilter.tooBig || fcFilter.wb !== workbook ? null : fcFilter.rows.get(sh);
        if (own && (hidden || own.has(rr))) return 2;
        if (!hidden) return 0;
        // shortcut: autofiltr arkusza bez warunku też daje 2 (czytnik podaje sam zakres), do zmiany z xlsx_read.rs
        const af = ws["!autofilter"] && ws["!autofilter"].ref;
        if (af) { try { const g = XLSX.utils.decode_range(af); if (rr > g.s.r && rr <= g.e.r) return 2; } catch { /* zły ref */ } }
        return Object.values(fcTables()).some((tb) => tb.filtered && tb.sheet === sh && rr >= tb.r1 + tb.headerRows && rr <= tb.r2 - tb.totalsRows) ? 2 : 1;
      },
      // operator zakresu rozlanego A1# — zwraca pełny zakres { r1, c1, r2, c2 } kotwicy rozlania
      spillRange: (sh, rr, cc) => {
        const ws = workbook.Sheets[sh];
        const ref = XLSX.utils.encode_cell({ r: rr, c: cc });
        const cell = ws && ws[ref];
        if (!cell || !cell.F) return null;
        if (String(cell.F).split(":")[0] !== ref) return null;
        try {
          const g = XLSX.utils.decode_range(cell.F);
          return { r1: g.s.r, c1: g.s.c, r2: g.e.r, c2: g.e.c };
        } catch { return null; }
      },
      sheetFor: fcSheetFor,
      now: () => FC.jsDateToSerial(new Date()),
      structured: FC.makeStructuredResolver(fcTables()),
      name: FC.makeNameResolver((workbook.Workbook && workbook.Workbook.Names) || [], workbook.SheetNames),
      formatNumber: (fmt, n) => { try { return XLSX.SSF.format(fmt, n); } catch { return null; } },
    };
  }
  const lang = typeof currentLang === "string" ? currentLang : "pl";
  FC.setLocale(lang); // „1 234,5” jako liczba po polsku, „1,000.5” po angielsku
  return { ...fcBaseCtx, sheetName, row: r, col: c, lang };
}

// ── silnik hybrydowy Wariant 1B (JS dla 149 funkcji; leniwy Worker WASM dla reszty) ────
const fcBackend = typeof SwbFormulaBackend !== "undefined" ? SwbFormulaBackend.create() : null;
const FC_DYNAMIC_REF_FNS = new Set(["INDIRECT", "OFFSET", "CELL", "INFO", "SHEET", "SHEETS"]);
const FC_OOXML_VALID_ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"]);

let fcWasmWb = null;
let fcWasmVersion = 0;
/** @type {Map<string, Set<number>|null>|null} */
let fcWasmLoadedCols = null;
/** @type {string[]|null} */
let fcWasmLoadedSheets = null;
let fcWasmNeedsReload = false;
/** @type {Promise<void>|null} */
let fcWasmInFlight = null;
/** @type {Map<string, Set<number>>} */
const fcWasmHiddenRowsBySheet = new Map();
/** @type {Map<string, { sheet: string, r: number, c: number }>} */
const fcWasmPendingUpdates = new Map();
/** @type {Set<string>} */
const fcWasmAutoDate = new Set();

function swbFormulaDispose() {
  fcWasmVersion++;
  fcWasmWb = null;
  fcWasmLoadedCols = null;
  fcWasmLoadedSheets = null;
  fcWasmNeedsReload = false;
  fcWasmInFlight = null;
  fcWasmHiddenRowsBySheet.clear();
  fcWasmPendingUpdates.clear();
  fcWasmAutoDate.clear();
  fcIndex = null;
  fcIndexBuild = null;
  fcBaseCtx = null;
  fcPending = null;
  fcForce = null;
  fcUncachedOnly = false;
  fcForceAll = false;
  fcAllUnlessWasm = null;
  fcFileSpills = null;
  fcFreshened = [];
  if (fcBackend) fcBackend.dispose();
}

function swbFormulaBackendStats() {
  return fcBackend ? fcBackend.stats() : { spawns: 0, terminates: 0, active: false };
}

// Czeka, aż wszystkie przeliczenia (także kolejne przebiegi po rozlaniu i Worker) się skończą.
// false = minął limit czasu, część wyników jest jeszcze stara.
async function swbFormulaWhenIdle(timeoutMs = 5000) {
  const end = timeoutMs > 0 ? performance.now() + timeoutMs : Infinity;
  for (let i = 0; i < 200; i++) {
    // Przeliczenie czeka jeszcze w mikrozadaniu (np. natychmiastowy zapis po wpisaniu formuły) — uruchom je od razu.
    if (fcPending || fcForce || fcForceAll) { fcFlush(); continue; }
    const p = fcWasmInFlight;
    if (!p) return true;
    const left = end - performance.now();
    if (left <= 0) return false;
    if (left === Infinity) await p;
    else {
      let timer = 0;
      await Promise.race([p, new Promise((resolve) => { timer = window.setTimeout(resolve, left); })]);
      clearTimeout(timer);
    }
  }
  return false;
}

if (typeof window !== "undefined") {
  window.addEventListener("pagehide", () => { if (fcBackend && fcBackend.isActive()) swbFormulaDispose(); });
}

// ── indeks zależności ───────────────────────────────────────────────────────
// entries: key "arkusz\u0000A1" → { sheet, r, c, f, ast|null, ok, wasm, hasUnknown, dynamicRef, deps:[{sheet,r1,c1,r2,c2}] }
// bySheet: arkusz → [{ r1,c1,r2,c2, key }] (zakresy CZYTANE przez formuły)
let fcIndex = null;
const fcAstCache = new Map();

const fcKids = (/** @type {any} */ n) => (n.args || []).concat(n.callee || [], n.a || [], n.b || [], n.rows ? n.rows.flat() : []);
// „&” skleja tekst dla człowieka; warunek „">"&A2” to liczba dla LICZ.JEŻELI i zostaje, jak rozumie go silnik
const fcIsJoin = (/** @type {any} */ n) => n.t === "bin" && n.op === "&" && !(n.a.t === "str" && /^[<>=]+$/.test(n.a.v));
const fcJoinsText = (/** @type {any} */ n) => fcIsJoin(n) || fcKids(n).some(fcJoinsText);

function fcParseFile(f, r, c) {
  let e = fcAstCache.get(f);
  if (e === undefined) {
    e = r == null ? undefined : fcFromShape(f, r, c);
    if (e === undefined) {
      try {
        const ast = FC.parse(f, { lang: "en" });
        const fns = [...(FC.unboundFunctionsOf ? FC.unboundFunctionsOf(ast) : FC.functionsOf(ast))];
        const isEng = FC.isEngineSupported || FC.isKnownFunction;
        const ok = fns.every((n) => FC.isSupported(n));
        const wasm = !ok && fns.some((n) => !FC.isSupported(n) && isEng(n));
        const hasUnknown = fns.some((n) => !FC.isSupported(n) && !isEng(n));
        const dynamicRef = fns.some((n) => FC_DYNAMIC_REF_FNS.has(n));
        const hasTextFn = fcJoinsText(ast) || fns.some((n) => FC.functionCategory(n) === "text"); // zależy od polskiego zapisu liczb
        const hasAggregate = fns.includes("AGGREGATE");
        const seesHidden = hasAggregate || fns.includes("SUBTOTAL");
        e = { ast, ok, wasm, hasUnknown, dynamicRef, hasTextFn, hasAggregate, seesHidden };
      } catch {
        e = { ast: null, ok: false, wasm: false, hasUnknown: false, dynamicRef: false, hasTextFn: false, hasAggregate: false, seesHidden: false };
      }
      if (r != null) fcShapeRemember(f, r, c, e);
    }
    if (fcAstCache.size > 50000) fcAstCache.clear();
    fcAstCache.set(f, e);
  }
  return e;
}

// ── wspólne „kształty” formuł ───────────────────────────────────────────────
// Plik z 28 tys. formuł ma ich zwykle kilkadziesiąt RÓŻNYCH: „=B2*C2” w wierszu 2 i „=B3*C3”
// w wierszu 3 to ta sama formuła przesunięta o wiersz. Klucz kształtu = tekst, w którym
// względne części adresów są zapisane jako odległość od komórki formuły (jak R1C1 w Excelu).
// Ten sam kształt → raz parsowane drzewo, kolejne komórki dostają FC.shift (to samo, co
// robi wypełnianie formułą). Bezpiecznik: przy PIERWSZYM parsowaniu kształtu adresy znalezione
// tu skanerem muszą się zgadzać co do sztuki z adresami w drzewie parsera (w tym zakresy
// kolumn/wierszy, których skaner nie przesuwa) — inaczej kształt jest wyłączony i każda
// komórka parsuje się jak dawniej. Wynik zawsze identyczny z FC.parse.
const fcShapes = new Map(); // klucz → { r, c, e } | null (kształt niebezpieczny)
const FC_REF_AT = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(.!\[À-ɏ])/y;
const FC_WORD_CH = /[A-Za-z0-9_.\\$À-ɏ]/;

function fcColIdx(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) & 0x1f);
  return n - 1;
}

// → { key, refs: [[r, c, ar, ac], …] } albo null (nie da się bezpiecznie opisać kształtu)
function fcShapeOf(f, r, c) {
  const s = String(f);
  let key = "";
  let last = 0;
  const refs = [];
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"' || ch === "'") { // literał tekstowy / nazwa arkusza w apostrofach — bez zmian
      const j = s.indexOf(ch, i + 1);
      if (j < 0) return null;
      i = j;
      continue;
    }
    if (i > 0 && FC_WORD_CH.test(s[i - 1])) continue;
    FC_REF_AT.lastIndex = i;
    const m = FC_REF_AT.exec(s);
    if (!m) continue;
    const rr = +m[4] - 1;
    const cc = fcColIdx(m[2]);
    const ar = !!m[3];
    const ac = !!m[1];
    refs.push([rr, cc, ar, ac]);
    key += s.slice(last, i) + "\u0001" + (ac ? "$" + cc : cc - c) + "," + (ar ? "$" + rr : rr - r) + "\u0002";
    last = i + m[0].length;
    i = last - 1;
  }
  return { key: key + s.slice(last), refs };
}

function fcShapeRefsMatch(ast, refs) {
  const fromAst = [];
  let bad = false;
  const walk = (n) => {
    if (!n || typeof n !== "object" || bad) return;
    if (n.t === "ref") fromAst.push(`${n.r},${n.c},${!!n.ar},${!!n.ac}`);
    else if (n.t === "range") {
      if (n.cols || n.rows) { bad = true; return; }
      fromAst.push(`${n.r1},${n.c1},${!!n.ar1},${!!n.ac1}`, `${n.r2},${n.c2},${!!n.ar2},${!!n.ac2}`);
    } else if (n.t === "call") n.args.forEach(walk);
    else if (n.t === "invoke") { walk(n.callee); n.args.forEach(walk); }
    else if (n.t === "bin") { walk(n.a); walk(n.b); }
    else if (n.t === "un" || n.t === "pct" || n.t === "paren" || n.t === "spill") walk(n.a);
    else if (n.t === "array") n.rows.forEach((row) => row.forEach(walk));
  };
  walk(ast);
  if (bad || fromAst.length !== refs.length) return false;
  const a = fromAst.sort();
  const b = refs.map(([rr, cc, ar, ac]) => `${rr},${cc},${ar},${ac}`).sort();
  return a.every((x, i) => x === b[i]);
}

function fcFromShape(f, r, c) {
  const sh = fcShapeOf(f, r, c);
  if (!sh || !sh.refs.length) return undefined;
  const base = fcShapes.get(sh.key);
  if (!base) return undefined;
  return {
    ast: FC.shift(base.e.ast, r - base.r, c - base.c),
    ok: base.e.ok,
    wasm: base.e.wasm,
    hasUnknown: base.e.hasUnknown,
    dynamicRef: base.e.dynamicRef,
    hasTextFn: base.e.hasTextFn,
    hasAggregate: base.e.hasAggregate,
    seesHidden: base.e.seesHidden,
  };
}

function fcShapeRemember(f, r, c, e) {
  if (!e.ast) return;
  const sh = fcShapeOf(f, r, c);
  if (!sh || !sh.refs.length || fcShapes.has(sh.key)) return;
  if (fcShapes.size > 5000) fcShapes.clear();
  fcShapes.set(sh.key, fcShapeRefsMatch(e.ast, sh.refs) ? { r, c, e } : null);
}

// info.unresolved: odwołanie, którego nie ma w tym pliku (inny plik, nieznana nazwa) — aplikacja nie policzy
// takiej formuły, więc zapisany wynik zostaje. info.inexact: zależności niepełne (nazwa z formułą w środku).
function fcDepsOf(ast, sheet, r, c, info = {}) {
  const out = [];
  if (!ast) return out;
  const ctx = fcContext(sheet, r, c);
  FC.refsOf(ast).forEach((ref) => {
    if (ref.table) {
      const rng = ctx.structured(ref.table, ref.spec, ctx);
      if (rng) out.push({ sheet: rng.sheet, r1: rng.r1, c1: rng.c1, r2: rng.r2, c2: rng.c2 });
      else info.unresolved = true;
      return;
    }
    if (ref.name) {
      const def = ctx.name(ref.name, ref.sheet, ctx);
      if (def && FC.isRange(def)) out.push({ sheet: def.sheet, r1: def.r1, c1: def.c1, r2: def.r2, c2: def.c2 });
      else if (def == null) info.unresolved = true;
      else if (FC.isErr(def)) info.nameErr = true;
      else info.inexact = true;
      return;
    }
    const sh = ref.sheet == null ? sheet : fcSheetFor(ref.sheet);
    if (sh == null) { info.unresolved = true; return; }
    out.push({ sheet: sh, r1: Math.min(ref.r1, ref.r2), c1: Math.min(ref.c1, ref.c2), r2: Math.max(ref.r1, ref.r2), c2: Math.max(ref.c1, ref.c2) });
  });
  return out;
}

function fcIndexAdd(sheet, ref, cell, idx = fcIndex) {
  const { r, c } = XLSX.utils.decode_cell(ref);
  const key = `${sheet}\u0000${ref}`;
  const p = fcParseFile(cell.f, r, c);
  /** @type {{ unresolved?: boolean, nameErr?: boolean, inexact?: boolean }} */
  const info = {};
  const deps = fcDepsOf(p.ast, sheet, r, c, info);
  // formuła tablicowa: liczymy tylko rozlewaną (tablica dynamiczna, kotwica zakresu) — stare CSE zostają z pliku
  const spill = !!(cell.F && cell.F.split(":")[0] === ref && p.ast && (FC.isSpillFormula(p.ast) || p.wasm));
  // tabele, do których formuła się odwołuje (Tabela[Kolumna]) — po urośnięciu tabeli zakres zależności
  // trzeba policzyć od nowa (swbFormulaTablesChanged)
  const tables = p.ast ? FC.refsOf(p.ast).filter((x) => x.table).map((x) => String(x.table).toLowerCase()) : [];
  idx.entries.set(key, {
    sheet, ref, r, c, f: cell.f, ast: p.ast,
    ok: p.ok && (!cell.F || spill),
    wasm: !!p.wasm && (!cell.F || spill),
    hasUnknown: !!p.hasUnknown,
    dynamicRef: !!p.dynamicRef,
    hasTextFn: !!p.hasTextFn,
    hasAggregate: !!p.hasAggregate,
    // nazwa, której nasz silnik nie policzył, może wyjść w Workerze — tam rozstrzyga wynik (fcFreezeUncomputable)
    unresolved: !!info.unresolved || (!!info.nameErr && !p.wasm),
    inexact: !!info.inexact || !!p.dynamicRef,
    frozen: false,
    spill, deps, tables: tables.length ? tables : null,
  });
  if (p.seesHidden) idx.subs.add(key);
  if (p.wasm && (!cell.F || spill)) idx.wasmCount = (idx.wasmCount || 0) + 1;
  if (spill) {
    if (!idx.spills) idx.spills = new Set();
    idx.spills.add(key);
  }
  deps.forEach((d) => {
    if (!idx.bySheet.has(d.sheet)) idx.bySheet.set(d.sheet, []);
    idx.bySheet.get(d.sheet).push({ ...d, key });
  });
}

function fcIndexRemove(key) {
  const e = fcIndex && fcIndex.entries.get(key);
  if (!e) return;
  if (e.wasm) fcIndex.wasmCount = Math.max(0, (fcIndex.wasmCount || 0) - 1);
  fcIndex.entries.delete(key);
  fcIndex.subs.delete(key);
  if (fcIndex.spills) fcIndex.spills.delete(key);
  new Set(e.deps.map((d) => d.sheet)).forEach((sh) => {
    const list = fcIndex.bySheet.get(sh);
    if (list) fcIndex.bySheet.set(sh, list.filter((x) => x.key !== key));
  });
}

// Budowa indeksu w porcjach (swbFormulaPrewarm): duży plik (28 tys. formuł) budował go
// ~0,3–0,5 s przy PIERWSZEJ edycji — Enter po otwarciu pliku stał. Teraz po wczytaniu
// pliku buduje się w bezczynności po kilka ms; gdy edycja przyjdzie wcześniej,
// fcEnsureIndex dokańcza resztę od razu (nigdy gorzej niż dawniej). Do końca budowy
// fcIndex zostaje pusty — swbFormulaCellChanged nic nie psuje, a budowa czyta stan
// komórek z chwili, w której do nich dochodzi.
let fcIndexBuild = null; // { wb, idx, sheets, sheetI, refs, refI, ms }
function fcBuildStep(budgetMs) {
  const b = fcIndexBuild;
  const t0 = performance.now();
  const end = t0 + budgetMs;
  while (b.sheetI < b.sheets.length) {
    const sn = b.sheets[b.sheetI];
    const ws = b.wb.Sheets[sn];
    if (!b.refs) { b.refs = ws ? Object.keys(ws) : []; b.refI = 0; }
    while (b.refI < b.refs.length) {
      const ref = b.refs[b.refI++];
      if (ref.charCodeAt(0) !== 33) { const cell = ws[ref]; if (cell && cell.f) fcIndexAdd(sn, ref, cell, b.idx); }
      if ((b.refI & 127) === 0 && performance.now() > end) { b.ms += performance.now() - t0; return false; }
    }
    b.sheetI++;
    b.refs = null;
  }
  b.ms += performance.now() - t0;
  return true;
}
function fcFinishBuild() {
  const b = fcIndexBuild;
  fcIndexBuild = null;
  fcIndex = b.idx;
  // filtr założony, zanim indeks był gotowy (np. widok przywrócony razem z arkuszem)
  if (fcIndex.subs.size && fcFilter.wb === workbook && fcFilter.rows.size) queueMicrotask(() => { if (!fcPending && fcFilterRefresh()) fcFilterPaint(); });
  if (typeof log === "function" && fcIndex.entries.size) log(`Formuły: indeks zależności ${fcIndex.entries.size} kom. (${Math.round(b.ms)} ms)`, "info");
}
function fcStartBuild() {
  fcIndexBuild = { wb: workbook, idx: { wb: workbook, entries: new Map(), bySheet: new Map(), subs: new Set(), wasmCount: 0 }, sheets: workbook.SheetNames.slice(), sheetI: 0, refs: null, refI: 0, ms: 0 };
}

function fcWorkbookNeedsWasm(idx) {
  return !!(idx && idx.wasmCount > 0);
}

function fcEnsureIndex() {
  if (!FC || typeof workbook === "undefined" || !workbook) return null;
  if (fcIndex && fcIndex.wb === workbook) return fcIndex;
  if (!fcIndexBuild || fcIndexBuild.wb !== workbook) fcStartBuild();
  fcBuildStep(Infinity);
  fcFinishBuild();
  return fcIndex;
}

// Po wczytaniu pliku (handleFile): indeks w tle, porcjami w bezczynności.
function swbFormulaPrewarm() {
  if (!FC || typeof workbook === "undefined" || !workbook) return;
  if ((fcIndex && fcIndex.wb === workbook) || (fcIndexBuild && fcIndexBuild.wb === workbook)) return;
  fcStartBuild();
  const wb = workbook;
  const ric = window.requestIdleCallback || ((fn) => setTimeout(() => fn({ timeRemaining: () => 8, didTimeout: false }), 60));
  const tick = (dl) => {
    if (!fcIndexBuild || fcIndexBuild.wb !== wb || workbook !== wb) return; // dokończone przez edycję albo nowy plik
    // Nie zabieraj klatek w trakcie aktywnego przewijania (w Safari bez rIC fallback setTimeout 60 ms
    // odpalał się pod palcem/gładzikiem).
    if (typeof swbVirt !== "undefined" && swbVirt.isScrolling && swbVirt.isScrolling()) {
      ric(tick, { timeout: 1500 });
      return;
    }
    const budget = Math.max(4, Math.min(10, dl && dl.timeRemaining ? dl.timeRemaining() : 8));
    if (fcBuildStep(budget)) fcFinishBuild();
    else ric(tick, { timeout: 1500 });
  };
  ric(tick, { timeout: 1500 });
}

// Komórka dostała/straciła formułę (wpisanie, nadpisanie wartością, Cofnij) — popraw indeks.
function swbFormulaCellChanged(sheet, ref) {
  // budowa w toku: komórka, którą budowa już minęła, miałaby stary wpis — dokończ teraz
  if (fcIndexBuild && fcIndexBuild.wb === workbook) fcEnsureIndex();
  if (!fcIndex || fcIndex.wb !== workbook) return;
  const key = `${sheet}\u0000${ref}`;
  // także lista z pliku usunięta, zanim indeks do niej doszedł
  const hadSpill = !!(fcIndex.spills && fcIndex.spills.has(key))
    || !!(fcFileSpills && fcFileSpills.wb === workbook && fcFileSpills.list.some((x) => x.sheet === sheet && x.ref === ref));
  fcIndexRemove(key);
  const ws = workbook.Sheets[sheet];
  const cell = ws && ws[ref];
  if (cell && cell.f) {
    fcIndexAdd(sheet, ref, cell);
    // Wpisana albo cofnięta przy filtrze: jej wynik może być „z filtrem”, a do pliku ma iść bez niego.
    if (fcFilter.wb === workbook) fcForce = (fcForce || []).concat(key);
  }
  if (hadSpill && ws && !(cell && cell.f && cell.F)) {
    // Formuła rozlewana została usunięta albo zastąpiona inną — wyczyść jej osierocone komórki _spill
    let clearedAny = false;
    for (const k of Object.keys(ws)) {
      if (k.charCodeAt(0) === 33) continue;
      const x = ws[k];
      if (!x || x.f || x._spill !== ref) continue;
      if (x.s || x.z || x.c) {
        const stub = { t: "z" };
        if (x.s) stub.s = x.s;
        if (x.z) stub.z = x.z;
        if (x.c) stub.c = x.c;
        ws[k] = stub;
      } else delete ws[k];
      try {
        const { r: rr, c: cc } = XLSX.utils.decode_cell(k);
        fcRefreshRow(sheet, rr, cc);
        if (fcWasmWb === workbook) fcWasmPendingUpdates.set(`${sheet}\u0000${rr}\u0000${cc}`, { sheet, r: rr, c: cc });
      } catch { /* ignore */ }
      clearedAny = true;
    }
    if (clearedAny) {
      bumpSheetDataStamp();
      queueMicrotask(() => { if (typeof renderActiveTable === "function") renderActiveTable(); });
    }
  }
  if (fcWasmWb === workbook) {
    try {
      const { r, c } = XLSX.utils.decode_cell(ref);
      fcWasmPendingUpdates.set(`${sheet}\u0000${r}\u0000${c}`, { sheet, r, c });
      const entry = fcIndex.entries.get(key);
      if (entry) {
        if (entry.dynamicRef) {
          fcWasmNeedsReload = true;
        } else if (fcWasmLoadedCols) {
          for (const d of entry.deps) {
            const loaded = fcWasmLoadedCols.get(d.sheet);
            if (loaded === null) continue;
            if (!loaded || !Number.isFinite(d.c2)) { fcWasmNeedsReload = true; break; }
            for (let cc = d.c1; cc <= d.c2; cc++) {
              if (!loaded.has(cc)) { fcWasmNeedsReload = true; break; }
            }
            if (fcWasmNeedsReload) break;
          }
        }
      }
    } catch { /* zły ref */ }
  }
}

// Tabela Excela urosła (nowy wiersz/kolumna — row-grow.js): formuły z Tabela[Kolumna] dostają zależności
// od nowego zakresu. Dawniej zostawał zakres z otwarcia pliku — lista UNIKATOWE(Tabela[Dział]) albo
// LICZ.JEŻELI(Tabela[Osoba];…) nie widziały nowego wiersza.
function swbFormulaTablesChanged(names) {
  if (!fcIndex || fcIndex.wb !== workbook) return;
  const want = new Set((names || []).map((n) => String(n).toLowerCase()));
  const hit = [];
  fcIndex.entries.forEach((e) => { if (e.tables && e.tables.some((t) => !want.size || want.has(t))) hit.push(e); });
  fcIndexBaseReset();
  hit.forEach((e) => swbFormulaCellChanged(e.sheet, e.ref));
  if (fcWasmWb === workbook) fcWasmNeedsReload = true;
}

function swbFormulaRowHiddenChanged(sheet, row0, hidden) {
  if (!fcBackend || !fcBackend.isActive() || fcWasmWb !== workbook || !workbook) return;
  const si = workbook.SheetNames.indexOf(sheet);
  if (si < 0) return;
  let set = fcWasmHiddenRowsBySheet.get(sheet);
  if (!set) { set = new Set(); fcWasmHiddenRowsBySheet.set(sheet, set); }
  const h = !!hidden;
  if (h === set.has(row0)) return;
  if (h) set.add(row0); else set.delete(row0);
  fcBackend.setRowHidden(si, row0, h).catch(() => {});
  swbFormulaTouched(sheet, row0, 0);
}

// ── filtr aplikacji a SUMY.CZĘŚCIOWE / AGREGUJ ──────────────────────────────
// Filtr nie trafia do pliku, więc wyniki „z filtrem” są tylko na ekranie. rows: arkusz → wiersze schowane filtrem;
// base: wyniki bez filtra komórek, które filtr zmienił — wracają po jego zdjęciu i to one idą do zapisu.
/** @type {{ wb: any, rows: Map<string, Set<number>>, base: Map<string, any>, reach: Set<string>, warned: boolean, tooBig: boolean }} */
let fcFilter = { wb: null, rows: new Map(), base: new Map(), reach: new Set(), warned: false, tooBig: false };
let fcFilterOff = false; // true = liczymy wyniki do pliku, jakby filtra nie było
const FC_FILTER_MAX_CELLS = 4e6;

// Wołane po każdej zmianie filtra (applyFilters, resetFilterInputs), przed rysowaniem.
function swbFormulaSyncHiddenRows(sheet) {
  if (!FC || !workbook || !sheet || sheet !== currentSheetName) return;
  if (fcFilter.wb !== workbook) fcFilter = { wb: workbook, rows: new Map(), base: new Map(), reach: new Set(), warned: false, tooBig: false };
  const prev = fcFilter.rows.get(sheet);
  /** @type {Set<number>|null} */
  let next = null;
  if (lastAppliedFilters && lastAppliedFilters.filtering) {
    next = new Set();
    let i = 0; // viewRows to tu baseRows bez schowanych, w tej samej kolejności
    for (const row of baseRows) { if (row === viewRows[i]) i++; else next.add(row.rowIndex0); }
    if (!next.size) next = null; // puste szukanie niczego nie filtruje: wiersze ukryte ręcznie zostają ręczne
  }
  if (!next && !prev) return;
  if (next && prev && next.size === prev.size && [...next].every((r) => prev.has(r))) return;
  if (!prev) fcFilter.warned = false;
  if (next) fcFilter.rows.set(sheet, next); else fcFilter.rows.delete(sheet);
  if (fcPending || !fcIndex || fcIndex.wb !== workbook) return; // policzy to zaległe przeliczenie albo koniec budowy indeksu
  if (fcFilterRefresh()) bumpSheetDataStamp();
}

// Formuły, które przy tych filtrach mają inny wynik: czytające ukryte wiersze i wszystko, co od nich zależy.
// Czego nie policzymy z filtrem (listy, funkcje z Workera), zostaje z wynikiem ze wszystkich wierszy razem z tym,
// co od niego zależy, i mówi o tym dymek: jedna liczba nigdy nie miesza wierszy widocznych ze wszystkimi.
function fcFilterKeys(idx) {
  /** @type {Set<string>} */
  const none = new Set();
  fcFilter.tooBig = false;
  fcFilter.reach = none;
  if (!idx.subs.size || fcFilter.wb !== workbook || !fcFilter.rows.size) return none;
  const warn = (/** @type {string} */ msg) => { if (!fcFilter.warned) { fcFilter.warned = true; toast(t(msg), "warning"); } };
  let cells = 0;
  const seeds = [...idx.subs].filter((key) => {
    const e = idx.entries.get(key);
    const deps = e.deps.filter((d) => fcFilter.rows.has(d.sheet));
    deps.forEach((d) => { cells += (Math.min(d.r2, fcContext(d.sheet, 0, 0).bounds(d.sheet).r2) - d.r1 + 1) * (Math.min(d.c2, 16383) - d.c1 + 1); });
    return deps.length || e.dynamicRef;
  });
  if (!seeds.length) return none;
  // numeracja „=SUMY.CZĘŚCIOWE(3;$B$2:B2)” w dziesiątkach tysięcy wierszy zatrzymałaby filtrowanie na długo
  if (cells > FC_FILTER_MAX_CELLS) {
    fcFilter.tooBig = true;
    warn("formulaFilterTooBig");
    return none;
  }
  const hit = fcReaders(idx, seeds);
  fcFilter.reach = new Set(hit); // także te, które zostaną bez filtra: mogą czytać komórkę z wynikiem z filtra
  const fixed = (/** @type {any} */ e) => !e.ok || !e.ast || e.spill || (e.unresolved && fcHasSavedResult(workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref], e));
  // zależności niepełne (ADR.POŚR, nazwa z formułą): mogą czytać sumę częściową, więc też liczą się bez filtra
  const stay = [];
  idx.entries.forEach((e, key) => { if (hit.has(key) ? fixed(e) : e.inexact) stay.push(key); });
  if (stay.length) {
    let some = false;
    fcReaders(idx, stay).forEach((key) => { if (hit.delete(key)) some = true; });
    if (some) warn("formulaFilterPartial");
  }
  return hit;
}

// Podane formuły i wszystkie, które z nich korzystają. Każda komórka pyta tylko o zakresy, które ją obejmują, a znaleziona
// formuła już nie wraca, więc długi łańcuch (saldo =B2+A3 na tysiące wierszy) kosztuje tyle, ile ma ogniw.
function fcReaders(idx, keys) {
  const out = new Set(keys);
  const at = new Map(); // arkusz → funkcja (r, c, fn) z fcRangeFinder
  for (const key of out) { // Set oddaje też formuły dodane w trakcie
    const e = idx.entries.get(key);
    if (!at.has(e.sheet)) at.set(e.sheet, fcRangeFinder(idx.bySheet.get(e.sheet) || []));
    at.get(e.sheet)(e.r, e.c, (/** @type {string} */ reader) => out.add(reader));
  }
  return out;
}

// Zakresy pogrupowane po kolumnach, w grupie według pierwszego wiersza; drzewo trzyma największy ostatni wiersz.
// Oddaje zakresy obejmujące komórkę, każdy tylko raz.
function fcRangeFinder(list) {
  const groups = new Map();
  for (const d of list) {
    const k = d.c1 * 16384 + d.c2;
    const g = groups.get(k);
    if (g) g.items.push(d); else groups.set(k, { c1: d.c1, c2: d.c2, items: [d], size: 0, max: null });
  }
  const byCol = new Map();
  const build = (g) => {
    g.items.sort((a, b) => a.r1 - b.r1);
    g.size = 1;
    while (g.size < g.items.length) g.size *= 2;
    g.max = new Float64Array(g.size * 2).fill(-1);
    g.items.forEach((d, i) => { g.max[g.size + i] = d.r2; });
    for (let i = g.size - 1; i > 0; i--) g.max[i] = Math.max(g.max[2 * i], g.max[2 * i + 1]);
  };
  const take = (g, i, from, span, r, fn) => { // węzeł i obejmuje zakresy from … from + span − 1
    if (g.max[i] < r || from >= g.items.length || g.items[from].r1 > r) return;
    if (i >= g.size) { g.max[i] = -1; fn(g.items[from].key); return; }
    take(g, 2 * i, from, span / 2, r, fn);
    take(g, 2 * i + 1, from + span / 2, span / 2, r, fn);
    g.max[i] = Math.max(g.max[2 * i], g.max[2 * i + 1]);
  };
  return (r, c, fn) => {
    let hit = byCol.get(c);
    if (!hit) byCol.set(c, hit = [...groups.values()].filter((g) => c >= g.c1 && c <= g.c2));
    for (const g of hit) {
      if (!g.max) build(g);
      take(g, 1, 0, g.size, r, fn);
    }
  };
}

// Wynik bez filtra dla komórki, która na ekranie pokazuje wynik z filtrem; null = to już inna formuła.
function fcFilterBase(b) {
  const ws = fcFilter.wb === workbook && workbook.Sheets[b.sheet];
  const cell = ws && ws[b.ref];
  if (!cell || cell.f !== b.f) return null;
  const own = { t: b.t, v: b.v, w: b.w };
  if (cell.z !== b.z) { // format zmieniono przy filtrze
    const c = { z: cell.z };
    fcStore(c, fcCellValue({ t: b.t, v: b.v, w: b.w, z: b.z }));
    Object.assign(own, { t: c.t, v: c.v, w: c.w });
  }
  return { cell, own: { ...own, _calc: b.calc } };
}

// Wraca do wyników bez filtra. true = coś na ekranie się zmieniło.
function fcFilterRestore() {
  let changed = false;
  fcFilter.base.forEach((b) => {
    const x = fcFilterBase(b);
    if (!x) return;
    const same = String(x.cell.v) === String(x.own.v) && x.cell.w === x.own.w;
    Object.assign(x.cell, x.own);
    if (same) return;
    changed = true;
    fcRefreshRow(b.sheet, b.r, b.c);
  });
  fcFilter.base.clear();
  return changed;
}

function fcFilterApply(idx) {
  const keys = fcFilterKeys(idx);
  if (!keys.size) return false;
  keys.forEach((key) => {
    const e = idx.entries.get(key);
    const cell = workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref];
    if (cell && cell.f) fcFilter.base.set(key, { sheet: e.sheet, ref: e.ref, r: e.r, c: e.c, f: cell.f, t: cell.t, v: cell.v, w: cell.w, z: cell.z, calc: cell._calc });
  });
  return fcEvalOrder(fcTopoOrder([...keys], idx), idx, { screen: true }).changedCount > 0;
}
function fcFilterRefresh() {
  const back = fcFilterRestore();
  return fcFilterApply(fcIndex) || back;
}
function fcFilterPaint() {
  bumpSheetDataStamp();
  renderActiveTable();
  if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true });
}
// Przeliczenie na wynikach bez filtra, potem ekran wraca do wyników z filtrem. true = trzeba narysować tabelę.
function fcWithoutFilter(idx, fn) {
  const back = fcFilterRestore();
  fcFilterOff = true;
  try { fn(); } finally { fcFilterOff = false; }
  return fcFilterApply(idx) || back;
}
// Odczyt skoroszytu tak, jak ma trafić do pliku: na czas fn komórki mają wyniki bez filtra.
function swbFormulaForFile(fn) {
  const was = fcFilterOff;
  /** @type {Array<[any, any]>} */
  const shown = [];
  fcFilter.base.forEach((b) => {
    const x = fcFilterBase(b);
    if (!x) return;
    shown.push([x.cell, { t: x.cell.t, v: x.cell.v, w: x.cell.w, _calc: x.cell._calc }]);
    Object.assign(x.cell, x.own);
  });
  fcFilterOff = true;
  try { return fn(); } finally {
    fcFilterOff = was;
    shown.forEach(([cell, own]) => Object.assign(cell, own));
  }
}
function fcIndexBaseReset() { fcBaseCtx = null; } // resolwer tabel w kontekście czyta currentTables od nowa

function fcDependents(sheet, r, c) {
  const list = fcIndex && fcIndex.bySheet.get(sheet);
  if (!list) return [];
  const out = [];
  for (let i = 0; i < list.length; i++) {
    const d = list[i];
    if (r >= d.r1 && r <= d.r2 && c >= d.c1 && c <= d.c2) out.push(d.key);
  }
  return out;
}

// ── wynik formuły → komórka ─────────────────────────────────────────────────
function fcTypeOf(v) {
  if (FC.isErr(v)) return "e";
  if (typeof v === "boolean") return "b";
  if (typeof v === "number") return "n";
  return "s";
}

function fcFormatted(cell, v) {
  if (FC.isErr(v)) return v.err;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "string") return v;
  const z = cell && cell.z && cell.z !== "General" ? cell.z : null;
  if (z) { const w = swbSsfFormat(z, v); if (w != null) return w; } // też „dd.mm.yyyy”, na którym SSF się wywraca
  return FC.generalText(v);
}

// Liczba seryjna → Date w czasie lokalnym, dokładnie jak czyta je z pliku xlsx-wasm.js (odwrotność
// FC.jsDateToSerial: do 28.02.1900 o dzień dalej, z milisekundami).
function fcSerialToDate(serial) {
  const u = new Date(Date.UTC(1899, 11, 30) + Math.round((serial < 60 ? serial + 1 : serial) * 86400000));
  return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds(), u.getUTCMilliseconds());
}
function fcIs1904() {
  const p = workbook && workbook.Workbook && workbook.Workbook.WBProps;
  return !!(p && p.date1904);
}
// System 1904: Date stoi 1462 dni dalej niż liczba w pliku. Daty silnik liczy w systemie 1900, ale czas
// trwania ([h]:mm) nie ma początku kalendarza — 48:00 to zawsze 2.
// Date → liczba w systemie dat tego pliku (tak idzie do <v>).
function fcFileSerial(/** @type {Date} */ d) { return FC.jsDateToSerial(d) - (fcIs1904() ? 1462 : 0); }
function fcDurationShift(z) { return fcIs1904() && swbFillIsTimeFmt(z) ? 1462 : 0; }
function fcDateSerial(cell) { return FC.jsDateToSerial(cell.v) - fcDurationShift(cell.z); }
function fcIsDateFormat(z) {
  return !!z && z !== "General" && typeof isDateFormatCode === "function" && isDateFormatCode(z);
}

// Wpisuje wynik do obiektu komórki (bez ruszania formuły i stylu). true = wynik się zmienił.
// Komórka w formacie daty dostaje Date (jak daty z pliku) — filtry dat i sortowanie widzą datę.
function fcStore(cell, v) {
  let t = fcTypeOf(v);
  let nv = FC.isErr(v) ? v.err : v;
  if (t === "n" && fcIsDateFormat(cell.z) && v >= 0) {
    const s = v + fcDurationShift(cell.z);
    const ms = Math.round(s * 86400000); // 59,99999999 z sumowania ułamków to też już 60. dzień
    if (ms < 60 * 86400000 || ms >= 61 * 86400000) { nv = fcSerialToDate(s); t = "d"; } // 60. dzień (29.02.1900) zostaje liczbą, jak w xlsx-wasm.js
  }
  const before = cell.v instanceof Date ? cell.v.getTime() : cell.v;
  const after = nv instanceof Date ? nv.getTime() : nv;
  const changed = before !== after || cell.t !== t;
  cell.v = nv;
  cell.t = t;
  if (changed || cell.w == null) cell.w = fcFormatted(cell, v); // bez zmiany wyniku tekst z pliku zostaje
  cell._calc = true; // wynik policzony w tej sesji → trafia do pliku (swbFormulaSaveEdits)
  return changed;
}

// Formuła wpisana w tej sesji, której wynik jest datą: format daty jak w Excelu (z komórki źródłowej, gdy jest) i wynik
// zapisany od nowa JAKO DATA — goła liczba z formatem daty nie istniała dla filtra, sortowania i profili.
function fcAutoDate(sheet, ref, cell, ast, value) {
  if (typeof value !== "number" || !ast || (cell.z && cell.z !== "General") || typeof cfmtRecord !== "function") return;
  let z = "yyyy-mm-dd";
  const isDateRef = (n) => {
    const ws = workbook.Sheets[n.sheet == null ? sheet : fcSheetFor(n.sheet)];
    const src = ws && ws[XLSX.utils.encode_cell({ r: n.r, c: n.c })];
    if (!src || !(src.v instanceof Date || fcIsDateFormat(src.z))) return false;
    z = fcIsDateFormat(src.z) ? src.z : "m/d/yy"; // data świeżo wpisana w komórkę Ogólną nie ma jeszcze formatu
    return true;
  };
  if (!FC.resultLooksLikeDate(ast, isDateRef)) return;
  cfmtRecord(sheet, ref, { numFmt: z });
  cell.z = z;
  fcStore(cell, value);
}

// Formuła z pliku ma zapisany wynik (błąd to też wynik) — nie wolno go zgubić, gdy nie umiemy jej policzyć.
// Wpisana w tej sesji takiego wyniku nie ma: pokazuje błąd, jak w Excelu.
function fcHasSavedResult(cell, e) {
  const pe = pendingEdits[e.sheet] && pendingEdits[e.sheet][e.ref];
  return !!cell && cell.t !== "z" && cell.v !== undefined && cell.v !== null && !(pe && pe.f);
}

// Odświeża wiersz tabeli (bieżący arkusz) po zmianie komórki r,c.
let fcRowMapCache = { rows: null, len: -1, last: null, map: null };
function fcRowFor(r) {
  // nowy wiersz (row-grow.js) jest DOPISYWANY do tej samej tablicy baseRows — sama tożsamość tablicy
  // nie wystarcza: pamięć bez nowych wierszy zostawiała wyniki formuł w arkuszu, a w tabeli puste
  // komórki (film 2026-11-11 22:07: drugi nowy wiersz bez „Jerzy Jodłowski” w C i E)
  // sama długość też nie: Cofnij zdejmuje nowy wiersz, a następny klik dokłada INNY obiekt w to miejsce
  const last = baseRows[baseRows.length - 1] || null;
  if (fcRowMapCache.rows !== baseRows || fcRowMapCache.len !== baseRows.length || fcRowMapCache.last !== last) {
    const map = new Map();
    baseRows.forEach((row) => { if (row && !row.isLongViewRow && Number.isFinite(row.rowIndex0) && !map.has(row.rowIndex0)) map.set(row.rowIndex0, row); });
    fcRowMapCache = { rows: baseRows, len: baseRows.length, last, map };
  }
  const row = fcRowMapCache.map.get(r);
  if (row) return row;
  // wiersz nad nagłówkiem (tytuł/KPI) — ten sam obiekt, który trzyma widok zaznaczenia i edytor
  if (typeof swbSelView === "function" && typeof currentHeaderRow === "number" && r < currentHeaderRow - 1) {
    const view = swbSelView();
    for (let i = 0; i < (view?.preCount || 0); i++) if (view.rows[i].rowIndex0 === r) return view.rows[i];
  }
  return null;
}
function fcRefreshRow(sheet, r, c) {
  if (sheet !== currentSheetName) return false;
  const row = fcRowFor(r);
  const col = c - currentStartCol;
  if (!row || col < 0 || !Array.isArray(row.values) || col >= row.values.length) return false;
  const cell = workbook.Sheets[sheet][XLSX.utils.encode_cell({ r, c })];
  const v = cell ? (cell.t === "e" ? null : (cell.v === undefined ? null : cell.v)) : null;
  row.values[col] = v;
  if (Array.isArray(row.rawValues) && row.rawValues !== row.values) row.rawValues[col] = v;
  if (Array.isArray(row.display)) {
    let shown = cell ? (cell.w != null ? String(cell.w) : (v == null ? "" : toDisplay(v))) : "";
    if (v instanceof Date && typeof localizeDisplayedDate === "function") shown = localizeDisplayedDate(v, shown, cell);
    if (cell && cell.t === "e") shown = cell.w || String(cell.v);
    shown = swbLocalizeCellText(shown, cell, currentLang);
    row.display[col] = shown;
  }
  if (row.recalcCells && row.recalcCells[col] !== undefined) delete row.recalcCells[col];
  return true;
}

// ── rozlewanie (tablice dynamiczne: UNIKATOWE, FILTRUJ, SORTUJ, STOS.PION…) ────────────
// Kotwica (komórka z formułą) trzyma cały wynik w cell.F („R4:R38”, jak SheetJS czyta z pliku);
// pozostałe komórki zakresu to zwykłe wartości bez formuły. Nowy wynik: stary zakres sprzątamy,
// nowy wypełniamy; gdy w nowym zakresie stoi coś obcego (wpis, inna formuła) — kotwica #ROZLANIE!
// jak w Excelu, a zakres pusty. Zwraca listę komórek (poza kotwicą), których wartość się zmieniła.
function fcSpill(sheet, r, c, cell, m) {
  const ws = workbook.Sheets[sheet];
  const enc = (rr, cc) => XLSX.utils.encode_cell({ r: rr, c: cc });
  let old;
  try { old = cell.F ? XLSX.utils.decode_range(cell.F) : { s: { r, c }, e: { r, c } }; } catch { old = { s: { r, c }, e: { r, c } }; }
  const inOld = (rr, cc) => rr >= old.s.r && rr <= old.e.r && cc >= old.s.c && cc <= old.e.c;
  const h = m.length, w = m[0].length;
  const filled = (x) => !!x && (x.f || (typeof isMeaningfulSheetCell === "function" ? isMeaningfulSheetCell(x) : x.v != null && x.v !== ""));
  const anchorRef0 = enc(r, c);
  const own = (x) => !!x && !x.f && x._spill === anchorRef0;
  let blocked = false;
  for (let rr = r; rr < r + h && !blocked; rr++) {
    for (let cc = c; cc < c + w; cc++) {
      if (rr === r && cc === c) continue;
      const x = ws[enc(rr, cc)];
      if (x && !own(x) && filled(x)) { blocked = true; break; }
    }
  }
  const changed = [];
  const clear = (rr, cc) => {
    const ref = enc(rr, cc);
    const x = ws[ref];
    if (!own(x)) return; // cudzy wpis (przeszkoda) zostaje
    if (x.v == null && x.t === "z") return;
    if (x.s || x.z || x.c) { const stub = { t: "z" }; if (x.s) stub.s = x.s; if (x.z) stub.z = x.z; if (x.c) stub.c = x.c; ws[ref] = stub; } else delete ws[ref];
    changed.push([rr, cc]);
  };
  const inNew = (rr, cc) => !blocked && rr >= r && rr < r + h && cc >= c && cc < c + w;
  for (let rr = old.s.r; rr <= old.e.r; rr++) for (let cc = old.s.c; cc <= old.e.c; cc++) {
    if ((rr !== r || cc !== c) && !inNew(rr, cc)) clear(rr, cc);
  }
  const anchorRef = enc(r, c);
  const want = `${anchorRef}:${enc(r + h - 1, c + w - 1)}`;
  if (blocked) {
    cell.F = `${anchorRef}:${anchorRef}`;
    cell._spillWant = want; // gdzie chce się rozlać — zmiana tam (usunięcie przeszkody) przelicza kotwicę
    return { changed, anchorChanged: fcStore(cell, FC.ERR["#SPILL!"]) };
  }
  for (let rr = r; rr < r + h; rr++) for (let cc = c; cc < c + w; cc++) {
    if (rr === r && cc === c) continue;
    const ref = enc(rr, cc);
    const x = ws[ref] && !ws[ref].f ? ws[ref] : {};
    if (x.t === "z") delete x.t;
    x._spill = anchorRef;
    if (fcStore(x, m[rr - r][cc - c])) changed.push([rr, cc]);
    ws[ref] = x;
  }
  cell.F = want;
  delete cell._spillWant;
  if (typeof swbEnsureSheetRef === "function") swbEnsureSheetRef(ws, r + h - 1, c + w - 1);
  return { changed, anchorChanged: fcStore(cell, m[0][0]) };
}

// ── ewaluacja całego skoroszytu w backendzie WASM (Wariant 1B) ──────────────
// Konstrukcje, których minimalny snapshot IronCalc nie powinien nadpisywać (linki zewnętrzne
// [1]Arkusz!A1, zakresy 3D Arkusz1:Arkusz3!A1, CSE, nieznane/VBA funkcje, AGGREGATE).
const FC_UNSUPPORTED_EXTERNAL_RE = /\[[^\]]+\][^!\]]*!|(?:^|[^A-Za-z0-9_'\]])[^!:,()\s+\-*/^&<>=]+:[^!:,()\s+\-*/^&<>=]+!/;
const FC_ARRAY_ACCEPTING_FNS = new Set([
  "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "MEDIAN", "PRODUCT", "STDEV", "STDEVP", "STDEV.S", "STDEV.P",
  "VAR", "VARP", "VAR.S", "VAR.P", "SUMPRODUCT", "SUBTOTAL", "AGGREGATE", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS",
  "AVERAGEIF", "AVERAGEIFS", "MINIFS", "MAXIFS", "FILTER", "UNIQUE", "SORT", "SORTBY", "VSTACK", "HSTACK", "TOCOL", "TOROW",
  "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "EXPAND", "WRAPROWS", "WRAPCOLS", "TRANSPOSE", "INDEX", "ROWS", "COLUMNS",
  "BYROW", "BYCOL", "MAP", "REDUCE", "SCAN", "LAMBDA", "MAKEARRAY", "MMULT", "MINVERSE", "MDETERM", "CONCAT", "TEXTJOIN",
  "IRR", "XIRR", "NPV", "XNPV", "CORREL", "SLOPE", "INTERCEPT", "FORECAST", "FORECAST.LINEAR", "PERCENTILE", "PERCENTILE.INC",
  "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "FREQUENCY", "LARGE", "SMALL", "RANK", "RANK.EQ", "RANK.AVG",
]);
// Liczba w tekście po polsku w formułach, które umie tylko Worker (np. LET): przecinek i 15 cyfr, jak w Excelu.
// Zapis sprawdzony na ironcalc_base 0.9.1. PL_NUM działa też na tablicach (n<"" = „to liczba”; ISNUMBER i ROUND nie umieją
// tablic), PL_ARG nie rusza zakresów, bo ZŁĄCZ.TEKST i POŁĄCZ.TEKSTY nie przyjmują tam tablic.
const FC_PL_NUM = 'LET(swb_n,swb_x,IF(swb_n<"",SUBSTITUTE(IF((ABS(swb_n)<1E-9)+(ABS(swb_n)>=1E15),TEXT(swb_n,"General"),LET(swb_t,TEXT(swb_n,"0.00000000000000E+00")*1,IF(swb_t=0,swb_n,swb_t))),".",","),swb_n))';
const FC_PL_ARG = `LET(swb_r,swb_x,IF(ROWS(swb_r)*COLUMNS(swb_r)=1,${FC_PL_NUM.replace("swb_x", "swb_r")},swb_r))`;
// TEKST(): tekst i PRAWDA/FAŁSZ (większe od "") przechodzą bez zmian; kropka i przecinek z cudzysłowów czekają jako \ue000 i \ue001
const FC_PL_TEXT = 'LET(swb_n,swb_x,IF(swb_n>"",swb_n,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TEXT(swb_n,swb_f),",","\u00a0"),".",","),"\ue000","."),"\ue001",",")))';
// Czy sklejony tekst wraca do liczenia (TEKST(x;"0,00")*2, WARTOŚĆ(a&b))? Worker czyta „1,125” jako 1125, więc taka formuła
// zostaje cała przy kropce. W razie wątpliwości: tak.
function fcTextFeedsNumber(ast) {
  const names = new Set(); // zmienne LET i LAMBDA, w których jest taki tekst
  const isText = (/** @type {any} */ n) => fcIsJoin(n) || (n.t === "call" && (/^(TEXT|CONCAT|CONCATENATE|TEXTJOIN)$/.test(n.name) || names.has(n.name)))
    || (n.t === "name" && names.has(String(n.v).toUpperCase())) || fcKids(n).some(isText);
  const add = (/** @type {any} */ n) => { if (n && n.t === "name") names.add(String(n.v).toUpperCase()); };
  const safeCall = (/** @type {string} */ name) => !names.has(name) && !/VALUE$/.test(name) && ["text", "logic", "lookup"].includes(FC.functionCategory(name));
  const walk = (/** @type {any} */ n) => {
    const kids = fcKids(n);
    if (n.t === "call" && n.name === "LET") n.args.forEach((x, i) => { if (i % 2 && i < n.args.length - 1 && isText(x)) add(n.args[i - 1]); });
    else if (n.t === "call" && n.name !== "LAMBDA" && kids.some(isText)) kids.forEach((x) => { if (x.name === "LAMBDA") x.args.slice(0, -1).forEach(add); });
    const counts = n.t === "un" || n.t === "pct" || n.t === "invoke" || (n.t === "bin" && /^[-+*/^]$/.test(n.op)) || (n.t === "call" && !safeCall(n.name));
    return (counts && kids.some(isText)) || kids.some(walk);
  };
  return walk(ast);
}
const fcPlTemplates = new Map();
function fcPlWrap(template, x, f = null) {
  let ast = fcPlTemplates.get(template);
  if (!ast) fcPlTemplates.set(template, ast = FC.parse(template, { lang: "en" }));
  const fill = (n) => {
    if (n.t === "name") return n.v === "swb_x" ? x : n.v === "swb_f" ? f : n;
    if (n.t === "call") return { ...n, args: n.args.map(fill) };
    if (n.t === "bin") return { ...n, a: fill(n.a), b: fill(n.b) };
    return n.a ? { ...n, a: fill(n.a) } : n;
  };
  return fill(ast);
}

const FC_SCALAR_ARG0_FNS = new Set([
  "VLOOKUP", "HLOOKUP", "MATCH", "XMATCH", "XLOOKUP", "LOOKUP", "IF", "SWITCH", "CHOOSE",
  "LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER", "LOWER", "PROPER", "TEXT", "VALUE",
  "YEAR", "MONTH", "DAY", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "EDATE", "EOMONTH", "DATEDIF",
  "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "ABS", "SIGN", "SQRT", "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT",
  "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST",
]);

function fcIsFrozenFormula(cell, entry) {
  if (!cell || !cell.f) return false;
  if (!entry || !entry.ast) return true;
  if (entry.hasUnknown) return true;
  if (entry.hasAggregate || entry.viaJs) return true;
  if (entry.frozen) return true;
  if (cell.F && !entry.spill) return true; // wielokomórkowa formuła CSE (nie tablica dynamiczna)
  if (entry.unresolved && fcHasSavedResult(cell, entry)) return true;
  if (FC_UNSUPPORTED_EXTERNAL_RE.test(String(cell.f).replace(/"[^"]*"/g, '""'))) return true;
  return false;
}

function fcStaticValueSpec(cell) {
  if (!cell || cell.t === "z") return { kind: "z" };
  if (cell.t === "e") return { kind: "e", value: String(cell.w || cell.v || "#VALUE!") };
  if (cell.v instanceof Date) return { kind: "n", value: fcDateSerial(cell) };
  if (cell.t === "b") return { kind: "b", value: !!cell.v };
  if (cell.t === "n" || cell.t === "d") {
    const num = typeof cell.v === "number" ? cell.v : Number(cell.v);
    return Number.isFinite(num) ? { kind: "n", value: num } : { kind: "z" };
  }
  if (cell.v === undefined || cell.v === null) return { kind: "z" };
  return { kind: "s", value: String(cell.v) };
}

// Rozwija odwołania tabel strukturalnych (Tabela[@Kolumna]) na zakresy A1 przed wysłaniem do backendu.
function fcResolveStructuredAst(ast, ctx, { alwaysSheet = false } = {}) {
  const walk = (n) => {
    if (!n || typeof n !== "object") return n;
    if (n.t === "sref") {
      const rng = ctx.structured ? ctx.structured(n.table, n.spec, ctx) : null;
      if (!rng) return { t: "err", v: "#REF!" };
      const sh = alwaysSheet || rng.sheet !== ctx.sheetName ? rng.sheet : null;
      if (rng.r1 === rng.r2 && rng.c1 === rng.c2) {
        return { t: "ref", sheet: sh, r: rng.r1, c: rng.c1, ar: false, ac: false };
      }
      return { t: "range", sheet: sh, r1: rng.r1, c1: rng.c1, r2: rng.r2, c2: rng.c2, ar1: false, ac1: false, ar2: false, ac2: false };
    }
    if (n.t === "call") return { ...n, args: n.args.map(walk) };
    if (n.t === "invoke") return { ...n, callee: walk(n.callee), args: n.args.map(walk) };
    if (n.t === "bin") return { ...n, a: walk(n.a), b: walk(n.b) };
    if (n.t === "un" || n.t === "pct" || n.t === "paren" || n.t === "spill") return { ...n, a: walk(n.a) };
    if (n.t === "array") return { ...n, rows: n.rows.map((row) => row.map(walk)) };
    return n;
  };
  return walk(ast);
}

function fcLookupDefinedNameDef(wb, name, sheetName) {
  const list = (wb && wb.Workbook && Array.isArray(wb.Workbook.Names)) ? wb.Workbook.Names : null;
  if (!list || !list.length) return null;
  const low = String(name).toLowerCase();
  const scopeIdx = wb.SheetNames ? wb.SheetNames.indexOf(sheetName) : -1;
  return list.find((n) => n && n.Name && n.Name.toLowerCase() === low && n.Sheet === scopeIdx)
    || list.find((n) => n && n.Name && n.Name.toLowerCase() === low && (n.Sheet === undefined || n.Sheet === null))
    || null;
}

// Przygotowuje AST formuły dla IronCalc:
// 1) rozwija Tabela[...] na A1,
// 2) rozwija nazwy zdefiniowane (stałe Kurs/Vat, zakresy Lista, tabele Tabela1[Cena]) bez naruszania LET/LAMBDA,
// 3) dla zwykłych (nie-tablicowych) formuł rozwiązuje przecięcie niejawne (np. =A:A*2, =VLOOKUP(A:A;...)),
// 4) tłumaczy polskie kody formatu w TEKST() (rrrr->yyyy, gg->hh, przecinek->kropka),
// 5) onlyWorker: liczby sklejane z tekstem zapisuje po polsku (formuły, których nie poprawi po Workerze fcFinishInJs).
function fcRewriteForBackend(ast, wb, sheet, r, c, cell, onlyWorker = false) {
  const ctx = fcContext(sheet, r, c);
  const plMode = typeof currentLang === "string" && currentLang === "pl";
  const plText = onlyWorker && plMode && !fcTextFeedsNumber(ast);
  const allowImplicit = !(cell && cell.F) && !FC.isSpillFormula(ast);

  const intersectRange = (n) => {
    if (!n || n.t !== "range") return n;
    if (n.c1 === n.c2 && r >= n.r1 && r <= n.r2) {
      return { t: "ref", sheet: n.sheet, r, c: n.c1, ar: false, ac: !!n.ac1 };
    }
    if (n.r1 === n.r2 && c >= n.c1 && c <= n.c2) {
      return { t: "ref", sheet: n.sheet, r: n.r1, c, ar: !!n.ar1, ac: false };
    }
    return n;
  };

  const walk = (n, bound, inArrayFn, expectScalar, depth) => {
    if (!n || typeof n !== "object" || depth > 14) return n;
    if (n.t === "sref") {
      const rng = ctx.structured ? ctx.structured(n.table, n.spec, ctx) : null;
      if (!rng) return { t: "err", v: "#REF!" };
      const sh = rng.sheet === sheet ? null : rng.sheet;
      const out = rng.r1 === rng.r2 && rng.c1 === rng.c2
        ? { t: "ref", sheet: sh, r: rng.r1, c: rng.c1, ar: false, ac: false }
        : { t: "range", sheet: sh, r1: rng.r1, c1: rng.c1, r2: rng.r2, c2: rng.c2, ar1: false, ac1: false, ar2: false, ac2: false };
      return expectScalar && allowImplicit && !inArrayFn ? intersectRange(out) : out;
    }
    if (n.t === "name") {
      const up = String(n.v).toUpperCase();
      if (!bound || !bound.has(up)) {
        const targetSheet = n.sheet != null ? (fcSheetFor(n.sheet) || sheet) : sheet;
        const def = fcLookupDefinedNameDef(wb, n.v, targetSheet);
        if (def && def.Ref && def.Ref !== "#N/A" && !String(def.Ref).includes("#REF!")) {
          try {
            const defAst = FC.parse(String(def.Ref), { lang: "en" });
            const defSheet = Number.isInteger(def.Sheet) && wb.SheetNames[def.Sheet] ? wb.SheetNames[def.Sheet] : sheet;
            const resolved = fcResolveStructuredAst(defAst, fcContext(defSheet, r, c), { alwaysSheet: true });
            const expanded = walk(resolved, bound, inArrayFn, expectScalar, depth + 1);
            if (expanded.t === "ref" || expanded.t === "range" || expanded.t === "num" || expanded.t === "str" || expanded.t === "bool") {
              return expanded;
            }
            return { t: "paren", a: expanded };
          } catch { /* zostaw nazwę bez zmian */ }
        }
      }
      return n;
    }
    if (n.t === "range") {
      if (allowImplicit && !inArrayFn && (expectScalar || n.cols || n.rows)) {
        return intersectRange(n);
      }
      return n;
    }
    if (n.t === "call") {
      if (n.name === "LET" && n.args.length >= 3) {
        const nextBound = new Set(bound || []);
        const newArgs = n.args.slice();
        for (let i = 0; i + 1 < n.args.length; i += 2) {
          newArgs[i + 1] = walk(n.args[i + 1], nextBound, true, false, depth + 1);
          if (n.args[i] && n.args[i].t === "name") nextBound.add(String(n.args[i].v).toUpperCase());
        }
        newArgs[n.args.length - 1] = walk(n.args[n.args.length - 1], nextBound, true, false, depth + 1);
        return { ...n, args: newArgs };
      }
      if (n.name === "LAMBDA" && n.args.length >= 1) {
        const nextBound = new Set(bound || []);
        for (let i = 0; i < n.args.length - 1; i++) {
          if (n.args[i] && n.args[i].t === "name") nextBound.add(String(n.args[i].v).toUpperCase());
        }
        const newArgs = n.args.slice();
        newArgs[n.args.length - 1] = walk(n.args[n.args.length - 1], nextBound, true, false, depth + 1);
        return { ...n, args: newArgs };
      }
      const childInArray = inArrayFn || FC_ARRAY_ACCEPTING_FNS.has(n.name);
      const scalar0 = allowImplicit && !inArrayFn && FC_SCALAR_ARG0_FNS.has(n.name);
      const newArgs = n.args.map((a, idx) => {
        if (plMode && n.name === "TEXT" && idx === 1 && a && a.t === "str" && typeof FC.plTextFormatToEn === "function") {
          return { ...a, v: FC.plTextFormatToEn(a.v) };
        }
        return walk(a, bound, childInArray, idx === 0 && scalar0, depth + 1);
      });
      if (plText && n.name === "TEXT" && newArgs.length === 2 && newArgs[1].t === "str") {
        const f = newArgs[1].v;
        if (!/[a-z@]/i.test(f.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, ""))) { // format liczby, nie daty
          const own = f.replace(/"[^"]*"|\\./g, (m) => m.replace(/\./g, "\ue000").replace(/,/g, "\ue001"));
          return fcPlWrap(FC_PL_TEXT, newArgs[0], { ...newArgs[1], v: own });
        }
      }
      const joined = n.name === "CONCAT" || n.name === "CONCATENATE" ? 0 : n.name === "TEXTJOIN" ? 2 : Infinity;
      return { ...n, args: plText ? newArgs.map((a, i) => (i < joined || a.t === "str" || a.t === "missing" ? a : fcPlWrap(FC_PL_ARG, a))) : newArgs };
    }
    if (n.t === "invoke") {
      return {
        ...n,
        callee: walk(n.callee, bound, true, false, depth + 1),
        args: n.args.map((a) => walk(a, bound, true, false, depth + 1)),
      };
    }
    if (n.t === "bin") {
      const side = (/** @type {any} */ x) => {
        const y = walk(x, bound, inArrayFn, false, depth + 1);
        return plText && fcIsJoin(n) && y.t !== "str" && !(y.t === "bin" && y.op === "&") ? fcPlWrap(FC_PL_NUM, y) : y;
      };
      return { ...n, a: side(n.a), b: side(n.b) };
    }
    if (n.t === "un" || n.t === "pct" || n.t === "paren" || n.t === "spill") {
      return { ...n, a: walk(n.a, bound, n.t === "spill" ? true : inArrayFn, false, depth + 1) };
    }
    if (n.t === "array") {
      return { ...n, rows: n.rows.map((row) => row.map((x) => walk(x, bound, true, false, depth + 1))) };
    }
    return n;
  };
  return walk(ast, null, false, false, 0);
}

function fcFormulaForBackend(sheet, r, c, cell, entry) {
  if (entry && entry.ast) {
    try {
      const rewritten = fcRewriteForBackend(entry.ast, workbook, sheet, r, c, cell, !entry.ok);
      return "=" + FC.serialize(rewritten, { lang: "en" });
    } catch { /* fallback do surowego tekstu formuły */ }
  }
  const f = String(cell.f || "");
  return f.startsWith("=") ? f : "=" + f;
}

// Niekompatybilna formuła (CSE, 3D, link zewnętrzny, VBA, AGGREGATE) idzie do Workera jako stała wartość, żeby zależne
// komórki nie dostały #NAZWA?. AGGREGATE liczymy od nowa: po Cofnij komórka ma wynik sprzed cofnięcia, także z filtra.
// Ekran odświeża dopiero fcApplyWasmResults, które samo tej zmiany już by nie zauważyło: stąd lista.
/** @type {[string, number, number][]} */
let fcFreshened = [];
function fcFreshAggregate(sheet, r, c, cell, entry) {
  if (!entry || !entry.ok || !entry.hasAggregate || (entry.unresolved && fcHasSavedResult(cell, entry))) return;
  try {
    const v = FC.evaluate(entry.ast, fcContext(sheet, r, c));
    if (v !== FC.UNSUPPORTED && fcStore(cell, v)) fcFreshened.push([sheet, r, c]);
  } catch { /* zostaw zapisany wynik */ }
}
function fcCellToBackendSpec(sheet, r, c, cell, entry) {
  if (!cell || cell.t === "z") return { kind: "z" };
  if (cell.f) {
    if (fcIsFrozenFormula(cell, entry)) {
      if (cell.w !== "") fcFreshAggregate(sheet, r, c, cell, entry); // "" = świeży wpis, wynik dopiero po Workerze
      return fcSentSpec(cell, entry);
    }
    return { kind: "f", value: fcFormulaForBackend(sheet, r, c, cell, entry) };
  }
  if (cell._spill && !fcSpillIsFrozen(sheet, cell)) return { kind: "z" };
  return fcStaticValueSpec(cell);
}
// Stały wynik wysłany do Workera: fcFinishInJs porównuje go z tym, co wyszło po przeliczeniu.
const fcSpecKey = (spec) => `${spec.kind}\u0000${spec.value}`;
function fcSentSpec(cell, entry) {
  const spec = fcStaticValueSpec(cell);
  if (entry) entry.sent = fcSpecKey(spec);
  return spec;
}
// Lista z formuły, której Worker nie liczy: jej pozycje idą do niego jako zwykłe wartości.
function fcSpillIsFrozen(sheet, cell) {
  const a = workbook.Sheets[sheet][cell._spill];
  return !!a && !!fcIndex && fcIsFrozenFormula(a, fcIndex.entries.get(`${sheet}\u0000${cell._spill}`));
}

// Selektywne ładowanie kolumn (-66% RAM na 290k):
// - gdy brak INDIRECT/OFFSET: ładujemy wyłącznie arkusze i kolumny czytane przez formuły (plus
//   kolumny samych formuł); małe arkusze <= 5000 kom. ładujemy w całości pod wykrywanie #ROZLANIE!,
// - gdy skoroszyt ma INDIRECT/OFFSET: ładujemy pełne wartości wszystkich arkuszy.
function fcBuildWasmSnapshot(wb, idx) {
  const sheets = (wb.SheetNames || []).slice();
  let hasDynamicRef = false;
  /** @type {Map<string, Set<number>|null>} */
  const usedColsBySheet = new Map();

  const markCol = (sh, c) => {
    const cur = usedColsBySheet.get(sh);
    if (cur === null) return;
    if (!cur) usedColsBySheet.set(sh, new Set([c]));
    else cur.add(c);
  };
  const markAllCols = (sh) => { usedColsBySheet.set(sh, null); };

  idx.entries.forEach((e) => {
    if (e.dynamicRef) hasDynamicRef = true;
    markCol(e.sheet, e.c);
    for (const d of e.deps) {
      if (!Number.isFinite(d.c2)) markAllCols(d.sheet);
      else for (let cc = d.c1; cc <= d.c2; cc++) markCol(d.sheet, cc);
    }
  });

  // Nazwy zdefiniowane z pliku: rozwijamy Tabela[Kolumna] na A1 i wysyłamy do IronCalc bez „=”,
  // ale tylko nazwy zakresowe (ref/range — ironcalc_base odrzuca stałe jak Kurs=4.25, te rozwijamy w AST).
  const names = [];
  const rawNames = (wb.Workbook && Array.isArray(wb.Workbook.Names)) ? wb.Workbook.Names : [];
  for (const nm of rawNames) {
    if (!nm || !nm.Name || !nm.Ref) continue;
    if (/^_xlnm\./i.test(nm.Name)) continue;
    const refStr = String(nm.Ref).trim().replace(/^=/, "");
    if (!refStr || refStr === "#N/A" || refStr.includes("#REF!")) continue;
    const scope = Number.isInteger(nm.Sheet) ? nm.Sheet : -1;
    const defSheet = scope >= 0 && sheets[scope] ? sheets[scope] : (sheets[0] || "");
    try {
      const ast = FC.parse(refStr, { lang: "en" });
      for (const fn of FC.functionsOf(ast)) if (FC_DYNAMIC_REF_FNS.has(fn)) hasDynamicRef = true;
      const resolved = fcResolveStructuredAst(ast, fcContext(defSheet, 0, 0), { alwaysSheet: true });
      for (const r of FC.refsOf(resolved)) {
        if (r.sheet != null) {
          const sh = fcSheetFor(r.sheet);
          if (sh) {
            if (!Number.isFinite(r.c2)) markAllCols(sh);
            else for (let cc = r.c1; cc <= r.c2; cc++) markCol(sh, cc);
          }
        }
      }
      if (resolved.t === "ref" || resolved.t === "range") {
        const cleanFormula = FC.serialize(resolved, { lang: "en" });
        names.push({ name: nm.Name, formula: cleanFormula, scope });
      }
    } catch { /* nieparsowalna nazwa */ }
  }

  /** @type {Array<{ sheet: number, row: number, col: number, kind: string, value?: any }>} */
  const cells = [];
  /** @type {Array<{ sheet: number, row: number, hidden: boolean }>} */
  const hiddenRows = [];
  /** @type {Map<string, Set<number>|null>} */
  const loadedCols = new Map();
  fcWasmHiddenRowsBySheet.clear();

  for (let si = 0; si < sheets.length; si++) {
    const sn = sheets[si];
    const ws = wb.Sheets[sn];
    if (!ws) { loadedCols.set(sn, new Set()); continue; }

    const hiddenSet = new Set();
    const rowsMeta = ws["!rows"];
    if (Array.isArray(rowsMeta)) {
      for (let r = 0; r < rowsMeta.length; r++) {
        if (rowsMeta[r] && rowsMeta[r].hidden) hiddenSet.add(r);
      }
    }
    fcWasmHiddenRowsBySheet.set(sn, hiddenSet);
    hiddenSet.forEach((r) => hiddenRows.push({ sheet: si, row: r, hidden: true }));

    const keys = Object.keys(ws);
    const wanted = usedColsBySheet.get(sn);
    const hasSheetInterest = hasDynamicRef || usedColsBySheet.has(sn);
    const loadAll = hasDynamicRef || wanted === null || (hasSheetInterest && keys.length <= 5000);
    if (!hasSheetInterest) {
      loadedCols.set(sn, new Set());
      continue;
    }
    loadedCols.set(sn, loadAll ? null : new Set(wanted));

    for (let i = 0; i < keys.length; i++) {
      const ref = keys[i];
      if (ref.charCodeAt(0) === 33) continue;
      const cell = ws[ref];
      if (!cell) continue;
      if (cell.f) {
        const { r, c } = XLSX.utils.decode_cell(ref);
        const entry = idx.entries.get(`${sn}\u0000${ref}`);
        if (fcIsFrozenFormula(cell, entry)) {
          fcFreshAggregate(sn, r, c, cell, entry);
          const spec = fcSentSpec(cell, entry);
          if (spec.kind !== "z") cells.push({ sheet: si, row: r, col: c, kind: spec.kind, value: spec.value });
          continue;
        }
        if (cell.F && cell.F.split(":")[0] !== ref) continue;
        cells.push({ sheet: si, row: r, col: c, kind: "f", value: fcFormulaForBackend(sn, r, c, cell, entry) });
        continue;
      }
      if (cell._spill && !fcSpillIsFrozen(sn, cell)) continue; // wynik listy; cudzy wpis w jej zakresie idzie do silnika (#ROZLANIE!)
      if (cell.t === "z" || (cell.v === undefined && cell.t !== "e")) continue;
      const { r, c } = XLSX.utils.decode_cell(ref);
      if (!loadAll && wanted && !wanted.has(c)) continue;
      const spec = fcStaticValueSpec(cell);
      if (spec.kind !== "z") cells.push({ sheet: si, row: r, col: c, kind: spec.kind, value: spec.value });
    }
  }

  return { snapshot: { sheets, names, cells, hiddenRows }, loadedCols, sheets };
}

function fcFromWasmVal(t, v) {
  if (t === "n") return typeof v === "number" && Number.isFinite(v) ? v : FC.ERR["#NUM!"];
  if (t === "b") return !!v;
  if (t === "s") return String(v ?? "");
  if (t === "e") {
    const code = v === "#ERROR!" ? "#VALUE!" : String(v || "#VALUE!");
    return FC.ERR[code] || { err: code };
  }
  return 0;
}

function fcSyncPendingFormulaResult(sheet, ref, cell) {
  if (typeof pendingEdits !== "object" || !pendingEdits) return;
  const pe = pendingEdits[sheet] && pendingEdits[sheet][ref];
  if (!pe || !pe.f) return;
  if (cell.t === "e") {
    if (FC_OOXML_VALID_ERRORS.has(String(cell.v))) {
      pe.t = "e";
      pe.err = String(cell.v);
      delete pe.v;
    } else {
      pe.t = "n";
      pe.v = null;
      delete pe.err;
    }
  } else {
    pe.t = cell.t === "d" ? "n" : cell.t;
    pe.v = cell.v instanceof Date ? fcFileSerial(cell.v) : cell.v;
    delete pe.err;
  }
}

function fcClearOwnSpill(ws, sheet, r, c, cell) {
  if (!cell.F) return [];
  const enc = (rr, cc) => XLSX.utils.encode_cell({ r: rr, c: cc });
  const anchorRef = enc(r, c);
  const changed = [];
  try {
    const old = XLSX.utils.decode_range(cell.F);
    for (let rr = old.s.r; rr <= old.e.r; rr++) for (let cc = old.s.c; cc <= old.e.c; cc++) {
      if (rr === r && cc === c) continue;
      const ref = enc(rr, cc);
      const x = ws[ref];
      if (!x || x.f || x._spill !== anchorRef) continue;
      if (x.s || x.z || x.c) {
        const stub = { t: "z" };
        if (x.s) stub.s = x.s;
        if (x.z) stub.z = x.z;
        if (x.c) stub.c = x.c;
        ws[ref] = stub;
      } else delete ws[ref];
      changed.push([rr, cc]);
    }
  } catch { /* zły zakres */ }
  delete cell.F;
  delete cell._spillWant;
  return changed;
}

// Formuły, których IronCalc nie policzył mimo nazwy na liście (#NAZWA?, #N/IMPL…), a plik ma ich wynik:
// zamrażamy je na zapisanym wyniku i liczymy resztę jeszcze raz — inaczej błąd (albo zero z JEŻELI.BŁĄD)
// wszedłby też do formuł zależnych. Tylko źródła błędu, nie komórki, które go dostały od innych.
const FC_WASM_UNABLE = new Set(["#NAME?", "#N/IMPL", "#ERROR!", "#SPILL!"]);
function fcFreezeUncomputable(wb, idx, results) {
  const errs = results.filter((x) => Array.isArray(x) && x[3] === "e" && x[5] !== -1);
  if (!errs.length || (idx.freezeRounds || 0) >= 5) return false;
  let frozen = false;
  for (const [si, r, c, , v] of errs) {
    if (!FC_WASM_UNABLE.has(String(v))) continue;
    const sn = wb.SheetNames[si];
    const ref = XLSX.utils.encode_cell({ r, c });
    const cell = wb.Sheets[sn] && wb.Sheets[sn][ref];
    const entry = idx.entries.get(`${sn}\u0000${ref}`);
    if (!cell || !cell.f || !entry || entry.frozen || !fcHasSavedResult(cell, entry)) continue;
    if (cell.F && v === "#SPILL!") continue; // prawdziwa przeszkoda na drodze listy
    const inherited = errs.some((x) => (x[0] !== si || x[1] !== r || x[2] !== c)
      && entry.deps.some((d) => d.sheet === wb.SheetNames[x[0]] && x[1] >= d.r1 && x[1] <= d.r2 && x[2] >= d.c1 && x[2] <= d.c2));
    if (inherited) continue;
    entry.frozen = true;
    frozen = true;
  }
  if (frozen) { idx.freezeRounds = (idx.freezeRounds || 0) + 1; fcWasmNeedsReload = true; }
  return frozen;
}

function fcApplyWasmResults(wb, idx, results, t0) {
  const scalars = [];
  const anchors = [];
  /** @type {Map<string, any[]>} */
  const spillsByAnchor = new Map();

  for (let i = 0; i < results.length; i++) {
    const item = results[i];
    if (!Array.isArray(item)) continue;
    if (item.length === 8 && item[5] === -1) {
      const ak = `${item[0]}\u0000${item[6]}\u0000${item[7]}`;
      let list = spillsByAnchor.get(ak);
      if (!list) { list = []; spillsByAnchor.set(ak, list); }
      list.push(item);
    } else if (item.length === 7) {
      anchors.push(item);
    } else if (item.length >= 5) {
      scalars.push(item);
    }
  }

  let renderNeeded = false;
  let rebuildNeeded = false;
  let changedCount = 0;

  for (const item of scalars) {
    const [si, r, c, t, v] = item;
    const sn = wb.SheetNames[si];
    const ws = sn && wb.Sheets[sn];
    if (!ws) continue;
    const ref = XLSX.utils.encode_cell({ r, c });
    const cell = ws[ref];
    if (!cell || !cell.f) continue;
    const key = `${sn}\u0000${ref}`;
    const entry = idx.entries.get(key);
    if (fcIsFrozenFormula(cell, entry)) continue;

    const val = fcFromWasmVal(t, v);
    const isPendingFormula = !!(typeof pendingEdits === "object" && pendingEdits && pendingEdits[sn] && pendingEdits[sn][ref] && pendingEdits[sn][ref].f);
    // Ochrona istniejących zwykłych formuł z pliku przed niekompatybilnym #SPILL!/#N/IMPL z IronCalc
    if (!isPendingFormula && !cell.F && entry && entry.ast && !FC.isSpillFormula(entry.ast)
      && FC.isErr(val) && (val.err === "#SPILL!" || val.err === "#N/IMPL")
      && cell.t !== "z" && cell.t !== "e" && cell.v !== undefined && cell.v !== null && cell.v !== "") {
      continue;
    }

    // system dat 1904: goła liczba-data z pliku zostaje (jak w fcFlush)
    if (cell.t === "n" && fcIs1904() && typeof val === "number" && Math.abs(val - cell.v) === 1462) continue;

    if (cell.F) {
      const cleared = fcClearOwnSpill(ws, sn, r, c, cell);
      for (const [rr, cc] of cleared) {
        changedCount++;
        if (fcRefreshRow(sn, rr, cc)) renderNeeded = true;
        else if (sn === currentSheetName) rebuildNeeded = true;
      }
    }
    const hadEmptyDisplay = cell.w === "";
    const changed = fcStore(cell, val);
    // Jeśli to znana funkcja tablicowa (np. UNIKATOWE), która teraz zwróciła 1x1, oznacz jako spill,
    // żeby po powrocie do trybu JS nadal potrafiła się rozlewać przy wzroście danych.
    if (entry && entry.ast && FC.isSpillFormula(entry.ast)) {
      entry.spill = true;
      if (!entry.wasm && !entry.hasUnknown) entry.ok = true;
      cell.F = `${ref}:${ref}`;
      if (idx.spills) idx.spills.add(key); else idx.spills = new Set([key]);
    }
    if (fcWasmAutoDate.delete(key) && entry) fcAutoDate(sn, ref, cell, entry.ast, val);
    fcSyncPendingFormulaResult(sn, ref, cell);
    if (changed || hadEmptyDisplay) {
      changedCount++;
      if (fcRefreshRow(sn, r, c)) renderNeeded = true;
      else if (sn === currentSheetName) rebuildNeeded = true;
    }
  }

  for (const item of anchors) {
    const [si, r, c, t, v, spillRows, spillCols] = item;
    const sn = wb.SheetNames[si];
    const ws = sn && wb.Sheets[sn];
    if (!ws) continue;
    const ref = XLSX.utils.encode_cell({ r, c });
    const cell = ws[ref];
    if (!cell || !cell.f) continue;
    const key = `${sn}\u0000${ref}`;
    const entry = idx.entries.get(key);
    if (fcIsFrozenFormula(cell, entry)) continue;

    const h = Math.max(1, spillRows | 0);
    const w = Math.max(1, spillCols | 0);
    const m = Array.from({ length: h }, () => Array(w).fill(0));
    m[0][0] = fcFromWasmVal(t, v);
    const kids = spillsByAnchor.get(`${si}\u0000${r}\u0000${c}`) || [];
    for (const k of kids) {
      const dr = k[1] - r;
      const dc = k[2] - c;
      if (dr >= 0 && dr < h && dc >= 0 && dc < w) m[dr][dc] = fcFromWasmVal(k[3], k[4]);
    }
    const res = fcSpill(sn, r, c, cell, m);
    if (entry) {
      entry.spill = true;
      if (entry.ast && !entry.wasm && !entry.hasUnknown) entry.ok = true;
    }
    if (idx.spills) idx.spills.add(key);
    else idx.spills = new Set([key]);
    fcSyncPendingFormulaResult(sn, ref, cell);
    for (const [rr, cc] of res.changed) {
      changedCount++;
      if (fcRefreshRow(sn, rr, cc)) renderNeeded = true;
      else if (sn === currentSheetName) rebuildNeeded = true;
    }
    if (res.anchorChanged || res.changed.length) {
      changedCount++;
      if (fcRefreshRow(sn, r, c)) renderNeeded = true;
      else if (sn === currentSheetName) rebuildNeeded = true;
    }
  }

  const js = fcFinishInJs(idx);
  changedCount += js.changedCount;
  renderNeeded = renderNeeded || js.renderNeeded;
  rebuildNeeded = rebuildNeeded || js.rebuildNeeded;
  changedCount += fcFreshened.length;
  fcFreshened.forEach(([sn, r, c]) => { if (fcRefreshRow(sn, r, c)) renderNeeded = true; });
  fcFreshened = [];

  if (changedCount) {
    bumpSheetDataStamp();
    const repaint = () => {
      if (wb !== workbook) return;
      if (rebuildNeeded && typeof rebuildCurrentSheetData === "function") {
        rebuildCurrentSheetData();
        if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true });
      } else if (renderNeeded) {
        renderActiveTable();
        if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true });
      }
      if (typeof cfRepaintAfterEdit === "function") cfRepaintAfterEdit();
    };
    // Nie przebudowuj <tbody> w połowie gestu przewijania — poczekaj na koniec ruchu (~220 ms).
    if (typeof swbVirt !== "undefined" && swbVirt.isScrolling && swbVirt.isScrolling() && typeof swbVirt.onIdle === "function") {
      swbVirt.onIdle(repaint);
    } else {
      repaint();
    }
    if (typeof log === "function") log(`Przeliczono ${changedCount} kom. formuł (WASM, ${Math.round(performance.now() - t0)} ms)`, "info");
  }
  return js.again;
}

// AGREGUJ (nie ma go w ironcalc_base 0.9.1) i polski TEKST() liczymy sami, już na świeżych wynikach Workera. Worker miał
// w ich miejscu poprzedni wynik, więc wszystko, co z nich korzysta, liczymy tu jeszcze raz, w kolejności zależności.
// again = komórki z nowym wynikiem, z którego korzysta formuła znana tylko Workerowi: trzeba policzyć ponownie.
const FC_PL_NUM_TEXT = /^-?[\d \u00a0]*,\d+%?$/;
function fcFinishInJs(idx) {
  const isPl = typeof currentLang === "string" && currentLang === "pl";
  const seeds = [];
  const loose = [];
  const numTexts = [];
  const textBefore = new Map();
  idx.entries.forEach((e, key) => {
    if (e.inexact) loose.push(key);
    if (isPl && !e.ok && FC_PL_NUM_TEXT.test(String(workbook.Sheets[e.sheet]?.[e.ref]?.v))) numTexts.push(key);
    if (!e.ok || !e.ast || !((isPl && e.hasTextFn) || e.hasAggregate || e.viaJs)) return;
    seeds.push(key);
    const cell = workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref];
    const mine = pendingEdits[e.sheet] && pendingEdits[e.sheet][e.ref];
    if (cell && !cell.F && mine && mine.f && FC.isSpillFormula(e.ast)) { // wpisana lista, np. FILTRUJ z progiem z AGREGUJ
      cell.F = `${e.ref}:${e.ref}`;
      e.spill = true;
      (idx.spills = idx.spills || new Set()).add(key);
    }
    if (cell && !cell.F && !e.hasAggregate && !e.viaJs) textBefore.set(key, cell.v);
  });
  if (!seeds.length && !numTexts.length) return { changedCount: 0, renderNeeded: false, rebuildNeeded: false, again: [] };
  // Tekst „1,125” z formuły Workera: kto liczy z niego dalej, liczy u nas, bo Worker przeczytałby 1125.
  if (numTexts.length) fcReaders(idx, numTexts).forEach((key) => {
    const e = idx.entries.get(key);
    const cell = workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref];
    if (cell && e.ok && !cell.F && !e.hasAggregate && !e.viaJs) textBefore.set(key, cell.v);
  });
  // ADR.POŚR, PRZESUNIĘCIE i nazwy z formułą nie mówią, co czytają, więc każda może czytać któryś z tych wyników
  const keys = fcReaders(idx, seeds.concat(numTexts, loose));
  const done = fcEvalOrder(fcTopoOrder([...keys], idx), idx);
  textBefore.forEach((v, key) => {
    const e = idx.entries.get(key);
    if (workbook.Sheets[e.sheet][e.ref].v !== v) e.viaJs = true; // Worker formatuje inaczej: od teraz dostaje gotowy tekst
  });
  let onlyWorker = false;
  const stale = [];
  keys.forEach((key) => {
    const e = idx.entries.get(key);
    const cell = workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref];
    if (!cell || !cell.f) return;
    if (e.ok) fcSyncPendingFormulaResult(e.sheet, e.ref, cell);
    if (!fcIsFrozenFormula(cell, e)) onlyWorker = onlyWorker || !e.ok || !!e.spill;
    else if (e.ok && e.sent !== fcSpecKey(fcStaticValueSpec(cell))) stale.push([e.sheet, e.r, e.c]);
  });
  done.spillTouched.forEach(([sheet, r, c]) => {
    const cell = workbook.Sheets[sheet][XLSX.utils.encode_cell({ r, c })];
    if (cell && (cell.f || !cell._spill || !fcSpillIsFrozen(sheet, cell))) return;
    stale.push([sheet, r, c]);
    onlyWorker = true; // formuły czytające pozycje listy zna tylko kolejność Workera
  });
  if (onlyWorker) stale.forEach(([sheet, r, c]) => fcWasmPendingUpdates.set(`${sheet}\u0000${r}\u0000${c}`, { sheet, r, c }));
  return { ...done, again: onlyWorker ? stale.map((x) => x.join("\u0000")) : [] };
}

// Na przemian AGREGUJ i funkcje Workera: runda na ogniwo. Bez odwołań w kółko każda runda zmienia choć jedną nową komórkę
// (moved), więc więcej rund niż tych komórek to LOS (co rundę inna liczba) albo kółko: one nigdy się nie ustalą.
const FC_WASM_MAX_ROUNDS = 50;
function fcRunWasmEval(wb, idx, run = { round: 0, moved: new Set() }) {
  if (fcBackend) fcWithoutFilter(idx, () => fcRunWasmEvalNow(wb, idx, run)); // Worker nie zna filtra: liczy wyniki do pliku
}
function fcRunWasmEvalNow(wb, idx, run) {
  const version = ++fcWasmVersion;
  const t0 = performance.now();
  const sheetsNow = wb.SheetNames || [];
  const sheetsSame = fcWasmLoadedSheets && fcWasmLoadedSheets.length === sheetsNow.length
    && fcWasmLoadedSheets.every((s, i) => s === sheetsNow[i]);
  const needFullLoad = !fcBackend.isActive() || fcWasmWb !== wb || fcWasmNeedsReload || !sheetsSame;

  const updates = [];
  if (!needFullLoad && fcWasmPendingUpdates.size) {
    fcWasmPendingUpdates.forEach(({ sheet, r, c }) => {
      const si = sheetsNow.indexOf(sheet);
      if (si < 0) return;
      const ws = wb.Sheets[sheet];
      const ref = XLSX.utils.encode_cell({ r, c });
      const cell = ws && ws[ref];
      const loaded = fcWasmLoadedCols && fcWasmLoadedCols.get(sheet);
      if (!cell || !cell.f) {
        if (loaded && !loaded.has(c)) return; // kolumna nieczytana przez żadną formułę
      }
      const entry = idx.entries.get(`${sheet}\u0000${ref}`);
      const spec = fcCellToBackendSpec(sheet, r, c, cell, entry);
      updates.push({ sheet: si, row: r, col: c, kind: spec.kind, value: spec.value });
    });
  }
  fcWasmPendingUpdates.clear();

  let job;
  if (needFullLoad) {
    const built = fcBuildWasmSnapshot(wb, idx);
    fcWasmWb = wb;
    fcWasmLoadedCols = built.loadedCols;
    fcWasmLoadedSheets = built.sheets;
    fcWasmNeedsReload = false;
    job = fcBackend.loadWorkbook(built.snapshot).then((loadRes) => {
      if (loadRes && Array.isArray(loadRes.warnings) && loadRes.warnings.length && typeof log === "function") {
        log(`Silnik formuł WASM (ostrzeżenia nazw): ${loadRes.warnings.slice(0, 3).join("; ")}`, "warning");
      }
      return fcBackend.evaluate(version);
    });
  } else {
    job = (updates.length ? fcBackend.setCells(updates) : Promise.resolve()).then(() => fcBackend.evaluate(version));
  }

  const wrapped = job.then((res) => {
    if (!res || res.stale || wb !== workbook || version !== fcWasmVersion) return;
    if (fcFreezeUncomputable(wb, idx, res.results)) { fcRunWasmEval(wb, idx); return; }
    /** @type {string[]} */
    let again = [];
    if (fcWithoutFilter(idx, () => { again = fcApplyWasmResults(wb, idx, res.results, t0); })) fcFilterPaint();
    again.forEach((k) => run.moved.add(k));
    if (again.length && ++run.round <= Math.min(FC_WASM_MAX_ROUNDS, run.moved.size)) fcRunWasmEval(wb, idx, run);
  }).catch((err) => {
    // Bezpieczny fallback: zachowujemy ostatnie cached values z pliku, nie zawieszamy apki
    if (err && err.message === "disposed") return;
    fcWasmNeedsReload = true;
    if (typeof log === "function") log(`Silnik formuł WASM (fallback na zapisane wartości): ${err && err.message ? err.message : err}`, "warning");
  }).then(() => { if (fcWasmInFlight === wrapped) fcWasmInFlight = null; });
  fcWasmInFlight = wrapped;
}

// ── przeliczenie ────────────────────────────────────────────────────────────
let fcPending = null; // Set "arkusz\u0000r\u0000c"
let fcRecalcing = false;
let fcUncachedOnly = false; // true = wyłącznie przeliczenie brakujących <v> po otwarciu pliku

// Wołane przy każdej zmianie wartości (updateSheetCell / formuła / Cofnij). Liczymy raz,
// po zakończeniu bieżącego zadania — wklejenie 500 komórek = jedno przeliczenie.
function swbFormulaTouched(sheet, r, c) {
  if (!FC || fcRecalcing) return;
  fcUncachedOnly = false;
  if (fcWasmWb === workbook) fcWasmPendingUpdates.set(`${sheet}\u0000${r}\u0000${c}`, { sheet, r, c });
  if (!fcPending) {
    fcPending = new Set();
    queueMicrotask(fcFlush);
    if (typeof cfRepaintAfterEdit === "function") queueMicrotask(cfRepaintAfterEdit); // kolory CF (po przeliczeniu)
  }
  fcPending.add(`${sheet}\u0000${r}\u0000${c}`);
}

// Przelicz same te formuły (i ich zależne) — np. po usunięciu arkusza odwołania w pliku są już „#REF!”,
// a w komórce została stara wartość (sheet-ops-ui.js). keys = ["arkusz\u0000A1", …]
let fcForce = null;
function swbFormulaRecalcCells(keys, opts = {}) {
  if (!FC || !keys || !keys.length) return;
  if (!opts.uncachedOnly) fcUncachedOnly = false;
  else if (!fcPending) fcUncachedOnly = true;
  fcForce = (fcForce || []).concat(keys);
  if (!fcPending) {
    fcPending = new Set();
    queueMicrotask(fcFlush);
    if (typeof cfRepaintAfterEdit === "function") queueMicrotask(cfRepaintAfterEdit);
  }
}

// Przelicz wszystkie formuły skoroszytu (otwarcie pliku z fullCalcOnLoad, przywrócona wersja robocza).
let fcForceAll = false;
let fcAllUnlessWasm = null; // klucze formuł bez wyniku: tylko one, gdyby pełne przeliczenie miało budzić Workera
function swbFormulaRecalcAll() {
  if (!FC || typeof workbook === "undefined" || !workbook) return;
  fcForceAll = true;
  fcUncachedOnly = false;
  if (!fcPending) {
    fcPending = new Set();
    queueMicrotask(fcFlush);
    if (typeof cfRepaintAfterEdit === "function") queueMicrotask(cfRepaintAfterEdit);
  }
}

// Komórki zmieniono poza zwykłą edycją (przywrócona wersja robocza) — indeks od zera i wszystko od nowa.
function swbFormulaReindex() {
  fcIndex = null;
  fcIndexBuild = null;
  fcWasmNeedsReload = true;
  swbFormulaRecalcAll();
}

// Formuła z pliku (bez „=”), której wynik rozlewa się na sąsiednie komórki (UNIKATOWE, FILTRUJ, SORTUJ…).
function swbFormulaIsSpill(f) {
  try { return !!FC && FC.isSpillFormula(FC.parse(String(f), { lang: "en" })); } catch { return false; }
}

// Czy wynikom zapisanym w pliku można wierzyć? fullCalcOnLoad="1" znaczy „przelicz przy otwarciu” — ustawia je
// każdy zapis tej aplikacji (także starsze wersje, które zostawiały stare sumy), a Excel zdejmuje po
// przeliczeniu. null = brak <calcPr> (pliki ze skryptów; starsze wersje aplikacji nic tam nie dopisywały):
// nie wiadomo, więc liczymy jak Excel, ale tylko naszym silnikiem — bez budzenia Workera przy otwarciu.
function fcFileWantsRecalc() {
  const cp = workbook.Workbook && workbook.Workbook.CalcPr;
  return cp ? /^(1|true)$/i.test(String(cp.fullCalcOnLoad)) : null;
}

// Pozycje listy z pliku są „własne” kotwicy (cudzy wpis w zakresie = #ROZLANIE!, nie nadpisanie). Od razu przy
// otwarciu, nie w indeksie budowanym w tle: wpis użytkownika sprzed końca budowy to już nie pozycja listy.
function fcOwnFileSpill(ws, ref, cell) {
  try {
    const g = XLSX.utils.decode_range(cell.F);
    const p = fcParseFile(cell.f, g.s.r, g.s.c);
    if (!p.ast || !(FC.isSpillFormula(p.ast) || p.wasm)) return; // stara tablica CSE zostaje z pliku
    for (let r = g.s.r; r <= g.e.r; r++) for (let c = g.s.c; c <= g.e.c; c++) {
      const x = ws[XLSX.utils.encode_cell({ r, c })];
      if (x && !x.f) x._spill = ref;
    }
  } catch { /* zły zakres */ }
}
// Po wczytaniu pliku, jak Excel przy otwarciu: gdy plik o to prosi — wszystkie formuły, inaczej tylko te
// bez zapisanego wyniku (czytnik daje im t:"z", v:0; testerzy AI 2026-12-11, docs/AUDYT-TESTERZY.md nr 3).
// Formuła bez wyniku w pliku, której aplikacja nie policzy: nie 0, tylko „(policzy Excel)”, a literówka — #NAZWA?.
function fcMarkUncomputed(/** @type {any} */ cell, /** @type {string} */ ref) {
  const at = XLSX.utils.decode_cell(ref);
  const p = fcParseFile(cell.f, at.r, at.c);
  if (!p.hasUnknown) return;
  if (!FC_CATCHES_ERRORS.test(cell.f) && fcMissingFns([...FC.unboundFunctionsOf(p.ast)].filter((n) => !FC.isEngineSupported(n)), cell.f).length) fcStore(cell, FC.ERR["#NAME?"]);
  else Object.assign(cell, { t: "s", v: "", w: t("formulaExcelWillCalc") });
}
let fcFileSpills = null; // { wb, list: [{ sheet, ref, F }] } — zakresy tablic zapisane w pliku
function swbFormulaRecalcUncached() {
  if (!FC || typeof workbook === "undefined" || !workbook) return 0;
  const keys = [];
  const list = [];
  let formulas = 0;
  for (const name of workbook.SheetNames || []) {
    const ws = workbook.Sheets[name];
    if (!ws) continue;
    for (const ref in ws) {
      if (ref.charCodeAt(0) === 33) continue;
      const cell = ws[ref];
      if (!cell || !cell.f) continue;
      formulas++;
      if (cell.F && cell.F.split(":")[0] === ref) {
        list.push({ sheet: name, ref, F: cell.F });
        fcOwnFileSpill(ws, ref, cell);
      }
      if (cell.t === "z" || cell.v == null) {
        fcMarkUncomputed(cell, ref);
        keys.push(`${name}\u0000${ref}`);
      }
    }
  }
  fcFileSpills = { wb: workbook, list };
  const wants = fcFileWantsRecalc();
  if (formulas && wants !== false) {
    swbFormulaRecalcAll();
    if (wants === null) fcAllUnlessWasm = keys;
    return formulas;
  }
  if (keys.length) swbFormulaRecalcCells(keys, { uncachedOnly: true });
  return keys.length;
}

// ── wyniki do pliku ─────────────────────────────────────────────────────────
// Wynik komórki w postaci dla zapisu: { t, v } albo { t: "e", err }. v: null = bez <v> (#ROZLANIE! itp.
// nie da się zapisać; aplikacja i Excel policzą je przy otwarciu).
function fcResultPayload(cell) {
  if (cell.t === "e") {
    const code = String(cell.v);
    return FC_OOXML_VALID_ERRORS.has(code) && code !== "#SPILL!" && code !== "#CALC!" ? { t: "e", err: code } : { t: "n", v: null };
  }
  if (cell.v instanceof Date) {
    return { t: "d", v: fcFileSerial(cell.v) };
  }
  if (cell.t === "b") return { t: "b", v: !!cell.v };
  if (typeof cell.v === "number") return { t: "n", v: Number.isFinite(cell.v) ? cell.v : null };
  return { t: "s", v: String(cell.v ?? "") };
}

// Edycje użytkownika + wyniki formuł policzonych w tej sesji — plik ma mieć to, co widać na ekranie.
// Wpis wyniku: { res: { t, v, err, ref? } } podmienia w pliku samo <v> (i zakres tablicy); kid: true = komórka
// rozlanego wyniku (bez <f>). `edits` zostaje bez zmian. Wołać po swbFormulaWhenIdle.
function swbFormulaSaveEdits(edits) { return swbFormulaForFile(() => fcSaveEdits(edits)); }
function fcSaveEdits(edits) {
  if (!FC || !workbook || !fcIndex || fcIndex.wb !== workbook) return edits;
  const out = { ...edits };
  const own = new Set(); // arkusze już skopiowane
  const put = (sheet, ref, p) => {
    if (!own.has(sheet)) { own.add(sheet); out[sheet] = { ...(out[sheet] || {}) }; }
    out[sheet][ref] = p;
  };
  const fileSpills = fcFileSpills && fcFileSpills.wb === workbook ? fcFileSpills.list : [];
  const inFile = new Set(fileSpills.map((x) => `${x.sheet}\u0000${x.ref}`));
  const eachKid = (F, ref, fn) => {
    const g = XLSX.utils.decode_range(F);
    for (let r = g.s.r; r <= g.e.r; r++) for (let c = g.s.c; c <= g.e.c; c++) {
      const k = XLSX.utils.encode_cell({ r, c });
      if (k !== ref) fn(k);
    }
  };
  fcIndex.entries.forEach((e, key) => {
    const ws = workbook.Sheets[e.sheet];
    const cell = ws && ws[e.ref];
    if (!cell || !cell.f || !cell._calc) return;
    const pe = edits[e.sheet] && edits[e.sheet][e.ref];
    const res = fcResultPayload(cell);
    if (pe && pe.f) {
      const p = { ...pe, t: res.t === "d" ? "n" : res.t, v: res.v };
      if (res.err) p.err = res.err; else delete p.err;
      put(e.sheet, e.ref, p);
    } else if (pe === undefined || (pe && !("t" in pe) && !pe.clear)) {
      // zakres tylko przy formule, która w pliku JEST tablicą — zwykłej nie zamieniamy po cichu w rozlewaną
      const arr = cell.F && inFile.has(key) && !(cell.t === "e" && cell.v === "#SPILL!");
      put(e.sheet, e.ref, { ...(pe || {}), res: arr ? { ...res, ref: cell.F } : res });
    } else return;
    if (!cell.F || !((pe && pe.f) || inFile.has(key))) return;
    eachKid(cell.F, e.ref, (k) => {
      const x = ws[k];
      if (!x || x.f || x._spill !== e.ref) return;
      const kp = edits[e.sheet] && edits[e.sheet][k];
      const keep = {};
      if (kp && kp.fmt) keep.fmt = kp.fmt;
      if (kp && "note" in kp) keep.note = kp.note;
      put(e.sheet, k, { ...keep, res: fcResultPayload(x), kid: true });
    });
  });
  // komórki dawnego wyniku z pliku, których lista już nie zajmuje (skróciła się albo formuła zniknęła)
  for (const x of fileSpills) {
    const ws = workbook.Sheets[x.sheet];
    const anchor = ws && ws[x.ref];
    if (!ws || (anchor && anchor.f && !anchor._calc)) continue;
    eachKid(x.F, x.ref, (k) => {
      const c = ws[k];
      const p = out[x.sheet] && out[x.sheet][k];
      if ((c && c.t !== "z") || p === null || (p && ("t" in p || p.clear))) return;
      put(x.sheet, k, p ? { ...p, clear: true } : null); // notatka albo format z tej sesji zostają
    });
  }
  return out;
}

// Kolejność liczenia: najpierw formuły, z których korzystają inne (w głąb po odwołaniach). Bez tego łańcuch
// dłuższy niż liczba przebiegów (saldo liczone od dołu, arkusz → arkusz → arkusz) kończył ze starym wynikiem.
// Komórki już odwiedzone „znikają” z kolumny (next = następna nieodwiedzona), więc długie zakresy są tanie.
function fcTopoOrder(keys, idx) {
  const sheets = new Map(); // arkusz → Map(kolumna → { rows, items, next })
  const nodes = [];
  for (const key of keys) {
    const e = idx.entries.get(key);
    if (!e) continue;
    let cols = sheets.get(e.sheet);
    if (!cols) sheets.set(e.sheet, cols = new Map());
    let col = cols.get(e.c);
    if (!col) cols.set(e.c, col = { rows: null, items: [], next: null });
    const n = { key, e, col, i: 0, d: 0 };
    col.items.push(n);
    nodes.push(n);
  }
  sheets.forEach((cols) => cols.forEach((col) => {
    col.items.sort((a, b) => a.e.r - b.e.r);
    col.items.forEach((n, i) => { n.i = i; });
    col.rows = col.items.map((n) => n.e.r);
    col.next = Int32Array.from({ length: col.rows.length + 1 }, (_, i) => i);
  }));
  const find = (col, i) => {
    const nx = col.next;
    while (nx[i] !== i) { nx[i] = nx[nx[i]]; i = nx[i]; }
    return i;
  };
  const free = (n) => n.col.next[n.i] === n.i;
  const inCol = (col, r1, r2) => {
    let lo = 0, hi = col.rows.length;
    while (lo < hi) { const m = (lo + hi) >> 1; if (col.rows[m] < r1) lo = m + 1; else hi = m; }
    const i = find(col, lo);
    return i < col.rows.length && col.rows[i] <= r2 ? col.items[i] : null;
  };
  // rozlane wyniki: kto czyta komórkę listy, czeka na jej kotwicę
  const spills = [];
  if (idx.spills && idx.spills.size) nodes.forEach((n) => {
    const cell = idx.spills.has(n.key) && workbook.Sheets[n.e.sheet][n.e.ref];
    if (cell && cell.F) { try { const g = XLSX.utils.decode_range(cell.F); spills.push({ n, g }); } catch { /* zły zakres */ } }
  });
  const nextDep = (n) => {
    for (; n.d < n.e.deps.length; n.d++) {
      const d = n.e.deps[n.d];
      const cols = sheets.get(d.sheet);
      if (cols) {
        if (d.c1 === d.c2) {
          const col = cols.get(d.c1);
          const hit = col && inCol(col, d.r1, d.r2);
          if (hit) return hit;
        } else {
          for (const [c, col] of cols) {
            const hit = c >= d.c1 && c <= d.c2 ? inCol(col, d.r1, d.r2) : null;
            if (hit) return hit;
          }
        }
      }
      for (const s of spills) {
        if (free(s.n) && s.n.e.sheet === d.sheet && s.g.s.r <= d.r2 && s.g.e.r >= d.r1 && s.g.s.c <= d.c2 && s.g.e.c >= d.c1) return s.n;
      }
    }
    return null;
  };
  const order = [];
  const stack = [];
  const visit = (n) => { n.col.next[n.i] = n.i + 1; stack.push(n); };
  for (const start of nodes) {
    if (!free(start)) continue;
    visit(start);
    while (stack.length) {
      const dep = nextDep(stack[stack.length - 1]);
      if (dep) visit(dep);
      else order.push(/** @type {any} */ (stack.pop()).key);
    }
  }
  return order;
}

// Liczy podane formuły po kolei (order z fcTopoOrder) i wpisuje wyniki do komórek.
// Wyniki idą do pliku, więc liczą się bez filtra; z filtrem tylko na wyraźną prośbę (screen, fcFilterApply).
function fcEvalOrder(order, idx, { screen = false } = {}) {
  const was = fcFilterOff;
  fcFilterOff = !screen;
  const d1904 = fcIs1904();
  let renderNeeded = false;
  let rebuildNeeded = false; // rozlanie weszło w wiersze, których tabela nie rysuje
  let changedCount = 0;
  const spillTouched = []; // komórki rozlanego wyniku — ich zależne liczymy w następnym przebiegu
  fcRecalcing = true;
  // wspólna pamięć zakresów dla wszystkich formuł tego przeliczenia (zrzut Mateusza
  // 2026-10-25: Enter/Wklej w arkuszu z ~300 LICZ.JEŻELI po całych kolumnach = 2 s blokady,
  // bo każda formuła budowała od nowa ten sam zakres komórka po komórce)
  fcContext(currentSheetName, 0, 0);
  const matrixCache = FC.makeMatrixCache ? FC.makeMatrixCache() : null;
  fcBaseCtx.matrixCache = matrixCache;
  try {
    // kolejność jest topologiczna, więc zwykle wystarcza jeden przebieg; następne tylko dla formuł, których
    // zależności nie znamy do końca (ADR.POŚR, PRZESUNIĘCIE, nazwy z formułą) albo które się rozlewają
    const passes = order.some((key) => { const e = idx.entries.get(key); return e && (e.inexact || e.spill); }) ? 3 : 1;
    for (let pass = 0; pass < passes; pass++) {
      let changedThisPass = false;
      for (const key of order) {
        const e = idx.entries.get(key);
        if (!e || !e.ok || !e.ast) continue;
        const cell = workbook.Sheets[e.sheet] && workbook.Sheets[e.sheet][e.ref];
        if (!cell || !cell.f) continue;
        if (e.unresolved && fcHasSavedResult(cell, e)) continue; // nie umiemy policzyć — zapisany wynik zostaje
        let v;
        if ((e.spill || (e.ast && FC.isSpillFormula(e.ast))) && cell.F) {
          let m;
          try { m = FC.evaluateArray(e.ast, fcContext(e.sheet, e.r, e.c)); } catch { continue; }
          if (m === FC.UNSUPPORTED) continue;
          const res = fcSpill(e.sheet, e.r, e.c, cell, m);
          res.changed.forEach(([rr, cc]) => {
            if (matrixCache) matrixCache.invalidate(e.sheet, rr, cc);
            changedCount++;
            changedThisPass = true;
            spillTouched.push([e.sheet, rr, cc]);
            if (fcRefreshRow(e.sheet, rr, cc)) renderNeeded = true;
            else if (e.sheet === currentSheetName) rebuildNeeded = true;
          });
          if (res.anchorChanged) {
            if (matrixCache) matrixCache.invalidate(e.sheet, e.r, e.c);
            changedThisPass = true;
            changedCount++;
            if (fcRefreshRow(e.sheet, e.r, e.c)) renderNeeded = true;
          } else if (res.changed.length) {
            // formuły z operatorem A1# zależą od kotwicy — przelicz także gdy zmienił się tylko ogon rozlania
            spillTouched.push([e.sheet, e.r, e.c]);
          }
          continue;
        }
        try { v = FC.evaluate(e.ast, fcContext(e.sheet, e.r, e.c)); } catch { continue; }
        if (v === FC.UNSUPPORTED) continue;
        // system dat 1904: silnik liczy od 1900, więc goła liczba-data różni się o 1462 dni — zostaje ta z pliku
        if (d1904 && cell.t === "n" && Math.abs(v - cell.v) === 1462) continue;
        if (fcStore(cell, v)) {
          if (matrixCache) matrixCache.invalidate(e.sheet, e.r, e.c);
          changedThisPass = true;
          changedCount++;
          if (fcRefreshRow(e.sheet, e.r, e.c)) renderNeeded = true;
        }
      }
      if (!changedThisPass) break;
    }
  } finally {
    fcRecalcing = false;
    fcFilterOff = was;
    if (fcBaseCtx) fcBaseCtx.matrixCache = null; // poza przeliczeniem komórki zmienia edycja — bez pamięci
  }
  return { changedCount, renderNeeded, rebuildNeeded, spillTouched };
}

function fcFlush() {
  const pending = fcPending;
  fcPending = null;
  let force = fcForce;
  fcForce = null;
  let uncachedOnly = fcUncachedOnly;
  fcUncachedOnly = false;
  let all = fcForceAll;
  fcForceAll = false;
  const unlessWasm = fcAllUnlessWasm;
  fcAllUnlessWasm = null;
  if (!pending || (!pending.size && !(force && force.length) && !all) || !workbook) return;
  if (fcWasmWb && fcWasmWb !== workbook && fcBackend) {
    fcBackend.dispose();
    fcWasmWb = null;
  }
  const idx = fcEnsureIndex();
  if (!idx || !idx.entries.size) {
    if (fcBackend && fcBackend.isActive()) { fcBackend.dispose(); fcWasmWb = null; }
    return;
  }
  // Wariant 1B: gdy choć jedna formuła skoroszytu używa funkcji IronCalc spoza naszego JS,
  // cały skoroszyt przelicza leniwy Web Worker WASM (zero mieszania dwóch grafów).
  // Wyjątek przy otwarciu pliku (swbFormulaRecalcUncached): jeśli SAME brakujące formuły
  // (i ich zależne) korzystają wyłącznie z funkcji JS, liczymy je w JS bez budowania snapshotu
  // 7 arkuszy i bez spawnowania Workera WASM (regresja v1.16.06: zbędny re-render podczas scrolla).
  const needsWasmWorkbook = !!(fcBackend && fcWorkbookNeedsWasm(idx));
  if (all && unlessWasm && needsWasmWorkbook && !pending.size) {
    all = false;
    force = unlessWasm;
    uncachedOnly = true;
  }
  if (needsWasmWorkbook && !uncachedOnly) {
    fcRunWasmEval(workbook, idx);
    return;
  }
  let exitedWasm = false;
  if (!needsWasmWorkbook && fcBackend && fcBackend.isActive()) {
    fcBackend.dispose();
    fcWasmWb = null;
    fcWasmLoadedCols = null;
    fcWasmLoadedSheets = null;
    fcWasmHiddenRowsBySheet.clear();
    fcWasmPendingUpdates.clear();
    exitedWasm = true;
  }
  if (exitedWasm && typeof renderActiveTable === "function") {
    queueMicrotask(() => renderActiveTable());
  }
  const t0 = performance.now();
  // zbiór formuł do przeliczenia (BFS po zależnościach)
  let order = [];
  const seen = new Set();
  const queue = [];
  if (all) idx.entries.forEach((e, key) => { order.push(key); });
  else pending.forEach((k) => {
    const [sheet, r, c] = k.split("\u0000");
    if (exitedWasm) {
      const ref = XLSX.utils.encode_cell({ r: +r, c: +c });
      const selfKey = `${sheet}\u0000${ref}`;
      const selfCell = workbook.Sheets[sheet] && workbook.Sheets[sheet][ref];
      if (selfCell && selfCell.f && selfCell.w === "" && idx.entries.has(selfKey) && !seen.has(selfKey)) {
        seen.add(selfKey);
        queue.push(selfKey);
      }
    }
    fcDependents(sheet, +r, +c).forEach((key) => { if (!seen.has(key)) { seen.add(key); queue.push(key); } });
    // zmiana w obszarze rozlania (wpis w środku listy, usunięta przeszkoda) — kotwica liczy się od nowa
    if (idx.spills) idx.spills.forEach((key) => {
      if (seen.has(key)) return;
      const e = idx.entries.get(key);
      const cell = e && e.sheet === sheet && workbook.Sheets[sheet] && workbook.Sheets[sheet][e.ref];
      const span = cell && (cell._spillWant || cell.F);
      if (!span) return;
      try {
        const g = XLSX.utils.decode_range(span);
        if (+r >= g.s.r && +r <= g.e.r && +c >= g.s.c && +c <= g.e.c && !(+r === e.r && +c === e.c)) { seen.add(key); queue.push(key); }
      } catch { /* zły zakres */ }
    });
  });
  if (!all) (force || []).forEach((key) => { if (!seen.has(key) && idx.entries.has(key)) { seen.add(key); queue.push(key); } });
  while (queue.length) {
    const key = queue.shift();
    order.push(key);
    const e = idx.entries.get(key);
    if (!e) continue;
    fcDependents(e.sheet, e.r, e.c).forEach((k2) => { if (!seen.has(k2)) { seen.add(k2); queue.push(k2); } });
    if (order.length > 200000) break; // bezpiecznik
  }
  if (!order.length) { if (fcFilterRefresh()) fcFilterPaint(); return; }
  if (needsWasmWorkbook && uncachedOnly) {
    const orderNeedsWasm = order.some((key) => {
      const e = idx.entries.get(key);
      return !!(e && e.wasm);
    });
    if (orderNeedsWasm) {
      fcRunWasmEval(workbook, idx);
      return;
    }
  }
  // Najpierw wyniki do pliku (bez filtra), potem to samo na ekran, z filtrem.
  // Zmiana, od której nie zależy nic liczonego z filtrem, zostawia jego wyniki w spokoju.
  const live = fcFilterKeys(idx);
  const touches = live.size ? order.some((key) => fcFilter.reach.has(key) || fcFilter.base.has(key) || /** @type {any} */ (idx.entries.get(key) || {}).inexact) : fcFilter.base.size > 0;
  let done = { changedCount: 0, renderNeeded: false, rebuildNeeded: false, spillTouched: [] };
  const run = () => { done = fcEvalOrder(fcTopoOrder(order, idx), idx); };
  let filtered = false;
  if (touches) filtered = fcWithoutFilter(idx, run); else run();
  const { changedCount, rebuildNeeded, spillTouched } = done;
  const renderNeeded = done.renderNeeded || filtered;
  // formuły czytające komórki rozlanego wyniku (np. LICZ.JEŻELI po liście R4:R38) — kolejny przebieg
  spillTouched.forEach(([sh, rr, cc]) => swbFormulaTouched(sh, rr, cc));
  if (changedCount || filtered) {
    bumpSheetDataStamp();
    if (rebuildNeeded && typeof rebuildCurrentSheetData === "function") {
      rebuildCurrentSheetData(); // nowe/zniknięte wiersze z rozlania — dane od nowa (filtry i sort zostają)
      if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true });
    } else if (renderNeeded) {
      renderActiveTable();
      if (typeof scheduleViewRefresh === "function") scheduleViewRefresh({ analyses: true });
    }
    if (typeof log === "function") log(`Przeliczono ${changedCount} formuł (${Math.round(performance.now() - t0)} ms)`, "info");
  }
}

// ── wpisanie formuły ────────────────────────────────────────────────────────
// text: to, co wpisał użytkownik (z „=”), w jego języku. Zwraca "ok" | "error" | "skip".
function swbFormulaCommit(row, col, text, opts = {}) {
  if (!row || row.isLongViewRow || !Number.isFinite(row.rowIndex0)) return "skip";
  const res = swbFormulaCommitAt(row.rowIndex0, col, text, opts);
  if (res === "ok" && Array.isArray(row.display) && fcLastUnknown) row.display[col] = t("formulaExcelWillCalc");
  return res;
}

// To samo bez obiektu wiersza — np. suma pod danymi, w wierszu, którego tabela jeszcze nie ma.
let fcLastUnknown = false;

// Nazwy z listy, których Excel nie ma (literówki). Nie zgadujemy przy pliku z makrami, nazwach zdefiniowanych
// (LAMBDA) i funkcjach dodatków, których wynik już jest w pliku — te zostają „policzy Excel”.
// text: formuła; nazwa z przedrostkiem _xlfn. / _xll. to nowsza funkcja albo dodatek, nie literówka.
const FC_CATCHES_ERRORS = /\b(IFERROR|IFNA|ISERROR|ISERR|ISNA|ERROR\.TYPE)\(/i; // wynik zależy od Excela, nie zawsze #NAZWA?
function fcMissingFns(names, text) {
  const up = String(text).toUpperCase();
  const bad = names.filter((n) => FC.isLikelyTypo(n) && !n.startsWith("_XL") && !up.includes(`_XLFN.${n}(`) && !up.includes(`_XLWS.${n}(`));
  if (!bad.length || /\.xlsm$/i.test(currentFileName || "")) return [];
  const defined = new Set(((workbook.Workbook && workbook.Workbook.Names) || []).map((/** @type {any} */ x) => String(x.Name).toUpperCase()));
  const inFile = (/** @type {string} */ n) => workbook.SheetNames.some((/** @type {string} */ sn) => {
    const ws = workbook.Sheets[sn];
    const own = pendingEdits[sn] || {};
    return Object.keys(ws || {}).some((ref) => ws[ref] && ws[ref].f && !/^[ez]$/.test(ws[ref].t) && ws[ref].v !== "" && !(own[ref] && own[ref].f) && String(ws[ref].f).toUpperCase().includes(`${n}(`));
  });
  return bad.filter((n) => !defined.has(n) && !inFile(n));
}

function swbFormulaCommitAt(rowIndex0, col, text, { silent = false } = {}) {
  fcLastUnknown = false;
  if (!FC || !workbook || !currentSheetName) return "skip";
  if (!Number.isFinite(rowIndex0)) return "skip";
  if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(col)) return "skip";
  const lang = typeof currentLang === "string" ? currentLang : "pl";
  let ast;
  try {
    ast = FC.parse(text, { lang });
  } catch (e) {
    if (!silent) toast(t("formulaSyntax", { msg: e.message }), "warning");
    return "error";
  }
  const fileF = FC.serialize(ast, { file: true });
  const r = rowIndex0;
  const c = currentStartCol + col;
  const ref = XLSX.utils.encode_cell({ r, c });
  // odwołanie do samej siebie (bez pośrednika) — Excel: odwołanie cykliczne
  const selfRef = FC.refsOf(ast).some((d) => !d.table && !d.name && (d.sheet == null || fcSheetFor(d.sheet) === currentSheetName)
    && r >= Math.min(d.r1, d.r2) && r <= Math.max(d.r1, d.r2) && c >= Math.min(d.c1, d.c2) && c <= Math.max(d.c1, d.c2));
  if (selfRef) {
    if (!silent) toast(t("formulaCircular", { ref }), "warning");
    return "error";
  }
  const fns = [...(FC.unboundFunctionsOf ? FC.unboundFunctionsOf(ast) : FC.functionsOf(ast))];
  const isEng = FC.isEngineSupported || FC.isKnownFunction;
  const unknownJs = fns.filter((n) => !FC.isSupported(n));
  const trulyUnknown = unknownJs.filter((n) => !isEng(n));
  const missing = fcMissingFns(trulyUnknown, text);
  if (missing.length && !silent) {
    toast(t("formulaNoSuchFn", { fns: missing.join(", ") }), "warning");
    return "error";
  }
  // Sprawdź ile formuł WASM ZOSTAJE w skoroszycie PO nadpisaniu tej komórki —
  // zastąpienie jedynej formuły IronCalc zwykłą formułą JS musi od razu policzyć się w JS!
  const prevEntry = fcIndex && fcIndex.wb === workbook ? fcIndex.entries.get(`${currentSheetName}\u0000${ref}`) : null;
  const remainingWasm = fcIndex && fcIndex.wb === workbook
    ? Math.max(0, (fcIndex.wasmCount || 0) - (prevEntry && prevEntry.wasm ? 1 : 0))
    : 0;
  const useWasm = !!(fcBackend && trulyUnknown.length === 0 && (unknownJs.length > 0 || remainingWasm > 0));

  if (useWasm) {
    fcWasmAutoDate.add(`${currentSheetName}\u0000${ref}`);
    updateSheetFormulaCell(r, col, fileF, null, { pendingAsync: true });
    fcRefreshRow(currentSheetName, r, c);
    fcLastUnknown = false;
    return "ok";
  }

  const unknown = trulyUnknown.length ? trulyUnknown : unknownJs;
  let value = null;
  if (!unknown.length) {
    try { value = swbFormulaForFile(() => FC.evaluate(ast, fcContext(currentSheetName, r, c))); } catch { value = null; }
    if (value === FC.UNSUPPORTED) value = null;
  } else if (missing.length && !FC_CATCHES_ERRORS.test(fileF)) value = FC.ERR["#NAME?"]; // wklejona / wypełniona z literówką: jak w Excelu #NAZWA?
  updateSheetFormulaCell(r, col, fileF, value);
  // Excel przy formacie Ogólnym sam daje formatu daty wynikom DZIŚ(), DATA()…
  const cell = workbook.Sheets[currentSheetName][ref];
  fcAutoDate(currentSheetName, ref, cell, ast, value);
  fcRefreshRow(currentSheetName, r, c);
  // formuła rozlewana (UNIKATOWE, FILTRUJ, SORTUJ…): kotwica + wynik w sąsiednich komórkach od razu
  if (!unknown.length && FC.isSpillFormula(ast)) {
    const ws = workbook.Sheets[currentSheetName];
    const anchor = ws[ref];
    const prevF = anchor.F;
    if (!prevF || prevF.split(":")[0] !== ref) anchor.F = `${ref}:${ref}`;
    swbFormulaCellChanged(currentSheetName, ref); // indeks: kotwica rozlania (e.spill)
    let m = null;
    try { m = swbFormulaForFile(() => FC.evaluateArray(ast, fcContext(currentSheetName, r, c))); } catch { m = null; }
    if (m && m !== FC.UNSUPPORTED) {
      // komórki starego i nowego wyniku do tego samego kroku Cofnij co formuła
      if (typeof undoCaptureCell === "function") {
        const spans = [{ s: { r, c }, e: { r: r + m.length - 1, c: c + m[0].length - 1 } }];
        try { if (prevF) spans.push(XLSX.utils.decode_range(prevF)); } catch { /* zły zakres */ }
        spans.forEach((g) => { for (let rr = g.s.r; rr <= g.e.r; rr++) for (let cc = g.s.c; cc <= g.e.c; cc++) if (rr !== r || cc !== c) undoCaptureCell(rr, cc - currentStartCol); });
      }
      const res = fcSpill(currentSheetName, r, c, anchor, m);
      let rebuild = false;
      res.changed.forEach(([rr, cc]) => {
        if (!fcRefreshRow(currentSheetName, rr, cc)) rebuild = true;
        swbFormulaTouched(currentSheetName, rr, cc); // formuły czytające rozlany wynik
      });
      fcRefreshRow(currentSheetName, r, c);
      bumpSheetDataStamp();
      // nowe wiersze z wynikiem (pod danymi) — dane od nowa; inaczej wystarczy narysować tabelę
      queueMicrotask(() => { if (rebuild && typeof rebuildCurrentSheetData === "function") rebuildCurrentSheetData(); else renderActiveTable(); });
    }
  }
  fcLastUnknown = unknown.length > 0 && !missing.length;
  if (unknown.length && !silent) toast(t("formulaUnknownFn", { fns: unknown.map((n) => FC.PL_NAMES[n] && lang === "pl" ? FC.PL_NAMES[n] : n).join(", ") }), "info");
  return "ok";
}

// Formuła z komórki do edycji (z „=”, w języku aplikacji). null = komórka bez formuły.
function swbFormulaText(sheet, ref) {
  const cell = workbook && workbook.Sheets[sheet] && workbook.Sheets[sheet][ref];
  if (!cell || !cell.f) return null;
  const lang = typeof currentLang === "string" ? currentLang : "pl";
  return "=" + (FC ? FC.localize(cell.f, lang) : cell.f);
}

// Formuła przesunięta o (dr, dc) — wypełnianie w dół/w prawo. Tekst w języku aplikacji.
function swbFormulaShifted(sheet, ref, dr, dc) {
  const cell = workbook && workbook.Sheets[sheet] && workbook.Sheets[sheet][ref];
  return cell && cell.f ? swbFormulaShiftText(cell.f, dr, dc) : null;
}
// To samo dla treści formuły z pliku (własny schowek, table.js). ownSheet: odwołania bez arkusza dostają
// tę nazwę — formuła wycięta w jednym arkuszu i wklejona w innym dalej czyta stare miejsce (jak Excel).
function swbFormulaShiftText(f, dr, dc, ownSheet = null) {
  if (!FC) return null;
  try {
    const lang = typeof currentLang === "string" ? currentLang : "pl";
    let ast = FC.shift(FC.parse(f, { lang: "en" }), dr, dc);
    if (ownSheet) ast = JSON.parse(JSON.stringify(ast), (k, n) => (n && (n.t === "ref" || n.t === "range") && n.sheet == null ? { ...n, sheet: ownSheet } : n));
    return "=" + FC.serialize(ast, { lang });
  } catch { return null; }
}

// ── Autosumowanie (Σ) ───────────────────────────────────────────────────────
// Jak w Excelu: na pustej komórce szuka ciągłego bloku liczb NAD nią (w arkuszu, nie
// w widoku po filtrze), a gdy go nie ma — po lewej. Zwraca tekst formuły do edytora
// (użytkownik zatwierdza Enterem) albo null.
function swbAutoSumFormula(fnName, rowIndex0, absCol) {
  if (!workbook || !currentSheetName) return null;
  const ws = workbook.Sheets[currentSheetName];
  const isNum = (r, c) => { const v = fcCellValue(ws[XLSX.utils.encode_cell({ r, c })]); return typeof v === "number"; };
  const lang = typeof currentLang === "string" ? currentLang : "pl";
  const name = lang === "pl" ? (FC.PL_NAMES[fnName] || fnName) : fnName;
  let r = rowIndex0 - 1;
  while (r >= 0 && !isNum(r, absCol) && r >= rowIndex0 - 1) r--; // jedna pusta przerwa tuż nad — nie
  r = rowIndex0 - 1;
  if (r >= 0 && isNum(r, absCol)) {
    let top = r;
    while (top - 1 >= 0 && isNum(top - 1, absCol)) top--;
    const a = XLSX.utils.encode_cell({ r: top, c: absCol });
    const b = XLSX.utils.encode_cell({ r, c: absCol });
    return `=${name}(${a}:${b})`;
  }
  let c = absCol - 1;
  if (c >= 0 && isNum(rowIndex0, c)) {
    let left = c;
    while (left - 1 >= 0 && isNum(rowIndex0, left - 1)) left--;
    const a = XLSX.utils.encode_cell({ r: rowIndex0, c: left });
    const b = XLSX.utils.encode_cell({ r: rowIndex0, c });
    return `=${name}(${a}:${b})`;
  }
  return `=${name}()`;
}

// ── Wiersze podsumowań (pasek sum pod tabelą, grupowanie) ─────────────────────
// Podsumowanie = formuła, która zbiera SWOJĄ kolumnę z innych wierszy (=SUMA(C2:C9) pod kwotami, SUMY.CZĘŚCIOWE,
// SUMA.JEŻELI…, także w ZAOKR albo JEŻELI.BŁĄD) albo liczy wyłącznie z takich komórek w swoim wierszu lub kolumnie
// (=SUMA(C10:D10) w wierszu „Razem”, =C10*23%). Zasada: tylko gdy pewne. Doliczone podsumowanie widać, a po cichu
// zgubionych danych nie, więc suma narastająca (=SUMA(C$2:C5)+B6) i wszystko niejasne to zwykłe dane.
const SWB_TOTAL_WRAP = new Set(["ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "ABS", "MROUND", "IFERROR", "IFNA"]);
const SWB_TOTAL_PLAIN = new Set(["SUM", "AVERAGE", "AVERAGEA", "COUNT", "COUNTA", "MIN", "MAX", "MEDIAN", "PRODUCT"]);
const SWB_TOTAL_COND = new Set(["SUBTOTAL", "AGGREGATE", "SUMIF", "SUMIFS", "AVERAGEIF", "AVERAGEIFS", "COUNTIF", "COUNTIFS", "MINIFS", "MAXIFS", "SUMPRODUCT"]);
const SWB_TOTAL_ANY_RE = /(?:SUM|AVERAGE|COUNT|MIN|MAX|MEDIAN|PRODUCT|SUBTOTAL|AGGREGATE)[A-Z]*\(/i;
const SWB_REF_RE = /(^|[^A-Za-z0-9_.$\\])\$?([A-Za-z]{1,3})\$?(\d{1,7})(?![A-Za-z0-9_.(])/g;
const fcIsNum = (/** @type {any} */ s) => !!s && (typeof s.v === "number" || s.v instanceof Date) && s.t !== "e";

let fcTotalMemo = { ws: null, stamp: -1, map: new Map() };
function swbIsTotalCell(sheetName, r, c, depth = 0) {
  const ws = workbook && workbook.Sheets[sheetName];
  const cell = ws && ws[XLSX.utils.encode_cell({ r, c })];
  if (!cell || !cell.f || !FC || depth > 4) return false;
  if (fcTotalMemo.ws !== ws || fcTotalMemo.stamp !== sheetDataStamp) fcTotalMemo = { ws, stamp: sheetDataStamp, map: new Map() };
  const key = r * 16384 + c;
  let res = fcTotalMemo.map.get(key);
  if (res === undefined) {
    res = fcMaybeTotal(ws, String(cell.f), r) && fcTotalNode(fcParseFile(cell.f, r, c).ast, sheetName, r, c, depth);
    if (res || depth === 0) fcTotalMemo.map.set(key, res); // „nie” z głębi może znaczyć tylko koniec limitu
  }
  return res;
}
// Tanie „na pewno nie” po samym tekście (60 tys. wierszy =C2*0,23): bez funkcji zbierającej, albo gdy sięga tylko
// do swojego wiersza, jedna wpisana liczba w źródłach rozstrzyga.
function fcMaybeTotal(ws, f, r) {
  if (/[!["'{#]/.test(f)) return true;
  const agg = SWB_TOTAL_ANY_RE.test(f);
  let typed = false;
  let ownRow = true;
  SWB_REF_RE.lastIndex = 0;
  for (let m = SWB_REF_RE.exec(f); m; m = SWB_REF_RE.exec(f)) {
    if (Number(m[3]) !== r + 1) ownRow = false;
    const s = ws[m[2].toUpperCase() + m[3]];
    if (fcIsNum(s) && !s.f) typed = true;
    if (typed && !agg) return false;
  }
  return !(typed && ownRow);
}
function fcTotalNode(n, sheet, r, c, depth) {
  if (!n) return false;
  const go = (x) => fcTotalNode(x, sheet, r, c, depth);
  if (n.t === "paren" || n.t === "un" || n.t === "pct") return go(n.a);
  if (n.t === "ref") return (n.sheet == null || fcSheetFor(n.sheet) === sheet) && (n.r === r || n.c === c) && swbIsTotalCell(sheet, n.r, n.c, depth + 1);
  if (n.t === "bin") {
    const num = (x) => x.t === "num" || (x.t === "pct" && x.a.t === "num");
    if ((n.op === "*" || n.op === "/") && (num(n.a) || num(n.b))) return go(num(n.a) ? n.b : n.a);
    return "+-*/".includes(n.op) && go(n.a) && go(n.b);
  }
  if (n.t !== "call") return false;
  if (SWB_TOTAL_WRAP.has(n.name)) return go(n.args[0]);
  const plain = SWB_TOTAL_PLAIN.has(n.name);
  if (!plain && !SWB_TOTAL_COND.has(n.name)) return false;
  const ws = workbook.Sheets[sheet];
  const deps = fcDepsOf(n, sheet, r, c);
  const own = fcOwnColumnDeps(deps, sheet, r, c);
  // liczby spoza podsumowań w podanym zakresie: → null, gdy zakres za duży, żeby to stwierdzić
  const others = (d, r1, r2) => {
    if ((r2 - r1 + 1) * (d.c2 - d.c1 + 1) > 50) return null;
    let nums = 0;
    for (let y = r1; y <= r2; y++) for (let x = d.c1; x <= d.c2; x++) {
      if ((y === r && x === c) || !fcIsNum(ws[XLSX.utils.encode_cell({ r: y, c: x })])) continue;
      if (!swbIsTotalCell(sheet, y, x, depth + 1)) return null;
      nums++;
    }
    return nums;
  };
  if (own.length) {
    // =SUMA(C2;B3) w kolumnie salda dokłada liczbę ze swojego wiersza — to dane (w …JEŻELI swój wiersz to kryterium)
    if (plain && deps.some((d) => d.sheet === sheet && d.r1 <= r && d.r2 >= r && others(d, r, r) == null)) return false;
    if (plain && own.reduce((k, d) => k + d.r2 - d.r1 + 1, 0) < 2) return false;
    // ta sama formuła w wierszu obok, ale z innym zakresem = kolumna narastająca, a nie podsumowanie
    const at = (y) => (y >= 0 && ws[XLSX.utils.encode_cell({ r: y, c })]) || {};
    const span = (y) => JSON.stringify(fcOwnColumnDeps(fcDepsOf(fcParseFile(at(y).f, y, c).ast, sheet, y, c), sheet, y, c).map((d) => [d.r1, d.r2]));
    const shape = fcShapeOf(at(r).f, r, c);
    return ![r - 1, r + 1].some((y) => {
      const near = at(y).f && shape && fcShapeOf(at(y).f, y, c);
      return !!near && near.key === shape.key && span(y) !== span(r);
    });
  }
  if (!plain || !deps.length) return false;
  let nums = 0;
  for (const d of deps) {
    const k = d.sheet === sheet && ((d.r1 === r && d.r2 === r) || (d.c1 === c && d.c2 === c)) ? others(d, d.r1, d.r2) : null;
    if (k == null) return false;
    nums += k;
  }
  return nums > 0;
}
const fcOwnColumnDeps = (deps, sheet, r, c) => deps.filter((d) => d.sheet === sheet && d.c1 <= c && d.c2 >= c && (d.r1 !== r || d.r2 !== r));

// Podsumowania bieżącego arkusza naraz (klucz: wiersz * 16384 + kolumna), liczone raz na zmianę danych — profile
// kolumn pytają o każdą liczbę przy każdym filtrze. Podsumowanie zaczyna się od funkcji zbierającej, więc zwykłe
// formuły (60 tys. =C2*0,23) sprawdzamy tylko w wierszach i kolumnach, w których już jakieś znaleziono.
let fcTotalSet = { ws: null, stamp: -1, rows: null, n: -1, set: new Set() };
function swbTotalCells() {
  const ws = workbook && workbook.Sheets[currentSheetName];
  if (!ws) return new Set();
  const m = fcTotalSet;
  if (m.ws === ws && m.stamp === sheetDataStamp && m.rows === baseRows && m.n === baseRows.length) return m.set;
  const set = new Set();
  const inRow = new Set();
  const inCol = new Set();
  const rest = [];
  const ask = (/** @type {number} */ r, /** @type {number} */ c) => {
    if (!swbIsTotalCell(currentSheetName, r, c)) return;
    set.add(r * 16384 + c);
    inRow.add(r);
    inCol.add(c);
  };
  const see = (/** @type {string} */ f, /** @type {number} */ r, /** @type {number} */ c) => {
    if (SWB_TOTAL_ANY_RE.test(f)) ask(r, c);
    else rest.push(r, c);
  };
  if (fcIndex && fcIndex.wb === workbook) { // indeks formuł (jest od pierwszej edycji) — bez przeglądania wszystkich komórek
    fcIndex.entries.forEach((/** @type {any} */ e) => {
      if (e.sheet === currentSheetName && ws[e.ref] && ws[e.ref].f) see(ws[e.ref].f, e.r, e.c);
    });
  } else {
    const letters = Array.from({ length: swbRealHeaderCount() }, (_, i) => XLSX.utils.encode_col(currentStartCol + i));
    baseRows.forEach((row) => letters.forEach((col, i) => {
      if (typeof row.values[i] !== "number" && !(row.values[i] instanceof Date)) return;
      const cell = ws[col + (row.rowIndex0 + 1)];
      if (cell && cell.f) see(cell.f, row.rowIndex0, currentStartCol + i);
    }));
  }
  if (set.size) for (let k = 0; k < rest.length; k += 2) if (inRow.has(rest[k]) || inCol.has(rest[k + 1])) ask(rest[k], rest[k + 1]);
  fcTotalSet = { ws, stamp: sheetDataStamp, rows: baseRows, n: baseRows.length, set };
  return set;
}

// Cały wiersz: same podsumowania. Wpisana liczba albo data, albo formuła, która podsumowaniem nie jest, znaczy, że to
// wiersz z danymi. Kolumn wyliczanych (nie ma ich w arkuszu) i dat z formuł (DZIŚ) nie pytamy.
function swbIsTotalRow(row, startCol = currentStartCol) {
  if (!row || !Array.isArray(row.values) || !Number.isFinite(row.rowIndex0)) return false;
  const ws = workbook && workbook.Sheets[currentSheetName];
  let totals = 0;
  for (let i = 0; i < row.values.length; i++) {
    const v = row.values[i];
    if (typeof v !== "number" && !(v instanceof Date)) continue;
    const cell = ws && ws[XLSX.utils.encode_cell({ r: row.rowIndex0, c: startCol + i })];
    if (!cell) continue;
    if (!cell.f) return false;
    if (swbIsTotalCell(currentSheetName, row.rowIndex0, startCol + i)) totals++;
    else if (typeof v === "number") return false;
  }
  return totals > 0;
}

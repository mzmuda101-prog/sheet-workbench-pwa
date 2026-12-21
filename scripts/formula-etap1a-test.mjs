// formula-etap1a-test.mjs — testy Etapu 1a hybrydowego silnika formuł (Wariant 1B).
//
// Pokrywa:
// 1. 3 naprawy parsera/serializera/ewaluatora (wywołanie postfiksowe expr(args),
//    operator zakresu rozlanego A1#, stałe tablicowe PL {1\2;3\4} <-> EN {1,2;3,4}).
// 2. 7 nowych funkcji w JS (AGGREGATE/AGREGUJ, PMT, FV, PV, TEXTBEFORE/TEKST.PRZED,
//    TEXTAFTER/TEKST.PO, TEXTSPLIT/PODZIEL.TEKST) — wyrocznia Microsoft Excel PL (2026-12-21).
// 3. Integralność pełnego słownika 498 funkcji PL<->EN, brak kolizji, prefiksy _xlfn.,
//    mapowanie błędów IronCalc (#CIRC!, #N/IMPL) oraz oddzielenie JS_SUPPORTED_FUNCTIONS od PL_NAMES.

import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const FE = require("../app/formula-engine.js");

let passed = 0;
const failures = [];

function check(cond, msg) {
  if (cond) passed++;
  else failures.push(msg);
}

function approx(got, want, tol = 1e-6) {
  return typeof got === "number" && typeof want === "number" && Math.abs(got - want) <= tol * Math.max(1, Math.abs(want));
}

function mkCtx(cells, extra = {}) {
  return {
    sheetName: "S",
    row: 0,
    col: 0,
    depth: 0,
    lang: extra.lang || "en",
    get: (sh, r, c) => {
      const ref = `${FE.indexToCol(c)}${r + 1}`;
      return Object.prototype.hasOwnProperty.call(cells, ref) ? cells[ref] : null;
    },
    formula: extra.formula || (() => ""),
    rowHidden: extra.rowHidden || (() => 0),
    spillRange: extra.spillRange || (() => null),
    bounds: () => ({ r2: 20, c2: 10 }),
    sheetFor: (s) => s,
    now: () => 46000,
  };
}

function evalF(src, ctx, lang = "en") {
  FE.setLocale(lang);
  try {
    const v = FE.evaluate(FE.parse(src, { lang }), ctx);
    return FE.isErr(v) ? v.err : v;
  } catch (e) {
    return `SYNTAX: ${e.message}`;
  }
}

function evalArr(src, ctx, lang = "en") {
  FE.setLocale(lang);
  try {
    const m = FE.evaluateArray(FE.parse(src, { lang }), ctx);
    return FE.isErr(m) ? m.err : m.map((r) => r.map((x) => (FE.isErr(x) ? x.err : x)));
  } catch (e) {
    return `SYNTAX: ${e.message}`;
  }
}

// ── 1. Trzy naprawy parsera / serializera / ewaluatora ──────────────────────
{
  // 1a. Wywołanie postfiksowe expr(args): LAMBDA(...)(...)
  const astPl = FE.parse("=LAMBDA(a;b;a+b)(3;4)", { lang: "pl" });
  check(astPl.t === "invoke", `LAMBDA postfiks AST.t = ${astPl.t}`);
  check(FE.serialize(astPl, { lang: "en" }) === "LAMBDA(a,b,a+b)(3,4)", `LAMBDA PL->EN: ${FE.serialize(astPl, { lang: "en" })}`);
  check(FE.serialize(astPl, { file: true }) === "_xlfn.LAMBDA(a,b,a+b)(3,4)", `LAMBDA file: ${FE.serialize(astPl, { file: true })}`);
  check(FE.serialize(astPl, { lang: "pl" }) === "LAMBDA(a;b;a+b)(3;4)", `LAMBDA PL->PL: ${FE.serialize(astPl, { lang: "pl" })}`);
  check([...FE.functionsOf(astPl)].includes("LAMBDA"), "functionsOf zawiera LAMBDA w invoke");

  // przesunięcie odwołań wewnątrz invoke
  const astInvRef = FE.parse("=LAMBDA(x;x+A1)(B2)", { lang: "pl" });
  check(FE.serialize(FE.shift(astInvRef, 1, 2), { lang: "en" }) === "LAMBDA(x,x+C2)(D3)", "shift wewnątrz invoke");
  check(FE.refsOf(astInvRef).filter((r) => !r.name).length === 2, `refsOf wewnątrz invoke: ${FE.refsOf(astInvRef).filter((r) => !r.name).length}`);

  // 1a-bis. Doprecyzowana reguła wywołania postfiksowego (recenzja PR #50):
  // =1(2), =A1:B2 (C1), ="abc"(1) muszą być błędem składni, nie #VALUE!
  const mustSyntaxFail = ["=1(2)", "=A1:B2 (C1)", '="abc"(1)', "=(1)(2)"];
  for (const badSrc of mustSyntaxFail) {
    let threw = false;
    try { FE.parse(badSrc, { lang: "en" }); } catch (e) { threw = !!e.formulaSyntax; }
    check(threw, `Wywołanie postfiksowe ${badSrc} powinno dać błąd składni`);
  }
  // Wywołania kaskadowe i zmienne z LET/LAMBDA nadal działają
  check(FE.parse("=LAMBDA(x;LAMBDA(y;x+y))(3)(4)", { lang: "pl" }).t === "invoke", "curried LAMBDA(x)(y)");
  check(FE.parse("=(LAMBDA(x;x+1))(5)", { lang: "pl" }).t === "invoke", "nawiasowe (LAMBDA)(5)");
  const letFnAst = FE.parse("=LET(f;LAMBDA(x;x*2);f(5))", { lang: "pl" });
  const unbound = [...FE.unboundFunctionsOf(letFnAst)];
  check(unbound.includes("LET") && unbound.includes("LAMBDA") && !unbound.includes("F"), `unboundFunctionsOf(LET f): ${unbound.join(",")}`);

  // 1b. Operator zakresu rozlanego # (A1#)
  const astSpill = FE.parse("=SUMA(A1#)", { lang: "pl" });
  check(FE.serialize(astSpill, { lang: "en" }) === "SUM(A1#)", `A1# PL->EN: ${FE.serialize(astSpill, { lang: "en" })}`);
  check(FE.serialize(astSpill, { lang: "pl" }) === "SUMA(A1#)", `A1# PL->PL: ${FE.serialize(astSpill, { lang: "pl" })}`);
  check(FE.serialize(FE.shift(astSpill, 2, 1), { lang: "en" }) === "SUM(B3#)", "shift A1# -> B3#");
  check(FE.isSpillFormula(FE.parse("=A1#", { lang: "en" })), "=A1# jest isSpillFormula");

  const spillCtx = mkCtx(
    { A1: 10, A2: 20, A3: 30, B1: 5 },
    { spillRange: (sh, r, c) => (r === 0 && c === 0 ? { r1: 0, c1: 0, r2: 2, c2: 0 } : null) },
  );
  check(evalF("=SUMA(A1#)", spillCtx, "pl") === 60, `SUMA(A1#) = ${evalF("=SUMA(A1#)", spillCtx, "pl")}`);
  check(evalF("=SUM(A1#)", spillCtx, "en") === 60, "SUM(A1#) = 60");
  check(evalF("=INDEX(A1#,2)", spillCtx, "en") === 20, "INDEX(A1#,2) = 20");
  check(evalF("=ROWS(A1#)", spillCtx, "en") === 3, "ROWS(A1#) = 3");
  // wyrocznia Excela: B1 nie jest rozlaną tablicą -> #REF!
  check(evalF("=SUM(B1#)", spillCtx, "en") === "#REF!", `SUM(B1#) bez spilla = ${evalF("=SUM(B1#)", spillCtx, "en")}`);

  // 1c. Stałe tablicowe PL {1\2;3\4} <-> EN {1,2;3,4} (wyrocznia Excela PL)
  const arrPl = FE.parse("={1\\2;3\\4}", { lang: "pl" });
  check(FE.serialize(arrPl, { lang: "en" }) === "{1,2;3,4}", `PL array -> EN: ${FE.serialize(arrPl, { lang: "en" })}`);
  check(FE.serialize(arrPl, { lang: "pl" }) === "{1\\2;3\\4}", `PL array -> PL: ${FE.serialize(arrPl, { lang: "pl" })}`);
  const arrEn = FE.parse("={1,2;3,4}", { lang: "en" });
  check(FE.serialize(arrEn, { lang: "pl" }) === "{1\\2;3\\4}", `EN array -> PL: ${FE.serialize(arrEn, { lang: "pl" })}`);
  const arrDecPl = FE.parse("={1,5\\2,5;3,5\\4,5}", { lang: "pl" });
  check(FE.serialize(arrDecPl, { lang: "en" }) === "{1.5,2.5;3.5,4.5}", `PL decimal array -> EN: ${FE.serialize(arrDecPl, { lang: "en" })}`);
  check(FE.serialize(arrDecPl, { lang: "pl" }) === "{1,5\\2,5;3,5\\4,5}", `PL decimal array -> PL: ${FE.serialize(arrDecPl, { lang: "pl" })}`);
  const emptyCtx = mkCtx({});
  check(evalF("=SUMA({1\\2;3\\4})", emptyCtx, "pl") === 10, "SUMA({1\\2;3\\4}) = 10");
  check(evalF("=INDEKS({1\\2;3\\4};2;1)", emptyCtx, "pl") === 3, "INDEKS({1\\2;3\\4};2;1) = 3");
  check(evalF("=INDEKS({1\\2;3\\4};1;2)", emptyCtx, "pl") === 2, "INDEKS({1\\2;3\\4};1;2) = 2");
}

// ── 2. 7 nowych funkcji w JS (wyrocznia Microsoft Excel PL 2026-12-21) ──────
{
  // 2a. AGGREGATE / AGREGUJ (kody 1-19 + opcje 0-7)
  const aggCtx = mkCtx(
    {
      D1: 10, D2: 20, D3: 30, D4: 20, D5: FE.ERR["#DIV/0!"], D6: 40,
      D7: 100, // zagnieżdżone SUBTOTAL
      D8: 50,  // ukryty ręcznie (row 7)
      D9: 60,  // ukryty filtrem (row 8)
    },
    {
      formula: (sh, r, c) => (c === 3 && r === 6 ? "SUBTOTAL(9,D1:D4)" : ""),
      rowHidden: (sh, r) => (r === 7 ? 1 : r === 8 ? 2 : 0),
    },
  );
  // wyrocznia Excela na D1:D6 = [10, 20, 30, 20, #DIV/0!, 40]
  check(evalF("=AGGREGATE(9,6,D1:D6)", aggCtx, "en") === 120, "AGGREGATE(9,6) = 120");
  check(evalF("=AGREGUJ(9;6;D1:D6)", aggCtx, "pl") === 120, "AGREGUJ(9;6) = 120");
  check(evalF("=AGGREGATE(9,4,D1:D6)", aggCtx, "en") === "#DIV/0!", "AGGREGATE(9,4) propaguje #DIV/0!");
  check(evalF("=AGGREGATE(1,6,D1:D6)", aggCtx, "en") === 24, "AGGREGATE(1,6) AVERAGE = 24");
  check(evalF("=AGGREGATE(2,6,D1:D6)", aggCtx, "en") === 5, "AGGREGATE(2,6) COUNT = 5");
  check(evalF("=AGGREGATE(3,6,D1:D6)", aggCtx, "en") === 5, "AGGREGATE(3,6) COUNTA = 5");
  check(evalF("=AGGREGATE(4,6,D1:D6)", aggCtx, "en") === 40, "AGGREGATE(4,6) MAX = 40");
  check(evalF("=AGGREGATE(5,6,D1:D6)", aggCtx, "en") === 10, "AGGREGATE(5,6) MIN = 10");
  check(evalF("=AGGREGATE(6,6,D1:D6)", aggCtx, "en") === 4800000, "AGGREGATE(6,6) PRODUCT = 4800000");
  check(evalF("=AGGREGATE(12,6,D1:D6)", aggCtx, "en") === 20, "AGGREGATE(12,6) MEDIAN = 20");
  check(evalF("=AGGREGATE(13,6,D1:D6)", aggCtx, "en") === 20, "AGGREGATE(13,6) MODE.SNGL = 20");
  check(evalF("=AGGREGATE(14,6,D1:D6,2)", aggCtx, "en") === 30, "AGGREGATE(14,6,2) LARGE = 30");
  check(evalF("=AGGREGATE(15,6,D1:D6,2)", aggCtx, "en") === 20, "AGGREGATE(15,6,2) SMALL = 20");
  check(evalF("=AGGREGATE(16,6,D1:D6,0.25)", aggCtx, "en") === 20, "AGGREGATE(16,6,0.25) PERCENTILE.INC = 20");
  check(evalF("=AGGREGATE(17,6,D1:D6,3)", aggCtx, "en") === 30, "AGGREGATE(17,6,3) QUARTILE.INC = 30");
  check(evalF("=AGGREGATE(18,6,D1:D6,0.25)", aggCtx, "en") === 15, "AGGREGATE(18,6,0.25) PERCENTILE.EXC = 15");
  check(evalF("=AGGREGATE(19,6,D1:D6,3)", aggCtx, "en") === 35, "AGGREGATE(19,6,3) QUARTILE.EXC = 35");
  // opcje ukrytych wierszy + zagnieżdżonych SUBTOTAL + błędów na D1:D9
  check(evalF("=AGGREGATE(9,3,D1:D9)", aggCtx, "en") === 120, `AGGREGATE(9,3) ign hidden+err+nested = ${evalF("=AGGREGATE(9,3,D1:D9)", aggCtx, "en")}`);
  check(evalF("=AGGREGATE(9,7,D1:D9)", aggCtx, "en") === 220, `AGGREGATE(9,7) ign hidden+err = ${evalF("=AGGREGATE(9,7,D1:D9)", aggCtx, "en")}`);
  check(evalF("=AGGREGATE(9,2,D1:D9)", aggCtx, "en") === 230, `AGGREGATE(9,2) ign err+nested = ${evalF("=AGGREGATE(9,2,D1:D9)", aggCtx, "en")}`);
  check(evalF("=AGGREGATE(9,6,D1:D9)", aggCtx, "en") === 330, `AGGREGATE(9,6) ign err only = ${evalF("=AGGREGATE(9,6,D1:D9)", aggCtx, "en")}`);
  // recenzja PR #50: bezpośredni błąd skalarny w argumencie AGGREGATE propaguje się jak w Excelu (nie jest ignorowany)
  check(evalF("=AGGREGATE(1,6,1/0,3)", aggCtx, "en") === "#DIV/0!", `AGGREGATE(1,6,1/0,3) = ${evalF("=AGGREGATE(1,6,1/0,3)", aggCtx, "en")}`);
  check(evalF("=AGGREGATE(2,6,1/0,3)", aggCtx, "en") === "#DIV/0!", `AGGREGATE(2,6,1/0,3) = ${evalF("=AGGREGATE(2,6,1/0,3)", aggCtx, "en")}`);
  check(evalF("=AGGREGATE(9,6,D5,3)", aggCtx, "en") === 3, `AGGREGATE(9,6,D5,3) (błąd w referencji) = ${evalF("=AGGREGATE(9,6,D5,3)", aggCtx, "en")}`);

  // 2b. PMT, FV, PV (wyrocznia Excela + poprawki PR #50: rate=-1 i duże stopy)
  const finCtx = mkCtx({ A1: null });
  check(approx(evalF("=PMT(0.05/12,360,200000)", finCtx, "en"), -1073.643246, 1e-5), "PMT basic");
  check(approx(evalF("=PMT(0,06/12;60;10000;-2000;1)", finCtx, "pl"), -163.84426, 1e-5), "PMT PL fv+type=1");
  check(approx(evalF("=PMT(0,12,1200)", finCtx, "en"), -100, 1e-9), "PMT rate=0");
  check(evalF("=PMT(-1,5,100)", finCtx, "en") === "#NUM!", `PMT(-1,5,100) = ${evalF("=PMT(-1,5,100)", finCtx, "en")}`);
  check(approx(evalF("=PMT(1E10,100,100)", finCtx, "en"), -1e12, 1e-9), `PMT(1E10,100,100) = ${evalF("=PMT(1E10,100,100)", finCtx, "en")}`);
  check(approx(evalF("=FV(0.05/12,120,-500,-1000,0)", finCtx, "en"), 79288.14941, 1e-5), "FV basic");
  check(approx(evalF("=FV(0,05/12;120;-500;-1000;1)", finCtx, "pl"), 79611.65407, 1e-5), "FV PL type=1");
  check(approx(evalF("=FV(0,10,-100,-500)", finCtx, "en"), 1500, 1e-9), "FV rate=0");
  check(approx(evalF("=PV(0.08/12,60,-500,0,0)", finCtx, "en"), 24659.21656, 1e-5), "PV basic");
  check(approx(evalF("=PV(0,08/12;60;-500;-1000;1)", finCtx, "pl"), 25494.82297, 1e-5), "PV PL fv+type=1");
  check(approx(evalF("=PV(0,12,-100,-500)", finCtx, "en"), 1700, 1e-9), "PV rate=0");
  check(evalF("=PV(-1,5,100)", finCtx, "en") === "#DIV/0!", `PV(-1,5,100) = ${evalF("=PV(-1,5,100)", finCtx, "en")}`);
  // recenzja PR #50: aliasy STDEVP / VARP w szybkim JS
  check(approx(evalF("=ODCH.STANDARD.POPUL(10;20;30)", finCtx, "pl"), evalF("=STDEV.P(10,20,30)", finCtx, "en"), 1e-9), "ODCH.STANDARD.POPUL (STDEVP) w JS");
  check(approx(evalF("=WARIANCJA.POPUL(10;20;30)", finCtx, "pl"), evalF("=VAR.P(10,20,30)", finCtx, "en"), 1e-9), "WARIANCJA.POPUL (VARP) w JS");

  // 2c. TEXTBEFORE / TEKST.PRZED, TEXTAFTER / TEKST.PO, TEXTSPLIT / PODZIEL.TEKST
  check(evalF('=TEXTBEFORE("a-b-c","-")', finCtx, "en") === "a", "TEXTBEFORE basic");
  check(evalF('=TEKST.PRZED("a-b-c";"-";2)', finCtx, "pl") === "a-b", "TEKST.PRZED instance 2");
  check(evalF('=TEXTBEFORE("a-b-c","-",-1)', finCtx, "en") === "a-b", "TEXTBEFORE instance -1");
  check(evalF('=TEXTBEFORE("Alpha-Beta","-b",1,1)', finCtx, "en") === "Alpha", "TEXTBEFORE case-insensitive");
  check(evalF('=TEXTBEFORE("abc","-",1,0,1)', finCtx, "en") === "abc", "TEXTBEFORE match_end=1");
  check(evalF('=TEXTBEFORE("abc","-",1,0,0,"brak")', finCtx, "en") === "brak", "TEXTBEFORE if_not_found");
  check(evalF('=TEXTBEFORE("abc","",1)', finCtx, "en") === "", "TEXTBEFORE empty delim +1");
  check(evalF('=TEXTBEFORE("abc","",-1)', finCtx, "en") === "abc", "TEXTBEFORE empty delim -1");
  check(evalF('=TEKST.PRZED("a/b-c";{"-"\\"/"} )', finCtx, "pl") === "a", "TEKST.PRZED array delim PL");

  check(evalF('=TEXTAFTER("a-b-c","-")', finCtx, "en") === "b-c", "TEXTAFTER basic");
  check(evalF('=TEKST.PO("a-b-c";"-";-1)', finCtx, "pl") === "c", "TEKST.PO instance -1");
  check(evalF('=TEXTAFTER("abc","-",1,0,1)', finCtx, "en") === "", "TEXTAFTER match_end=1 pos");
  check(evalF('=TEXTAFTER("abc","-",-1,0,1)', finCtx, "en") === "abc", "TEXTAFTER match_end=1 neg");

  check(FE.isSpillFormula(FE.parse('=PODZIEL.TEKST("a,b;c,d";",";";")', { lang: "pl" })), "PODZIEL.TEKST isSpillFormula");
  check(
    evalF('=TEXTJOIN("|",FALSE,TEXTSPLIT("a,b;c,d,e",",",";",FALSE,0,"X"))', finCtx, "en") === "a|b|X|c|d|e",
    "TEXTSPLIT 2D pad_with X",
  );
  check(
    evalF('=POŁĄCZ.TEKSTY("|";FAŁSZ;PODZIEL.TEKST("a,,b";",";;PRAWDA))', finCtx, "pl") === "a|b",
    "PODZIEL.TEKST PL ignore_empty",
  );
  const splitMat = evalArr('=TEXTSPLIT("a,b;c,d,e",",",";")', finCtx, "en");
  check(
    Array.isArray(splitMat) && splitMat.length === 2 && splitMat[0].length === 3 && splitMat[0][2] === "#N/A" && splitMat[1][2] === "e",
    `TEXTSPLIT 2D default #N/A pad: ${JSON.stringify(splitMat)}`,
  );
  // recenzja PR #50: TEXTSPLIT na pustej komórce i "" -> #VALUE! (z ignore_empty i bez)
  check(evalF('=TEXTSPLIT(A1,",")', finCtx, "en") === "#VALUE!", `TEXTSPLIT(pusta) = ${evalF('=TEXTSPLIT(A1,",")', finCtx, "en")}`);
  check(evalF('=TEXTSPLIT(A1,",",,TRUE)', finCtx, "en") === "#VALUE!", `TEXTSPLIT(pusta, ignore_empty) = ${evalF('=TEXTSPLIT(A1,",",,TRUE)', finCtx, "en")}`);
  check(evalF('=PODZIEL.TEKST("";",")', finCtx, "pl") === "#VALUE!", `PODZIEL.TEKST("") = ${evalF('=PODZIEL.TEKST("";",")', finCtx, "pl")}`);
}

// ── 3. Integralność słownika 498 funkcji PL<->EN, _xlfn., błędy IronCalc ────
{
  const plEntries = Object.entries(FE.PL_NAMES);
  check(plEntries.length >= 498, `PL_NAMES ma ${plEntries.length} wpisów (oczekiwano >= 498)`);

  // Brak kolizji PL -> EN oraz pełny jednoznaczny round-trip PL <-> EN dla wszystkich ~498 funkcji
  const seenPl = new Map();
  let roundtripBad = 0;
  for (const [en, pl] of plEntries) {
    if (seenPl.has(pl)) failures.push(`Kolizja PL "${pl}": ${seenPl.get(pl)} i ${en}`);
    seenPl.set(pl, en);
    if (FE.EN_FROM_PL[pl] !== en) {
      roundtripBad++;
      if (roundtripBad <= 5) failures.push(`EN_FROM_PL["${pl}"] = ${FE.EN_FROM_PL[pl]}, oczekiwano ${en}`);
    }
    // round-trip parsowania i serializacji PL <-> EN
    const asEn = FE.serialize(FE.parse(`=${pl}(1)`, { lang: "pl" }), { lang: "en" });
    const backPl = FE.serialize(FE.parse(`=${asEn}`, { lang: "en" }), { lang: "pl" });
    if (asEn !== `${en}(1)` || backPl !== `${pl}(1)`) {
      roundtripBad++;
      if (roundtripBad <= 5) failures.push(`Round-trip ${en}/${pl}: EN=${asEn}, PL=${backPl}`);
    }
  }
  check(roundtripBad === 0, `Round-trip PL<->EN dla ${plEntries.length} funkcji: ${roundtripBad} błędów`);

  // Kluczowe oficjalne polskie nazwy Microsoft Excel PL (wyrocznia Excel PL 2026-12-21)
  const KEY_PL = {
    AGGREGATE: "AGREGUJ", PMT: "PMT", FV: "FV", PV: "PV", NPV: "NPV", IRR: "IRR", XIRR: "XIRR", XNPV: "XNPV",
    LET: "LET", LAMBDA: "LAMBDA", INDIRECT: "ADR.POŚR", OFFSET: "PRZESUNIĘCIE", RATE: "RATE", NPER: "NPER",
    VSTACK: "STOS.PION", HSTACK: "STOS.POZ", BYROW: "WIERSZAMI", BYCOL: "BYCOL", MAP: "MAP",
    REDUCE: "REDUCE", SCAN: "SCAN", MAKEARRAY: "MAKEARRAY", REGEXEXTRACT: "REGEXWYODRĘBNIJ",
    "NORM.S.INV": "ROZKŁ.NORMALNY.S.ODWR", TEXTBEFORE: "TEKST.PRZED", TEXTAFTER: "TEKST.PO", TEXTSPLIT: "PODZIEL.TEKST",
    "STDEV.P": "ODCH.STAND.POPUL", STDEVP: "ODCH.STANDARD.POPUL", "VAR.P": "WARIANCJA.POP", VARP: "WARIANCJA.POPUL",
    MAX: "MAX", FORMULATEXT: "FORMUŁA.TEKST", ISFORMULA: "CZY.FORMUŁA", AREAS: "OBSZARY",
  };
  for (const [en, pl] of Object.entries(KEY_PL)) {
    check(FE.PL_NAMES[en] === pl, `PL_NAMES[${en}] = ${FE.PL_NAMES[en]}, oczekiwano ${pl}`);
  }

  // Prefiksy _xlfn. przy zapisie do .xlsx
  const MUST_XLFN = ["TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "AGGREGATE", "LET", "LAMBDA", "BYROW", "BYCOL", "MAP", "REDUCE", "SCAN", "MAKEARRAY", "REGEXEXTRACT", "NORM.S.INV", "XLOOKUP"];
  for (const fn of MUST_XLFN) {
    const out = FE.serialize(FE.parse(`=${fn}(1)`, { lang: "en" }), { file: true });
    check(out === `_xlfn.${fn}(1)`, `Zapis _xlfn. dla ${fn}: ${out}`);
  }
  // Klasyczne funkcje bez _xlfn.
  for (const fn of ["SUM", "PMT", "FV", "PV", "VLOOKUP", "SUBTOTAL"]) {
    const out = FE.serialize(FE.parse(`=${fn}(1)`, { lang: "en" }), { file: true });
    check(out === `${fn}(1)`, `Bez _xlfn. dla ${fn}: ${out}`);
  }

  // Oddzielenie funkcji obsługiwanych lokalnie w JS od słownika PL<->EN (147 + STDEVP + VARP = 149)
  check(FE.JS_SUPPORTED_FUNCTIONS instanceof Set && FE.JS_SUPPORTED_FUNCTIONS.size === 149, `JS_SUPPORTED_FUNCTIONS.size = ${FE.JS_SUPPORTED_FUNCTIONS?.size} (oczekiwano 149)`);
  for (const fn of ["AGGREGATE", "PMT", "FV", "PV", "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "STDEVP", "VARP"]) {
    check(FE.isSupported(fn) && FE.isKnownFunction(fn), `${fn} obsługiwana w JS i w słowniku`);
  }
  for (const fn of ["LAMBDA", "LET", "BYROW", "INDIRECT", "OFFSET", "XIRR", "NORM.S.INV"]) {
    check(!FE.isSupported(fn) && FE.isKnownFunction(fn), `${fn} w słowniku (Etap 1b WASM), nie w szybkim JS`);
  }
  check(!FE.isKnownFunction("NIEISTNIEJE_XYZ"), "nieznana funkcja -> isKnownFunction = false");
  check(Array.isArray(FE.ALL_FUNCTIONS) && FE.ALL_FUNCTIONS.length >= 498, `ALL_FUNCTIONS ma ${FE.ALL_FUNCTIONS?.length} wpisów`);
  check(Array.isArray(FE.UI_FUNCTIONS) && FE.UI_FUNCTIONS.length === FE.ALL_FUNCTIONS.length - 4, `UI_FUNCTIONS pomija 4 niezaimplementowane FORECAST.ETS*: ${FE.UI_FUNCTIONS?.length}`);
  check(!FE.isEngineSupported("FORECAST.ETS") && !FE.isEngineSupported("FORECAST.ETS.STAT") && FE.isEngineSupported("XIRR"), "isEngineSupported wyklucza FORECAST.ETS*");
  const validCats = new Set(["math", "stat", "fin", "logic", "lookup", "date", "text", "info", "eng", "db"]);
  check(FE.ALL_FUNCTIONS.every((en) => validCats.has(FE.functionCategory(en))), "Wszystkie 498 funkcji mają poprawną kategorię w UI");

  // Mapowanie wewnętrznych błędów IronCalc pod Etap 1b
  check(FE.ERR_PL["#CIRC!"] === "#CYKL!", `ERR_PL[#CIRC!] = ${FE.ERR_PL["#CIRC!"]}`);
  check(FE.ERR_PL["#N/IMPL"] === "#N/IMPL", `ERR_PL[#N/IMPL] = ${FE.ERR_PL["#N/IMPL"]}`);
  check(FE.serialize(FE.parse("=#CYKL!", { lang: "pl" }), { lang: "en" }) === "#CIRC!", "#CYKL! -> #CIRC!");
  check(FE.serialize(FE.parse("=#CIRC!", { lang: "en" }), { lang: "pl" }) === "#CYKL!", "#CIRC! -> #CYKL!");
}

if (failures.length) {
  console.error(`❌ formula-etap1a: ${failures.length} błędów (ok: ${passed}):`);
  failures.forEach((f) => console.error("  ✗ " + f));
  process.exit(1);
}
console.log(`✅ formula-etap1a: ${passed} sprawdzeń OK, 0 błędów`);

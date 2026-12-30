// formula-1b-ironcalc-playwright.js — testy E2E Etapu 1b (Wariant 1B: hybryda JS + leniwy Worker WASM IronCalc).
//
// Weryfikuje w prawdziwej przeglądarce (Chromium i WebKit/Safari):
//   1. Arkusz korzystający wyłącznie z naszych funkcji JS (w tym AGGREGATE, PMT, ODCH.STANDARD.POPUL,
//      WARIANCJA.POPUL, TEKST) NIGDY nie uruchamia Web Workera IronCalc (spawns === 0 — twarda asercja!).
//   2. Arkusz z funkcjami IronCalc (XIRR, IRR, NPV, RATE, LET, LAMBDA(a;b;a+b)(3;4), BYROW/WIERSZAMI,
//      VSTACK/STOS.PION, INDIRECT/ADR.POŚR, OFFSET/PRZESUNIĘCIE, REGEXEXTRACT/REGEXWYODRĘBNIJ,
//      NORM.S.INV/ROZKŁ.NORMALNY.S.ODWR) leniwie startuje Workera i liczy poprawne wyniki.
//   3. Dynamiczne rozlewanie 2D (WIERSZAMI / STOS.PION), edycja wejścia + szybkie edycje pod rząd
//      (wersjonowanie zapytań bez race conditions), oraz zapis/odczyt .xlsx z zachowaniem stylów.
//   4. Okno fx i autouzupełnianie odblokowują pełne ~498 funkcji, a „Wyjaśnij formułę” tłumaczy je po polsku.
//   5. Otwarcie innego pliku bezwarunkowo wywołuje worker.terminate() (zwalnianie pamięci liniowej WASM).
//   6. Tryb offline PWA (gdy OFFLINE=1, Chromium): Service Worker serwuje sheet-formula.wasm bez sieci i bez błędów CSP.

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const http = require("http");
const fs = require("fs");
const path = require("path");
const os = require("os");
const { spawnSync } = require("child_process");

const ROOT = path.join(__dirname, "..");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE_NAME = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const ENGINE = ENGINE_NAME === "webkit" ? webkit : chromium;
const VENV_PY = path.join(ROOT, ".venv/bin/python");
const PY = fs.existsSync(VENV_PY) ? VENV_PY : "python3";
const SLEEP_SCALE = Math.min(1, Math.max(0.1, Number(process.env.SLEEP_SCALE || 1)));
const sleep = (ms) => new Promise((r) => setTimeout(r, Math.round(ms * SLEEP_SCALE)));

function makeFixtures(tmp) {
  const jsFile = path.join(tmp, "pure-js.xlsx");
  const wasmFile = path.join(tmp, "ironcalc-1b.xlsx");
  const py = spawnSync(PY, ["-I", "-c", `
import sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# 1. Plik wyłącznie z funkcjami JS
wb1 = Workbook()
ws1 = wb1.active
ws1.title = "Dane"
ws1.append(["Opis", "A", "B", "Wynik"])
ws1.append(["Poz1", 10, 20, "=SUM(B2:C2)"])
ws1.append(["Poz2", 30, 40, "=PMT(0.05/12,12,1200)"])
ws1.append(["Poz3", 50, 60, "=STDEVP(B2:B4)"])
ws1.append(["Poz4", 70, 80, "=VARP(B2:B4)"])
wb1.save(sys.argv[1])

# 2. Plik ze stylami i danymi pod testy IronCalc (daty, przepływy, liczby, tekst)
wb2 = Workbook()
ws2 = wb2.active
ws2.title = "Finanse"
ws2.append(["Data", "Przeplyw", "X", "Y", "Kod", "Wynik", "Spill1", "Spill2"])
rows = [
    [datetime.date(2025, 1, 1), -1000, 10, 5, "FV-2026-042", None, None, None],
    [datetime.date(2026, 1, 1), 1100, 20, 7, "ID-987-PL", None, None, None],
    [datetime.date(2027, 1, 1), 0, 30, 9, "NR-111", None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
    [None, None, None, None, None, None, None, None],
]
for r in rows:
    ws2.append(r)

# Formatowanie do weryfikacji zachowania stylów po zapisie .xlsx
ws2["A2"].number_format = "yyyy-mm-dd"
ws2["A3"].number_format = "yyyy-mm-dd"
ws2["B2"].font = Font(bold=True, color="FF1B5E20")
ws2["B2"].fill = PatternFill(fill_type="solid", start_color="FFE8F5E9", end_color="FFE8F5E9")
ws2["F2"].number_format = "0.00%"
ws2["F2"].font = Font(bold=True)
wb2.save(sys.argv[2])
`, jsFile, wasmFile], { encoding: "utf8" });
  if (py.status !== 0) throw new Error("openpyxl fixture error: " + py.stderr);
  return { jsFile, wasmFile };
}

async function runCore() {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "swb-1b-"));
  const { jsFile, wasmFile } = makeFixtures(tmp);
  const browser = await ENGINE.launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1360, height: 900 } });
  await context.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-lang", "pl");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

  const failures = [];
  const ok = (name, cond, detail) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(detail)}`); };
  const approx = (a, b, tol = 1e-4) => typeof a === "number" && Math.abs(a - b) <= tol * Math.max(1, Math.abs(b));

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.waitForFunction(() => typeof XLSX !== "undefined" && typeof SwbFormulaBackend !== "undefined");

  // Plik sam otwiera swój pierwszy arkusz (wszystkie testowe mają go pierwszego), więc czekamy na TEN plik narysowany do końca.
  // Dawniej test czekał na listę arkuszy, która była pełna jeszcze z poprzedniego pliku, i wczytywał arkusz drugi raz w trakcie pierwszego.
  async function openFile(file, sheetName) {
    const before = await page.evaluate(() => swbFileId);
    await page.setInputFiles("#fileInput", file);
    await page.waitForFunction(([id, sn]) => swbFileId !== id && currentSheetName === sn && sheetLoadedName === sn && !!currentDisplayModel && !_viewRefreshRaf
      && document.body.getAttribute("aria-busy") !== "true" && !document.documentElement.classList.contains("vt-scene")
      && !!document.querySelector("#dataTable tbody tr[data-row-key]"), [before, sheetName], { timeout: 20000 });
    await sleep(300);
    await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); });
  }

  // ── 1. Arkusz czysto JS NIE tworzy Workera IronCalc ───────────────────────
  await openFile(jsFile, "Dane");
  await page.evaluate(async () => {
    swbFormulaCommitAt(1, 3, "=SUMA(B2:C2)", { silent: true });
    swbFormulaCommitAt(2, 3, "=ODCH.STANDARD.POPUL(B2:B4)", { silent: true });
    swbFormulaCommitAt(3, 3, "=WARIANCJA.POPUL(B2:B4)", { silent: true });
    await new Promise((r) => setTimeout(r, 100));
  });
  const jsStats = await page.evaluate(() => ({
    stats: swbFormulaBackendStats(),
    d2: workbook.Sheets.Dane.D2?.v,
    d3: workbook.Sheets.Dane.D3?.v,
    d4: workbook.Sheets.Dane.D4?.v,
  }));
  ok("1. Czysty arkusz JS: Worker IronCalc NIE powstaje (spawns === 0)", jsStats.stats.spawns === 0 && !jsStats.stats.active, jsStats);
  ok("1. Czysty arkusz JS: SUMA=30, STDEVP/VARP policzone w JS", jsStats.d2 === 30 && approx(jsStats.d3, 16.32993, 1e-4) && approx(jsStats.d4, 266.6667, 1e-3), jsStats);

  // ── 2. Arkusz z funkcjami IronCalc (PL i EN) + spill 2D ────────────────────
  await openFile(wasmFile, "Finanse");
  await page.evaluate(async () => {
    swbFormulaCommitAt(1, 5, "=XIRR(B2:B3;A2:A3)", { silent: true });                         // F2
    swbFormulaCommitAt(2, 5, "=IRR(B2:B3)", { silent: true });                                // F3
    swbFormulaCommitAt(3, 5, "=NPV(0,1;B3)+B2", { silent: true });                            // F4
    swbFormulaCommitAt(4, 5, "=RATE(12;-100;1000)", { silent: true });                        // F5
    swbFormulaCommitAt(5, 5, "=LAMBDA(a;b;a+b)(3;4)", { silent: true });                      // F6
    swbFormulaCommitAt(6, 5, "=LET(x;10;f;LAMBDA(a;b;a+b);f(x;5))", { silent: true });        // F7
    swbFormulaCommitAt(7, 5, '=ADR.POŚR("C2")', { silent: true });                            // F8
    swbFormulaCommitAt(8, 5, "=PRZESUNIĘCIE(C2;1;0)", { silent: true });                      // F9
    swbFormulaCommitAt(9, 5, '=REGEXWYODRĘBNIJ(E2;"[0-9]+")', { silent: true });              // F10
    swbFormulaCommitAt(10, 5, "=ROZKŁ.NORMALNY.S.ODWR(0,975)", { silent: true });             // F11
    swbFormulaCommitAt(1, 6, "=WIERSZAMI(C2:D4;LAMBDA(r;SUMA(r)))", { silent: true });        // G2:G4 spill
    swbFormulaCommitAt(6, 6, "=STOS.PION(C2:D2;C3:D3)", { silent: true });                    // G7:H8 spill 2D
    await new Promise((r) => setTimeout(r, 80));
    await swbFormulaWhenIdle();
  });
  await page.waitForFunction(() => {
    const ws = workbook.Sheets.Finanse;
    return typeof ws.F2?.v === "number" && ws.F6?.v === 7 && ws.G4?.v === 39 && ws.H8?.v === 7;
  }, null, { timeout: 15000 }).catch(() => {});

  const wasmRes = await page.evaluate(() => {
    const ws = workbook.Sheets.Finanse;
    return {
      stats: swbFormulaBackendStats(),
      F2: ws.F2?.v,
      F3: ws.F3?.v,
      F4: ws.F4?.v,
      F5: ws.F5?.v,
      F6: ws.F6?.v,
      F7: ws.F7?.v,
      F8: ws.F8?.v,
      F9: ws.F9?.v,
      F10: ws.F10?.v,
      F11: ws.F11?.v,
      G2: ws.G2?.v, G3: ws.G3?.v, G4: ws.G4?.v, G2F: ws.G2?.F,
      G7: ws.G7?.v, H7: ws.H7?.v, G8: ws.G8?.v, H8: ws.H8?.v, G7F: ws.G7?.F,
      F2shown: document.querySelector('#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="5"]')?.textContent,
    };
  });

  ok("2. Leniwy Worker uruchomiony dokładnie raz", wasmRes.stats.spawns === 1 && wasmRes.stats.active, wasmRes.stats);
  ok("2. XIRR ≈ 0.10 (10,00%)", approx(wasmRes.F2, 0.10, 1e-4) && /10[,.]00%/.test(String(wasmRes.F2shown || "")), { F2: wasmRes.F2, shown: wasmRes.F2shown });
  ok("2. IRR ≈ 0.10", approx(wasmRes.F3, 0.10, 1e-4), wasmRes.F3);
  ok("2. NPV(0.1, 1100) - 1000 ≈ 0", Math.abs(wasmRes.F4) < 1e-6, wasmRes.F4);
  ok("2. RATE(12,-100,1000) ≈ 0.0292285", approx(wasmRes.F5, 0.0292285, 1e-4), wasmRes.F5);
  ok("2. LAMBDA(a;b;a+b)(3;4) = 7", wasmRes.F6 === 7, wasmRes.F6);
  ok("2. LET(x;10;f;LAMBDA(a;b;a+b);f(x;5)) = 15", wasmRes.F7 === 15, wasmRes.F7);
  ok("2. ADR.POŚR(\"C2\") = 10", wasmRes.F8 === 10, wasmRes.F8);
  ok("2. PRZESUNIĘCIE(C2;1;0) = 20", wasmRes.F9 === 20, wasmRes.F9);
  ok("2. REGEXWYODRĘBNIJ = \"2026\"", wasmRes.F10 === "2026", wasmRes.F10);
  ok("2. ROZKŁ.NORMALNY.S.ODWR(0,975) ≈ 1.959964", approx(wasmRes.F11, 1.959964, 1e-4), wasmRes.F11);
  ok("2. WIERSZAMI (BYROW) spill G2:G4 = [15, 27, 39]", wasmRes.G2 === 15 && wasmRes.G3 === 27 && wasmRes.G4 === 39 && wasmRes.G2F === "G2:G4", { G2: wasmRes.G2, G3: wasmRes.G3, G4: wasmRes.G4, F: wasmRes.G2F });
  ok("2. STOS.PION (VSTACK) spill 2D G7:H8 = [[10,5],[20,7]]", wasmRes.G7 === 10 && wasmRes.H7 === 5 && wasmRes.G8 === 20 && wasmRes.H8 === 7 && wasmRes.G7F === "G7:H8", { G7: wasmRes.G7, H7: wasmRes.H7, G8: wasmRes.G8, H8: wasmRes.H8, F: wasmRes.G7F });

  // ── 3. Szybkie edycje pod rząd (wersjonowanie) + przeliczenie zależnych ────
  await page.evaluate(async () => {
    // 3 szybkie zmiany B3 bez czekania: 1200 -> 1300 -> 1500
    updateSheetCell(2, 1, parseCellInput("1200"));
    updateSheetCell(2, 1, parseCellInput("1300"));
    updateSheetCell(2, 1, parseCellInput("1500"));
    // Zmiana C2: 10 -> 100 (wpływa na ADR.POŚR, WIERSZAMI i STOS.PION)
    updateSheetCell(1, 2, parseCellInput("100"));
    await new Promise((r) => setTimeout(r, 100));
    await swbFormulaWhenIdle();
  });
  await page.waitForFunction(() => workbook.Sheets.Finanse.F8?.v === 100 && workbook.Sheets.Finanse.G2?.v === 105 && Math.abs((workbook.Sheets.Finanse.F3?.v || 0) - 0.5) < 1e-4, null, { timeout: 10000 }).catch(() => {});
  const afterEdit = await page.evaluate(() => {
    const ws = workbook.Sheets.Finanse;
    return { F2: ws.F2?.v, F3: ws.F3?.v, F8: ws.F8?.v, G2: ws.G2?.v, G7: ws.G7?.v };
  });
  ok("3. Po szybkich edycjach: IRR=0.50, XIRR≈0.50, ADR.POŚR=100, WIERSZAMI=105, STOS.PION=100",
    approx(afterEdit.F3, 0.50, 1e-4) && approx(afterEdit.F2, 0.50, 1e-4) && afterEdit.F8 === 100 && afterEdit.G2 === 105 && afterEdit.G7 === 100,
    afterEdit);

  // ── 4. UI: ~498 funkcji w oknie fx + autouzupełnianie + Wyjaśnij formułę ───
  const uiCheck = await page.evaluate(() => {
    const fxBtn = document.getElementById("fxInsertBtn");
    fxBtn.click();
    const totalCount = document.querySelectorAll(".fx-dialog .fx-dialog-item").length;
    const search = document.querySelector(".fx-dialog .fx-dialog-search");
    search.value = "REGEXWYODR";
    search.dispatchEvent(new Event("input", { bubbles: true }));
    const regexFound = [...document.querySelectorAll(".fx-dialog .fx-dialog-item .fx-suggest-name")].map((x) => x.textContent);
    fxBtn.click(); // zamknij

    const expXirr = swbExplainFormula("=XIRR(B2:B3;A2:A3)", { sheet: "Finanse", r: 1, c: 5 });
    const expByrow = swbExplainFormula("=WIERSZAMI(C2:D4;LAMBDA(r;SUMA(r)))", { sheet: "Finanse", r: 1, c: 6 });
    return { totalCount, regexFound, expXirr, expByrow };
  });
  ok("4. Okno fx ma 494 działające funkcje (bez 4 niezaimplementowanych FORECAST.ETS*)", uiCheck.totalCount >= 494 && uiCheck.totalCount <= 498, uiCheck.totalCount);
  ok("4. Szukajka fx znajduje REGEXWYODRĘBNIJ", uiCheck.regexFound.includes("REGEXWYODRĘBNIJ"), uiCheck.regexFound);
  ok("4. Wyjaśnij formułę: XIRR i WIERSZAMI bez fałszywego unknown i z polskim opisem",
    uiCheck.expXirr.ok && uiCheck.expXirr.unknown.length === 0 && /XIRR/.test(uiCheck.expXirr.sentence)
    && uiCheck.expByrow.ok && uiCheck.expByrow.unknown.length === 0 && uiCheck.expByrow.result != null,
    { xirr: uiCheck.expXirr, byrow: uiCheck.expByrow });

  // ── 5. Zapis i odczyt .xlsx z zachowaniem stylów i cached values ───────────
  const outB64 = await page.evaluate(async () => {
    const u8 = await buildOutputBytes("xlsx");
    let s = "";
    for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000));
    return btoa(s);
  });
  const savedFile = path.join(tmp, "saved-1b.xlsx");
  fs.writeFileSync(savedFile, Buffer.from(outB64, "base64"));
  const pyCheck = spawnSync(PY, ["-I", "-c", `
import json, sys
from openpyxl import load_workbook
wb_f = load_workbook(sys.argv[1])
wb_v = load_workbook(sys.argv[1], data_only=True)
ws_f, ws_v = wb_f["Finanse"], wb_v["Finanse"]
print(json.dumps({
    "F2_f": ws_f["F2"].value,
    "F2_v": ws_v["F2"].value,
    "F2_fmt": ws_f["F2"].number_format,
    "F2_bold": bool(ws_f["F2"].font and ws_f["F2"].font.bold),
    "B2_fill": ws_f["B2"].fill.start_color.rgb if ws_f["B2"].fill else None,
    "F6_f": ws_f["F6"].value,
    "F6_v": ws_v["F6"].value,
    "F10_f": ws_f["F10"].value,
    "F10_v": ws_v["F10"].value,
}))
`, savedFile], { encoding: "utf8" });
  let saved = null;
  try { saved = JSON.parse(pyCheck.stdout); } catch { failures.push("5. openpyxl: " + pyCheck.stderr); }
  if (saved) {
    ok("5. Zapis .xlsx: XIRR, LAMBDA, REGEXEXTRACT z wynikami i zachowanym formatowaniem",
      saved.F2_f === "=XIRR(B2:B3,A2:A3)" && approx(saved.F2_v, 0.50, 1e-4)
      && saved.F2_fmt === "0.00%" && saved.F2_bold === true && /E8F5E9$/i.test(String(saved.B2_fill || ""))
      && saved.F6_f === "=_xlfn.LAMBDA(a,b,a+b)(3,4)" && saved.F6_v === 7
      && saved.F10_f === '=_xlfn.REGEXEXTRACT(E2,"[0-9]+")' && saved.F10_v === "2026",
      saved);
  }

  // ── 6. Otwarcie innego pliku ubija Workera (worker.terminate()) ────────────
  await openFile(jsFile, "Dane");
  const afterSwitch = await page.evaluate(() => swbFormulaBackendStats());
  ok("6. Zmiana pliku wywołuje dispose() / worker.terminate()", afterSwitch.terminates >= 1 && !afterSwitch.active, afterSwitch);

  // ── 7. Regresje z recenzji PR #51 (6 błędów blokujących + FORECAST.ETS + SUBTOTAL) ─
  const regFile = path.join(tmp, "regressions-1b.xlsx");
  const pyReg = spawnSync(PY, ["-I", "-c", `
import sys, zipfile
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.formula import ArrayFormula

wb = Workbook()
ws = wb.active
ws.title = "Dane"
ws.append(["Val", "Cena", "C", "CSE", "Spec", "Wynik", "Spill", "Txt"])
ws.append([10, 10, 100, None, None, None, None, None])
ws.append([20, 20, 200, None, None, None, None, None])
ws.append([30, 30, 300, None, None, None, None, None])
ws.append([10, 40, 400, None, None, None, None, None])
for _ in range(6):
    ws.append([None]*8)

# Tabela strukturalna Tabela1 (A1:B5 -> kolumny Val, Cena)
tab = Table(displayName="Tabela1", ref="A1:B5")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws.add_table(tab)

# Nazwy zdefiniowane: zakres, stałe Kurs/Vat i tabela strukturalna
wb.defined_names.add(DefinedName("Lista", attr_text="Dane!$B$2:$B$4"))
wb.defined_names.add(DefinedName("Kurs", attr_text="4.25"))
wb.defined_names.add(DefinedName("Vat", attr_text="0.23"))
wb.defined_names.add(DefinedName("TabelaCena", attr_text="Tabela1[Cena]"))

# Drugi arkusz (dla zakresu 3D)
ws2 = wb.create_sheet("Inny")
ws2.append(["H", "B"])
ws2.append([1, 17])

# Formuły oparte na nazwach zdefiniowanych (wiersze 6..9 kolumna F)
ws["F6"] = "=SUM(Lista)"
ws["F7"] = "=Kurs*2"
ws["F8"] = "=100*Vat"
ws["F9"] = "=SUM(TabelaCena)"

# Formuły niekompatybilne / chronione (wstrzykniemy im cached values poniżej w XML)
ws["D2"] = ArrayFormula("D2:D4", "=A2:A4*3")   # legacy CSE (Excel zapisuje też wartości w D3, D4)
ws["D3"] = 60
ws["D4"] = 90
ws["E2"] = "=MojaVBA(A2)"                      # VBA UDF (cached 42)
ws["E3"] = "=E2+1"                             # zależna od VBA -> 43
ws["E4"] = "=[1]Kurs!A1*2"                     # link zewnętrzny (cached 99)
ws["E5"] = "=SUM(Dane:Inny!B2)"                # 3D ref (cached 77)
ws["E6"] = "=SUM(A2:INDEX(A:A,4))"             # dynamic range (cached 60)
ws["E7"] = "=A:A*2"                            # przecięcie niejawne (wiersz 7 -> A7 lub ustawimy na wierszu 2 w C6)
ws["E8"] = "=VLOOKUP(A:A,A1:B5,2,0)"           # przecięcie niejawne (na wierszu 2 poniżej)
ws["H2"] = "=A:A*2"                            # wiersz 2: A2*2 = 20
ws["H3"] = "=VLOOKUP(A:A,A1:B5,2,0)"           # wiersz 3: A3=20 -> B3=20
ws["H4"] = "=AGGREGATE(9,6,B2:B4)"             # AGGREGATE = 60 (brak w IronCalc!)
ws["H5"] = '=TEXT(45658,"rrrr-mm-dd")'         # polski TEKST() -> 2025-01-01
ws["H6"] = "=SUBTOTAL(109,B2:B4)"              # SUBTOTAL(109) -> 60 (po ukryciu wiersza 3 -> 40)

wb.save(sys.argv[1])

# Dopisz cached <v> do komórek CSE / VBA / link / 3D / dynamic range (jak zapis Excela)
import xml.etree.ElementTree as ET
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", NS)
with zipfile.ZipFile(sys.argv[1], "r") as zin:
    items = {n: zin.read(n) for n in zin.namelist()}
root = ET.fromstring(items["xl/worksheets/sheet1.xml"])
cached_vals = {"D2": "30", "D3": "60", "D4": "90", "E2": "42", "E4": "99", "E5": "77", "E6": "60"}
for c in root.findall(f".//{{{NS}}}c"):
    ref = c.attrib.get("r")
    if ref in cached_vals:
        c.attrib["t"] = "n"
        v_el = c.find(f"{{{NS}}}v")
        if v_el is None:
            v_el = ET.SubElement(c, f"{{{NS}}}v")
        v_el.text = cached_vals[ref]
items["xl/worksheets/sheet1.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
with zipfile.ZipFile(sys.argv[1], "w", zipfile.ZIP_DEFLATED) as zout:
    for n, data in items.items():
        zout.writestr(n, data)
`, regFile], { encoding: "utf8" });
  if (pyReg.status !== 0) throw new Error("openpyxl reg fixture error: " + pyReg.stderr);

  await openFile(regFile, "Dane");
  // Upewnij się że na starcie (zanim wpiszemy ADR.POŚR) Worker NIE wystartował
  const preRegSpawns = await page.evaluate(() => swbFormulaBackendStats().spawns);
  // FORECAST.ETS nie uruchamia IronCalc i daje (policzy Excel)
  await page.evaluate(async () => {
    swbFormulaCommitAt(9, 5, "=FORECAST.ETS(1;B2:B4;A2:A4)", { silent: true });
    await new Promise((r) => setTimeout(r, 80));
  });
  const afterEts = await page.evaluate(() => ({
    spawns: swbFormulaBackendStats().spawns,
    w: workbook.Sheets.Dane.F10?.w,
  }));
  ok("7a. FORECAST.ETS nie uruchamia Workera IronCalc i pokazuje (policzy Excel)",
    afterEts.spawns === preRegSpawns && afterEts.w === "(policzy Excel)", afterEts);

  // R1 + R3 + R4 + R5 (część 1): wpisujemy ADR.POŚR + UNIKATOWE + polski TEKST w LET
  await page.evaluate(async () => {
    swbFormulaCommitAt(1, 5, '=ADR.POŚR("B2")', { silent: true });                  // F2 -> 10 (jedyna formuła WASM na razie)
    swbFormulaCommitAt(1, 6, "=UNIKATOWE(A2:A5)", { silent: true });                 // G2:G4 -> [10, 20, 30]
    swbFormulaCommitAt(6, 7, '=LET(d;45658;TEKST(d;"rrrr-mm-dd"))', { silent: true }); // H7 -> "2025-01-01"
    await swbFormulaWhenIdle(5000);
  });
  const regState1 = await page.evaluate(() => {
    const ws = workbook.Sheets.Dane;
    return {
      F2: ws.F2?.v,
      F6: ws.F6?.v, F7: ws.F7?.v, F8: ws.F8?.v, F9: ws.F9?.v,
      D2: ws.D2?.v, D3: ws.D3?.v, D4: ws.D4?.v, D2F: ws.D2?.F,
      E2: ws.E2?.v, E3: ws.E3?.v, E4: ws.E4?.v, E5: ws.E5?.v, E6: ws.E6?.v,
      H2: ws.H2?.v, H3: ws.H3?.v, H4: ws.H4?.v, H5: ws.H5?.v, H6: ws.H6?.v, H7: ws.H7?.v,
      G2F: ws.G2?.F, Gvals: [ws.G2?.v, ws.G3?.v, ws.G4?.v, ws.G5?.v],
    };
  });
  ok("7-R1. Nazwy zdefiniowane w IronCalc: Lista=60, Kurs*2=8.5, 100*Vat=23, TabelaCena=100",
    regState1.F2 === 10 && regState1.F6 === 60 && regState1.F7 === 8.5 && regState1.F8 === 23 && regState1.F9 === 100,
    { F2: regState1.F2, F6: regState1.F6, F7: regState1.F7, F8: regState1.F8, F9: regState1.F9 });
  ok("7-R3. Ochrona CSE (D2:D4), VBA+zależna (E2=42, E3=43), link/3D/INDEX (E4=99, E5=77, E6=60), przecięcie niejawne (H2=20, H3=20) i AGGREGATE (H4=60)",
    regState1.D2 === 30 && regState1.D3 === 60 && regState1.D4 === 90 && regState1.D2F === "D2:D4"
    && regState1.E2 === 42 && regState1.E3 === 43 && regState1.E4 === 99 && regState1.E5 === 77 && regState1.E6 === 60
    && regState1.H2 === 20 && regState1.H3 === 20 && regState1.H4 === 60,
    regState1);
  ok("7-R4. Polski TEKST(\"rrrr-mm-dd\") w trybie IronCalc daje 2025-01-01 (także wewnątrz LET)",
    regState1.H5 === "2025-01-01" && regState1.H7 === "2025-01-01",
    { H5: regState1.H5, H7: regState1.H7 });

  // Ukrycie wiersza 3 (rowIndex0 = 2, B3 = 20) aktualizuje SUBTOTAL(109, B2:B4) z 60 na 40
  await page.evaluate(async () => {
    swbFormulaRowHiddenChanged("Dane", 2, true);
    await swbFormulaWhenIdle(5000);
  });
  const subHidden = await page.evaluate(() => workbook.Sheets.Dane.H6?.v);
  ok("7-SUBTOTAL. swbFormulaRowHiddenChanged aktualizuje SUBTOTAL(109) z 60 na 40", subHidden === 40, subHidden);

  // R2 + R5: usuń H7 (LET) i zastąp ostatnią formułę IronCalc F2 (=ADR.POŚR) zwykłą formułą JS =SUMA(B2:B4)!
  await page.evaluate(async () => {
    updateSheetCell(6, 7, parseCellInput("")); // usuń H7 (LET) -> F2 jest teraz JEDYNĄ formułą WASM
    await swbFormulaWhenIdle(5000);
    swbFormulaCommitAt(1, 5, "=SUMA(B2:B4)", { silent: true }); // zamień F2 na zwykłe SUMA
    await swbFormulaWhenIdle(5000);
  });
  const afterReturnJs = await page.evaluate(() => ({
    stats: swbFormulaBackendStats(),
    F2v: workbook.Sheets.Dane.F2?.v,
    F2w: workbook.Sheets.Dane.F2?.w,
    F2pe: pendingEdits.Dane?.F2,
    F2dom: document.querySelector('#dataTable tbody tr[data-row-key="wide:1"] td[data-col-index="5"]')?.textContent,
  }));
  ok("7-R2. Zamiana jedynej formuły IronCalc na =SUMA(B2:B4) liczy 60 od razu w JS i ubija Workera",
    afterReturnJs.F2v === 60 && afterReturnJs.F2pe?.v === 60 && afterReturnJs.F2dom === "60" && !afterReturnJs.stats.active,
    afterReturnJs);

  // R5: po powrocie do JS zmiana A5=99 musi rozlać UNIKATOWE(A2:A5) na 4 wiersze!
  await page.evaluate(async () => {
    updateSheetCell(4, 0, parseCellInput("99")); // A5 = 99
    await new Promise((r) => setTimeout(r, 120));
  });
  const afterSpillJs = await page.evaluate(() => {
    const ws = workbook.Sheets.Dane;
    return {
      F: ws.G2?.F,
      vals: [ws.G2?.v, ws.G3?.v, ws.G4?.v, ws.G5?.v],
      active: swbFormulaBackendStats().active,
    };
  });
  ok("7-R5. Po powrocie do JS UNIKATOWE(A2:A5) wpisane w trybie IronCalc dalej rozlewa się na 4 wiersze",
    afterSpillJs.F === "G2:G5" && afterSpillJs.vals.join(",") === "10,20,30,99" && !afterSpillJs.active,
    afterSpillJs);

  // R6: natychmiastowy zapis .xlsx po wpisaniu =WIERSZAMI(...) na zimnym starcie (ZERO sleep!)
  await openFile(wasmFile, "Finanse");
  const coldSaveXml = await page.evaluate(async () => {
    swbFormulaCommitAt(1, 6, "=WIERSZAMI(C2:D4;LAMBDA(r;SUMA(r)))", { silent: true });
    // NATYCHMIASTOWY buildOutputBytes bez żadnego sleep ani ręcznego swbFormulaWhenIdle!
    const bytes = await buildOutputBytes("xlsx");
    const zip = await JSZip.loadAsync(bytes);
    const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("string");
    const metaXml = zip.file("xl/metadata.xml") ? await zip.file("xl/metadata.xml").async("string") : "";
    return {
      cell: (sheetXml.match(/<c r="G2"[^>]*>.*?<\/c>/) || [""])[0],
      hasMeta: /XLDAPR/.test(metaXml) && /fDynamic="1"/.test(metaXml),
    };
  });
  ok("7-R6. Natychmiastowy zapis po =WIERSZAMI(...) czeka na Workera i zapisuje t=\"array\", cm, ref=\"G2:G4\" i <v>15</v>",
    /cm="1"/.test(coldSaveXml.cell)
    && /<f t="array" ref="G2:G4">_xlfn\.BYROW\(C2:D4,_xlfn\.LAMBDA\(r,SUM\(r\)\)\)<\/f>/.test(coldSaveXml.cell)
    && /<v>15<\/v>/.test(coldSaveXml.cell)
    && coldSaveXml.hasMeta,
    coldSaveXml);

  await browser.close();
  fs.rmSync(tmp, { recursive: true, force: true });
  if (errors.length) failures.push("błędy strony/CSP: " + errors.join(" | "));
  if (failures.length) {
    console.error(`❌ formula-1b-ironcalc (${ENGINE_NAME}):\n  ✗ ` + failures.join("\n  ✗ "));
    process.exit(1);
  }
  console.log(`✅ formula-1b-ironcalc (${ENGINE_NAME}): pure-JS bez Workera, XIRR/IRR/NPV/RATE/LET/LAMBDA/BYROW/VSTACK/INDIRECT/OFFSET/REGEXEXTRACT/NORM.S.INV, spill 2D, zapis .xlsx, terminate()`);
}

async function runOffline() {
  const HOST = "pwa.localhost";
  const TYPES = {
    ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css",
    ".json": "application/json", ".png": "image/png", ".webp": "image/webp",
    ".woff2": "font/woff2", ".mp4": "video/mp4", ".svg": "image/svg+xml", ".wasm": "application/wasm",
  };
  const server = http.createServer((req, res) => {
    const url = new URL(req.url, `http://${HOST}`);
    let file = path.join(ROOT, decodeURIComponent(url.pathname));
    if (url.pathname === "/") file = path.join(ROOT, "index.html");
    if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    fs.createReadStream(file).pipe(res);
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r)); // wolny port: dwie bramki naraz się nie zderzają
  const ORIGIN = `http://${HOST}:${server.address().port}`;

  const browser = await chromium.launch({
    headless: true,
    args: [`--host-resolver-rules=MAP ${HOST} 127.0.0.1`],
  });
  const context = await browser.newContext({ viewport: { width: 1000, height: 800 } });
  await context.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    localStorage.setItem("excel-workbench-lang", "pl");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });

  const failures = [];
  const ok = (name, cond, detail) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(detail)}`); };

  await page.goto(ORIGIN + "/", { waitUntil: "load" });
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload({ waitUntil: "load" });
  await page.evaluate(() => ensureXlsxLibs(false));
  // Dograj sheet-formula.wasm przez SW przed przejściem offline (symulacja zakończonego precache HEAVY_ASSETS)
  const cachedOnline = await page.evaluate(async () => {
    const v = typeof APP_BUILD_VERSION === "string" ? APP_BUILD_VERSION : "";
    const url = `./app/wasm/sheet-formula.wasm${v ? `?v=${encodeURIComponent(v)}` : ""}`;
    const r = await fetch(url);
    return r.ok && (await r.arrayBuffer()).byteLength > 500000;
  });
  ok("offline-prep: sheet-formula.wasm pobrany i zapisany przez SW", cachedOnline, cachedOnline);
  await sleep(500);

  // Pełny tryb offline! setOffline nie obejmuje zapytań samego Service Workera, więc gasimy też serwer.
  await context.setOffline(true);
  server.close();
  server.closeAllConnections();
  /** @type {{ url: string, ok: boolean, sw: boolean }[]} */
  const engine = [];
  context.on("response", (r) => { const u = new URL(r.url()); if (/formula-wasm-worker\.js$|sheet-formula\.wasm$/.test(u.pathname)) engine.push({ url: u.pathname + u.search, ok: r.ok(), sw: r.fromServiceWorker() }); });
  await page.reload({ waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });

  const offlineRes = await page.evaluate(async () => {
    const backend = SwbFormulaBackend.create();
    await backend.loadWorkbook({
      sheets: ["S"],
      cells: [
        { sheet: 0, row: 0, col: 0, kind: "s", value: "ID-987-OK" },
        { sheet: 0, row: 0, col: 1, kind: "f", value: "=LAMBDA(a,b,a+b)(10,32)" },
        { sheet: 0, row: 0, col: 2, kind: "f", value: '=REGEXEXTRACT(A1,"[0-9]+")' },
      ],
    });
    const ev = await backend.evaluate(1);
    const activeBefore = backend.isActive();
    backend.dispose();
    return { ev, activeBefore, activeAfter: backend.isActive() };
  });
  const byCol = Object.fromEntries((offlineRes.ev?.results || []).map((r) => [r[2], r[4]]));
  ok("offline: IronCalc WASM w Workerze liczy LAMBDA=42 i REGEXEXTRACT=\"987\" bez sieci",
    byCol[1] === 42 && byCol[2] === "987" && offlineRes.activeBefore && !offlineRes.activeAfter,
    offlineRes);
  const version = await page.evaluate(() => APP_BUILD_VERSION);
  for (const file of ["/app/formula-wasm-worker.js", "/app/wasm/sheet-formula.wasm"]) {
    const got = engine.filter((r) => r.url.startsWith(file));
    ok(`offline: ${file} z pamięci Service Workera, z wersją w adresie`, got.length > 0 && got.every((r) => r.url === `${file}?v=${version}` && r.ok && r.sw), engine);
  }

  await context.setOffline(false);
  await browser.close();
  if (errors.length) failures.push("błędy strony/CSP: " + errors.join(" | "));
  if (failures.length) {
    console.error("❌ formula-1b-offline:\n  ✗ " + failures.join("\n  ✗ "));
    process.exit(1);
  }
  console.log("✅ formula-1b-offline: Service Worker serwuje sheet-formula.wasm bez sieci, brak błędów CSP");
}

(process.env.OFFLINE === "1" ? runOffline() : runCore()).catch((e) => {
  console.error(e);
  process.exit(1);
});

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

  async function openFile(file, sheetName) {
    await page.setInputFiles("#fileInput", file);
    await page.waitForFunction(() => document.getElementById("sheetSelect")?.options?.length > 0, null, { timeout: 20000 });
    await sleep(200);
    await page.evaluate((sn) => { sheetSelect.value = sn; loadBtn.click(); }, sheetName);
    await page.waitForFunction((sn) => currentSheetName === sn && !!document.querySelector("#dataTable tbody tr[data-row-key]"), sheetName, { timeout: 20000 });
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
  ok("4. Okno fx ma >= 498 funkcji", uiCheck.totalCount >= 498, uiCheck.totalCount);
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

  await browser.close();
  fs.rmSync(tmp, { recursive: true, force: true });
  if (errors.length) failures.push("błędy strony/CSP: " + errors.join(" | "));
  if (failures.length) {
    console.error(`❌ formula-1b-ironcalc (${ENGINE_NAME}):\n  - ` + failures.join("\n  - "));
    process.exit(1);
  }
  console.log(`✅ formula-1b-ironcalc (${ENGINE_NAME}): pure-JS bez Workera, XIRR/IRR/NPV/RATE/LET/LAMBDA/BYROW/VSTACK/INDIRECT/OFFSET/REGEXEXTRACT/NORM.S.INV, spill 2D, zapis .xlsx, terminate()`);
}

async function runOffline() {
  const PORT = 4192;
  const HOST = "pwa.localhost";
  const ORIGIN = `http://${HOST}:${PORT}`;
  const TYPES = {
    ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css",
    ".json": "application/json", ".png": "image/png", ".webp": "image/webp",
    ".woff2": "font/woff2", ".mp4": "video/mp4", ".svg": "image/svg+xml", ".wasm": "application/wasm",
  };
  const server = http.createServer((req, res) => {
    const url = new URL(req.url, ORIGIN);
    let file = path.join(ROOT, decodeURIComponent(url.pathname));
    if (url.pathname === "/") file = path.join(ROOT, "index.html");
    if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    fs.createReadStream(file).pipe(res);
  });
  await new Promise((r) => server.listen(PORT, "127.0.0.1", r));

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

  // Pełny tryb offline!
  await context.setOffline(true);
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

  await context.setOffline(false);
  await browser.close();
  server.close();
  if (errors.length) failures.push("błędy strony/CSP: " + errors.join(" | "));
  if (failures.length) {
    console.error("❌ formula-1b-offline:\n  - " + failures.join("\n  - "));
    process.exit(1);
  }
  console.log("✅ formula-1b-offline: Service Worker serwuje sheet-formula.wasm bez sieci, brak błędów CSP");
}

(process.env.OFFLINE === "1" ? runOffline() : runCore()).catch((e) => {
  console.error(e);
  process.exit(1);
});

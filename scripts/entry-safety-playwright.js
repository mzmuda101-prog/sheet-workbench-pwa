// entry-safety-playwright.js — Wpisywanie nie trafia w cudzy wiersz, nie zapisuje po cichu złej daty i nie gubi kartki.
//
// Każda część (A, B…) to osobny punkt raportu zwiadu z 2026-12-22 i dostaje świeżo wczytany plik.
// ENGINE=chromium|webkit, MOBILE=1 (390 px, dotyk), ONLY=A,B — tylko wybrane części.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const fs = require("fs");
const os = require("os");
const { spawnSync } = require("child_process");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const settled = require("./table-settled");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const ENGINE = process.env.ENGINE || (MOBILE ? "webkit" : "chromium");
const ONLY = (process.env.ONLY || "").split(",").filter(Boolean);
const VENV_PY = path.join(__dirname, "..", ".venv/bin/python");
const PY = fs.existsSync(VENV_PY) ? VENV_PY : "python3";

// Arkusz „Obieg” (Nr. + 3 cykle osoba/od/do) i „Lista” (klucz powtórzony, pusty i jedyny).
// Wersja 2 tego samego pliku: bez wiersza 005 i bez pierwszej „Ewa Lis”. Wersja 3: daty liczone od 1904.
// Wersja 4: te same numery u innych osób i zamienione kolumny Osoba/Miejsce. Wersja 5: bez 005, „Osoba2” już zajęta.
function makeFiles(dir) {
  const py = spawnSync(PY, ["-I", "-c", `
import sys, os, datetime as d
from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule
def book(v):
    wb = Workbook(); ws = wb.active; ws.title = "Obieg"
    ws.append(["Nr.", "Osoba", "od", "do", "Osoba2", "od2", "do2", "Osoba3", "od3", "do3"])
    for n in range(1, 25):
        if v in (2, 5) and n == 5: continue
        row = [n, "Osoba %02d" % n, d.datetime(2026, 3, n), None] + [None] * 6
        if n % 4 == 0: row[3] = d.datetime(2026, 4, n)
        if n % 6 == 0: row[1] = row[2] = row[3] = None
        if v == 4: row[1] = "Inna %02d" % n
        if v == 5: row[4] = "Cudza"
        ws.append(row)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).number_format = "000"
        for c in (3, 4, 6, 7, 9, 10): ws.cell(r, c).number_format = "dd\\\\.mm\\\\.yyyy"
    li = wb.create_sheet("Lista"); li.append(["Osoba", "Ilość", "Data", "Miasto"])
    rows = [("Jan Kowalski", 1, 1, "Opole"), ("Ewa Lis", 2, 2, "Opole"), (None, 3, 3, "Radom"), ("Ewa Lis", 4, 4, "Radom"),
            ("Anna Nowak", 5, 5, None), ("Piotr Zając", 6, 6, "Opole"), ("Ola Maj", 7, 7, "Radom"), ("Iza Kos", 8, 8, "Opole")]
    for i, (o, n, day, m) in enumerate(rows):
        if v == 2 and i == 1: continue
        li.append([o, n, d.datetime(2026, 5, day), m]); li.cell(li.max_row, 3).number_format = "dd\\\\.mm\\\\.yyyy"
    li.conditional_formatting.add("B2:B20", CellIsRule(operator="greaterThan", formula=["100"], fill=PatternFill(bgColor="FFFF0000")))
    po = wb.create_sheet("Pomyłki"); po.append(["Osoba", "Data"]) # „5.12” wpisane dawniej jako liczba: 5.01.1900
    for i, o in enumerate(["Jan", "Ewa", "Ola", "Iza"]): po.append([o, 5.12 + i]); po.cell(po.max_row, 2).number_format = "dd\\\\.mm\\\\.yyyy"
    nr = wb.create_sheet("Nowy rok"); nr.append(["Nr."]) # te same numery, ale bez 005, więc o wiersz wyżej
    for n in range(1, 25):
        if n != 5: nr.append([n]); nr.cell(nr.max_row, 1).number_format = "000"
    wy = wb.create_sheet("Wydania"); kol = ["Miejsce", "Osoba"] if v == 4 else ["Osoba", "Miejsce"] # dwa pola danych w cyklu
    wy.append(["Nr."] + [k + x for x in ("", "2", "3") for k in kol + ["od", "do"]])
    for n in range(1, 6): wy.append([n, "x", "y", d.datetime(2026, 3, n), d.datetime(2026, 4, n)])
    ob = wb.create_sheet("Wydawanie"); ob.append(["Nr."] + [k + x for x in ("", "2") for k in ("Osoba", "od", "do")]) # nazwiska powtarzają się dopiero w obu cyklach razem
    for n in range(1, 13):
        ob.append([n] + ([] if n in (5, 6) else [["Anna Nowak", "Jan Kowalski"][n % 2], d.datetime(2026, 3, n), d.datetime(2026, 4, n), ["Jan Kowalski", "Ewa Lisek"][n % 2], d.datetime(2026, 5, n), None])); ob.cell(ob.max_row, 1).number_format = "000"
    if v == 3: wb.epoch = CALENDAR_MAC_1904
    os.makedirs(os.path.join(sys.argv[1], "v%d" % v), exist_ok=True)
    wb.save(os.path.join(sys.argv[1], "v%d" % v, "obieg.xlsx"))
for v in range(1, 6): book(v)
`, dir], { encoding: "utf8" });
  if (py.status !== 0) throw new Error("openpyxl: " + py.stderr);
}

const failures = [];
const ok = (name, cond, got) => { if (!cond) failures.push(`${name} — dostałem: ${JSON.stringify(got)}`); };

async function run() {
  const dir = process.env.KEEP_DIR || fs.mkdtempSync(path.join(os.tmpdir(), "swb-entry-safety-")); // KEEP_DIR: zostaw pliki do ręcznego sprawdzenia
  makeFiles(dir);
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext(MOBILE
    ? { serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 }
    : { serviceWorkers: "block", viewport: { width: 1280, height: 860 } });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  page.setDefaultTimeout(8000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);

  // fresh = nowa strona (jak odświeżenie); inaczej plik wczytany w tej samej sesji
  const load = async (sheet, { v = 1, fresh = true, keep = false, name = "obieg.xlsx" } = {}) => {
    if (fresh) {
      await page.goto(APP_URL, { waitUntil: "load" });
      await page.evaluate((k) => { if (!k) localStorage.removeItem("excel-workbench-entry"); document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); }, keep);
    }
    await page.evaluate(() => { window.__wbBefore = workbook; });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: fs.readFileSync(path.join(dir, `v${v}`, "obieg.xlsx")) });
    await page.waitForFunction(() => workbook && workbook !== window.__wbBefore && currentDisplayModel && document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await showSheet(sheet);
    await page.evaluate(() => { sheetEditUi.setMode("edit"); });
    await settled(page);
  };
  const showSheet = async (sheet) => {
    await page.evaluate((s) => { if (currentSheetName !== s) { sheetSelect.value = s; loadBtn.click(); } }, sheet);
    await page.waitForFunction((s) => currentSheetName === s && currentDisplayModel && currentDisplayModel.mode === "wide", sheet);
    await settled(page);
  };
  const st = () => page.evaluate(() => { const s = window.__entry.state(); return { step: s.step, row: s.target ? (s.target.newRow ? "new" : s.target.rowIndex0 + 1) : null, fields: s.fields, queue: s.queue }; });
  const step = (s) => page.waitForFunction((x) => window.__entry.state().step === x, s);
  // na wąskim telefonie dymek potrafi zasłonić dolne przyciski — człowiek go odrzuca, test też
  const noToasts = () => page.evaluate((m) => { if (m) document.querySelectorAll(".toast").forEach((x) => x.remove()); }, MOBILE);
  const openEntry = async (keyCol) => {
    await noToasts();
    await page.evaluate(() => window.__entry.open());
    await page.waitForSelector("#entryOverlay:not(.hidden) #enStage > *");
    if (keyCol !== undefined && (await page.evaluate(() => window.__entry.ui.keyCol)) !== keyCol) {
      await page.evaluate(() => document.getElementById("enSettingsBtn").click());
      await page.selectOption("#enKeyCol", String(keyCol));
      await page.evaluate(() => document.getElementById("enSettingsBtn").click());
    }
  };
  const closeEntry = () => page.evaluate(() => window.__entry.close());
  // wybór wiersza po numerze Excela (gdy klucz się powtarza albo jest pusty)
  const pickRow = async (q, row) => {
    await noToasts();
    await page.fill("#enTargetInput", q);
    if (row) await page.click(`#enCandidates [data-en-row="${row - 1}"]`); else await page.press("#enTargetInput", "Enter");
  };
  const allFields = async () => { if (await page.$("#enSmartOff")) await page.click("#enSmartOff"); };
  // wartość komórki po kluczu: { wiersz Excela: tekst } dla kolumny
  const colOf = (ref) => page.evaluate((c) => {
    const ws = workbook.Sheets[currentSheetName], out = {};
    for (let r = 2; r < 40; r++) { const x = ws[c + r]; if (x && x.v != null && x.v !== "") out[r] = x.v instanceof Date ? `${x.v.getFullYear()}-${x.v.getMonth() + 1}-${x.v.getDate()}` : x.v; }
    return out;
  }, ref);
  const rowOps = async (kind, row) => {
    await page.evaluate(async ([k, r]) => { setFocusedCell(`wide:${r - 1}`, 0); await swbRowOpsUi.run(k, "row", "before"); }, [kind, row]);
    await settled(page);
  };
  const undo = async (what) => { await page.evaluate((w) => { if (w === "undo") undoLast(); else redoLast(); }, what); await page.waitForFunction(() => !swbSheetOpsUi.isBusy()); await settled(page); };
  const commitCard = async () => {
    await page.click("#enReviewBtn"); await step(3);
    for (const cb of await page.$$("#entryOverlay [data-en-overwrite]")) await cb.check();
    await page.click("#enCommitBtn");
  };
  const toasts = () => page.evaluate(() => [...document.querySelectorAll(".toast .toast-msg")].map((e) => e.textContent).join(" | "));

  const parts = {
    // A. Otwarta kartka idzie za swoim wierszem: wstawienie, Cofnij, Ponów; usunięty wiersz = ponowny wybór.
    async A() {
      await load("Obieg"); await openEntry();
      await pickRow("020"); await step(2); await allFields();
      await page.fill("#enF4", "Moja Osoba"); await closeEntry();
      const nr = async () => page.evaluate(() => { const s = window.__entry.state(); const r = s.target && window.__entry.rowAt(s.target.rowIndex0); return r ? r.values[0] : null; });
      for (const [name, act] of [["wstawienie", () => rowOps("ins", 5)], ["Cofnij", () => undo("undo")], ["Ponów", () => undo("redo")], ["usunięcie wyżej", () => rowOps("del", 3)]]) {
        await act(); await openEntry();
        const s = await st();
        ok(`A. ${name}: kartka nadal dla 020`, (await nr()) === 20 && s.fields[4] === "Moja Osoba", { nr: await nr(), s });
        await closeEntry();
      }
      await openEntry();
      if ((await st()).step === 2) await commitCard();
      await step(1);
      const e = await colOf("E");
      const a = await colOf("A");
      ok("A. wpis tylko przy 020", Object.keys(e).filter((r) => e[r] === "Moja Osoba").map((r) => a[r]).join() === "20", { e });

      // wiersz kartki usunięty: nic nie zgadujemy, wpisane pola czekają na ponowny wybór
      await pickRow("010"); await step(2); await allFields();
      await page.fill("#enF7", "Do Zgubienia"); await closeEntry();
      const gone = Object.keys(await colOf("A")).find((r) => a[r] === 10);
      await rowOps("del", Number(gone)); await openEntry();
      const lost = await st();
      ok("A. usunięty wiersz: kartka stoi na wyborze", lost.step === 1 && lost.row === null, lost);
      ok("A. usunięty wiersz: widać, co było wpisane", /010/.test(await page.textContent("#enStage")) && /Do Zgubienia/.test(await page.textContent("#enStage")), await page.textContent("#enStage"));
      await page.press("#enTargetInput", "Enter");
      ok("A. sam Enter nie wybiera za człowieka", (await st()).step === 1, await st());
      if (lost.step === 1) {
        await page.click("#enDraftResume");
        await pickRow("011"); await step(2);
        ok("A. po wyborze wracają wpisane pola", (await nr()) === 11 && (await st()).fields[7] === "Do Zgubienia", await st());
      }
    },

    // B. Kolejka po wstawieniu i usunięciu: te same karty co na liście.
    async B() {
      await load("Obieg"); await openEntry();
      await pickRow("010, 011, 012"); await step("queue"); await closeEntry();
      await rowOps("ins", 4); await openEntry();
      await page.click('[data-en-q-perrow="f7"]');
      for (const i of [0, 1, 2]) await page.fill(`[data-en-q-val="${i}"]`, `K${i}`);
      await page.click("#enQAll"); await step("queueReview"); await page.click("#enCommitBtn"); await step("queueAfter");
      const a = await colOf("A"), h = await colOf("H");
      ok("B. wartości przy 010, 011, 012", Object.entries(h).map(([r, v]) => `${a[r]}=${v}`).join() === "10=K0,11=K1,12=K2", { h, a });
      await page.click("#enQAfterEnd"); await step(1);
      // jedna pozycja znika: kolejka staje i pyta tylko o nią
      await pickRow("013, 014, 015"); await step("queue"); await closeEntry();
      await rowOps("del", Number(Object.keys(a).find((r) => a[r] === 14))); await openEntry();
      const q = (await st()).queue.items.map((x) => (Number.isInteger(x.choice) ? "wiersz" : x.choice));
      ok("B. usunięta pozycja bez wiersza, reszta zostaje", JSON.stringify(q) === '["wiersz",null,"wiersz"]', q);
      ok("B. przyciski czekają na wybór", await page.$eval("#enQAll", (b) => b.disabled) && await page.$eval("#enQWalk", (b) => b.disabled), null);
      await page.selectOption('[data-en-q-choose="1"]', "skip");
      ok("B. po „Pomiń” można iść dalej", !(await page.$eval("#enQWalk", (b) => b.disabled)), null);
    },

    // C. Klucz powtórzony i pusty: wstawienie prowadzi kartkę za wierszem, a inna wersja pliku o tej samej nazwie — pyta.
    async C() {
      await load("Lista"); await openEntry(0);
      for (const [name, q, row, at] of [["powtórzony klucz", "ewa lis", 5, 6], ["pusty klucz", "Miasto:Radom", 5, 6]]) {
        await pickRow(q, row); await step(2); await page.fill("#enF3", "Kartka"); await closeEntry();
        await rowOps("ins", 2); await openEntry();
        ok(`C. ${name}: po wstawieniu wiersz ${at}`, (await st()).row === at, await st());
        await page.click("#enChangeTarget"); await step(1);
      }
      // plik v2 nie ma pierwszej „Ewa Lis”: kartka dla niej nie może trafić do drugiej, tej jedynej
      for (const fresh of [false, true]) {
        const how = fresh ? "po odświeżeniu" : "w tej samej sesji";
        await load("Lista"); await openEntry(0);
        await pickRow("ewa lis", 3); await step(2); await page.fill("#enF3", "Kartka"); await closeEntry();
        await load("Lista", { v: 2, fresh, keep: true }); await openEntry(0);
        const s = await st();
        const canResume = await page.evaluate(() => window.__entry.state().drafts?.some((d) => !d.lost) ?? !!document.querySelector("#enDraftResume"));
        ok(`C. inna wersja pliku ${how}: nie zgaduje wiersza`, s.step === 1 && !canResume, { s, canResume });
        // Piotr Zając: jedyny klucz, wiersz wyżej niż był — kartka idzie za nim
        await load("Lista"); await openEntry(0);
        await pickRow("piotr zając"); await step(2); await page.fill("#enF3", "Kartka"); await closeEntry();
        await load("Lista", { v: 2, fresh, keep: true }); await openEntry(0);
        if (await page.$("#enDraftResume")) await page.click("#enDraftResume");
        ok(`C. inna wersja pliku ${how}: jedyny klucz odnaleziony`, (await st()).row === 6 && (await st()).fields[3] === "Kartka", await st());
        await closeEntry();
      }
    },

    // D. Zgoda na nadpisanie dotyczy tego, co było widać; Cofnij oddaje kartkę kolejce; szkic z obecnej wersji nie ginie.
    async D() {
      await load("Lista"); await openEntry(0);
      await pickRow("ola maj"); await step(2); await page.fill("#enF1", "70");
      await page.click("#enReviewBtn"); await step(3); await page.check("[data-en-overwrite]"); await closeEntry();
      await page.evaluate(() => { writeCellFromInput(currentDisplayModel, getRowByKey("wide:7"), 1, "99"); renderActiveTable(); });
      await openEntry(0);
      ok("D. zmieniona wartość: zgoda od nowa", !(await page.isChecked("[data-en-overwrite]")) && await page.$eval("#enCommitBtn", (b) => b.disabled), await page.textContent("#enStage"));
      await page.check("[data-en-overwrite]"); await page.click("#enCommitBtn"); await step(1);
      // kolejka po kolei: cofnięta kartka wraca do niewpisanych
      await pickRow("jan kowalski, anna nowak"); await step("queue"); await page.click("#enQWalk"); await step(2);
      await page.fill("#enF1", "11"); await commitCard(); await page.waitForFunction(() => window.__entry.state().target?.rowIndex0 === 5);
      await page.evaluate(() => undoLast());
      const back = (await st()).queue.items.map((x) => x.state);
      ok("D. cofnięta kartka kolejki znowu czeka", back.join() === "pending,pending", back);

      // szkic zapisany przez v1.16.23 (bez informacji, czyj to wiersz)
      const old = (rowIndex0, query) => page.evaluate(([r, q]) => {
        const x = { options: {}, scopes: { "obieg.xlsx\tLista": { keyCol: 0, fieldOrder: [0, 1, 2, 3], selected: [0, 1, 2, 3], pinned: {}, at: Date.now(),
          draft: { target: { rowIndex0: r }, fields: { 3: "Stara" }, notes: {}, query: q, savedAt: Date.now() }, queue: null } } };
        localStorage.setItem("excel-workbench-entry", JSON.stringify(x));
      }, [rowIndex0, query]);
      await load("Lista"); await closeEntry(); await old(5, "anna nowak");
      await openEntry(0);
      ok("D. stary szkic zgodny z wierszem wraca od razu", await page.evaluate(() => window.__entry.state().drafts?.[0]?.lost === false), await page.textContent("#enStage"));
      await load("Lista"); await old(2, "anna nowak"); await openEntry(0);
      ok("D. stary szkic przy cudzym wierszu pyta o wiersz", await page.evaluate(() => window.__entry.state().drafts?.[0]?.lost === true) && /Stara/.test(await page.textContent("#enStage")), await page.textContent("#enStage"));
    },

    // E. Kolumna wstawiona obok i usunięta: pola idą za swoją kolumną; kartka kolejki wraca po odświeżeniu.
    async E() {
      await load("Lista"); await openEntry(0);
      await pickRow("ola maj"); await step(2); await page.fill("#enF3", "Kielce"); await closeEntry();
      const col = async (kind, c) => { await page.evaluate(async ([k, x]) => { setFocusedCell("wide:3", x); await swbRowOpsUi.run(k, "col", "before"); }, [kind, c]); await settled(page); await openEntry(); };
      await col("ins", 1);
      ok("E. kolumna wstawiona: „Miasto” dalej w Mieście", (await st()).fields[4] === "Kielce" && Object.keys((await st()).fields).length === 1, await st());
      await closeEntry(); await col("del", 4);
      const s = await st();
      ok("E. kolumna usunięta: wpis nie trafia do innej", !Object.values(s.fields).includes("Kielce") && /Kielce/.test(await toasts()), { s, t: await toasts() });
      if (await page.$("#enChangeTarget")) await page.click("#enChangeTarget");

      await load("Lista"); await openEntry(0);
      await pickRow("jan kowalski, anna nowak"); await step("queue"); await page.click("#enQWalk"); await step(2);
      await page.fill("#enF1", "55"); await page.click('[data-en-q-jump="1"]'); await page.fill("#enF1", "66");
      await closeEntry(); await load("Lista", { keep: true }); await openEntry(0);
      await page.click("#enQueueDraftResume"); await step("queue"); await page.click("#enQWalk"); await step(2);
      const one = (await st()).fields[1]; await page.click('[data-en-q-jump="1"]');
      ok("E. obie zaczęte kartki kolejki wracają", one === "55" && (await st()).fields[1] === "66", [one, await st()]);
    },

    // F. Data bez roku w kolumnie dat: bieżący rok i pełna data przed zapisem; w styczniu „28.12” → poprzedni rok jednym ruchem.
    async F() {
      const FIX = "#enStage .en-date-fix", FULL = "05.12.2026", ISO = "2026-12-5";
      const will = async (name, sel, full = FULL) => ok(name, (await page.textContent(sel)).includes(`Zapisze się jako: ${full}`) && !(await page.$(FIX)), await page.textContent("#enStage"));
      const shows = async (name) => ok(name, (await page.$$eval("#enStage .en-after", (l) => l.map((x) => x.textContent))).every((x) => x === FULL) && !(await page.$("#enStage .en-warn:not([hidden])")), await page.textContent("#enStage"));
      const oneFix = async (name, v) => ok(name, (await page.$$eval(FIX, (l) => l.map((b) => b.dataset.v))).join() === v, await page.textContent("#enStage"));
      await page.clock.install({ time: new Date(2026, 11, 10, 9) });
      await load("Lista"); await openEntry(0);
      await pickRow("jan kowalski"); await step(2); await page.fill("#enF1", "5.12");
      ok("F. karta: w kolumnie liczb „5.12” zostaje liczbą", !(await page.textContent("#enP1")).includes("2026"), await page.textContent("#enP1"));
      await page.fill("#enF1", ""); await page.fill("#enF2", "5.12"); await will("F. karta: pełna data pod polem", "#enP2");
      await page.click("#enReviewBtn"); await step(3); await shows("F. karta: pełna data w podglądzie");
      await page.check("[data-en-overwrite]"); await page.click("#enCommitBtn"); await step(1);
      ok("F. karta: w arkuszu 5 grudnia", (await colOf("C"))[2] === ISO, await colOf("C"));
      // kolejka zwykłych pól: wspólne i „inne w każdym wierszu”
      await pickRow("piotr zając, ola maj"); await step("queue"); await page.fill("#enQF2", "5 gru"); await will("F. kolejka: pełna data pod polem wspólnym", "#enQF2 + .en-preview");
      await page.click('[data-en-q-perrow="f2"]'); await page.fill('[data-en-q-val="0"]', "5/12"); await will("F. kolejka: pełna data przy wierszu", "#enQList");
      await page.click("#enQAll"); await step("queueReview"); await page.check("#enQOverwrite"); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("F. kolejka: w arkuszu 5 grudnia tylko w tym wierszu", (await colOf("C"))[7] === ISO && (await colOf("C"))[8] === "2026-5-7", await colOf("C"));

      await load("Obieg"); await openEntry();
      await pickRow("003"); await step(2); await page.fill("#enSmartDate", "5.12"); await will("F. Zdaj: pełna data pod polem", "#enSmartNotes");
      await page.press("#enSmartDate", "Enter"); await step(3); await shows("F. Zdaj: pełna data w podglądzie");
      await page.keyboard.press("Enter"); await step(1); // tyle samo ruchów co z pełną datą
      ok("F. Zdaj: w arkuszu 5 grudnia", (await colOf("D"))[4] === ISO, await colOf("D"));
      await pickRow("001, 002"); await step("queue"); await page.click('[data-en-q-action="close"]');
      await page.fill("#enQSmartDate", "5.12"); await will("F. kolejka Zdaj: pełna data pod polem", "#enQSmartDate + .en-preview");
      await page.click("#enQAll"); await step("queueReview"); await shows("F. kolejka Zdaj: pełna data w podglądzie"); await page.click("#enCommitBtn"); await step("queueAfter");
      const d = await colOf("D");
      ok("F. kolejka Zdaj: w arkuszu 5 grudnia", d[2] === ISO && d[3] === ISO, d);
      await page.click("#enQAfterEnd"); await step(1);
      await pickRow("007"); await step(2); await page.fill("#enSmartDate", "31.04");
      ok("F. nieistniejący dzień nadal ostrzega", /nie wygląda na datę/.test(await page.textContent("#enSmartNotes")), await page.textContent("#enSmartNotes"));

      // styczeń: „28.12” to miniony grudzień, a nie następny
      await page.clock.setSystemTime(new Date(2027, 0, 5, 9));
      const BACK = "28.12.2026";
      await load("Lista"); await openEntry(0);
      await pickRow("jan kowalski"); await step(2); await page.fill("#enF2", "28.12"); await oneFix("F. styczeń, karta: poprzedni rok pod polem", BACK);
      await page.click("#enReviewBtn"); await step(3); await page.check("[data-en-overwrite]"); await oneFix("F. styczeń, karta: poprzedni rok w podglądzie", BACK);
      await page.click(FIX);
      ok("F. styczeń, karta: pełna data, zgoda od nowa", (await st()).fields[2] === BACK && !(await page.isChecked("[data-en-overwrite]")), await st());
      await load("Obieg"); await openEntry();
      await pickRow("003"); await step(2); await page.fill("#enSmartDate", "28.12"); await oneFix("F. styczeń, Zdaj: poprzedni rok pod datą", BACK);
      await page.press("#enSmartDate", "Enter"); await step(3); await oneFix("F. styczeń, Zdaj: poprzedni rok w podglądzie", BACK);
      await page.keyboard.press("Enter"); // Enter tylko poprawia, dopiero następny zapisuje
      ok("F. styczeń, Zdaj: pierwszy Enter nie zapisuje", (await st()).step === 3 && !(await colOf("D"))[4], await st());
      await page.keyboard.press("Enter"); await step(1);
      ok("F. styczeń, Zdaj: w arkuszu 28 grudnia 2026", (await colOf("D"))[4] === "2026-12-28", await colOf("D"));
      await pickRow("001, 002"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.fill("#enQSmartDate", "28.12");
      await page.click("#enQAll"); await step("queueReview"); await oneFix("F. styczeń, kolejka Zdaj: jedna poprawka dla wszystkich", BACK);
      await page.keyboard.press("Enter"); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("F. styczeń, kolejka Zdaj: w arkuszu 28 grudnia 2026", (await colOf("D"))[2] === "2026-12-28", await colOf("D"));
      // bez kroku „Sprawdź”: podejrzana data i tak zatrzymuje na podglądzie, zwykła bez roku nie
      await page.click("#enQAfterEnd"); await step(1);
      await page.evaluate(() => { window.__entry.ui.options.confirmStep = false; });
      await pickRow("007"); await step(2); await page.fill("#enSmartDate", "28.12"); await page.press("#enSmartDate", "Enter"); await step(3);
      ok("F. bez podglądu: data z przyszłości nie zapisuje się od razu", !(await colOf("D"))[8], await st());
      await page.click("#enBackBtn"); await step(2); await page.fill("#enSmartDate", "4.01"); await page.press("#enSmartDate", "Enter"); await step(1);
      ok("F. bez podglądu: „4.01” zapisuje się od razu", (await colOf("D"))[8] === "2027-1-4", await colOf("D"));

      // kolumna dat z samymi pomyłkami typu 5.01.1900: bez „W tej kolumnie są liczby”
      await load("Pomyłki"); await openEntry(0);
      await pickRow("jan"); await step(2); await page.fill("#enF1", "4.01.2027");
      ok("F. kolumna z datami 1900: bez mylącego ostrzeżenia", !(await page.$("#enP1 .en-warn")), await page.textContent("#enP1"));
      await page.click("#enReviewBtn"); await step(3); ok("F. kolumna z datami 1900: podgląd bez ostrzeżenia", !(await page.$(".en-change .en-warn")), await page.textContent("#enStage"));
      await page.clock.setSystemTime(new Date());
    },

    // G. Zdanie przed wydaniem i rok z pomyłki: ostrzeżenie w karcie i kolejce, zapis nadal możliwy.
    async G() {
      const warn = async (name, re, sel = "#enStage") => ok(name, re.test(await page.$$eval(`${sel} .en-warn`, (l) => l.filter((x) => x.offsetParent).map((x) => x.textContent).join(" | "))), await page.textContent("#enStage"));
      const ORDER = /01\.02\.2026.*wcześniej/, YEAR = /Rok 2206/;
      await load("Obieg"); await openEntry();
      for (const [q, date, re, name] of [["003", "1.02.2026", ORDER, "zdanie przed wydaniem"], ["007", "5.04.2206", YEAR, "rok 2206"]]) {
        await pickRow(q); await step(2); await page.fill("#enSmartDate", date); await warn(`G. Zdaj, ${name}: pod polem`, re);
        await page.press("#enSmartDate", "Enter"); await step(3); await warn(`G. Zdaj, ${name}: w podglądzie`, re);
        await page.keyboard.press("Enter"); await step(1);
      }
      const d = await colOf("D");
      ok("G. zapis nie jest blokowany", d[4] === "2026-2-1" && d[8] === "2206-4-5", d);
      await pickRow("009"); await step(2); await page.fill("#enSmartDate", "20.04.2026");
      ok("G. zwykła data bez ostrzeżeń", !(await page.$("#enSmartNotes .en-warn")), await page.textContent("#enStage"));
      await allFields(); await page.fill("#enF3", "1.02.2026"); await warn("G. zwykła karta: pod polem", ORDER);
      await page.click("#enChangeTarget"); await step(1);
      await pickRow("001, 002"); await step("queue"); await page.click('[data-en-q-action="close"]');
      await page.fill("#enQSmartDate", "1.02.2026"); await warn("G. kolejka: przy wierszu", ORDER, "#enQList");
      await page.fill("#enQSmartDate", "5.04.2206"); await warn("G. kolejka: rok pod datą", YEAR);
      await page.click("#enQAll"); await step("queueReview"); await warn("G. kolejka: rok w podglądzie", YEAR);
      ok("G. kolejka: zapis nie jest blokowany", !(await page.$eval("#enCommitBtn", (b) => b.disabled)), null);
    },

    // H. Zaczęte Zdaj/Wydaj wraca po odświeżeniu: akcja, osoba i data; sama data domyślna to jeszcze nie kartka.
    async H() {
      await load("Obieg"); await openEntry();
      await pickRow("004"); await step(2); await page.click('[data-en-action="issue"]');
      await page.fill("#enSD0", "Zenon Test"); await page.fill("#enSmartDate", "2.06.2026");
      const saved = () => page.evaluate(() => { const r = Object.values(JSON.parse(localStorage.getItem("excel-workbench-entry") || "{}").scopes || {})[0]; return !!(r && r.draft && r.draft.smart?.date === "2.06.2026"); });
      await page.waitForFunction(() => /2\.06\.2026/.test(localStorage.getItem("excel-workbench-entry") || ""), null, { timeout: 2000 }).catch(() => {});
      ok("H. szkic zapisuje się w trakcie pisania", await saved(), null);
      await load("Obieg", { keep: true }); await openEntry(); // odświeżenie bez zamykania trybu
      if (await page.$("#enDraftResume")) await page.click("#enDraftResume");
      const got = (await st()).step === 2 ? await page.evaluate(() => [document.querySelector("#enSD0")?.value, document.querySelector("#enSmartDate")?.value, document.querySelector('[data-en-action="issue"]')?.getAttribute("aria-pressed")]) : [];
      ok("H. wracają osoba, data i Wydaj", got.join() === "Zenon Test,2.06.2026,true", got);
      if (got.length) { await commitCard(); await step(1); }
      const e = await colOf("E"), f = await colOf("F");
      ok("H. wpis przy 004", e[5] === "Zenon Test" && f[5] === "2026-6-2", { e, f });
      await pickRow("001"); await step(2); await closeEntry(); await load("Obieg", { keep: true }); await openEntry();
      ok("H. nietknięta karta nie zostawia szkicu", !(await page.$("#enDraft")), null);
    },

    // I. „Inny wiersz” nie kasuje wpisanych pól: kartka czeka i wraca, także gdy wybrać ten sam wiersz.
    async I() {
      await load("Lista"); await openEntry(0);
      await pickRow("ola maj"); await step(2); await page.fill("#enF3", "Kielce"); await page.click("#enChangeTarget"); await step(1);
      ok("I. widać, że kartka czeka", /ola maj/i.test(await page.$eval("#enDraft", (e) => e.textContent).catch(() => "")), await page.textContent("#enStage"));
      await pickRow("iza kos"); await step(2); await page.fill("#enF3", "Lublin"); await commitCard(); await step(1);
      await pickRow("ola maj"); await step(2);
      ok("I. ten sam wiersz: pola wracają", (await st()).fields[3] === "Kielce", await st());
      await page.click("#enChangeTarget"); await step(1); await page.click("#enDraftDiscard", { timeout: 1500 }).catch(() => {});
      ok("I. Odrzuć: znika", !(await page.$("#enDraft")), null);
      await pickRow("ola maj"); await step(2);
      ok("I. po Odrzuć czysta karta", !(await st()).fields[3], await st());
      await page.click("#enChangeTarget"); await step(1);
      ok("I. pusta karta nic nie zostawia", !(await page.$("#enDraft")), null);
      await load("Obieg"); await openEntry();
      await pickRow("004"); await step(2); await page.click('[data-en-action="issue"]'); await page.fill("#enSD0", "Zenon"); await page.click("#enChangeTarget"); await step(1);
      await page.click("#enDraftResume", { timeout: 1500 }).catch(() => {});
      ok("I. Wydaj też wraca", (await page.$eval("#enSD0", (e) => e.value).catch(() => "")) === "Zenon", null);
    },

    // J. Drobne: „Ostatnie wpisy” po Cofnij i Ponów, zgoda na nadpisanie z klawiatury.
    async J() {
      const log = () => page.$eval("#enLogBtn", (b) => Number(/\d+/.exec(b.textContent)[0]));
      const waitLog = (n) => page.waitForFunction((x) => Number(/\d+/.exec(document.getElementById("enLogBtn").textContent)[0]) === x, n, { timeout: 1500 }).catch(() => {});
      await load("Lista"); await openEntry(0);
      for (const [q, v] of [["jan kowalski", "11"], ["anna nowak", "55"]]) { await pickRow(q); await step(2); await page.fill("#enF1", v); await commitCard(); await step(1); }
      ok("J. dwa wpisy na liście", (await log()) === 2, await log());
      await page.locator(".toast button", { hasText: "Cofnij" }).last().click(); await waitLog(1);
      ok("J. Cofnij z dymka zdejmuje wpis z listy", (await log()) === 1, await log());
      await page.evaluate(() => redoLast()); await waitLog(2);
      ok("J. Ponów przywraca go na listę", (await log()) === 2, await log());
      await page.click("#enLogBtn");
      for (const n of [1, 0]) { await page.click("#enLogUndo", { timeout: 1500 }).catch(() => {}); await waitLog(n); }
      const b = await colOf("B");
      ok("J. „Cofnij ostatni” dwa razy cofa oba wpisy", (await log()) === 0 && b[2] === 1 && b[6] === 5, { n: await log(), b });
      await page.click("#enLogBtn");

      await pickRow("ola maj"); await step(2); await page.fill("#enF1", "70"); await page.fill("#enF3", "Kielce");
      await page.click("#enReviewBtn"); await step(3);
      const at = () => page.evaluate(() => { const a = document.activeElement; return a.id || a.dataset.enOverwrite || a.tagName; });
      ok("J. fokus na pierwszej zgodzie", (await at()) === "1", await at());
      for (let k = 0; k < 3; k++) await page.keyboard.press("Enter");
      ok("J. sam Enter nie zgadza się i nie cofa", (await st()).step === 3 && !(await page.$("[data-en-overwrite]:checked")) && (await colOf("B"))[8] === 7, await st());
      if ((await at()) === "1") for (const key of ["Space", "Enter", "Space", "Enter"]) await page.keyboard.press(key);
      ok("J. po obu zgodach fokus na „Wpisz”", (await at()) === "enCommitBtn", await at());
      if ((await at()) === "enCommitBtn") { await page.keyboard.press("Enter"); await step(1); }
      ok("J. nadpisane z klawiatury", (await colOf("B"))[8] === "70" || (await colOf("B"))[8] === 70, await colOf("B"));
      // „naraz”: ta sama zasada
      await pickRow("piotr zając, iza kos"); await step("queue"); await page.fill("#enQF1", "9"); await page.click("#enQAll"); await step("queueReview");
      const first = await at(); await page.keyboard.press("Enter");
      ok("J. kolejka: Enter bez zgody nic nie robi", first === "enQOverwrite" && (await st()).step === "queueReview" && !(await page.isChecked("#enQOverwrite")), [first, await st()]);
      await page.keyboard.press("Space"); await page.keyboard.press("Enter"); await page.keyboard.press("Enter");
      await step("queueAfter");
    },

    // K. Spisywanie: po odznaczeniu Enter idzie dalej, zamiast odhaczyć ten sam wiersz z powrotem.
    async K() {
      await load("Lista");
      await page.evaluate(() => openTranscribe()); await page.waitForSelector("#trMarkChip", { state: "visible" });
      const chip = () => page.$eval("#trMarkChip", (b) => b.getAttribute("aria-pressed"));
      await page.click("#trMarkChip"); await page.focus("#trMarkChip"); await page.keyboard.press("Enter");
      ok("K. odznaczone, fokus na „Spisane i dalej”", (await chip()) === "false" && await page.evaluate(() => document.activeElement.id) === "trMarkBtn", await page.evaluate(() => document.activeElement.id));
      // „Ukryj spisane”: odhaczenie zdejmuje wiersz z ekranu, a fokus zostaje przy znaczniku
      await page.evaluate(() => trSetHideDone(true));
      await page.focus("#trMarkChip"); await page.keyboard.press("Enter");
      ok("K. przy ukrywaniu spisanych fokus nie skacze", (await page.evaluate(() => document.activeElement.id)) === "trMarkChip", await page.evaluate(() => document.activeElement.id));
      await page.evaluate(() => closeTranscribe());
    },

    // L. Wydaj: stuknięcie obok pola zamyka listę nazwisk, a wybór z listy działa jak dotąd.
    async L() {
      const tap = (sel, o) => (MOBILE ? page.tap(sel, o) : page.click(sel, o));
      await load("Obieg"); await openEntry();
      await page.evaluate(() => { for (let i = 1; i < 7; i++) rememberColumnValue(1, `Osoba 0${i}`); }); // nazwiska z tej sesji
      await pickRow("004"); await step(2); await page.click('[data-en-action="issue"]');
      const list = page.locator(".cell-suggest:not(.hidden)");
      await tap("#enSD0"); await page.type("#enSD0", "Osoba"); await list.waitFor();
      await tap(".en-target-name"); await page.waitForTimeout(0);
      ok("L. stuknięcie obok zamyka listę", (await list.count()) === 0, null);
      await tap("#enSD0"); await page.type("#enSD0", " 0"); await list.waitFor();
      await tap(".cell-suggest:not(.hidden) > :first-child");
      ok("L. wybór z listy", /^Osoba 0\d$/.test(await page.inputValue("#enSD0")), await page.inputValue("#enSD0"));
    },

    // M. Cofnij przy innym arkuszu i Ponów po wstawieniu wiersza nie przestawiają kolejki na sąsiednie wiersze.
    async M() {
      const who = async () => { const a = await colOf("A"), e = await colOf("E"); return Object.entries(e).map(([r, v]) => `${a[r]}=${v}`).join(); };
      const all = async () => {
        await page.click('[data-en-q-pickall="all"]'); await page.fill("#enQF4", "W"); await page.click("#enQAll"); await step("queueReview");
        await page.click("#enCommitBtn"); await step("queueAfter"); await page.click("#enQAfterEnd"); await step(1);
      };
      await load("Obieg"); await openEntry();
      await pickRow("010, 011, 012, 013"); await step("queue"); await page.click("#enQWalk"); await step(2); await allFields();
      await page.fill("#enF4", "K10"); await commitCard(); await page.waitForFunction(() => window.__entry.state().queue.pos === 1); await closeEntry();
      await showSheet("Nowy rok"); await undo("undo"); await showSheet("Obieg"); await openEntry();
      if (await page.$("#enQBack")) await page.click("#enQBack");
      await step("queue"); await all();
      ok("M. Cofnij przy innym arkuszu: wpis przy 010–013", (await who()) === "10=W,11=W,12=W,13=W", await who());

      // to samo, gdy w innym arkuszu otwarto Wpisywanie: cofnięta pozycja wraca do niewpisanych
      await load("Obieg"); await openEntry();
      await pickRow("010, 011"); await step("queue"); await page.click("#enQWalk"); await step(2); await allFields();
      await page.fill("#enF4", "K10"); await commitCard(); await page.waitForFunction(() => window.__entry.state().queue.pos === 1); await closeEntry();
      await showSheet("Nowy rok"); await openEntry(); await closeEntry(); await undo("undo"); await showSheet("Obieg"); await openEntry();
      await page.click("#enQueueDraftResume"); await step("queue");
      const back = (await st()).queue.items.map((x) => `${x.choice + 1}${x.state}`).join();
      ok("M. cofnięta przy innym arkuszu znowu czeka", back === "11pending,12pending", back);

      // cofnięte „naraz” i wiersz wstawiony tam: numery nadal śledzone, więc bez pytania o każdą pozycję
      await load("Obieg"); await openEntry(); await pickRow("010, 011, 012"); await step("queue"); await page.fill("#enQF4", "W"); await page.click("#enQAll"); await step("queueReview");
      await page.click("#enCommitBtn"); await step("queueAfter"); await closeEntry();
      await showSheet("Nowy rok"); await undo("undo"); await openEntry(); await closeEntry(); await rowOps("ins", 3); await showSheet("Obieg"); await rowOps("ins", 3); await openEntry();
      await page.click("#enQueueDraftResume"); await step("queue");
      const kept = (await st()).queue.items.map((x) => x.choice + 1).join();
      ok("M. cofnięte naraz przy innym arkuszu: pozycje znają swoje wiersze", kept === "12,13,14", kept);

      await load("Obieg"); await rowOps("ins", 3); await openEntry();
      await pickRow("005"); await step(2); await allFields(); await page.fill("#enF4", "K5"); await commitCard(); await step(1);
      await pickRow("010, 011, 012"); await step("queue"); await closeEntry();
      await undo("undo"); await undo("undo"); await openEntry(); await closeEntry();
      await undo("redo"); await undo("redo"); await openEntry(); await step("queue"); await all();
      ok("M. Ponów po wstawieniu wiersza: wpis przy 010–012", (await who()) === "5=K5,10=W,11=W,12=W", await who());
    },

    // N. Pozycja kolejki bez wiersza: widać, co wpisano, i da się wskazać dowolny wiersz — także w kolejce ze starszej wersji.
    async N() {
      const rescue = async (name, i, text) => {
        ok(`N. ${name}: widać wpis`, (await page.$eval(`[data-en-q="${i}"]`, (e) => e.textContent)).includes(text), await page.textContent("#enStage"));
        await page.selectOption(`[data-en-q-choose="${i}"]`, "find", { timeout: 1500 }); await step(1); await noToasts();
        ok(`N. ${name}: przy wyborze widać, dla czego`, (await page.textContent(".en-draft")).includes(text), await page.textContent("#enStage"));
        await page.fill("#enTargetInput", "nieistniejący"); await page.press("#enTargetInput", "Enter");
        ok(`N. ${name}: tu nie powstaje nowy wiersz`, (await st()).step === 1 && !(await page.$("[data-en-new]")), await st());
        await pickRow("anna nowak"); await step("queue");
        ok(`N. ${name}: pozycja ma wskazany wiersz`, (await page.evaluate((k) => { const c = window.__entry.state().queue.items[k].choice; return Number.isInteger(c) && window.__entry.rowAt(c).values[0]; }, i)) === "Anna Nowak", (await st()).queue);
      };
      await load("Lista"); await openEntry(0);
      await page.fill("#enTargetInput", "Miasto:Radom"); await page.click("[data-en-queue-all]"); await step("queue"); await page.click("#enQWalk"); await step(2);
      await page.fill("#enF3", "Długi wpis"); await closeEntry(); await rowOps("del", 4); await openEntry(0); await step("queue");
      await rescue("usunięty wiersz", 0, "Długi wpis").catch((e) => ok("N. usunięty wiersz: da się wskazać", false, e.message.split("\n")[0]));
      if ((await st()).step === "queue" && !(await page.$eval("#enQWalk", (b) => b.disabled))) {
        await page.click("#enQWalk"); await step(2);
        const s = await st();
        ok("N. karta z wpisem w nowym wierszu, z informacją skąd", s.fields[3] === "Długi wpis" && !!(await page.$("#enFrom")), s);
      }
      // kolejka zapisana przez v1.16.24: pusty klucz, bez informacji, czyj to wiersz
      await load("Lista"); await closeEntry();
      await page.evaluate(() => localStorage.setItem("excel-workbench-entry", JSON.stringify({ options: {}, scopes: { "obieg.xlsx\tLista": { keyCol: 0, fieldOrder: [0, 1, 2, 3], selected: [0, 1, 2, 3], pinned: {}, at: Date.now(), draft: null,
        queue: { items: [{ text: "wiersz 4", status: "ok", rowIndex0: 3, options: null, choice: 3, state: "pending", vals: { f3: "Stary wpis" } }, { text: "Ola Maj", status: "ok", rowIndex0: 7, options: null, choice: 7, state: "pending" }],
          pos: -1, mode: null, common: {}, perRow: ["f3"], dupes: [], done: 0, ow: false, action: "fields", smart: { date: null, data: {}, note: "" } } } } })));
      await openEntry(0); await page.click("#enQueueDraftResume"); await step("queue");
      await rescue("stara kolejka", 0, "Stary wpis").catch((e) => ok("N. stara kolejka: da się wskazać", false, e.message.split("\n")[0]));
    },

    // O. Pola zgubionej kartki nie wchodzą same do następnej — dopiero po „Wybierz wiersz”, z informacją, skąd są.
    async O() {
      await load("Obieg"); await openEntry();
      await pickRow("010"); await step(2); await page.fill("#enSmartDate", "2.06.2026"); await closeEntry();
      await rowOps("del", 11); await openEntry(); await step(1);
      await pickRow("013"); await step(2);
      ok("O. następna kartka jest czysta", (await page.inputValue("#enSmartDate")) !== "2.06.2026" && !(await page.$("#enFrom")), await page.textContent("#enStage"));
      await page.click("#enChangeTarget"); await step(1);
      ok("O. zgubiona dalej czeka", /010.*2\.06\.2026/.test(await page.textContent("#enDraft")), await page.textContent("#enStage"));
      await page.click("#enDraftResume"); await closeEntry(); await openEntry(); await pickRow("013"); await step(2);
      ok("O. „Wybierz wiersz” sprzed wyjścia już nie obowiązuje", (await page.inputValue("#enSmartDate")) !== "2.06.2026", await page.inputValue("#enSmartDate"));
      await page.click("#enChangeTarget"); await step(1); await page.click("#enDraftResume"); await pickRow("013"); await step(2);
      ok("O. po „Wybierz wiersz” pola wracają z informacją", (await page.inputValue("#enSmartDate")) === "2.06.2026" && /010/.test(await page.textContent("#enFrom")), await page.textContent("#enStage"));
      await commitCard(); await step(1); await pickRow("014"); await step(2);
      ok("O. informacja znika z kolejnej kartki", !(await page.$("#enFrom")), null);
    },

    // P. Poprawka w tym samym wierszu przy powtórzonym albo pustym kluczu nie pyta; zamiana wierszy treścią — pyta.
    async P() {
      const write = async (cells) => { await page.evaluate((l) => { l.forEach(([r, c, v]) => writeCellFromInput(currentDisplayModel, getRowByKey(`wide:${r - 1}`), c, v)); renderActiveTable(); }, cells); await settled(page); };
      for (const [name, q, row] of [["powtórzony klucz", "ewa lis", 3], ["pusty klucz", "Miasto:Radom", 4]]) {
        await load("Lista"); await openEntry(0); await pickRow(q, row); await step(2); await page.fill("#enF3", "Kartka"); await closeEntry();
        await write([[row, 1, "77"]]); await openEntry(0);
        ok(`P. ${name}: kartka zostaje otwarta`, (await st()).row === row && (await st()).fields[3] === "Kartka", await st());
      }
      await load("Lista"); await openEntry(0); await pickRow("ewa lis", 3); await step(2); await page.fill("#enF3", "Kartka"); await closeEntry();
      await write([[3, 1, "4"], [3, 2, "4.05.2026"], [3, 3, "Radom"], [5, 1, "2"], [5, 2, "2.05.2026"], [5, 3, "Opole"]]); await openEntry(0);
      const s = await st();
      ok("P. wiersze zamienione treścią: kartka nie zostaje w cudzym", s.row !== 3, s);
    },

    // R. Drobiazgi: zgoda po zmianie wartości, usunięty wiersz na liście wpisów, plik 1904, opis starego szkicu, dymek nad przyciskami.
    async R() {
      await load("Lista"); await openEntry(0);
      await pickRow("iza kos"); await step(2); await page.fill("#enF1", "900"); await page.fill("#enF3", "Kielce"); await page.click("#enReviewBtn"); await step(3);
      for (const c of [1, 3]) await page.check(`[data-en-overwrite="${c}"]`);
      await page.click("#enBackBtn"); await step(2); await page.fill("#enF1", "901"); await page.click("#enReviewBtn"); await step(3);
      ok("R. zgoda znika tylko przy zmienionej wartości", !(await page.isChecked('[data-en-overwrite="1"]')) && await page.isChecked('[data-en-overwrite="3"]'), await page.textContent("#enStage"));
      await page.check('[data-en-overwrite="1"]'); await noToasts(); await page.click("#enCommitBtn"); await step(1); await closeEntry();
      await rowOps("del", 9); await openEntry(0); await noToasts(); await page.click("#enLogBtn");
      ok("R. wpis z usuniętego wiersza", /wiersz usunięty/.test(await page.textContent("#enLog")) && !(await page.$("[data-en-log-row]")), await page.textContent("#enLog"));
      await page.click("#enLogBtn");
      // dymek o zmianie arkusza nie leży na przyciskach kolejki
      await pickRow("jan kowalski, anna nowak"); await step("queue"); await closeEntry(); await rowOps("del", 6); await openEntry(0); await step("queue");
      const over = await page.evaluate(async () => {
        const c = document.querySelector(".toast-container"), bar = document.querySelector("#enBar");
        await Promise.all(document.getAnimations().map((a) => a.finished.catch(() => {})));
        return { toasts: c.childElementCount, gap: bar.getBoundingClientRect().top - c.getBoundingClientRect().bottom };
      });
      ok("R. dymek nad przyciskami kolejki", over.toasts > 0 && over.gap >= 0, over);
      const low = await page.$$eval("#enQList select", (l) => l.map((x) => x.getBoundingClientRect().height).filter((h) => h < 36));
      ok("R. lista „Wybierz wiersz” ma wysokość palca", !low.length, low);
      // szkic i kolejka starszej wersji: opis mówi, co się stało
      await load("Obieg"); await closeEntry();
      await page.evaluate(() => localStorage.setItem("excel-workbench-entry", JSON.stringify({ options: {}, scopes: { "obieg.xlsx\tObieg": { keyCol: 0, fieldOrder: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9], selected: [0, 4], pinned: {}, at: Date.now(), queue: null,
        draft: { target: { rowIndex0: 10 }, fields: { 4: "S" }, notes: {}, query: "10" } } } })));
      await openEntry();
      ok("R. stary szkic nie mówi o zmianie arkusza", /poprzedniej wersji/.test(await page.textContent("#enDraft")), await page.textContent("#enDraft"));
      await load("Lista", { v: 3 }); await openEntry(0);
      await pickRow("jan kowalski"); await step(2); await page.fill("#enF2", "5.12");
      ok("R. plik 1904: „5.12” dostaje bieżący rok", (await page.textContent("#enP2")).includes(`Zapisze się jako: 05.12.${new Date().getFullYear()}`), await page.textContent("#enStage"));
    },

    // S. Inny plik o tej samej nazwie: numer nie wystarcza, pola idą za nazwą kolumny, a zgoda na nadpisanie przepada.
    async S() {
      const swap = (v, sheet) => load(sheet, { v, fresh: false });
      await load("Obieg"); await openEntry(); await pickRow("010"); await step(2); await allFields(); await page.fill("#enF4", "Kartka"); await page.click("#enChangeTarget"); await step(1); await closeEntry();
      await swap(4, "Obieg");
      for (let i = 0; i < 3; i++) { await openEntry(); await closeEntry(); }
      const lost = await page.evaluate(() => window.__entry.state().drafts.map((d) => d.lost));
      ok("S. kartka nie wraca do cudzego wpisu po kolejnych wejściach", lost.join() === "true", lost);

      await load("Wydania"); await openEntry(); await pickRow("002"); await step(2);
      await page.click('[data-en-action="issue"]'); await page.fill("#enSD0", "Zenon"); await page.fill("#enSD1", "Hala"); await page.click("#enChangeTarget"); await step(1);
      await pickRow("003, 004"); await step("queue"); await page.click('[data-en-q-action="issue"]'); await page.fill("#enQSD1", "Magazyn");
      await page.click('[data-en-q-perrow="d0"]'); await page.fill('[data-en-q-val="0"]', "Anna"); await page.fill('[data-en-q-val="1"]', "Piotr"); await closeEntry();
      await swap(4, "Wydania"); await openEntry();
      if (await page.$("#enQueueDraftResume")) await page.click("#enQueueDraftResume");
      for (const i of [0, 1]) if ((await st()).queue.items[i].choice === null) await page.selectOption(`[data-en-q-choose="${i}"]`, String(3 + i));
      ok("S. kolejka: osoba i miejsce przy swoich nazwach", (await page.inputValue("#enQSD0")) === "Magazyn" && (await page.$$eval('[data-en-q-val][data-key="d1"]', (l) => l.map((x) => x.value))).join() === "Anna,Piotr", await page.textContent("#enStage"));
      await page.click("#enQCancel"); await step(1); await page.click("[data-en-resume]"); if ((await st()).step === 1) await pickRow("002"); await step(2);
      const [a, b] = [await page.inputValue("#enSD0"), await page.inputValue("#enSD1")];
      ok("S. kartka: osoba i miejsce przy swoich nazwach", a === "Hala" && b === "Zenon", [a, b]);

      await load("Obieg"); await openEntry(); await pickRow("010, 015"); await step("queue"); await page.fill("#enQF1", "Nowa"); await page.fill("#enQF4", "W");
      await page.click("#enQAll"); await step("queueReview"); await page.check("#enQOverwrite");
      await swap(5, "Obieg"); await page.click("#enCommitBtn").catch(() => {}); await page.waitForTimeout(100);
      const e = await colOf("E");
      ok("S. zgoda sprzed podmiany pliku nie nadpisuje nowej treści", !Object.values(e).includes("W"), { e, st: (await st()).step });

      // Ponów po „naraz”: znaczki i odznaczenie jak po zapisie
      await load("Obieg"); await openEntry(); await pickRow("010, 011, 012"); await step("queue"); await page.uncheck('[data-en-q-pick="2"]'); await page.fill("#enQF4", "W"); await page.click("#enQAll"); await step("queueReview");
      await page.click("#enCommitBtn"); await step("queueAfter"); await page.click("#enQAfterNext"); await step("queue");
      const marks = async () => (await st()).queue.items.map((x) => `${(x.got || []).join("+")}/${x.pick}`).join();
      const after = await marks(); await page.evaluate(() => undoLast()); const undone = await marks(); await page.evaluate(() => redoLast());
      ok("S. Ponów po „naraz” przywraca znaczki", (await marks()) === after && undone !== after, [after, undone, await marks()]);
    },

    // T. Pod Wpisywaniem tabela się nie rysuje (na tym schodziło czekanie), ale każde wyjście pokazuje świeże dane i kolory.
    async T() {
      const cell = (row, col) => page.evaluate(([r, c]) => { const td = document.querySelector(`#dataTable tbody tr[data-row-key="wide:${r - 1}"] td[data-col-index="${c}"]`); return td ? { text: td.textContent.trim(), color: getComputedStyle(td).backgroundColor } : null; }, [row, col]);
      await load("Lista");
      await page.evaluate(() => { window.__draws = 0; window.__cols = 0;
        const draw = renderActiveTable; renderActiveTable = (...a) => { window.__draws++; return draw(...a); };
        const cols = SwbEntryCore.distinguishingCols; SwbEntryCore.distinguishingCols = (...a) => { window.__cols++; return cols(...a); }; });
      const plain = (await cell(6, 1)).color;
      const write = async (q, v) => { await pickRow(q); await step(2); await page.fill("#enF1", v); await commitCard(); await step(1); };
      await openEntry(0);
      await write("anna nowak", "700"); await write("piotr zając", "800");
      ok("T. kartki nie rysują zasłoniętej tabeli", (await page.evaluate(() => window.__draws)) === 0, null);
      ok("T. kolumny opisu kandydatów liczone raz, nie przy każdym klawiszu", (await page.evaluate(() => window.__cols)) === 1, await page.evaluate(() => window.__cols));
      await closeEntry(); await settled(page);
      const [a, b] = [await cell(6, 1), await cell(7, 1)];
      ok("T. po wyjściu tabela ma obie kartki i kolor reguły", a.text === "700" && b.text === "800" && a.color !== plain, { a, b, plain });

      await openEntry(0); await write("ola maj", "900");
      await page.evaluate(() => [...document.querySelectorAll(".toast button")].find((x) => x.textContent === t("entryDoneShow")).click()); await settled(page);
      ok("T. „Pokaż w tabeli” pokazuje świeży wpis", (await cell(8, 1)).text === "900" && !(await page.evaluate(() => window.__entry.state().open)), await cell(8, 1));

      await openEntry(0); await write("anna nowak", "1");
      await page.evaluate(() => { undoLast(); undoLast(); }); await closeEntry(); await settled(page);
      const [c, d] = [await cell(6, 1), await cell(8, 1)];
      ok("T. Cofnij w trakcie: tabela ma cofnięte wartości i kolor", c.text === "700" && c.color === a.color && d.text === "7", { c, d });
      await page.evaluate(() => { redoLast(); }); await settled(page);
      ok("T. Ponów po wyjściu od razu widać", (await cell(8, 1)).text === "900", await cell(8, 1));
    },

    // U. Data w Zdaj/Wydaj: „Zostaw” na następne karty, wyraźny napis i powrót do dzisiejszej jednym ruchem; kartka z wczoraj tak samo.
    async U() {
      const TODAY = "10.12.2026", OLD = "07.12.2026";
      const date = (sel = "#enSmartDate") => page.inputValue(sel);
      const note = () => page.$eval("#enDateNote", (e) => (e.hidden ? "" : e.querySelector(".tr-notice-text").textContent));
      const kept = () => page.getAttribute("#enKeepDate", "aria-pressed");
      const zdaj = async (q) => { await pickRow(q); await step(2); };
      const save = async () => { await page.keyboard.press("Enter"); await step(3); await page.keyboard.press("Enter"); await step(1); };
      await page.clock.install({ time: new Date(2026, 11, 10, 9) });
      await load("Obieg"); await openEntry();
      await zdaj("001"); ok("U. zwykły dzień: dzisiejsza data, bez napisu", (await date()) === TODAY && !(await note()) && (await kept()) === "false", [await date(), await note()]);
      await page.fill("#enSmartDate", "7.12"); await page.click("#enKeepDate");
      ok("U. „Zostaw”: napis z pełną datą", (await kept()) === "true" && (await note()).includes(OLD), await note());
      const small = await page.$$eval("#enKeepDate, #enDateToday", (l) => l.map((b) => Math.round(b.getBoundingClientRect().height)));
      ok("U. przyciski mają co najmniej 36 px", !MOBILE || small.every((h) => h >= 36), small);
      ok("U. karta mieści się na szerokość", await page.evaluate(() => document.querySelector("#enStage").scrollWidth <= document.querySelector("#enStage").clientWidth), null);
      await page.focus("#enSmartDate"); await save();
      await zdaj("002"); ok("U. następna karta: ta sama data, nadal zostaje, napis widoczny", (await date()) === OLD && (await kept()) === "true" && (await note()).includes(OLD), [await date(), await note()]);
      ok("U. Zdaj: fokus na przycisku, tyle samo ruchów", await page.evaluate(() => document.activeElement?.id === "enReviewBtn"), null);
      await save(); ok("U. zapisana zostawiona data", (await colOf("D"))[3] === "2026-12-7", await colOf("D"));
      await closeEntry(); await load("Obieg", { keep: true }); await openEntry();
      await zdaj("003"); ok("U. po odświeżeniu strony data dalej zostaje i to widać", (await date()) === OLD && !!(await note()), [await date(), await note()]);
      await page.click('[data-en-action="issue"]'); ok("U. Wydaj ma tę samą zostawioną datę", (await date()) === OLD && (await kept()) === "true", await date());
      await page.click("#enDateToday"); ok("U. „Wpisz dzisiejszą”: dzisiejsza data i nic nie zostaje", (await date()) === TODAY && !(await note()) && (await kept()) === "false", [await date(), await note()]);
      await page.click("#enChangeTarget"); await step(1); await zdaj("005"); ok("U. następna karta znów z dzisiejszą", (await date()) === TODAY, await date());
      await page.fill("#enSmartDate", "7.12"); await page.click("#enChangeTarget"); await step(1); await zdaj("007");
      ok("U. bez „Zostaw” data dotyczy jednej karty", (await date()) === TODAY, await date());

      // kolejka po kolei: „Zostaw” na karcie obejmuje następne pozycje, zdjęcie wraca do wspólnej daty
      await load("Obieg"); await openEntry();
      await pickRow("001, 002, 003, 005"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.click("#enQWalk"); await step(2);
      await page.fill("#enSmartDate", OLD); await page.click("#enKeepDate");
      const next = async () => { await page.click("#enReviewBtn"); await step(3); await page.click("#enCommitBtn"); await step(2); };
      await next(); ok("U. kolejka: następna pozycja ma zostawioną datę", (await date()) === OLD && !!(await note()), await date());
      await page.click("#enKeepDate"); ok("U. kolejka: zdjęte „Zostaje” nie zmienia tej karty", (await date()) === OLD && (await kept()) === "false", await date());
      ok("U. zdjęte „Zostaje”: uwaga o starej dacie dalej widoczna", (await note()).includes(OLD) && (await note()).includes(TODAY), await note());
      await next(); ok("U. kolejka: po zdjęciu wraca wspólna data", (await date()) === TODAY && !(await note()), await date());

      // „Zostaw” na ekranie kolejki, dokończona następnego dnia: „Wpisz dzisiejszą” obejmuje też dalsze karty
      await load("Obieg"); await openEntry();
      await pickRow("001, 002, 003"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.click("#enKeepDate"); await closeEntry();
      await page.clock.setSystemTime(new Date(2026, 11, 11, 9)); await openEntry(); await step("queue"); await page.click("#enQWalk"); await step(2);
      await page.fill("#enSmartDate", "9.12"); await next();
      await page.click("#enDateToday"); await next();
      ok("U. kolejka z „Zostaw”: trzecia karta ma dzisiejszą", (await date()) === "11.12.2026" && !(await note()), [await date(), await note()]);
      await page.clock.setSystemTime(new Date(2026, 11, 10, 9));

      // zdjęte „Zostaje” na zwykłej karcie: data z poprzedniej karty nie zmienia się po cichu i nie traci uwagi
      await load("Obieg"); await openEntry();
      await zdaj("001"); await page.click("#enKeepDate"); await page.fill("#enSmartDate", "7.12"); await page.focus("#enSmartDate"); await save();
      await zdaj("002"); await page.click("#enKeepDate");
      ok("U. po odpięciu: ta sama data i uwaga", (await date()) === OLD && (await kept()) === "false" && (await note()).includes(OLD), [await date(), await note()]);
      await page.click("#enReviewBtn"); await step(3); ok("U. po odpięciu: uwaga też w podglądzie", (await note()).includes(OLD), await page.textContent("#enStage"));
      await page.click("#enBackBtn"); await step(2); await page.fill("#enSmartDate", "8.12"); ok("U. własna data: uwaga znika", !(await note()), await note());
      await page.fill("#enSmartDate", OLD); await page.click("#enReviewBtn"); await step(3); await page.click("#enDateToday");
      ok("U. „Wpisz dzisiejszą” w podglądzie", (await page.textContent("#enStage .en-after")) === TODAY && !(await note()), await page.textContent("#enStage"));
      await page.click("#enCommitBtn"); await step(1); ok("U. po odpięciu: w arkuszu dzisiejsza", (await colOf("D"))[3] === "2026-12-10", await colOf("D"));

      // kartka zaczęta wczoraj: swoja data, napis i jeden ruch do dzisiejszej (karta i ekran kolejki)
      await load("Obieg"); await openEntry();
      await zdaj("002"); await page.click('[data-en-action="issue"]'); await page.fill("#enSD0", "Ewa"); await page.evaluate(() => window.__entry.close());
      await page.clock.setSystemTime(new Date(2026, 11, 11, 9)); await load("Obieg", { keep: true }); await openEntry();
      await page.click("#enDraftResume"); await step(2);
      ok("U. kartka z wczoraj: swoja data i napis", (await date()) === TODAY && (await note()).includes(TODAY) && (await note()).includes("11.12.2026"), [await date(), await note()]);
      await page.click("#enDateToday"); ok("U. kartka z wczoraj: dzisiejsza jednym ruchem, osoba zostaje", (await date()) === "11.12.2026" && !(await note()) && (await page.inputValue("#enSD0")) === "Ewa", await date());
      await page.click("#enChangeTarget"); await step(1); await page.click("[data-en-discard]");
      await pickRow("001, 003"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.evaluate(() => window.__entry.close());
      await page.clock.setSystemTime(new Date(2026, 11, 14, 9)); await load("Obieg", { keep: true }); await openEntry(); await page.click("#enQueueDraftResume"); await step("queue");
      ok("U. kolejka z wczoraj: swoja data i napis", (await date("#enQSmartDate")) === "11.12.2026" && (await note()).includes("14.12.2026"), [await date("#enQSmartDate"), await note()]);
      await page.click("#enDateToday"); await page.click("#enQAll"); await step("queueReview"); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("U. kolejka z wczoraj: zapis z dzisiejszą", (await colOf("D"))[2] === "2026-12-14" && (await colOf("D"))[4] === "2026-12-14", await colOf("D"));
      await page.clock.setSystemTime(new Date());
    },

    // Y. Północ przy otwartej karcie: stara data nigdy nie idzie do arkusza bez uwagi, a rok zostaje taki, jak w podglądzie.
    async Y() {
      const note = () => page.$eval("#enDateNote", (e) => (e.hidden ? "" : e.querySelector(".tr-notice-text").textContent));
      const noted = (day) => page.waitForFunction((d) => { const e = document.querySelector("#enDateNote"); return e && !e.hidden && e.textContent.includes(`Dziś jest ${d}`); }, day);
      const at = (y, m, d, h = 9, min = 0) => page.clock.setSystemTime(new Date(y, m - 1, d, h, min));
      const after = () => page.$$eval("#enStage .en-after", (l) => l.map((x) => x.textContent).join());
      const zdaj = async (q) => { await pickRow(q); await step(2); };
      await page.clock.install({ time: new Date(2026, 11, 22, 21) });
      await load("Obieg"); await openEntry();
      await zdaj("001"); await at(2026, 12, 23); await page.clock.runFor(21000); // Mac: bez przejścia w tło
      await noted("23.12.2026"); ok("Y. karta przez północ: data zostaje, uwaga się pojawia", (await page.inputValue("#enSmartDate")) === "22.12.2026", await note());
      await page.click("#enChangeTarget"); await step(1);

      await at(2026, 12, 22, 21); await zdaj("002"); await at(2026, 12, 23);
      await page.evaluate(() => document.dispatchEvent(new Event("visibilitychange"))); await noted("23.12.2026"); // iPad: powrót do aplikacji
      await page.click("#enChangeTarget"); await step(1);

      // podgląd: pierwszy klik po północy pokazuje uwagę zamiast zapisać, jeden ruch daje dzisiejszą
      await at(2026, 12, 22, 21); await zdaj("003"); await page.click("#enReviewBtn"); await step(3); ok("Y. podgląd tego samego dnia bez uwagi", !(await note()), await note());
      await at(2026, 12, 23); await page.click("#enCommitBtn"); await noted("23.12.2026");
      ok("Y. podgląd przez północ: nic nie zapisane bez uwagi", (await st()).step === 3 && !(await colOf("D"))[4], await colOf("D"));
      await page.click("#enDateToday"); ok("Y. podgląd: dzisiejsza jednym ruchem", (await after()) === "23.12.2026" && !(await note()), await after());
      await page.click("#enCommitBtn"); await step(1); ok("Y. zapisana dzisiejsza", (await colOf("D"))[4] === "2026-12-23", await colOf("D"));

      // bez kroku „Sprawdź” i w kolejce „po kolei”
      await page.evaluate(() => { window.__entry.ui.options.confirmStep = false; });
      await at(2026, 12, 22, 21); await zdaj("005"); await at(2026, 12, 23); await page.click("#enReviewBtn"); await step(3); await noted("23.12.2026");
      ok("Y. bez podglądu: stara data zatrzymuje na podglądzie", !(await colOf("D"))[6], await colOf("D"));
      await page.click("#enCommitBtn"); await step(1); ok("Y. świadoma zgoda zapisuje datę z podglądu", (await colOf("D"))[6] === "2026-12-22", await colOf("D"));
      await page.evaluate(() => { window.__entry.ui.options.confirmStep = true; });
      await at(2026, 12, 22, 21); await pickRow("007, 009"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.click("#enQWalk"); await step(2);
      await at(2026, 12, 23); await page.clock.runFor(21000); await noted("23.12.2026");
      await page.click("#enReviewBtn"); await step(3); ok("Y. po kolei: uwaga w podglądzie", !!(await note()), await note());
      await page.click("#enDateToday"); await page.click("#enCommitBtn"); await step(2);
      ok("Y. po kolei: następna karta z dzisiejszą albo z uwagą", (await page.inputValue("#enSmartDate")) === "23.12.2026" || !!(await note()), await page.inputValue("#enSmartDate"));

      // kolejka „naraz”
      await at(2026, 12, 22, 21); await load("Obieg"); await openEntry();
      await pickRow("001, 002"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.click("#enQAll"); await step("queueReview");
      await at(2026, 12, 23); await page.click("#enCommitBtn"); await noted("23.12.2026"); ok("Y. naraz: nic nie zapisane bez uwagi", !(await colOf("D"))[2], await colOf("D"));
      await page.click("#enDateToday"); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("Y. naraz: dzisiejsza w obu wierszach", (await colOf("D"))[2] === "2026-12-23" && (await colOf("D"))[3] === "2026-12-23", await colOf("D"));
      await page.clock.setSystemTime(new Date());
    },

    // Z. Nowy Rok: data bez roku zapisuje się dokładnie tak, jak w podglądzie, a szkic z grudnia zostaje w swoim roku.
    async Z() {
      const noted = (day) => page.waitForFunction((d) => { const e = document.querySelector("#enDateNote"); return e && !e.hidden && e.textContent.includes(`Dziś jest ${d}`); }, day);
      const note = () => page.$eval("#enDateNote", (e) => (e.hidden ? "" : e.querySelector(".tr-notice-text").textContent));
      const at = (y, m, d, h = 9, min = 0) => page.clock.setSystemTime(new Date(y, m - 1, d, h, min));
      const after = () => page.$$eval("#enStage .en-after", (l) => l.map((x) => x.textContent).join());
      const zdaj = async (q) => { await pickRow(q); await step(2); };
      await page.clock.install({ time: new Date(2026, 11, 30, 9) });
      // szkice z grudnia otwarte w styczniu: Zdaj, zwykłe pola i kolejka
      await at(2026, 12, 30); await load("Obieg"); await openEntry(); await zdaj("007"); await page.fill("#enSmartDate", "30.12"); await closeEntry();
      await at(2027, 1, 4); await load("Obieg", { keep: true }); await openEntry(); await page.click("#enDraftResume"); await step(2);
      ok("Z. szkic Zdaj z grudnia: rok 2026 i uwaga", (await page.inputValue("#enSmartDate")) === "30.12.2026" && (await note()).includes("30.12.2026"), [await page.inputValue("#enSmartDate"), await note()]);
      await page.click("#enReviewBtn"); await step(3); ok("Z. szkic Zdaj z grudnia: podgląd 2026", (await after()) === "30.12.2026", await after());
      await at(2026, 12, 30); await load("Lista"); await openEntry(0); await pickRow("jan kowalski"); await step(2); await page.fill("#enF2", "30.12"); await closeEntry();
      await at(2027, 1, 4); await load("Lista", { keep: true }); await openEntry(); await page.click("#enDraftResume"); await step(2);
      ok("Z. szkic pól z grudnia: rok 2026", (await page.inputValue("#enF2")) === "30.12.2026", await page.inputValue("#enF2"));
      await at(2026, 12, 30); await load("Lista"); await openEntry(0); await pickRow("piotr zając, ola maj"); await step("queue"); await page.fill("#enQF2", "30.12"); await closeEntry();
      await at(2027, 1, 4); await load("Lista", { keep: true }); await openEntry(); await page.click("#enQueueDraftResume"); await step("queue");
      ok("Z. kolejka z grudnia: rok 2026", (await page.inputValue("#enQF2")) === "30.12.2026", await page.inputValue("#enQF2"));

      // sylwester: data bez roku zapisuje się dokładnie tak, jak w podglądzie (zwykła karta, Zdaj, kolejki)
      const EVE = [2026, 12, 31, 23, 50], NEW = [2027, 1, 1, 0, 10], ISO = "2026-12-30";
      await at(...EVE); await load("Lista"); await openEntry(0);
      for (const [text, who, i] of [["30.12", "jan kowalski", 2], ["30 gru", "anna nowak", 6]]) {
        await at(...EVE); await pickRow(who); await step(2); await page.fill("#enF2", text); await page.click("#enReviewBtn"); await step(3);
        const seen = await after(); await page.check("[data-en-overwrite]"); await at(...NEW); await page.click("#enCommitBtn"); await step(1);
        ok(`Z. sylwester, karta „${text}”: zapis jak w podglądzie`, seen === "30.12.2026" && (await colOf("C"))[i] === ISO, [seen, (await colOf("C"))[i]]);
      }
      await at(...EVE); await pickRow("piotr zając, ola maj"); await step("queue"); await page.fill("#enQF2", "30.12"); await page.click('[data-en-q-perrow="f1"]'); await page.click("#enQAll"); await step("queueReview");
      await page.check("#enQOverwrite"); await at(...NEW); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("Z. sylwester, kolejka pól: zapis jak w podglądzie", (await colOf("C"))[7] === ISO && (await colOf("C"))[8] === ISO, await colOf("C"));
      await at(...EVE); await load("Obieg"); await openEntry();
      await zdaj("001"); await page.fill("#enSmartDate", "30.12"); await page.click("#enReviewBtn"); await step(3); await at(...NEW); await page.click("#enCommitBtn"); await noted("01.01.2027");
      ok("Z. sylwester, Zdaj: podgląd dalej z 2026", (await after()) === "30.12.2026", await after());
      await page.click("#enCommitBtn"); await step(1); ok("Z. sylwester, Zdaj: w arkuszu 2026", (await colOf("D"))[2] === ISO, await colOf("D"));
      await at(...EVE); await pickRow("002, 003"); await step("queue"); await page.click('[data-en-q-action="close"]'); await page.fill("#enQSmartDate", "30.12"); await page.click("#enQAll"); await step("queueReview");
      await at(...NEW); await page.click("#enCommitBtn"); await noted("01.01.2027"); await page.click("#enCommitBtn"); await step("queueAfter");
      ok("Z. sylwester, kolejka Zdaj: w arkuszu 2026", (await colOf("D"))[3] === ISO && (await colOf("D"))[4] === ISO, await colOf("D"));
      await page.click("#enQAfterEnd"); await step(1);
      // wpisane już po północy ma nowy rok, choć karta stoi od starego
      await at(...EVE); await zdaj("005"); await at(...NEW); await page.fill("#enSmartDate", "1.01"); await page.click("#enReviewBtn"); await step(3);
      ok("Z. wpisane po północy: nowy rok", (await after()) === "01.01.2027", await after());
      await page.click("#enCommitBtn"); await step(1);

      await page.clock.setSystemTime(new Date());
    },

    // V. Wydaj: ta sama podpowiedź literówki co na zwykłej karcie (karta, kolejka, przy wierszu); niczego nie zmienia sama i nie blokuje.
    async V() {
      const HINT = /Może chodziło o «Anna Nowak»/;
      const typo = async (sel) => HINT.test(await page.textContent(sel));
      await load("Wydawanie"); await openEntry();
      await pickRow("005"); await step(2);
      ok("V. pusty wiersz: karta Wydaj", (await page.getAttribute('[data-en-action="issue"]', "aria-pressed")) === "true", null);
      await page.fill("#enSD0", "Anna Novak");
      ok("V. karta: podpowiedź pod polem", await typo("#enSD0 + .en-preview"), await page.textContent("#enSmart"));
      ok("V. karta: nazwisko zostaje, jak wpisano", (await page.inputValue("#enSD0")) === "Anna Novak", null);
      await page.click("#enSD0 + .en-preview .en-date-fix");
      ok("V. karta: poprawka jednym ruchem", (await page.inputValue("#enSD0")) === "Anna Nowak" && !(await typo("#enSmart")), await page.textContent("#enSmart"));
      await page.fill("#enSD0", "Anna Novak");
      await page.click("#enReviewBtn"); await step(3); await page.click("#enCommitBtn"); await step(1);
      ok("V. karta: zapis bez poprawki przechodzi", (await colOf("B"))[6] === "Anna Novak", await colOf("B"));
      await page.evaluate(() => undoLast());

      await pickRow("005, 006"); await step("queue"); await page.click('[data-en-q-action="issue"]');
      await page.fill("#enQSD0", "Anna Novak"); ok("V. kolejka: podpowiedź pod polem wspólnym", await typo("#enQSD0 + .en-preview"), await page.textContent("#enStage"));
      await page.click("#enQSD0 + .en-preview .en-date-fix"); ok("V. kolejka: poprawka jednym ruchem", (await page.inputValue("#enQSD0")) === "Anna Nowak", null);
      await page.click('[data-en-q-perrow="d0"]'); await page.fill('[data-en-q-val="0"]', "Anna Novak");
      ok("V. kolejka: podpowiedź przy wierszu", await typo("#enQList"), await page.textContent("#enQList"));
      await page.evaluate(() => { window.__entry.ui.options.typoHints = false; });
      await page.fill('[data-en-q-val="0"]', "Anna Nowek"); ok("V. wyłączona opcja: bez podpowiedzi", !(await typo("#enQList")), await page.textContent("#enQList"));
    },

    // W. Zapisany plik „…_edited” to dla pamięci nowy plik: propozycja przeniesienia ustawień, dopiero po zgodzie, po nazwach kolumn.
    async W() {
      const cfgNow = () => page.evaluate(() => { const u = window.__entry.ui, h = currentDisplayModel.headers; return { key: h[u.keyCol], off: h.filter((_, i) => !u.selected.has(i)).join(), pinned: Object.fromEntries([...u.pinned].map((c) => [h[c], u.fields[c] || ""])), issue: u.smartCfg.issueName, date: u.keepDate, order: u.fieldOrder.map((c) => h[c]).join() }; });
      const settings = () => page.evaluate(() => document.getElementById("enSettingsBtn").click());
      await load("Wydania", { fresh: true }); await openEntry();
      ok("W. pierwszy plik: nie ma czego proponować", !(await page.$("#enMove")), null);
      await settings(); await page.uncheck('[data-en-fieldrow="1"] [data-en-field-on]'); await page.click('[data-en-fieldrow="3"] [data-en-move="up"]'); await page.fill("#enSmartIssueName", "Pożycz"); await settings();
      await pickRow("2"); await step(2); await page.fill("#enSmartDate", "7.04.2026"); await page.click("#enKeepDate"); await page.click("#enSmartOff");
      await page.fill("#enF2", "Hala"); await page.click('[data-en-col="2"] .en-pin'); await closeEntry();
      const first = await cfgNow();

      // ten sam plik zapisany pod nową nazwą, z zamienionymi kolumnami Osoba/Miejsce
      const edited = { v: 4, keep: true, name: "obieg_edited.xlsx" };
      await load("Wydania", edited); await openEntry();
      const before = await cfgNow();
      ok("W. propozycja z nazwą pliku i tym, co przeniesie", /obieg\.xlsx.*pola na karcie.*zostawione wartości.*07\.04\.2026|obieg\.xlsx.*pola na karcie.*zostawione wartości.*7\.04\.2026/.test(await page.textContent("#enMove")), await page.textContent("#enStage"));
      ok("W. bez zgody nic się nie przenosi", before.off === "" && !before.date && !before.issue && !Object.keys(before.pinned).length, before);
      ok("W. fokus zostaje w polu wyboru wiersza", await page.evaluate(() => document.activeElement?.id === "enTargetInput"), null);
      await page.click("#enMoveNo");
      ok("W. odmowa niczego nie zmienia", JSON.stringify(await cfgNow()) === JSON.stringify(before) && !(await page.$("#enMove")), await cfgNow());
      await closeEntry(); await load("Wydania", edited); await openEntry();
      ok("W. po odmowie nie pyta drugi raz", !(await page.$("#enMove")), null);

      await closeEntry(); // otwarte Wpisywanie zapisałoby odmowę jeszcze raz przy odświeżeniu
      await page.evaluate(() => { const s = JSON.parse(localStorage.getItem("excel-workbench-entry")); delete s.scopes["obieg_edited.xlsx\tWydania"]; localStorage.setItem("excel-workbench-entry", JSON.stringify(s)); });
      await load("Wydania", edited); await openEntry(); await closeEntry(); await load("Wydania", edited); await openEntry(); // samo otwarcie to nie odpowiedź
      await page.click("#enMoveYes");
      const after = await cfgNow();
      ok("W. zgoda: ustawienia idą za nazwami kolumn", after.off === first.off && after.issue === "Pożycz" && after.date === first.date && after.pinned["Miejsce"] === "Hala" && after.order === first.order && after.key === first.key, { first, after });
      await closeEntry(); await load("Wydania", edited); await openEntry();
      ok("W. przeniesione zostają po ponownym otwarciu", JSON.stringify(await cfgNow()) === JSON.stringify(after) && !(await page.$("#enMove")), await cfgNow());

      await load("Wydania", { keep: true, name: "calkiem_inny.xlsx", v: 1 }); await showSheet("Lista"); await openEntry(0);
      ok("W. arkusz bez wcześniejszych ustawień: bez propozycji", !(await page.$("#enMove")), await page.textContent("#enStage"));
    },

    // X. Dymki: starszy „Pokaż w tabeli” trafia w swój wpis, a dymek sprzed otwarcia nie zasłania dolnych przycisków.
    async X() {
      const show = async (i = 0) => { await page.evaluate((k) => [...document.querySelectorAll(".toast button")].filter((x) => x.textContent === t("entryDoneShow"))[k].click(), i); await page.waitForFunction(() => focusedCellState && currentSheetName === "Obieg"); await settled(page); return page.evaluate(() => ({ sheet: currentSheetName, row: Number(String(focusedCellState && focusedCellState.rowKey).split(":")[1]) + 1, open: window.__entry.state().open })); };
      // dymek żyje kilka sekund, a operacje na pliku w tłoku trwają dłużej i znikał, zanim test go kliknął; czasu dymków pilnuje ux-contract
      const hold = () => page.evaluate(() => liveToasts().forEach((el) => toastTouched(el, 60000)));
      const save = async (q) => { await page.fill("#enTargetInput", q); await page.press("#enTargetInput", "Enter"); await step(2); await page.fill("#enSmartDate", "9.04.2026"); await page.press("#enSmartDate", "Enter"); await step(3); await page.click("#enCommitBtn"); await step(1); await hold(); };
      await load("Obieg"); await openEntry(); await save("009"); await closeEntry(); // wiersz 10
      await rowOps("ins", 3);
      const a = await show(); ok("X. wiersz wstawiony wyżej: ten sam wpis", a.row === 11 && a.sheet === "Obieg", a);

      await load("Obieg"); await openEntry(); await save("009"); await closeEntry();
      await showSheet("Lista"); const b = await show();
      ok("X. inny arkusz: wraca do właściwego", b.row === 10 && b.sheet === "Obieg", b);

      await load("Obieg"); await openEntry(); await save("009"); await closeEntry();
      await rowOps("del", 10); await page.evaluate(() => { [...document.querySelectorAll(".toast button")].find((x) => x.textContent === t("entryDoneShow")).click(); });
      await page.waitForFunction(() => [...document.querySelectorAll(".toast .toast-msg")].some((e) => e.textContent.includes("nie ma w arkuszu")));
      // usunięty wiersz wrócił przez Cofnij: starszy dymek znowu go znajduje, także z innego arkusza
      await load("Obieg"); await openEntry(); await save("009"); await closeEntry(); await rowOps("del", 10);
      await page.evaluate(() => undoLast()); await page.waitForFunction(() => !swbSheetOpsUi.isBusy() && document.body.getAttribute("aria-busy") !== "true" && currentDisplayModel.rows.length === 24); await settled(page);
      await showSheet("Lista"); const g = await show(); ok("X. usunięty i cofnięty wiersz: ten sam wpis", g.row === 10 && g.sheet === "Obieg", g);

      await load("Obieg"); await openEntry(); await save("009"); await closeEntry();
      await load("Lista", { fresh: false, v: 2 });
      await page.evaluate(() => { [...document.querySelectorAll(".toast button")].find((x) => x.textContent === t("entryDoneShow"))?.click(); });
      await page.waitForFunction(() => [...document.querySelectorAll(".toast .toast-msg")].some((e) => e.textContent.includes("nie jest już otwarty")));
      ok("X. inny plik: komunikat, bez skoku", (await page.evaluate(() => currentSheetName)) === "Lista", null);

      // inny plik wczytany w trakcie przechodzenia do arkusza z dymka: bez skoku w cudzy wiersz
      await load("Obieg"); await openEntry(); await save("009"); await closeEntry(); await showSheet("Lista");
      await page.evaluate(() => {
        hasUnsavedChanges = false; window.__jump = []; const wb = workbook, real = setFocusedCell;
        window.setFocusedCell = (...a) => { if (workbook !== wb) window.__jump.push(a[0]); return real(...a); };
        [...document.querySelectorAll(".toast button")].find((x) => x.textContent === t("entryDoneShow")).click();
      });
      await load("Obieg", { fresh: false, v: 2 });
      await page.waitForFunction(() => window.__jump.length || [...document.querySelectorAll(".toast .toast-msg")].some((e) => e.textContent.includes("nie jest już otwarty")));
      ok("X. inny plik w trakcie przechodzenia: bez skoku", !(await page.evaluate(() => window.__jump.length)), await page.evaluate(() => window.__jump));

      // dymek pokazany PRZED otwarciem Wpisywania
      await load("Obieg");
      await page.evaluate(() => { document.querySelectorAll(".toast").forEach((x) => x.remove()); toast(t("resumeAsk", { where: "Obieg · H120" }), "info", { action: t("resumeGo"), duration: 60000, onAction: () => {} }); });
      await page.evaluate(() => window.__entry.open());
      const clear = async (name) => {
        await page.evaluate(() => new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res))));
        await page.waitForFunction(() => { const r = [...document.querySelectorAll(".toast")].map((x) => Math.round(x.getBoundingClientRect().top)).join(); const same = window.__lastTop === r; window.__lastTop = r; return same; }, null, { polling: 120 });
        const got = await page.evaluate(() => {
          const d = document.querySelector(".toast").getBoundingClientRect(), bar = document.getElementById("enBar").getBoundingClientRect();
          return { toast: [Math.round(d.top), Math.round(d.bottom)], bar: Math.round(bar.top), page: innerHeight, wide: d.right > innerWidth };
        });
        ok(`X. dymek nad dolnym paskiem: ${name}`, got.toast[1] <= got.bar && got.toast[0] >= 0 && !got.wide, got);
      };
      await clear("wybór wiersza");
      await page.fill("#enTargetInput", "003"); await page.press("#enTargetInput", "Enter"); await step(2); await clear("karta");
      await page.click("#enReviewBtn"); await step(3); await clear("podgląd");
      await page.click("#enBackBtn"); await step(2); await page.click("#enChangeTarget"); await step(1);
      await page.fill("#enTargetInput", "001, 002"); await page.press("#enTargetInput", "Enter"); await step("queue"); await clear("kolejka");
      await closeEntry(); await page.evaluate(() => new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res))));
      const back = await page.evaluate(() => { const d = document.querySelector(".toast").getBoundingClientRect(); return [Math.round(d.top), Math.round(d.bottom), innerHeight]; });
      ok("X. po wyjściu dymek w całości na ekranie", back[0] >= 0 && back[1] <= back[2], back);
    },
  };
  for (const [name, fn] of Object.entries(parts)) {
    if (ONLY.length && !ONLY.includes(name)) continue;
    const t0 = Date.now();
    try { await fn(); } catch (e) { failures.push(`${name}. przerwane: ${String(e.message).split("\n").slice(0, process.env.DEBUG ? 12 : 3).join(" ")} · ${await toasts().catch(() => "")}`); }
    if (process.env.DEBUG) console.log(name, Date.now() - t0, "ms");
  }
  ok("bez błędów JS", !errors.length, errors);
  await browser.close();
  if (!process.env.KEEP_DIR) fs.rmSync(dir, { recursive: true, force: true });
}

run().catch((e) => failures.push(e.message)).then(() => {
  const label = `entry-safety (${ENGINE}${MOBILE ? ", telefon" : ""})`;
  if (failures.length) { console.log(`❌ ${label}`); failures.forEach((f) => console.log("  ✗ " + f)); process.exit(1); }
  console.log(`✅ ${label}: wszystko przeszło`);
});

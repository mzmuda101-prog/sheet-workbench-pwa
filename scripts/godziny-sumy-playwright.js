// godziny-sumy-playwright.js — godziny w pasku, sumach i sortowaniu, SUMY.CZĘŚCIOWE po filtrze, widok po Cofnij, „Przywróć”.
//   node scripts/godziny-sumy-playwright.js     ENGINE=webkit …
// Oczekiwane wyniki sum częściowych: wyrocznia Excela (Mac, 2026-12-22).

const pw = require("playwright");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawnSync } = require("child_process");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const VENV_PY = path.join(__dirname, "..", ".venv/bin/python");
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "godziny-sumy-"));
const py = (code, ...args) => {
  const r = spawnSync(fs.existsSync(VENV_PY) ? VENV_PY : "python3", ["-c", code, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
};
const fails = [];
const same = (name, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  console.log(`${ok ? "ok  " : "BŁĄD"} ${name}`);
  if (!ok) fails.push(`${name}\n      jest:   ${JSON.stringify(got)}\n      ma być: ${JSON.stringify(want)}`);
};
setTimeout(() => { console.error(`BŁĄD godziny-sumy (${ENGINE}): przekroczony czas`); process.exit(1); }, 170000).unref();

// godziny (1900 i 1904), sumy częściowe z wynikami zapisanymi jak przez Excela, długi arkusz
py(`
import sys, datetime as d, re, zipfile
from openpyxl import Workbook
from openpyxl.worksheet.table import Table
from openpyxl.utils.datetime import CALENDAR_MAC_1904
out = sys.argv[1] + "/"
for name in ("1900", "1904"):
    wb = Workbook()
    if name == "1904": wb.epoch = CALENDAR_MAC_1904
    ws = wb.active; ws.title = "Dane"
    ws.append(["Osoba", "Od", "Czas pracy", "Liczba", "Podwojnie", "Wpisane"])
    for i, (h, m) in enumerate([(23, 30), (8, 15), (12, 0), (9, 45)], 2):
        ws.append(["Osoba " + str(i), d.time(h, m), d.timedelta(hours=h, minutes=m), i, "=C%d*2" % i])
        ws.cell(i, 2).number_format = "h:mm"
        for c in (3, 5): ws.cell(i, c).number_format = "[h]:mm"
        ws.cell(i, 6).number_format = "h:mm"
    wb.save(out + name + ".xlsx")
wb = Workbook(); ws = wb.active; ws.title = "Dane"
ws.append(["Kat", "Kwota", "Wynik", "Opis"])
for i, k in enumerate("ABABAB", 2): ws.append([k, 10 ** (i - 2)])
res = {"C2": ("SUBTOTAL(9,B2:B7)", 111111), "C3": ("SUBTOTAL(109,B2:B7)", 111111), "C4": ("SUM(B2:B7)", 111111), "C5": ("C2*2", 222222), "C6": ("_xlfn.AGGREGATE(9,5,B2:B7)", 111111)}
s2 = wb.create_sheet("Raport"); s2["A1"] = "Razem"
res2 = {"A2": ("SUBTOTAL(103,Dane!A2:A7)", 6), "A3": ("SUM(Dane!C2:C3)", 222222)}
for sh, rr in ((ws, res), (s2, res2)):
    for ref, (f, v) in rr.items(): sh[ref] = "=" + f
for name in ("Tabela", "Zwykly"):
    s = wb.create_sheet(name); s.append(["Kat", "Kwota", "x"])
    for i, k in enumerate("ABABAB", 2): s.append([k, 10 ** (i - 2)])
    s["D2"] = "=SUBTOTAL(9,B2:B7)"
    for r in (3, 5, 7): s.row_dimensions[r].hidden = True
    if name == "Tabela":
        t = Table(displayName="TabelaKat", ref="A1:B7"); s.add_table(t)
        from openpyxl.worksheet.filters import AutoFilter, FilterColumn, Filters
        t._initialise_columns(); t.autoFilter = AutoFilter(ref="A1:B7", filterColumn=[FilterColumn(colId=0, filters=Filters(filter=["A"]))])
wb.calculation.fullCalcOnLoad = False
wb.save(out + "tmp.xlsx")
with zipfile.ZipFile(out + "tmp.xlsx") as a, zipfile.ZipFile(out + "sumy.xlsx", "w", zipfile.ZIP_DEFLATED) as b:
    for n in a.namelist():
        x = a.read(n)
        for file, rr in (("sheet1", res), ("sheet2", res2)):
            if n.endswith(file + ".xml"):
                x = x.decode()
                for ref, (f, v) in rr.items(): x = re.sub(r'(<c r="%s"[^>]*><f>[^<]*</f>)<v ?/?>(</v>)?' % ref, r'\\g<1><v>%d</v>' % v, x)
                x = x.encode()
        b.writestr(n, x)
wb = Workbook(); ws = wb.active; ws.title = "Dane"
ws.append(["Nr"] + ["K%d" % c for c in range(2, 13)])
for i in range(2, 402): ws.append([i] + [i * c for c in range(2, 13)])
wb.save(out + "dlugi.xlsx")
`, tmp);

(async () => {
  const browser = await pw[ENGINE].launch();
  let ctx;
  const profile = async () => { // czysta przeglądarka: bez szkiców z poprzedniej części
    if (ctx) await ctx.close();
    ctx = await browser.newContext({ viewport: { width: 1280, height: 860 }, serviceWorkers: "block", locale: "pl-PL", timezoneId: "Europe/Warsaw" });
    ctx.setDefaultTimeout(20000);
    await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  };
  await profile();
  const errors = [];
  const ready = async (page) => {
    await page.waitForFunction(() => currentDisplayModel && document.querySelector("#dataTable tr.header-row th") && document.body.getAttribute("aria-busy") !== "true");
    await settled(page);
  };
  const blank = async () => {
    const page = await ctx.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL);
    await page.evaluate(() => {
      document.getElementById("heroSplash")?.remove();
      const at = (ref) => { const { r, c } = XLSX.utils.decode_cell(ref); return [baseRows.find((x) => x.rowIndex0 === r), c - currentStartCol, `wide:${r}`]; };
      const clean = (s) => String(s).replace(/[\u00a0\u202f]/g, " ");
      window.T = {
        see: (...refs) => refs.map((ref) => { const [row, col] = at(ref); return row ? clean(getDisplayValue(row, col)) : null; }),
        type: (ref, text) => { const [row, col] = at(ref); const r = writeCellFromInput(currentDisplayModel, row, col, text); setDirtyState(true); return r; },
        pick: (a, b = a) => {
          setSelectionKind("cell", { repaint: false });
          setFocusedCell(at(a)[2], at(a)[1]);
          setSelectedCell(at(b)[2], at(b)[1]);
          return Object.fromEntries([...document.querySelectorAll("#cellStatsBar .cell-stat")].map((e) => [e.dataset.statKey, clean(e.querySelector(".cell-stat-value").textContent)]));
        },
        find: (q) => { quickSearchOperatorsEl.checked = false; quickSearchEl.value = q; commitQuickSearch(); },
        v: (sheet, ...refs) => refs.map((ref) => workbook.Sheets[sheet][ref]?.v),
        save: async () => Array.from(new Uint8Array(await buildOutputBytes("xlsx"))),
        busy: () => swbSheetOpsUi.isBusy(),
      };
    });
    return page;
  };
  const open = async (name) => {
    const page = await blank();
    await page.setInputFiles("#fileInput", path.join(tmp, name));
    await ready(page);
    return page;
  };
  const run = async (page, fn, arg) => { const r = await page.evaluate(fn, arg); await settled(page); return r; };
  const saved = async (page, sheet, refs) => {
    fs.writeFileSync(path.join(tmp, "zapis.xlsx"), Buffer.from(await page.evaluate(() => T.save())));
    return JSON.parse(py(`
import sys, json, openpyxl
ws = openpyxl.load_workbook(sys.argv[1], data_only=True)[sys.argv[2]]
print(json.dumps([ws[r].value for r in sys.argv[3].split(",")]))`, path.join(tmp, "zapis.xlsx"), sheet, refs.join(",")));
  };
  const stats = ({ sum, avg, min, max }) => [sum, avg, min, max];
  let page;

  // ── 1 i 2: godziny ─────────────────────────────────────────────────────────
  for (const sys of ["1900", "1904"]) {
    page = await open(`${sys}.xlsx`);
    const HOURS = ["53:30", "13:22:30", "8:15", "23:30"];
    same(`${sys}: pasek, godziny h:mm z pliku`, stats(await page.evaluate(() => T.pick("B2", "B5"))), HOURS);
    same(`${sys}: pasek, czas [h]:mm z pliku`, stats(await page.evaluate(() => T.pick("C2", "C5"))), HOURS);
    same(`${sys}: pasek, wynik formuły`, stats(await page.evaluate(() => T.pick("E2", "E5"))), ["107:00", "26:45", "16:30", "47:00"]);
    same(`${sys}: pasek, godziny z liczbami (doby, jak Excel)`, stats(await page.evaluate(() => T.pick("C2", "D5"))), ["16,229167", "2,028646", "8:15", "5"]);
    same(`${sys}: oglądanie nie zmienia pliku`, await page.evaluate(() => hasUnsavedChanges), false);
    await run(page, () => { T.type("F2", "10:30"); T.type("F3", "7:05"); T.type("F4", "22:00"); T.type("F5", "9:00"); });
    same(`${sys}: pasek, godziny wpisane`, stats(await page.evaluate(() => T.pick("F2", "F5"))), ["48:35", "12:08:45", "7:05", "22:00"]);
    same(`${sys}: sumy całego widoku bez godzin z zegara`, await page.evaluate(() => { setSelectedCell("", -1); setFocusedCell("", -1); return Object.fromEntries([...document.querySelectorAll("#cellStatsBar .cell-stat")].map((e) => [e.querySelector(".cell-stat-label").textContent, e.querySelector(".cell-stat-value").textContent])); }),
      { "Σ Czas pracy": "53:30", "Σ Liczba": "14", "Σ Podwojnie": "107:00" });
    same(`${sys}: raport podaje sumę i średnią godzin`, await page.evaluate(() => {
      window.__report.open();
      const txt = document.getElementById("rpPage").innerText;
      window.__report.close();
      return [/Czas pracy[^\n]*53:30/.test(txt.replace(/\n+/g, " ")), /2330|2 330|\.1899|\.1904/.test(txt)];
    }), [true, false]);
    // wpisana godzina między godzinami z pliku
    await run(page, () => { T.type("B3", "10:00"); setPrimarySort("Od", "asc"); applyCurrentSort(); });
    same(`${sys}: sortowanie godzin z pliku i wpisanych`, await page.evaluate(() => currentDisplayModel.rows.map((r) => getDisplayValue(r, 1))), ["9:45", "10:00", "12:00", "23:30"]);
    await page.close();
  }

  // ── 3: SUMY.CZĘŚCIOWE a filtr ──────────────────────────────────────────────
  const ALL = [111111, 111111, 111111, 222222, 111111];
  const REFS = ["C2", "C3", "C4", "C5", "C6"];
  page = await open("sumy.xlsx");
  const calc = () => page.evaluate((r) => [T.v("Dane", ...r), T.v("Raport", "A2", "A3")], REFS);
  same("sumy częściowe: otwarcie", await calc(), [ALL, [6, 222222]]);
  await run(page, () => T.find("B"));
  same("sumy częściowe: po filtrze tylko widoczne", await calc(), [[101010, 101010, 111111, 202020, 101010], [3, 202020]]);
  same("sumy częściowe: tabela pokazuje nowy wynik", await page.evaluate(() => T.see("C3", "C5")), ["101010", "202020"]);
  same("filtr nie zmienia pliku", [await page.evaluate(() => hasUnsavedChanges), await saved(page, "Dane", REFS)], [false, ALL]);
  await run(page, () => T.type("B2", "1001")); // schowany wiersz
  await run(page, () => T.type("B3", "20"));
  same("edycja przy filtrze: ekran", await calc(), [[101020, 101020, 112121, 202040, 101020], [3, 202040]]);
  same("edycja przy filtrze: do pliku wyniki bez filtra", [await saved(page, "Dane", REFS), await saved(page, "Raport", ["A2", "A3"])], [[112121, 112121, 112121, 224242, 112121], [6, 224242]]);
  await run(page, () => T.type("D3", "=SUMY.CZĘŚCIOWE(9;B2:B7)"));
  same("suma wpisana przy filtrze: ekran i plik", [await page.evaluate(() => T.v("Dane", "D3")), await saved(page, "Dane", ["D3"])], [[101020], [112121]]);
  await run(page, () => undoLast()); await run(page, () => redoLast());
  same("suma po Cofnij i Ponów: ekran i plik", [await page.evaluate(() => T.v("Dane", "D3")), await saved(page, "Dane", ["D3"])], [[101020], [112121]]);
  await run(page, () => T.find(""));
  same("sumy częściowe: zdjęty filtr", await calc(), [[112121, 112121, 112121, 224242, 112121], [6, 224242]]);
  // formuła liczona w tle (Worker) przelicza cały skoroszyt; filtra nie zna, a ekran i plik mają się zgadzać jak wyżej
  await run(page, () => { T.type("D4", '=ADR.POŚR("B4")'); T.find("B"); });
  await page.evaluate(() => swbFormulaWhenIdle(15000));
  await run(page, () => T.type("B3", "10"));
  await page.evaluate(() => swbFormulaWhenIdle(15000));
  same("liczenie w tle przy filtrze: ekran i plik", [await calc(), await page.evaluate(() => fcBackend.isActive()), await saved(page, "Dane", REFS)], [[[101010, 101010, 112111, 202020, 101010], [3, 202020]], true, [112111, 112111, 112111, 224222, 112111]]);
  await run(page, () => { undoLast(); undoLast(); T.find(""); });
  // wiersze ukryte w pliku: filtr tabeli z warunkiem pomija je też w kodzie 9, ukryte ręcznie nie
  await run(page, () => { workbook.Sheets.Tabela.B2.v = 2; workbook.Sheets.Zwykly.B2.v = 2; swbFormulaRecalcAll(); });
  same("kod 9 i wiersze ukryte w pliku: filtr tabeli, ręcznie", await page.evaluate(() => [...T.v("Tabela", "D2"), ...T.v("Zwykly", "D2")]), [10102, 111112]);
  await page.close();

  // ── 4: widok po Cofnij i Ponów wstawienia / usunięcia wiersza ──────────────
  page = await open("dlugi.xlsx");
  const view = () => page.evaluate(() => {
    const wrap = document.getElementById("tableWrap").getBoundingClientRect();
    const td = document.querySelector("#dataTable td.cell-active, #dataTable tr.row-focused td[data-col-index]");
    const b = td && td.getBoundingClientRect();
    return [focusedCellState && focusedCellState.rowKey, !!b && b.top >= wrap.top && b.bottom <= wrap.bottom + 1];
  });
  const fileStep = async (fn) => { await page.evaluate(fn); await page.waitForFunction(() => !T.busy()); await settled(page); };
  for (const kind of ["ins", "del"]) {
    await run(page, () => { sheetEditUi.setMode("edit"); setSelectionKind("cell", { repaint: false }); setFocusedCell("wide:300", 2, { scroll: true }); });
    await page.evaluate((k) => swbRowOpsUi.run(k, "row"), kind);
    await settled(page);
    await fileStep(() => undoLast());
    same(`${kind}: po Cofnij widać miejsce zmiany`, await view(), ["wide:300", true]);
    await fileStep(() => redoLast());
    same(`${kind}: po Ponów widać miejsce zmiany`, await view(), ["wide:300", true]);
    await fileStep(() => undoLast());
  }
  await page.close();

  // ── 5: awaria zaraz po „Przywróć”, przecinek w .xls ────────────────────────
  const crash = async () => {
    await page.evaluate(async () => {
      Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" });
      document.dispatchEvent(new Event("visibilitychange"));
      await swbDrafts._flush();
    });
    await page.close({ runBeforeUnload: false });
    page = await blank();
  };
  await profile();
  page = await open("sumy.xlsx");
  await run(page, () => { sheetSelect.value = "Zwykly"; loadBtn.click(); });
  await ready(page);
  await run(page, () => { T.type("C2", "zmiana"); T.find("A"); });
  await crash();
  // arkusz nigdy się nie wczyta: tyle zdąży aplikacja, która pada zaraz po „Przywróć”
  await page.evaluate(() => { buildRowsAsync = () => new Promise(() => {}); });
  await page.click("#draftRecovery .btn.primary");
  await page.waitForFunction(() => hasUnsavedChanges);
  await page.evaluate(() => swbDrafts._flush());
  await crash();
  await page.click("#draftRecovery .btn.primary");
  await page.waitForFunction(() => currentDisplayModel);
  await ready(page);
  same("po drugiej awarii wraca arkusz, filtr i zmiana", await page.evaluate(() => [currentSheetName, quickSearchEl.value, viewRows.length, T.see("C2")[0]]), ["Zwykly", "A", 3, "zmiana"]);
  await page.evaluate(() => swbDrafts._flush());

  const xls = await page.evaluate(() => {
    const ws = XLSX.utils.aoa_to_sheet([["Kwota", "Opis"], [1.5, "a"], [2.5, "b"], [3.5, "c"]]);
    ["A2", "A3", "A4"].forEach((r) => { ws[r].z = "0.00"; });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Dane");
    return Array.from(new Uint8Array(XLSX.write(wb, { bookType: "xls", type: "array" })));
  });
  fs.writeFileSync(path.join(tmp, "stary.xls"), Buffer.from(xls));
  await profile();
  page = await open("stary.xls");
  await run(page, () => T.type("A3", "5.12.2026"));
  const before = await page.evaluate(() => T.see("A2", "A3"));
  await crash();
  await page.click("#draftRecovery .btn.primary");
  await page.waitForFunction(() => currentDisplayModel);
  await ready(page);
  same(".xls po „Przywróć”: polski przecinek", [before, await page.evaluate(() => T.see("A2", "A3"))], [["1,50", "46361,00"], ["1,50", "46361,00"]]);

  same("bez błędów strony", errors, []);
  await browser.close();
  fs.rmSync(tmp, { recursive: true, force: true });
  console.log(fails.length ? `\n✗ godziny-sumy (${ENGINE}):\n  ${fails.map((f) => `✗ ${f}`).join("\n  ")}` : `✅ godziny-sumy (${ENGINE})`);
  process.exit(fails.length ? 1 : 0);
})().catch((e) => { console.error("BŁĄD", e); process.exit(1); });

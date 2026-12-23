// save-formula-results-playwright.js — zapisany plik ma te same wyniki formuł, które widać na ekranie
// (zwiad 2026-12: B9 stare sumy po zapisie, B10 puste wyniki po wstawieniu wiersza, B17 listy bez pozycji).
//
// Każdy scenariusz: zmiana → buildOutputBytes → odczyt zapisanego <v> prosto z XML pliku, bez liczenia w aplikacji.
// Oba tory zapisu: Rust/WASM i zapasowy JS. Pliki są syntetyczne, składane w teście.

const pw = require("playwright");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";

const CALC_OK = '<calcPr calcId="191029"/>'; // zapisał Excel: wynikom z pliku wierzymy
const CALC_FULL = '<calcPr calcId="191029" fullCalcOnLoad="1"/>'; // „przelicz przy otwarciu” — każdy zapis tej aplikacji

const row = (r, ...cells) => `<row r="${r}">${cells.join("")}</row>`;
const n = (ref, v) => `<c r="${ref}"><v>${v}</v></c>`;
const s = (ref, v) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
const f = (ref, text, v, a = "", fa = "") => `<c r="${ref}"${a}><f${fa}>${text}</f>${v === null ? "" : `<v>${v}</v>`}</c>`;

// Dane: suma, formuły wspólne, łańcuch liczony od dołu, tekst / logiczna / błąd, formuły spoza możliwości aplikacji
const DANE = [
  row(1, s("A1", "Kwota"), s("B1", "Podwójnie"), s("C1", "Saldo"), s("D1", "Różne"), s("E1", "Obce"), s("F1", "CSE")),
  row(2, n("A2", 100), f("B2", "A2*2", 200, "", ' t="shared" ref="B2:B4" si="0"'), f("C2", "C3+1", 106), f("D2", "&quot;Suma: &quot;&amp;A5", "Suma: 600", ' t="str"'), f("E2", "[1]Inny!A1+A2", 777), f("F2", "A2:A3*2", 200, "", ' t="array" ref="F2:F3"')),
  row(3, n("A3", 200), '<c r="B3"><f t="shared" si="0"/><v>400</v></c>', f("C3", "C4+1", 105), f("D3", "A5&gt;1000", 0, ' t="b"'), f("E3", "MOJAFUNKCJA(A2)", 55), n("F3", 400)),
  row(4, n("A4", 300), '<c r="B4"><f t="shared" si="0"/><v>600</v></c>', f("C4", "C5+1", 104), f("D4", "1/(A2-1000)", "-1.1111111111111111E-3"), f("E4", "IFERROR(MOJAFUNKCJA(A2),0)", 56)),
  row(5, f("A5", "SUM(A2:A4)", 600, ' s="1"'), f("C5", "C6+1", 103), f("E5", "NieznanaNazwa*A2", 57)),
  row(6, f("C6", "C7+1", 102), f("E6", "E3*2", 110)),
  row(7, f("C7", "A2+1", 101), f("E7", "A3+1", 201)),
].join("");
const RAPORT = row(1, f("A1", "Dane!A5*2", 1200)) + row(2, f("A2", "A1+1", 1201));
const LISTA = [
  row(1, s("A1", "Kategoria"), s("B1", "Kwota"), s("C1", "-"), s("D1", "Unikatowe"), s("E1", "Filtr"), s("F1", "Sort")),
  row(2, s("A2", "Dom"), n("B2", 30)), row(3, s("A3", "Auto"), n("B3", 10)), row(4, s("A4", "Dom"), n("B4", 20)), row(5, s("A5", "Sport &amp; gry"), n("B5", 40)),
].join("");

// zawieszona strona nie może trzymać całej bramki
const DIAG = { t0: Date.now(), l: [], k: "" };
setTimeout(() => { console.error(`✗ POMIAR save ${ENGINE} (limit): ${DIAG.l.join(" ")}`); console.error(`❌ save-formula-results (${ENGINE}): przekroczony czas`); process.exit(1); }, 90000).unref();

(async () => {
  const browser = await pw[ENGINE].launch();
  const ctx = await browser.newContext({ viewport: { width: 1200, height: 800 }, serviceWorkers: "block", locale: "pl-PL" });
  await ctx.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.setDefaultTimeout(30000);
  const fails = [];
  page.on("pageerror", (e) => fails.push(`błąd strony: ${e.message}`));
  await page.goto(APP_URL);
  await page.waitForFunction(() => typeof handleFile === "function" && typeof swbDrafts !== "undefined");
  await page.evaluate(async () => {
    document.getElementById("heroSplash")?.remove();
    await ensureXlsxLibs(false);
    const T = (window.__t = { wasm: 0 });
    const api = globalThis.SWB_XLSX_WASM;
    const patch = api.patchXlsxAsync;
    T.path = (p) => {
      api.patchXlsxAsync = p === "js" ? async () => { throw new Error("test: tor JS"); }
        : async (...a) => { const o = await patch.apply(api, a); if (o && o.byteLength > 22) T.wasm++; return o; };
    };
    // sheets: { nazwa: treść <sheetData> }; style s: 1 = kwota, 2 = [h]:mm:ss, 3 = data; x: przedrostek w workbook.xml
    T.make = async (sheets, calc, { wbPr = "", x: px = "" } = {}) => {
      const zip = new JSZip();
      const names = Object.keys(sheets);
      const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
      const h = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
      const rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
      zip.file("[Content_Types].xml", `${h}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${ct}.worksheet+xml"/>`).join("")}</Types>`);
      zip.file("_rels/.rels", `${h}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rt}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
      zip.file("xl/workbook.xml", `${h}<${px}workbook ${px ? ns.replace("xmlns=", `xmlns:${px.slice(0, -1)}=`) : ns}>${wbPr}<${px}sheets>${names.map((x, i) => `<${px}sheet name="${x}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</${px}sheets>${calc}</${px}workbook>`);
      zip.file("xl/_rels/workbook.xml.rels", `${h}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rt}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId99" Type="${rt}/styles" Target="styles.xml"/></Relationships>`);
      zip.file("xl/styles.xml", `${h}<styleSheet ${ns}><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="4" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>${[46, 14].map((x) => `<xf numFmtId="${x}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join("")}</cellXfs></styleSheet>`);
      names.forEach((x, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `${h}<worksheet ${ns}><sheetData>${sheets[x]}</sheetData></worksheet>`));
      return zip.generateAsync({ type: "uint8array" });
    };
    T.open = async (bytes) => {
      setDirtyState(false); // bez pytania o niezapisane zmiany poprzedniego scenariusza
      await handleFile(new File([bytes], "test.xlsx"));
      await T.sheet(workbook.SheetNames[0]);
      await swbFormulaWhenIdle(15000);
    };
    // zapis → { arkusz: { A1: { v, t, f, ref, cm, xml } } }; DOMParser pilnuje przy okazji poprawności XML
    T.save = async () => {
      const bytes = await buildOutputBytes("xlsx");
      const zip = await JSZip.loadAsync(bytes);
      const out = { __bytes: bytes, __wb: await zip.file("xl/workbook.xml").async("string") };
      for (let i = 0; i < workbook.SheetNames.length; i++) {
        const xml = await zip.file(`xl/worksheets/sheet${i + 1}.xml`).async("string");
        const doc = new DOMParser().parseFromString(xml, "application/xml");
        if (doc.getElementsByTagName("parsererror").length) throw new Error(`zły XML: ${workbook.SheetNames[i]}`);
        const map = (out[workbook.SheetNames[i]] = {});
        let last = [0, 0];
        for (const c of doc.getElementsByTagName("c")) {
          const ref = c.getAttribute("r");
          const p = XLSX.utils.decode_cell(ref);
          if (p.r < last[0] || (p.r === last[0] && p.c < last[1]) || map[ref]) throw new Error(`zła kolejność komórek: ${ref}`);
          last = [p.r, p.c];
          const fe = c.getElementsByTagName("f")[0];
          const ve = c.getElementsByTagName("v")[0];
          const is = c.getElementsByTagName("is")[0];
          map[ref] = { v: ve ? ve.textContent : is ? is.textContent : null, t: c.getAttribute("t"), s: c.getAttribute("s"), f: fe ? fe.textContent : null, ft: fe && fe.getAttribute("t"), ref: fe && fe.getAttribute("ref"), xml: (xml.match(new RegExp(`<c r="${ref}"(?:[^>]*/>|[^>]*>.*?</c>)`)) || [""])[0] };
        }
      }
      return out;
    };
    T.sheet = async (name) => { currentSheetName = ""; sheetSelect.value = name; loadBtn.click(); for (let i = 0; i < 200 && currentSheetName !== name; i++) await new Promise((r) => setTimeout(r, 20)); };
    T.num = (r1, c, v) => updateSheetCell(r1 - 1, c, { type: "number", value: v });
    T.v = (sh, ref) => { const c = workbook.Sheets[sh][ref]; return c ? c.v : undefined; };
    T.rowOp = (kind, at, sheet = currentSheetName) => swbSheetOpsUi.apply(async (zip) => {
      const res = await swbRowOps.apply(zip, { sheet, axis: "row", kind, at, count: 1 });
      if (!res.ok) throw new Error(res.reason);
      return sheet;
    }, () => "ok");
  });

  let path = "";
  const ok = (name, cond, got) => { const k = `${path}${name.match(/^\d+/)?.[0] || "k"}`; if (k !== DIAG.k) { DIAG.k = k; DIAG.l.push(`${k}:${Math.round((Date.now() - DIAG.t0) / 100) / 10}`); } console.log(`${cond ? "ok  " : "BŁĄD"} [${path}] ${name}${cond ? "" : ` — ${JSON.stringify(got)}`}`); if (!cond) fails.push(`[${path}] ${name} — ${JSON.stringify(got)}`); };
  const vals = (m, refs) => refs.map((r) => (m[r] ? m[r].v : undefined)).join("|");
  const run = (fn, arg) => page.evaluate(fn, arg);

  for (path of ["wasm", "js"]) {
    await run((p) => window.__t.path(p), path);

    // 1. B9: zmiana kwoty → wszystkie zależne, także w innym arkuszu i na końcu łańcucha
    const one = await run(async ([sheets, calc]) => {
      const T = window.__t;
      const src = await T.make(sheets, calc);
      await T.open(src);
      await T.sheet("Dane");
      const clean = await T.save();
      T.num(2, 0, 1000);
      const a = await T.save();
      const screen = Object.fromEntries(["A5", "C2", "D2"].map((r) => [r, T.v("Dane", r)]));
      T.num(2, 0, 100); // powrót do starej wartości — wyniki też wracają
      const back = await T.save();
      await T.open(a.__bytes);
      const again = { sum: T.v("Dane", "A5"), rep: T.v("Raport", "A2"), e: ["E2", "E3", "E4", "E5"].map((r) => T.v("Dane", r)) };
      const resaved = await T.save();
      return { clean, a, back, screen, again, resaved };
    }, [{ Dane: DANE, Raport: RAPORT }, CALC_OK]);
    const d = one.a.Dane;
    ok("1. suma, wynik z innego arkusza i kolejny za nim", vals(d, ["A5"]) === "1500" && vals(one.a.Raport, ["A1", "A2"]) === "3000|3001", [d.A5, one.a.Raport]);
    ok("1. łańcuch liczony od dołu (6 ogniw)", vals(d, ["C2", "C3", "C4", "C5", "C6", "C7"]) === "1006|1005|1004|1003|1002|1001", vals(d, ["C2", "C3", "C4", "C5", "C6", "C7"]));
    ok("1. formuła wspólna: nowy wynik, grupa zostaje", d.B2.v === "2000" && d.B2.ft === "shared" && d.B3.xml === '<c r="B3"><f t="shared" si="0"/><v>400</v></c>', [d.B2, d.B3]);
    ok("1. tekst, PRAWDA i błąd mają właściwy typ", d.D2.v === "Suma: 1500" && d.D2.t === "str" && d.D3.v === "1" && d.D3.t === "b" && d.D4.v === "#DIV/0!" && d.D4.t === "e", [d.D2, d.D3, d.D4]);
    ok("1. styl i tekst formuły zostają", d.A5.s === "1" && d.A5.f === "SUM(A2:A4)", d.A5);
    ok("1. ekran = plik", String(one.screen.A5) === d.A5.v && String(one.screen.C2) === d.C2.v && one.screen.D2 === d.D2.v, one.screen);
    ok("1. formuły, których aplikacja nie policzy, trzymają zapisany wynik", vals(d, ["E2", "E3", "E4", "E5", "E6"]) === "777|55|56|57|110", vals(d, ["E2", "E3", "E4", "E5", "E6"]));
    ok("1. niezależna komórka i CSE bez zmian co do bajtu", d.E7.xml === '<c r="E7"><f>A3+1</f><v>201</v></c>' && d.F2.xml === '<c r="F2"><f t="array" ref="F2:F3">A2:A3*2</f><v>200</v></c>', [d.E7, d.F2]);
    ok("1. powrót do starej kwoty przywraca wyniki", vals(one.back.Dane, ["A5", "C2", "D2"]) === "600|106|Suma: 600" && one.back.Raport.A2.v === "1201", one.back.Dane.A5);
    ok("1. zapis bez zmian nie rusza komórek", Object.values(one.clean.Dane).every((c) => c.xml && !/undefined|NaN/.test(c.xml)) && vals(one.clean.Dane, ["A5", "E2", "E4"]) === "600|777|56", one.clean.Dane.A5);
    ok("1. po ponownym otwarciu to samo, nieobliczalne nadal bez zmian", one.again.sum === 1500 && one.again.rep === 3001 && one.again.e.join() === "777,55,56,57", one.again);
    ok("1. drugi zapis też ich nie psuje", vals(one.resaved.Dane, ["A5", "E2", "E3", "E4", "E5"]) === "1500|777|55|56|57", vals(one.resaved.Dane, ["A5", "E2", "E3", "E4", "E5"]));

    // 2. plik zapisany dawniej ze starymi sumami: fullCalcOnLoad → liczymy przy otwarciu; bez calcPr też
    const old = await run(async ([dane, raport, calcs]) => {
      const T = window.__t;
      const res = [];
      for (const calc of calcs) {
        await T.open(await T.make({ Dane: dane.replace("<v>100</v>", "<v>1000</v>"), Raport: raport }, calc));
        res.push({ sum: T.v("Dane", "A5"), rep: T.v("Raport", "A2"), e: ["E2", "E3", "E4", "E5"].map((r) => T.v("Dane", r)).join(), saved: await T.save() });
      }
      return res;
    }, [DANE, RAPORT, [CALC_FULL, "", CALC_OK]]);
    ok("2. stary plik ze starymi sumami po otwarciu liczy się od nowa", old[0].sum === 1500 && old[0].rep === 3001 && old[0].e === "777,55,56,57", { ...old[0], saved: 0 });
    ok("2. … i po zapisie ma dobre wyniki", vals(old[0].saved.Dane, ["A5", "C2", "E3"]) === "1500|1006|55", old[0].saved.Dane.A5);
    ok("2. plik bez <calcPr> (ze skryptu) też", old[1].sum === 1500 && old[1].rep === 3001, { ...old[1], saved: 0 });
    ok("2. zapis dopisuje znacznik przeliczenia, gdy plik go nie miał", /<\/sheets><calcPr fullCalcOnLoad="1"\/><\/workbook>/.test(old[1].saved.__wb), old[1].saved.__wb.slice(-160));
    ok("2. plik zapisany przez Excela otwiera się z wynikami z pliku", old[2].sum === 600, old[2].sum);

    // 3. B10: wstawienie i usunięcie wiersza
    const rows = await run(async ([sheets, calc]) => {
      const T = window.__t;
      await T.open(await T.make(sheets, calc));
      await T.sheet("Dane");
      T.num(2, 0, 1000);
      const ins = await T.rowOp("ins", 4);
      await swbFormulaWhenIdle(15000);
      const a = await T.save();
      const del = await T.rowOp("del", 4);
      await swbFormulaWhenIdle(15000);
      const b = await T.save();
      const del2 = await T.rowOp("del", 4); // znika A4 = 300
      const c = await T.save();
      return { ins, del, del2, a, b, c };
    }, [{ Dane: DANE, Raport: RAPORT }, CALC_OK]);
    const empty = (m) => ["Dane", "Raport"].flatMap((sh) => Object.entries(m[sh]).filter(([, c]) => c.f !== null && c.v === null).map(([r]) => `${sh}!${r}`));
    ok("3. po wstawieniu wiersza żadna formuła nie jest pusta", rows.ins && !empty(rows.a).length, empty(rows.a));
    ok("3. … a wyniki są aktualne", vals(rows.a.Dane, ["A6", "C2", "D2"]) === "1500|1006|Suma: 1500" && rows.a.Raport.A2.v === "3001" && rows.a.Dane.A6.f === "SUM(A2:A5)", [rows.a.Dane.A6, rows.a.Raport]);
    ok("3. … nieobliczalne trzymają wynik", vals(rows.a.Dane, ["E2", "E3", "E5", "E6"]) === "777|55|56|57", vals(rows.a.Dane, ["E2", "E3", "E5", "E6"]));
    ok("3. usunięcie wstawionego wiersza", rows.del && !empty(rows.b).length && vals(rows.b.Dane, ["A5", "C2"]) === "1500|1006", [empty(rows.b), rows.b.Dane.A5]);
    ok("3. usunięcie wiersza z danymi: nowa suma", rows.del2 && rows.c.Dane.A4.v === "1200" && rows.c.Raport.A2.v === "2401", [rows.c.Dane.A4, rows.c.Raport]);

    // 4. B17: listy rozlewane — wszystkie pozycje w pliku, po otwarciu, po skróceniu, wydłużeniu i usunięciu
    const sp = await run(async ([sheets, calc]) => {
      const T = window.__t;
      await T.open(await T.make(sheets, calc));
      await T.sheet("Lista");
      const res = [swbFormulaCommitAt(1, 3, "=UNIKATOWE(A2:A5)", { silent: true }), swbFormulaCommitAt(1, 4, "=FILTRUJ(B2:B5;B2:B5>15)", { silent: true }), swbFormulaCommitAt(1, 5, "=SORTUJ(B2:B5)", { silent: true })];
      const typed = await T.save();
      await T.open(typed.__bytes);
      await T.sheet("Lista");
      const opened = ["D2", "D3", "D4", "E2", "E3", "E4", "F2", "F3", "F4", "F5"].map((r) => T.v("Lista", r)).join("|");
      T.num(2, 1, 5); // 30 → 5: FILTRUJ krótsze o jedną pozycję, SORTUJ w innej kolejności
      const shorter = await T.save();
      updateSheetCell(3, 0, { type: "string", value: "Zdrowie" }); // UNIKATOWE dłuższe
      const longer = await T.save();
      const re = await (async () => { await T.open(longer.__bytes); return ["D2", "D3", "D4", "D5", "E2", "E3", "E4"].map((r) => T.v("Lista", r) ?? "-").join("|"); })();
      await T.sheet("Lista");
      updateSheetCell(1, 3, { value: null });
      const gone = await T.save();
      updateSheetCell(1, 5, { type: "string", value: "koniec" }); // lista nadpisana tekstem
      const over = await T.save();
      return { res, typed, opened, shorter, longer, re, gone, over };
    }, [{ Lista: LISTA }, CALC_OK]);
    const L = (k) => sp[k].Lista;
    ok("4. wpisane listy: wszystkie pozycje w pliku", vals(L("typed"), ["D2", "D3", "D4", "E2", "E3", "E4", "F2", "F3", "F4", "F5"]) === "Dom|Auto|Sport & gry|30|20|40|10|20|30|40", sp.typed.Lista);
    ok("4. … zakres tablicy i brak <f> w pozycjach", L("typed").D2.ref === "D2:D4" && L("typed").D2.ft === "array" && L("typed").D3.f === null, [L("typed").D2, L("typed").D3]);
    ok("4. po otwarciu widać wszystkie pozycje", sp.opened === "Dom|Auto|Sport & gry|30|20|40|10|20|30|40", sp.opened);
    ok("4. lista krótsza: nowy zakres, bez osieroconej komórki", L("shorter").E2.ref === "E2:E3" && vals(L("shorter"), ["E2", "E3"]) === "20|40" && !(L("shorter").E4 && L("shorter").E4.v !== null) && vals(L("shorter"), ["F2", "F3", "F4", "F5"]) === "5|10|20|40", [L("shorter").E2, L("shorter").E3, L("shorter").E4]);
    ok("4. lista dłuższa", L("longer").D2.ref === "D2:D5" && vals(L("longer"), ["D2", "D3", "D4", "D5"]) === "Dom|Auto|Zdrowie|Sport & gry", [L("longer").D2, L("longer").D5]);
    ok("4. … i po otwarciu", sp.re === "Dom|Auto|Zdrowie|Sport & gry|20|40|-", sp.re);
    ok("4. usunięta lista nie zostawia pozycji w pliku", ["D2", "D3", "D4", "D5"].every((r) => !L("gone")[r] || (L("gone")[r].v === null && L("gone")[r].f === null)), ["D2", "D3", "D4", "D5"].map((r) => L("gone")[r]));
    ok("4. lista nadpisana tekstem: sam tekst, bez znacznika tablicy i starych pozycji", L("over").F2.v === "koniec" && !/cm=/.test(L("over").F2.xml) && ["F3", "F4", "F5"].every((r) => !L("over")[r] || L("over")[r].v === null), ["F2", "F3", "F4", "F5"].map((r) => L("over")[r]));

    // 5. formuła wpisana w tej sesji, potem zmiana danych; format i notatka na komórce z formułą; Cofnij
    const ed = await run(async ([sheets, calc]) => {
      const T = window.__t;
      await T.open(await T.make(sheets, calc));
      await T.sheet("Dane");
      swbFormulaCommitAt(8, 0, "=A5+B4", { silent: true });
      T.num(4, 0, 0);
      cfmtRecord("Dane", "A5", { numFmt: "0.0" });
      pendingSheetEdits("Dane").C2 = { note: "uwaga" };
      const a = await T.save();
      pendingSheetEdits("Dane").B3 = { t: "n", v: 1 }; // jedna z grupy wspólnej nadpisana liczbą
      workbook.Sheets.Dane.B3 = { t: "n", v: 1, w: "1" };
      const b = await T.save();
      return { a, b };
    }, [{ Dane: DANE, Raport: RAPORT }, CALC_OK]);
    ok("5. formuła z tej sesji ma wynik po późniejszej zmianie danych", ed.a.Dane.A9.v === "300", ed.a.Dane.A9);
    ok("5. zmiana formatu i nowy wynik naraz", ed.a.Dane.A5.v === "300" && ed.a.Dane.A5.s !== "1" && ed.a.Dane.A5.f === "SUM(A2:A4)", ed.a.Dane.A5);
    ok("5. rozdzielona grupa wspólna: sąsiad ma formułę i wynik", ed.b.Dane.B4.f === "A4*2" && ed.b.Dane.B4.v === "0" && ed.b.Dane.B2.f === "A2*2" && ed.b.Dane.B2.v === "200" && ed.b.Dane.B3.v === "1", [ed.b.Dane.B2, ed.b.Dane.B3, ed.b.Dane.B4]);

    // 6. IronCalc (Worker): zapis natychmiast po zmianie, zanim silnik skończy liczyć
    const ic = await run(async ([dane, calc]) => {
      const T = window.__t;
      await T.open(await T.make({ Dane: dane }, calc));
      await T.sheet("Dane");
      T.num(2, 0, 1000);
      const a = await T.save();
      await T.open(a.__bytes);
      const e = ["E2", "E3", "E4", "E5", "E6"].map((r) => T.v("Dane", r)).join();
      const b = await T.save();
      return { a, b, e };
    }, [DANE + row(8, f("A8", "_xlfn.LET(_xlpm.x,A5,_xlpm.x*2)", 1200), f("B8", "A8+1", 1201)), CALC_OK]);
    ok("6. LET (silnik w tle) i formuła za nim: świeży wynik mimo natychmiastowego zapisu", vals(ic.a.Dane, ["A8", "B8", "A5", "C2"]) === "3000|3001|1500|1006", vals(ic.a.Dane, ["A8", "B8", "A5", "C2"]));
    ok("6. nieobliczalne bez zmian także z tym silnikiem", vals(ic.a.Dane, ["E2", "E3", "E4", "E5", "E6"]) === "777|55|56|57|110" && ic.e === "777,55,56,57,110" && vals(ic.b.Dane, ["E2", "E3", "E4", "E5", "E6"]) === "777|55|56|57|110", [vals(ic.a.Dane, ["E2", "E3", "E4", "E5", "E6"]), ic.e, vals(ic.b.Dane, ["E2", "E3", "E4", "E5", "E6"])]);

    // 7. przywrócona wersja robocza: formuły zależne od przywróconych kwot, lista znowu rozlana
    const dr = await run(async ([sheets, calc]) => {
      const T = window.__t;
      await T.open(await T.make(sheets, calc));
      await T.sheet("Lista");
      swbFormulaCommitAt(1, 3, "=UNIKATOWE(A2:A5)", { silent: true });
      await T.sheet("Dane");
      T.num(2, 0, 1000);
      setDirtyState(true);
      await swbDrafts.saveImmediately();
      await swbDrafts._flush();
      const id = swbDrafts._id();
      const restored = await swbDrafts.restore(id);
      await swbFormulaWhenIdle(15000);
      return { restored, sum: T.v("Dane", "A5"), rep: T.v("Raport", "A2"), saved: await T.save() };
    }, [{ Dane: DANE, Raport: RAPORT, Lista: LISTA }, CALC_OK]);
    ok("7. po przywróceniu wersji roboczej wyniki są aktualne", dr.restored && dr.sum === 1500 && dr.rep === 3001, { ...dr, saved: 0 });
    ok("7. … w pliku też, razem z listą", vals(dr.saved.Dane, ["A5", "C2", "E2"]) === "1500|1006|777" && vals(dr.saved.Lista, ["D2", "D3", "D4"]) === "Dom|Auto|Sport & gry", [dr.saved.Dane.A5, dr.saved.Lista.D2, dr.saved.Lista.D3]);

    // 8. godziny ponad dobę i daty z początku 1900 r.: liczba w pliku = liczba, z której liczą formuły zależne
    const CZAS = [
      row(2, f("A2", "0.5+C2-C2", 0.5, ' s="2"'), n("C2", 1)), row(3, '<c r="A3" s="2"><v>0.5</v></c>'), row(4, '<c r="A4" s="2"><v>0.5</v></c>', '<c r="C4" s="2"><v>2</v></c>', f("D4", "C4*24*C2", 48)),
      row(5, f("A5", "SUM(A2:A4)*C2", 1.5, ' s="2"'), f("B5", "A5*24", 36), '<c r="C5" s="2"><v>60.25</v></c>', f("D5", "C5*24*C2", 1446)),
      row(6, f("A6", "DATE(1900,1,15)+C2", 16, ' s="3"'), f("B6", "A6+0", 16)),
      row(7, f("A7", "60.5*C2", 60.5, ' s="2"'), f("B7", "A7*24", 1452)),
      row(8, f("A8", "C2/7", 0.142857142857143, ' s="2"'), f("B8", "A8*24", 3.42857142857143)),
    ].join("");
    const cz = await run(async ([dane, calcs]) => {
      const T = window.__t;
      const out = {};
      for (const [k, wbPr] of [["y1900", ""], ["y1904", '<workbookPr date1904="1"/>']]) {
        await T.open(await T.make({ Czas: dane }, calcs, { wbPr }));
        T.num(2, 2, 2);
        const shown = T.v("Czas", "A5");
        const a = await T.save();
        updateSheetCell(8, 0, { type: "date", value: new Date(workbook.Sheets.Czas.C4.v.getTime()) }); // wklejone 48:00:00 → A9
        cfmtRecord("Czas", "A9", { numFmt: "[h]:mm:ss" });
        updateSheetCell(9, 0, { type: "date", value: new Date(1900, 0, 15) }); // wpisana data → A10
        swbFormulaCommitAt(8, 1, "=A9*24", { silent: true });
        out[k] = { a: a.Czas, w: workbook.Sheets.Czas.A5.w, shown, b: (await T.save()).Czas };
      }
      return out;
    }, [CZAS, CALC_OK]);
    for (const [k, name] of [["y1900", "1900"], ["y1904", "1904"]]) {
      const m = cz[k].a;
      ok(`8. (${name}) suma godzin ponad dobę i godziny z niej`, vals(m, ["A5", "B5"]) === "3|72" && cz[k].w === "72:00:00", [m.A5.v, m.B5.v, cz[k].w]);
      ok(`8. (${name}) stała 48:00:00 czytana przez formułę`, vals(m, ["D4"]) === "96", m.D4);
      ok(`8. (${name}) godziny 1440–1464 (60. dzień)`, vals(m, ["A7", "B7", "D5"]) === "121|2904|2892", vals(m, ["A7", "B7", "D5"]));
      ok(`8. (${name}) wynik z ułamkami sekund`, Math.abs(Number(m.B8.v) - 48 / 7) < 1e-6, m.B8.v);
    }
    ok("8. data ze stycznia 1900", vals(cz.y1900.a, ["A6", "B6"]) === "17|17", vals(cz.y1900.a, ["A6", "B6"]));
    ok("8. wklejone 48:00:00 i formuła, która je czyta", vals(cz.y1900.b, ["A9", "B9"]) === "2|48", vals(cz.y1900.b, ["A9", "B9"]));
    ok("8. wpisana data 15.01.1900", cz.y1900.b.A10.v === "15", cz.y1900.b.A10);

    // 9. workbook.xml z przedrostkiem przestrzeni nazw: znacznik przeliczenia w istniejącym <x:calcPr>
    const px = await run(async (lista) => {
      const T = window.__t;
      const out = [];
      for (const calc of ['<x:calcPr calcId="1"/>', ""]) {
        await T.open(await T.make({ Lista: lista }, calc, { x: "x:" }));
        T.num(2, 1, 5);
        out.push((await T.save()).__wb);
      }
      return out;
    }, LISTA);
    ok("9. jeden <x:calcPr> z fullCalcOnLoad", px.every((x) => (x.match(/calcPr\b/g) || []).length === 1 && /<x:calcPr[^>]* fullCalcOnLoad="1"/.test(x)), px.map((x) => x.slice(-120)));

    // 10. Cofnij po usunięciu / nadpisaniu listy: pozycje wracają na ekran i do pliku
    const SPILL = LISTA
      .replace(/(<row r="2">.*?)(<\/row>)/, `$1${f("D2", "_xlfn.UNIQUE(A2:A5)", "Dom", ' t="str"', ' t="array" ref="D2:D4"')}$2`)
      .replace(/(<row r="3">.*?)(<\/row>)/, '$1<c r="D3" t="str"><v>Auto</v></c>$2').replace(/(<row r="4">.*?)(<\/row>)/, '$1<c r="D4" t="str"><v>Sport &amp; gry</v></c>$2');
    const un = await run(async ([lista, calcs]) => {
      const T = window.__t;
      const mem = () => ["D2", "D3", "D4"].map((r) => T.v("Lista", r) ?? "-").join("|");
      const file = async () => { const m = (await T.save()).Lista; return ["D2", "D3", "D4"].map((r) => m[r]?.v ?? "-").join("|"); };
      const out = [];
      for (const calc of calcs) {
        for (const kill of [() => updateSheetCell(1, 3, { value: null }), () => updateSheetCell(1, 3, { type: "string", value: "x" }), () => swbFormulaCommitAt(1, 3, "=SUMA(B2:B3)", { silent: true }), () => swbFormulaCommitAt(1, 3, "=UNIKATOWE(A2:A4)", { silent: true })]) {
          await T.open(await T.make({ Lista: lista }, calc));
          await T.sheet("Lista");
          const r = {};
          kill(); await swbFormulaWhenIdle(15000);
          r.killed = [mem(), await file()];
          undoLast(); await swbFormulaWhenIdle(15000);
          r.undo = [mem(), await file()];
          r.shown = [...document.querySelectorAll('#dataTable tbody tr[data-row-key] td[data-col-index="3"]')].slice(0, 3).map((x) => x.textContent.trim()).join("|");
          redoLast(); await swbFormulaWhenIdle(15000);
          r.redo = [mem(), await file()];
          undoLast(); T.num(2, 1, 5); await swbFormulaWhenIdle(15000);
          r.again = [mem(), await file()];
          out.push(r);
        }
      }
      return out;
    }, [SPILL, [CALC_FULL, CALC_OK]]);
    const FULL = "Dom|Auto|Sport & gry";
    un.forEach((r, i) => {
      const nm = `${["usunięta", "nadpisana tekstem", "nadpisana zwykłą formułą", "zamieniona na krótszą"][i % 4]}, ${i < 4 ? "zapis aplikacji" : "plik z Excela"}`;
      const want = ["-|-|-", "x|-|-", "40|-|-", "Dom|Auto|-"][i % 4];
      ok(`10. lista ${nm}: bez starych pozycji`, r.killed.concat(r.redo).every((x) => x === want), [r.killed, r.redo]);
      ok(`10. … Cofnij oddaje wszystkie pozycje`, r.undo.concat(r.again, r.shown).every((x) => x === FULL), [r.undo, r.again, r.shown]);
    });

    // 11. nieobliczalne formuły przy silniku w tle i bez niego: zostaje wynik z Excela, także błąd
    const G = [f("G1", 'TEXT(NieznanaNazwa,"0.00")', "12,34", ' t="str"'), f("H1", "AGGREGATE(9,5,NieznanaNazwa)", 99), f("J1", "NieznanaNazwa*A2", "#N/A", ' t="e"'), f("K1", "IFERROR(J1,5)", 5)].join("");
    const nf = await run(async ([dane, extra, calcs]) => {
      const T = window.__t;
      const out = [];
      for (const tail of ["", extra]) for (const calc of calcs) {
        await T.open(await T.make({ Dane: dane + tail }, calc));
        T.num(2, 0, 1000);
        const a = await T.save();
        swbFormulaCommitAt(9, 0, "=InnaNieznana*2", { silent: true });
        await swbFormulaWhenIdle(15000);
        out.push({ a: a.Dane, typed: T.v("Dane", "A10") });
      }
      return out;
    }, [DANE.replace("</row>", `${G}</row>`), row(8, f("A8", "_xlfn.LET(_xlpm.x,A5,_xlpm.x*2)", 1200), f("B8", "_xlfn.LET(_xlpm.x,1,IFERROR(NieznanaNazwa+_xlpm.x,0))", 88)), [CALC_OK, CALC_FULL]]);
    nf.forEach((r, i) => {
      const nm = `${i < 2 ? "bez silnika w tle" : "z silnikiem w tle"}, ${i % 2 ? "zapis aplikacji" : "plik z Excela"}`;
      ok(`11. (${nm}) zapisane wyniki zostają`, vals(r.a, ["G1", "H1", "J1", "K1", "A5"]) === "12,34|99|#N/A|5|1500" && (i < 2 || r.a.B8.v === "88"), vals(r.a, ["G1", "H1", "J1", "K1", "A5", "B8"]));
      ok(`11. (${nm}) wpisana formuła z nieznaną nazwą pokazuje błąd`, r.typed === "#NAME?", r.typed);
    });
    ok("11. LET ze zmienną liczy się dalej", nf[2].a.A8.v === "3000", nf[2].a.A8);

    // 12. lista się skraca, a zwolniona komórka ma w tej sesji notatkę albo nowy format
    const nt = await run(async ([lista, calcs]) => {
      const T = window.__t;
      const out = [];
      for (const calc of calcs) for (const kind of ["note", "fmt"]) {
        await T.open(await T.make({ Lista: lista }, calc));
        await T.sheet("Lista");
        if (kind === "note") pendingSheetEdits("Lista").D4 = { note: "uwaga" };
        else cfmtRecord("Lista", "D4", { numFmt: "0.00" });
        updateSheetCell(4, 0, { type: "string", value: "Dom" });
        const m = await T.save();
        out.push({ d4: m.Lista.D4 || null, ref: m.Lista.D2.ref });
      }
      return out;
    }, [SPILL, [CALC_FULL, CALC_OK]]);
    ok("12. zwolniona komórka z notatką lub formatem nie trzyma starej pozycji", nt.every((x) => x.ref === "D2:D3" && (!x.d4 || x.d4.v === null)), nt);
    ok("12. … a nowy format zostaje", nt[1].d4 && nt[1].d4.s, nt[1]);

    // 13. zmiana w obszarze listy, zanim skończy się indeksowanie formuł w tle
    const rc = await run(async (lista) => {
      const T = window.__t;
      const ric = window.requestIdleCallback;
      window.requestIdleCallback = () => 0;
      try {
        const bytes = await T.make({ Lista: lista }, '<calcPr calcId="191029"/>');
        await T.open(bytes);
        updateSheetCell(2, 3, { type: "string", value: "blokada" });
        updateSheetCell(2, 0, { type: "string", value: "Kino" });
        const a = await T.save();
        const anchor = T.v("Lista", "D2");
        await T.open(bytes);
        updateSheetCell(1, 3, { value: null });
        const b = await T.save();
        const mem = ["D2", "D3", "D4"].map((r) => T.v("Lista", r) ?? "-").join("|");
        await T.open(await T.make({ Lista: lista.replace("<v>Dom</v></c>", "<v/></c>").replace("<v>Auto</v>", "<v>wpis</v>") }, '<calcPr calcId="191029"/>'));
        updateSheetCell(2, 3, { type: "string", value: "blokada" });
        await swbFormulaWhenIdle(15000);
        const e = (await T.save()).Lista.D2;
        return { empty: [e.t, e.v], anchor, a: a.Lista, b: b.Lista, mem };
      } finally { window.requestIdleCallback = ric; }
    }, SPILL);
    ok("13. wpis w środku listy zostaje, lista zgłasza #ROZLANIE!", rc.a.D3.v === "blokada" && rc.anchor === "#SPILL!" && !(rc.a.D4 && rc.a.D4.v), [rc.a.D2, rc.a.D3, rc.a.D4, rc.anchor]);
    ok("13. #ROZLANIE! nie zostawia w pliku pustego <v/> ani typu tekstowego", rc.empty.join() === ",", rc.empty);
    ok("13. usunięta lista znika w całości", rc.mem === "-|-|-" && ["D2", "D3", "D4"].every((r) => !rc.b[r] || rc.b[r].v === null), [rc.mem, rc.b.D3, rc.b.D4]);

    const used = await run(() => { const x = window.__t.wasm; window.__t.wasm = 0; return x; });
    ok(path === "wasm" ? "zapis naprawdę szedł torem Rust/WASM" : "zapis naprawdę szedł torem JS", path === "wasm" ? used > 10 : used === 0, used);
  }

  await browser.close();
  if (fails.length) { console.log(`❌ save-formula-results (${ENGINE}): ${fails.length} błędów`); fails.forEach((x) => console.log("  ✗", x)); process.exit(1); }
  if (process.env.SLEEP_SCALE === "0.5") { console.log(`✗ POMIAR save ${ENGINE}: ${DIAG.l.join(" ")}`); process.exit(1); }
  console.log(`✅ save-formula-results (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });

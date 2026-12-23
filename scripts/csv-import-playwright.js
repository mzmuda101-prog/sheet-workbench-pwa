// csv-import-playwright.js — polski CSV/TSV otwiera się z prawdziwymi kwotami, datami i literami.
//
// Pliki są syntetyczne i powstają w teście. Sprawdza:
//   1. kwoty z przecinkiem i spacją tysięcy (zwykłą i twardą) są liczbami, daty dd.mm / rrrr-mm-dd /
//      dd/mm są datami (dzień/miesiąc) i działa po nich filtr dat,
//   2. kody, zera na początku, długie numery, „1-2”, „3/4” zostają tekstem,
//   3. UTF-8 z BOM i bez, Windows-1250, UTF-16 (TSV),
//   4. kropka dziesiętna z przecinkiem jako separatorem kolumn,
//   5. zapis do xlsx trzyma typy; eksport do CSV i ponowne otwarcie nie zmienia wartości,
//   6. CSV nie dostaje uchwytu do zapisu w miejscu (inaczej „Zapisz” wpisałoby xlsx do pliku .csv).

const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE === "webkit" ? webkit : chromium;
const MOBILE = process.env.MOBILE === "1";

const utf8 = (s) => Buffer.from(s, "utf8");
const bom = (s) => Buffer.from("﻿" + s, "utf8");
const utf16 = (s) => Buffer.from("﻿" + s, "utf16le");
// Windows-1250 dla polskich liter (Node nie ma tego kodowania)
const CP1250 = { "ą": 0xb9, "ć": 0xe6, "ę": 0xea, "ł": 0xb3, "ń": 0xf1, "ó": 0xf3, "ś": 0x9c, "ź": 0x9f, "ż": 0xbf, "Ą": 0xa5, "Ć": 0xc6, "Ę": 0xca, "Ł": 0xa3, "Ń": 0xd1, "Ó": 0xd3, "Ś": 0x8c, "Ź": 0x8f, "Ż": 0xaf };
const cp1250 = (s) => Buffer.from([...s].map((c) => CP1250[c] ?? c.charCodeAt(0)));

const BANK = [
  "Data;Opis;Kwota",
  "01.12.2026;Przelew za prąd;-50,00",
  "2026-12-02;Żółć łąka;-12,50",
  "03/12/2026;Wpływ;3 500,00",
  "04.12.2026;Odsetki;0,5",
  "05.12.2026 14:30;Sklep;1.234,56",
  "06.12.2026;Premia;12\u00a0000,00",
  "07.12.2026;Zwrot;1\u202f000,10",
].join("\r\n") + "\r\n";
const BANK_AMOUNTS = [-50, -12.5, 3500, 0.5, 1234.56, 12000, 1000.1];

const IDS = [
  "Kod;Numer;Konto;Telefon;A;B;C;D;Kwota",
  "00-950;007;12345678901234567890123456;0048600100200;1-2;3/4;31.02.2026;1E5;-50,00",
  "02-001;00123;12 3456 7890 1234 5678 9012 3456;+48600100200;MARZEC1;1 1/2;12.03;=HIPERŁĄCZE(\"x\");0,5",
  "0001;00;44051401359;600 100 200;'=1+1;(100);1.234;-007;3 500,00",
].join("\n");

const EXPORTED = [
  "Data;Opis;Kwota;Udział;Kod;Saldo;Ujemne",
  "15.12.2026;Internet;70,00 zł;1,89%;0014;3 710,76 zł;-5,00 zł",
  "5.12.2026;'=SUMA;412,30 zł;11,11%;0009;2 497,36 zł;(12,50)",
  "1 gru 2026;\"a; \"\"b\"\"\";1 850,50 zł;49,87%;0007;1 850,50 zł;12%",
].join("\r\n") + "\r\n";

const results = [];
const check = (name, cond, got) => {
  results.push(!!cond);
  console.log(`${cond ? "✅" : "❌"} ${name}${cond ? "" : ` — dostałem: ${JSON.stringify(got)}`}`);
};

async function main() {
  const browser = await ENGINE.launch({ headless: true });
  const context = await browser.newContext(MOBILE
    ? { serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, timezoneId: "Europe/Warsaw" }
    : { serviceWorkers: "block", viewport: { width: 1280, height: 900 }, timezoneId: "Europe/Warsaw" }); // strefa ≠ UTC łapie przesunięte daty
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => ensureXlsxLibs(false));

  // Otwarcie pliku tą samą drogą co „Otwórz”: handleFile + openDefaultSheet.
  async function open(name, buffer) {
    await page.evaluate(async ({ name, b64 }) => {
      const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      setDirtyState(false);
      baseRows = [];
      if (await handleFile(new File([bytes], name))) openDefaultSheet();
    }, { name, b64: buffer.toString("base64") });
    // widok rysuje się po wczytaniu danych (pod obciążeniem wyraźnie później) — czekamy na oba
    await page.waitForFunction(() => typeof baseRows !== "undefined" && baseRows.length > 0 && (currentDisplayModel?.rows.length ?? 0) > 0, null, { timeout: 30000 });
  }
  // Komórki arkusza jako [typ, wartość]; data = „rrrr-mm-dd gg:mm”.
  const cells = () => page.evaluate(() => {
    const ws = workbook.Sheets[workbook.SheetNames[0]];
    const out = {};
    const p = (n) => String(n).padStart(2, "0");
    for (const ref in ws) {
      if (ref[0] === "!") continue;
      const c = ws[ref];
      out[ref] = c.v instanceof Date
        ? ["d", `${c.v.getFullYear()}-${p(c.v.getMonth() + 1)}-${p(c.v.getDate())} ${p(c.v.getHours())}:${p(c.v.getMinutes())}`]
        : [c.t, c.v];
    }
    return out;
  });
  const is = (got, t, v) => got && got[0] === t && got[1] === v;
  const column = (c, col, from, to) => Array.from({ length: to - from + 1 }, (_, i) => c[`${col}${from + i}`]);

  // 1. wyciąg z banku w trzech kodowaniach
  for (const [label, name, buf] of [
    ["UTF-8 bez BOM", "bank.csv", utf8(BANK)],
    ["UTF-8 z BOM", "bank-bom.csv", bom(BANK)],
    ["Windows-1250", "bank-1250.CSV", cp1250(BANK.replace(/\u202f/g, "\u00a0"))],
  ]) {
    await open(name, buf);
    const c = await cells();
    const amounts = column(c, "C", 2, 8).map((x) => x && x[0] === "n" ? x[1] : x);
    check(`${label}: kwoty to właściwe liczby`, JSON.stringify(amounts) === JSON.stringify(BANK_AMOUNTS), amounts);
    check(`${label}: polskie litery`, is(c.B2, "s", "Przelew za prąd") && is(c.B3, "s", "Żółć łąka") && is(c.C1, "s", "Kwota"), [c.B2, c.B3]);
    const dates = column(c, "A", 2, 8).map((x) => x && x[1]);
    check(`${label}: daty dzień/miesiąc`, column(c, "A", 2, 8).every((x) => x[0] === "d")
      && dates[0] === "2026-12-01 00:00" && dates[1] === "2026-12-02 00:00" && dates[2] === "2026-12-03 00:00" && dates[4] === "2026-12-05 14:30", dates);
  }
  const shown = await page.evaluate(() => [...document.querySelectorAll("#dataTable tbody tr")].slice(0, 3).map((tr) => tr.textContent));
  check("w tabeli widać polski zapis", shown[0]?.includes("-50,00") && shown[0]?.includes("01.12.2026"), shown);
  const text = await page.evaluate(() => [2, 4].map((col) => currentDisplayModel.rows.map((r) => getDisplayValue(r, col).replace(/\u00a0/g, " ")))[0]);
  check("kwoty na ekranie jak w polskim Excelu",
    JSON.stringify(text) === JSON.stringify(["-50,00", "-12,50", "3 500,00", "0,5", "1 234,56", "12 000,00", "1 000,10"]), text);

  // filtr dat działa po datach z CSV
  await page.evaluate(() => {
    document.getElementById("dateFrom").value = "2026-12-02";
    document.getElementById("dateTo").value = "2026-12-04";
    document.getElementById("applyFilterBtn").click();
  });
  await page.waitForFunction(() => (currentDisplayModel?.rows.length ?? 0) === 3, null, { timeout: 5000 }).catch(() => {});
  const filtered = await page.evaluate(() => currentDisplayModel.rows.map((r) => getDisplayValue(r, 1)));
  check("filtr dat 02–04.12 zostawia 3 wiersze", JSON.stringify(filtered) === JSON.stringify(["Żółć łąka", "Wpływ", "Odsetki"]), filtered);

  // zapis do xlsx trzyma typy
  const saved = await page.evaluate(async () => {
    const out = XLSX.read(await buildOutputBytes("xlsx"), { cellNF: true });
    const ws = out.Sheets[out.SheetNames[0]];
    return { amount: [ws.C2.t, ws.C2.v, ws.C2.z], date: [ws.A2.v, ws.A6.v, ws.A2.z], text: ws.B3.v };
  });
  // 46357 = 01.12.2026, 46361,604… = 05.12.2026 14:30 (numery dni Excela)
  check("zapisany xlsx: kwota liczbą, data tego samego dnia, polskie litery",
    saved.amount[0] === "n" && saved.amount[1] === -50 && saved.date[0] === 46357 && Math.abs(saved.date[1] - (46361 + 14.5 / 24)) < 1e-6
    && saved.date[2] === "dd.mm.yyyy" && saved.text === "Żółć łąka", saved);

  // formuła wpisana w otwartym CSV liczy na zaimportowanych wartościach, a zapis ma wynik z ekranu
  const formulas = await page.evaluate(async () => {
    const type = async (rowIndex0, col, raw) => {
      if (raw.startsWith("=")) swbFormulaCommitAt(rowIndex0, col, raw, { silent: true }); // jak Enter w edytorze
      else updateSheetCell(rowIndex0, col, parseCellInput(raw, rowIndex0, col));
      await swbFormulaWhenIdle(10000);
    };
    await type(1, 1, "=SUMA(C2:C8)");
    await type(2, 1, "=A2+1");
    await type(1, 2, "-60"); // zmiana kwoty po wpisaniu formuły
    const ws = XLSX.read(await buildOutputBytes("xlsx"), { cellFormula: true }).Sheets.Sheet1;
    return { sum: [ws.B2?.f, ws.B2?.v], day: [ws.B3?.f, ws.B3?.v] };
  });
  check("formuły w CSV: suma po zmianie kwoty i data + 1 w zapisanym pliku",
    formulas.sum[0] && Math.abs(formulas.sum[1] - 17662.66) < 1e-6 && formulas.day[0] === "A2+1" && formulas.day[1] === 46358, formulas);

  // 2. identyfikatory i wszystko niejednoznaczne = tekst
  await open("numery.csv", utf8(IDS));
  const ids = await cells();
  const lines = IDS.split("\n").slice(1);
  lines.forEach((line, r) => line.split(";").slice(0, 8).forEach((raw, i) => {
    const ref = `${"ABCDEFGH"[i]}${r + 2}`;
    const want = raw.replace(/^'/, "");
    check(`tekst bez zmian: ${want}`, is(ids[ref], "s", want), ids[ref]);
  }));
  check("tekst zaczynający się od = nie staje się formułą",
    await page.evaluate(() => !Object.values(workbook.Sheets.Sheet1).some((c) => c && c.f)), null);

  await open("kropki.csv", utf8("Lp;Kwota;Kurs\n1;12.50;1.234\n2;-0.5;4.321\n"));
  const dots = await cells();
  check("średniki + same kropki dziesiętne: liczby, a kolumna „1.234” niejednoznaczna → tekst", is(dots.B2, "n", 12.5) && is(dots.B3, "n", -0.5) && is(dots.C2, "s", "1.234"), dots);

  // 3. TSV (UTF-16 z Excela) i przecinek dziesiętny
  await open("tab.tsv", utf16("Lp\tKwota\tOpis\r\n1\t1,5\tŁódź, ul. 1\r\n2\t-0,25\t\"dwie\nlinie\"\r\n"));
  const tsv = await cells();
  check("TSV UTF-16: liczby i litery", is(tsv.B2, "n", 1.5) && is(tsv.B3, "n", -0.25) && is(tsv.C2, "s", "Łódź, ul. 1") && is(tsv.C3, "s", "dwie\nlinie") && is(tsv.A2, "n", 1), tsv);

  // 4. kropka dziesiętna, przecinek rozdziela kolumny
  await open("comma.csv", utf8('name,amount,date,us,qty\n"Kowalski, Jan",1234.56,2026-12-01,12/31/2026,"1,234"\nNowak,0.1,12/11/2026,01/02/2026,7\n'));
  const comma = await cells();
  check("przecinek jako separator: liczby z kropką", is(comma.B2, "n", 1234.56) && is(comma.B3, "n", 0.1) && is(comma.A2, "s", "Kowalski, Jan") && is(comma.E3, "n", 7), comma);
  check("kolumna z datą w układzie amerykańskim zostaje tekstem", is(comma.D2, "s", "12/31/2026") && is(comma.D3, "s", "01/02/2026"), [comma.D2, comma.D3]);
  check("„1,234” przy kropce dziesiętnej jest niejednoznaczne → tekst", is(comma.E2, "s", "1,234"), comma.E2);
  check("data ISO i dd/mm w jednej kolumnie", comma.C2?.[1] === "2026-12-01 00:00" && comma.C3?.[1] === "2026-11-12 00:00", [comma.C2, comma.C3]);

  await open("jedna.csv", utf8("Kwota\n-50,00\n0,5\n"));
  const one = await cells();
  check("jedna kolumna: przecinek nie dzieli liczby", is(one.A2, "n", -50) && is(one.A3, "n", 0.5) && !one.B2, one);

  // 5. wartości z eksportu (procenty, zera, zł, daty) i obieg eksport → otwarcie
  await open("exp.csv", bom(EXPORTED));
  const first = await cells();
  check("zł, procenty, zera na początku, daty",
    is(first.C2, "n", 70) && is(first.D2, "n", 0.0189) && is(first.E2, "s", "0014") && is(first.F2, "n", 3710.76)
    && is(first.G2, "n", -5) && is(first.G3, "n", -12.5) && is(first.G4, "n", 0.12) && is(first.B3, "s", "=SUMA")
    && is(first.B4, "s", 'a; "b"') && first.A3?.[1] === "2026-12-05 00:00" && first.A4?.[1] === "2026-12-01 00:00", first);
  for (const sep of ["semicolon", "comma", "tab"]) {
    const csv = await page.evaluate(async (sep) => {
      let blob = null;
      const real = window.deliverExportFile;
      window.deliverExportFile = (b) => { blob = b; return Promise.resolve("test"); };
      exportPrefs.sep = sep;
      runCsvExport();
      window.deliverExportFile = real;
      return [...new Uint8Array(await blob.arrayBuffer())];
    }, sep);
    await open("z-eksportu.csv", Buffer.from(csv));
    const again = await cells();
    const diff = Object.keys({ ...first, ...again }).filter((ref) => JSON.stringify(first[ref]) !== JSON.stringify(again[ref]));
    check(`eksport (${sep}) → otwarcie: te same wartości`, diff.length === 0, diff.map((ref) => [ref, first[ref], again[ref]]));
  }

  // 7. recenzja PR #57: każdy plik to [nazwa, treść, oczekiwane komórki]; tekst = string, data = „d:…”, godzina = „t:…”
  const want = async (label, content, expected) => {
    await open("r.csv", utf8(content));
    const c = await cells();
    const got = Object.fromEntries(Object.keys(expected).map((ref) => {
      const cell = c[ref];
      if (!cell) return [ref, null];
      if (cell[0] === "d") return [ref, `d:${cell[1]}`];
      if (cell[0] === "n" && typeof expected[ref] === "string" && expected[ref].startsWith("t:")) {
        const min = Math.round(cell[1] * 1440);
        return [ref, `t:${String(Math.floor(min / 60)).padStart(2, "0")}:${String(min % 60).padStart(2, "0")}`];
      }
      return [ref, cell[1]];
    }));
    check(label, JSON.stringify(got) === JSON.stringify(expected), got);
  };
  // separator kolumn
  await want("separator: wiersze wstępne z przecinkami nad tabelą ze średnikiem",
    "Klient: Jan Kowalski, Warszawa\nSaldo początkowe: 10 000,00\nSaldo końcowe: 12 345,67\nSuma uznań: 2 408,17\nSuma obciążeń: -62,50\nData;Opis;Kwota;Saldo\n01.12.2026;Przelew;-50,00;9 950,00\n02.12.2026;Sklep;-12,50;9 937,50\n03.12.2026;Wpływ;2 408,17;12 345,67\n",
    { B6: "Opis", D6: "Saldo", B7: "Przelew", C7: -50, D7: 9950 });
  await want("separator: średnik w tekście pliku z przecinkami",
    "id,name,a;b,price,qty\n1,Widget,red;blue,10.50,3\n2,Gadget,green;yellow,20.00,1\n", { E1: "qty", C2: "red;blue", D2: 10.5, E3: 1 });
  await want("separator: to samo bez nagłówka",
    "1,Widget,red;blue,10.50,3\n2,Gadget,green;yellow,20.00,1\n3,Bolt,a;b,1.25,7\n", { B1: "Widget", C1: "red;blue", E3: 7 });
  await want("separator: dwie kolumny samych liczb", "1,100\n2,200\n3,300\n", { A1: 1, B1: 100, A3: 3, B3: 300 });
  await want("separator: jedna kolumna kwot bez nagłówka", "-50,00\n-12,50\n0,5\n", { A1: -50, A3: 0.5, B1: null });
  await want("separator: dwie kolumny kwot bez nagłówka", "-50,00;9 950,00\n-12,50;9 937,50\n", { A1: -50, B1: 9950, B2: 9937.5 });
  await want("separator: przecinki w adresach przy średniku", "Nazwa;Adres\nA;ul. X 1, 00-001, Łódź\nB;ul. Y 2, 00-002, Łódź\n", { B2: "ul. X 1, 00-001, Łódź" });
  // dwukropek
  await want("dwukropek: 08:30 i 10:00 to godziny, proporcje zostają tekstem",
    "Godzina;Zapis\n08:30;16:9\n10:00;1:2\n23:59;2026:01\n9:05;14:99\n",
    { A2: "t:08:30", A3: "t:10:00", A4: "t:23:59", A5: "t:09:05", B2: "16:9", B3: "1:2", B4: "2026:01", B5: "14:99" });
  // data z godziną
  await want("data z godziną wchodzi cała albo zostaje tekstem",
    "Kiedy\n1 gru 2026 14:30\n05.12.2026 25:30\n05.12.2026 14:99\n05.12.2026 08:05\n2026-12-05T23:10\n",
    { A2: "1 gru 2026 14:30", A3: "05.12.2026 25:30", A4: "05.12.2026 14:99", A5: "d:2026-12-05 08:05", A6: "d:2026-12-05 23:10" });
  // znak dziesiętny
  await want("dziesiętny: przecinki obok kolumny z kropkami zostają tekstem",
    'id,price,pair\n1,12.50,"500,1000"\n2,19.99,"1,2345"\n3,5.00,"1,234"\n', { B2: 12.5, B4: 5, C2: "500,1000", C3: "1,2345", C4: "1,234" });
  await want("dziesiętny: jedno pole „10,20” nie przestawia pliku z kropkami",
    'id,name,price,ids\n1,Alpha,12.50,"10,20"\n2,Beta,19.99,"3,4"\n', { C2: 12.5, C3: 19.99, D2: "10,20", D3: "3,4" });
  await want("dziesiętny: kolumna samych „1.234” przy średniku jest niejednoznaczna",
    "Wersja;Liczba\n1.2;1.234\n1.3;2.500\n", { B2: "1.234", B3: "2.500" });
  await want("dziesiętny: kolumna z czterema miejscami rozstrzyga też trzy",
    "Wersja;Waluta;Kurs\n1.2;EUR;4,2345\n1.3;USD;3,987\n", { C2: 4.2345, C3: 3.987 });
  await want("dziesiętny: kolumna mieszana zostaje tekstem, inne liczbami",
    "A;B;C\n1,5;10,00;7,25\n2.5;20,00;8,00\n", { A2: "1,5", A3: "2.5", B2: 10, C3: 8 });
  // angielskie tysiące i precyzja
  await want("„1,234.56” w pliku z kropką jest liczbą",
    'Item,Price\nPen,50.00\nLaptop,"1,234.56"\nMouse,25.50\nCar,"-1,234,567.5"\n', { B2: 50, B3: 1234.56, B4: 25.5, B5: -1234567.5 });
  await open("p.csv", utf8("a;b;c;d;e\n1 234,567;0,001%;4,2345;12,500;1 000,1234 zł\n"));
  const precise = () => page.evaluate(() => [0, 1, 2, 3, 4].map((i) => getDisplayValue(currentDisplayModel.rows[0], i).replace(/\u00a0/g, " ")));
  const before = await precise();
  check("wyświetlanie nie ucina cyfr z pliku", JSON.stringify(before) === JSON.stringify(["1 234,567", "0,001%", "4,2345", "12,500", "1 000,1234 zł"]), before);
  const exact = await cells();
  for (const sep of ["semicolon", "comma"]) {
    const csv = await page.evaluate(async (sep) => {
      let blob = null;
      const real = window.deliverExportFile;
      window.deliverExportFile = (b) => { blob = b; return Promise.resolve("test"); };
      exportPrefs.sep = sep;
      runCsvExport();
      window.deliverExportFile = real;
      return [...new Uint8Array(await blob.arrayBuffer())];
    }, sep);
    await open("z-eksportu.csv", Buffer.from(csv));
    // przy przecinku jako separatorze „12,500” w jednej kolumnie jest niejednoznaczne → tekst, ale cyfry zostają
    const same = JSON.stringify(await precise()) === JSON.stringify(before);
    check(`precyzja: eksport (${sep}) → otwarcie bez strat`, same && (sep === "comma" || JSON.stringify(await cells()) === JSON.stringify(exact)), await precise());
  }
  // drobiazgi
  await want("TRUE/FALSE i PRAWDA/FAŁSZ są logiczne niezależnie od języka; „+” zostaje w numerze",
    "a;b;c;d;e\nTRUE;false;PRAWDA;Fałsz;+12345678\n", { A2: true, B2: false, C2: true, D2: false, E2: "+12345678" });

  // 6. CSV bez uchwytu zapisu w miejscu + okno wyboru przyjmuje CSV/TSV
  const handle = await page.evaluate(async () => {
    setDirtyState(false);
    await handleFile(new File(["a;b\n1;2\n"], "h.csv"), { name: "h.csv" });
    return currentFileHandle;
  });
  check("CSV nie trzyma uchwytu oryginału", handle === null, handle);
  const accept = await page.evaluate(() => [fileInput.accept, JSON.stringify(FSA_FILE_TYPES)]);
  check("wybór pliku przyjmuje .csv i .tsv", accept.every((a) => a.includes(".csv") && a.includes(".tsv")), accept);

  check("bez błędów na stronie", errors.length === 0, errors);
  await browser.close();
  const failed = results.filter((ok) => !ok).length;
  console.log(`\n${results.length - failed}/${results.length} OK`);
  process.exit(failed ? 1 : 0);
}

main().catch((e) => { console.error(e); process.exit(1); });

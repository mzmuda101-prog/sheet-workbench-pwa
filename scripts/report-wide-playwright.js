// report-wide-playwright.js — szerokie tabele w Raporcie i w PDF: „Cykl jako wiersz”, bloki pod spodem, podział na strony.
// Cztery arkusze: 33 kolumny (1 + 8 cykli × 4), kwartały Q1–Q4 bez słowa „Cykl”, 18 zwykłych kolumn i wąska tabela.
// ENGINE=webkit, MOBILE=1 (390 px). SHOTS=folder zapisuje zrzuty. Czysta logika: report-layout-test.js.
const { chromium, webkit } = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const tableSettled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const MOBILE = process.env.MOBILE === "1";
const WEBKIT = process.env.ENGINE === "webkit";

// Dane budowane w stronie; zwraca liczbę wierszy.
function sheetData(kind) {
  const merges = [];
  const group = (i, first, span) => merges.push({ s: { r: 0, c: first + i * span }, e: { r: 0, c: first + i * span + span - 1 } });
  if (kind === "obieg" || kind === "obieg-dlugi") {
    const top = [""];
    const head = ["Nr."];
    for (let i = 0; i < 8; i++) { top.push(`${i + 1} Cykl`, "", "", ""); head.push("Imię i Nazwisko", "od", "do", "Długość"); group(i, 1, 4); }
    const aoa = [top, head];
    for (let r = 1; r <= (kind === "obieg" ? 120 : 300); r++) {
      const n = r === 42 ? 8 : r === 5 ? 0 : r % 17 === 0 ? 3 : r % 3 === 0 ? 2 : 1;
      const row = [String(r).padStart(3, "0")];
      for (let i = 0; i < 8; i++) row.push(...(i < n ? [r % 11 ? `Osoba ${r}` : "Aleksandra Kowalska-Nowaczyk", `${1 + (r % 28)} maj 26`, i === n - 1 ? "" : "15 mar 26", r === 9 && i === 1 ? "#ARG!" : "4m 13d 🛡️"] : ["", "", "", ""]));
      aoa.push(row);
    }
    return { aoa, merges, headerRow: 2 };
  }
  if (kind === "kwartaly") {
    const aoa = [["", ""], ["Region", "Opiekun"]];
    for (let i = 0; i < 4; i++) { aoa[0].push(`Q${i + 1}`, "", ""); aoa[1].push("Plan", "Wykonanie", "Odchylenie procentowe"); group(i, 2, 3); }
    for (let r = 0; r < 40; r++) aoa.push([`Region ${r + 1}`, `Opiekun numer ${r}`, ...Array.from({ length: 12 }, (_, i) => (i > 8 && r > 4 ? "" : `${1000 + r * i} zł`))]);
    return { aoa, merges, headerRow: 2 };
  }
  if (kind === "szeroka") {
    const aoa = ["Kod,Klient,Miasto,Ulica,Telefon,Mail,Status,Data,Kwota,Rabat,Netto,Waluta,Opiekun,Typ,Źródło,Priorytet,Termin,Uwagi".split(",")];
    for (let r = 0; r < 70; r++) {
      const late = r < 6 || r === 40;
      aoa.push([`K-${100 + r}`, `Klient ${r}`, "Bielsko-Biała", `Długa ${r}`, "600 700 800", `osoba${r}@przyklad.pl`, "W toku", "2026-01-12", `${r * 13} zł`, r === 3 ? "#DZIEL/0!" : "5%", `${r * 12} zł`, "PLN", "Anna Ślęzak", "Serwis",
        late ? "Polecenie" : "", late ? "Wysoki" : "", late ? "2026-02-01" : "", r === 2 ? "Klient prosi o telefon po południu, najlepiej po 16:00. ".repeat(8) : ""]);
    }
    return { aoa, merges, headerRow: 1 };
  }
  if (kind === "dlugie-nazwy") { // 6 grup z 15-znakową nazwą
    const aoa = [[""], ["Nr"]];
    for (let i = 0; i < 6; i++) { aoa[0].push(`Zapotrzebowanie ${i + 1}`, "", "", ""); aoa[1].push("Osoba", "od", "do", "Uwagi"); group(i, 1, 4); }
    for (let r = 1; r <= 40; r++) aoa.push([String(r), ...Array.from({ length: 24 }, (_, i) => `wpis ${r}/${i}`)]);
    return { aoa, merges, headerRow: 2 };
  }
  if (kind === "etapy") { // 7 kolumn: za szerokie w pionie, mieszczą się w poziomie
    const aoa = [["", "Etap 1", "", "", "Etap 2", "", ""], ["Zlecenie", "Osoba", "Miejsce", "Stan", "Osoba", "Miejsce", "Stan"]];
    group(0, 1, 3); group(1, 1, 3);
    for (let r = 1; r <= 20; r++) aoa.push([`ZL-2026-${r}`, ...Array.from({ length: 6 }, (_, i) => ["Aleksandra Nowak", "Bielsko-Biała 12", "Gotowe do wydania"][i % 3])]);
    return { aoa, merges, headerRow: 2 };
  }
  if (kind === "dwa-wiersze" || kind === "podtytuly") {
    // Scalenia w dwóch wierszach nad nagłówkiem: tej samej szerokości albo podtytuły węższe od grup.
    const sub = kind === "podtytuly";
    const width = sub ? 4 : 2;
    const n = sub ? 2 : 6;
    const aoa = [["Nr"], [""], [""]].map((x) => x.slice());
    aoa[0][0] = ""; aoa[2][0] = "Nr";
    for (let i = 0; i < n; i++) {
      aoa[0].push(`Rok ${2021 + i}`, ...Array(width - 1).fill(""));
      group(i, 1, width);
      for (let j = 0; j < width / 2; j++) {
        aoa[1].push(`Q${i * (width / 2) + j + 1}`, "");
        aoa[2].push(...(sub ? [`Plan ${"AB"[j]}`, `Wynik ${"AB"[j]}`] : [`Plan ${i}x`, `Wynik ${i}x`]));
        merges.push({ s: { r: 1, c: 1 + i * width + j * 2 }, e: { r: 1, c: 2 + i * width + j * 2 } });
      }
    }
    for (let r = 1; r <= 10; r++) aoa.push([String(r), ...Array.from({ length: n * width }, (_, i) => `w${r}k${i}`)]);
    return { aoa, merges, headerRow: 3 };
  }
  if (kind === "numerowane") {
    const aoa = [["Klient", "Plan1", "Plan2", "Plan3", "Wynik1", "Wynik2", "Wynik3", "Premia1", "Premia2", "Premia3"]];
    for (let r = 1; r <= 12; r++) aoa.push([`Klient ${r}`, ...Array.from({ length: 9 }, (_, i) => `${r * 100 + i} zł`)]);
    return { aoa, merges, headerRow: 1 };
  }
  if (kind === "dlugi-pierwszy") { // wiersz 1 nie mieści się pod nagłówkiem kartki
    const aoa = [Array.from({ length: 18 }, (_, i) => `Pole ${"ABCDEFGHIJKLMNOPQR"[i]}`)];
    for (let r = 0; r < 25; r++) aoa.push(Array.from({ length: 18 }, (_, i) => (i === 3 && r === 0 ? "Klient prosi o telefon po południu, najlepiej po 16:00. ".repeat(22) : `wartość ${r}/${i}`)));
    return { aoa, merges, headerRow: 1 };
  }
  const aoa = [["Nr", "Klient", "Miasto", "Kwota", "Data"]];
  for (let r = 0; r < 30; r++) aoa.push([String(r + 1), `Klient ${r}`, "Łódź", `${r * 10} zł`, "2026-01-01"]);
  return { aoa, merges, headerRow: 1 };
}

async function run() {
  const browser = await (WEBKIT ? webkit : chromium).launch();
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport: MOBILE ? { width: 390, height: 844 } : { width: 1440, height: 900 },
    ...(MOBILE ? { hasTouch: true, isMobile: true, deviceScaleFactor: 2 } : {}),
  });
  await context.addInitScript(() => localStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });
  let failed = 0;
  let count = 0;
  const check = (name, cond, got) => {
    count++;
    if (!cond) failed++;
    console.log(`${cond ? "✅" : "✗"} ${name}${cond ? "" : ` — dostałem: ${JSON.stringify(got)}`}`);
  };
  const shot = async (name, suffix = MOBILE ? "390" : "pc") => {
    await page.evaluate(() => document.getElementById("toastContainer").replaceChildren()); // dymki zasłaniałyby pasek
    if (process.env.SHOTS) await page.screenshot({ path: path.join(process.env.SHOTS, `${name}-${suffix}.png`) });
  };

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
  await page.waitForFunction(() => typeof buildRows === "function" && window.__report);

  const load = async (kind) => {
    const data = sheetData(kind);
    await page.evaluate(({ data, kind }) => {
      window.__report.close();
      const ws = XLSX.utils.aoa_to_sheet(data.aoa.map((r) => r.map((v) => (v === "" ? null : v))));
      ws["!merges"] = data.merges;
      workbook = { SheetNames: [kind], Sheets: { [kind]: ws }, Props: {} };
      currentFileName = `${kind}.xlsx`;
      sheetSelect.replaceChildren(new Option(kind, kind));
      document.getElementById("headerRow").value = String(data.headerRow);
      document.getElementById("autoHeaderRow").checked = false;
      baseRows = [];
      document.getElementById("loadBtn").click();
    }, { data, kind });
    await page.waitForFunction((n) => baseRows.length === n, data.aoa.length - data.headerRow, { timeout: 15000 });
    await tableSettled(page);
  };
  const report = (prefs = {}) => page.evaluate((x) => {
    window.__report.close();
    localStorage.setItem("swb-report-prefs", JSON.stringify({ preset: "custom", sections: ["data"], ...x }));
    window.__report.open();
  }, prefs);
  // Opcje układu na telefonie siedzą pod „Wygląd”.
  const openLook = async () => { if (MOBILE && !(await page.isVisible("#rpOrient"))) await page.click("#rpLookBtn"); };
  const pick = async (sel, value) => { await openLook(); await page.selectOption(sel, value); };
  const state = () => page.evaluate(() => {
    const $ = (id) => /** @type {any} */ (document.getElementById(id));
    const root = $("rpPage");
    const cells = [...root.querySelectorAll(".rp-data .rp-table th, .rp-data .rp-table td")];
    return {
      layouts: $("rpLayoutField").classList.contains("hidden") ? [] : [...$("rpLayout").options].map((o) => o.text),
      layout: $("rpLayout").value,
      skipShown: !$("rpSkipField").classList.contains("hidden"),
      orient: root.dataset.orient,
      pages: window.__report.pageCount(),
      bad: window.__report.marginViolations(),
      fit: $("rpFitNote").textContent,
      notes: [...root.querySelectorAll(".rp-data .rp-note, .rp-total-line")].map((x) => x.textContent),
      titles: [...root.querySelectorAll(".rp-band-title")].map((x) => x.firstChild.textContent),
      heads: [...root.querySelectorAll(".rp-data table")].map((x) => [...x.tHead.rows].map((r) => [...r.cells].map((c) => c.textContent))),
      rows: [...root.querySelectorAll(".rp-data table")].map((x) => [...x.tBodies[0].rows].filter((r) => !/rp-(gap|head)/.test(r.className)).map((r) => [...r.cells].map((c) => c.textContent))),
      repeats: [...root.querySelectorAll(".rp-head-repeat")].map((r) => [...r.cells].map((c) => c.textContent).join("|")),
      // Tekst wystający z komórki albo tabela szersza od kartki.
      cut: cells.filter((c) => c.scrollWidth > c.clientWidth + 1).map((c) => c.textContent).slice(0, 5),
      wide: [...root.querySelectorAll(".rp-data table")].filter((x) => x.offsetWidth > x.closest(".rp-data").clientWidth + 1).length,
      pt: cells.length ? (parseFloat(getComputedStyle(cells[0]).fontSize) * 72) / 96 : 0,
    };
  });
  // Druk prawdziwym silnikiem (tylko Chromium): tyle stron, ile w podglądzie.
  const printOk = async (name, st) => {
    if (WEBKIT || MOBILE) return;
    const pdf = (await page.pdf({ preferCSSPageSize: true })).toString("latin1");
    const n = (pdf.match(/\/Type\s*\/Page[^s]/g) || []).length;
    const land = /\/MediaBox\s*\[0 0 84\d/.test(pdf);
    check(`${name}: druk = podgląd (${st.pages} str., ${st.orient})`, n === st.pages && land === (st.orient === "landscape"), { n, land });
  };
  const clean = (name, st) => check(`${name}: nic nie wystaje, marginesy całe, czcionka ≥ 8 pt`, !st.cut.length && !st.wide && !st.bad.length && st.pt >= 7.99, { cut: st.cut, wide: st.wide, bad: st.bad.slice(0, 3), pt: st.pt });

  // ── Raport: 33 kolumny ────────────────────────────────────────────────────
  await load("obieg");
  await report();
  let s = await state();
  check("Raport: domyślnie „Cykl jako wiersz”, pionowo", s.layouts.join() === "Cykl jako wiersz,Bloki pod spodem" && s.layout === "rows" && s.orient === "portrait" && s.skipShown, s.layouts);
  check("Raport: wąska tabela z prawdziwymi nazwami", s.heads[0][0].join() === "Nr.,Cykl,Imię i Nazwisko,od,do,Długość", s.heads[0]);
  const of = (nr) => s.rows[0].filter((r) => r[0] === nr);
  check("Raport: 8 cykli w 8 wierszach, bez cyklu 1 wiersz, puste pominięte", of("042").length === 8 && of("005").length === 1 && of("001").length === 1 && of("009").length === 2, [of("042").length, of("005").length]);
  check("Raport: błąd formuły widać", of("009")[1][5] === "#ARG!", of("009"));
  clean("Raport, cykl jako wiersz", s);
  await printOk("Raport, cykl jako wiersz", s);
  await openLook();
  await shot("raport-cykl-jako-wiersz");
  await page.click("#rpSkipEmpty");
  s = await state();
  check("Raport: „Pomijaj puste” wyłączone = każdy cykl", s.rows[0].length === 120 * 8, s.rows[0].length);
  await page.click("#rpSkipEmpty");

  await pick("#rpLayout", "blocks");
  s = await state();
  check("Raport, bloki: poziomo, pełne cykle, Nr. w każdym", s.orient === "landscape" && s.titles[0] === "1 Cykl – 2 Cykl" && s.titles.length === 4 && s.heads.every((h) => h[1][0] === "Nr." && (h[1].length - 1) % 4 === 0), [s.orient, s.titles]);
  check("Raport, bloki: w dalszych tylko wiersze z danymi", s.rows[0].length === 120 && s.rows[1].every((r) => r.slice(1).some(Boolean)) && s.rows[3].length === 1, s.rows.map((r) => r.length));
  check("Raport, bloki: oba wiersze nagłówka na kolejnej stronie", s.repeats.length >= 2 && s.repeats[0] === "|1 Cykl|2 Cykl" && s.repeats[1].startsWith("Nr.|"), s.repeats.slice(0, 2));
  check("Raport, bloki: tytuł nie zostaje sam na dole strony", await page.evaluate(() => [...document.querySelectorAll("#rpPage .rp-band-title")].every((h) => {
    const row = /** @type {any} */ (h.nextElementSibling).tBodies[0].rows[0];
    const P = rpMmToPx(rpPageMm().h) + rpMmToPx(8);
    return Math.floor(rpRelTop(h) / P) === Math.floor(rpRelTop(row) / P);
  })));
  clean("Raport, bloki", s);
  await printOk("Raport, bloki", s);
  await shot("raport-bloki");
  await pick("#rpOrient", "portrait");
  s = await state();
  check("Raport, bloki pionowo: po 1 cyklu", s.titles[0] === "1 Cykl" && s.titles.length === 8, s.titles);
  clean("Raport, bloki pionowo", s);

  // Podsumowanie w zdaniu pod tabelą, nie jako osobny „cykl”.
  await report({ layout: "rows" });
  const total = await page.evaluate(() => {
    const row = baseRows[baseRows.length - 1];
    const real = window.swbIsTotalRow;
    window.swbIsTotalRow = (r) => r === row;
    window.__report.close(); window.__report.open();
    window.swbIsTotalRow = real;
    return { lines: [...document.querySelectorAll("#rpPage .rp-total-line")].map((x) => x.textContent), rows: [...document.querySelectorAll("#rpPage .rp-data tbody tr")].filter((r) => r.cells[0].textContent === "120").length };
  });
  check("Raport: wiersz podsumowania pod tabelą", total.lines.length === 1 && /^120 · 1 Cykl: Imię i Nazwisko Osoba 120/.test(total.lines[0]) && total.rows === 0, total);

  // ── Raport: kwartały, zwykła szeroka, wąska ───────────────────────────────
  await load("kwartaly");
  await report();
  s = await state();
  check("Kwartały: „Grupa jako wiersz”, etykiety Q1–Q4, zero „Cykl”", s.layouts[0] === "Grupa jako wiersz" && s.heads[0][0].join() === "Region,Opiekun,Grupa,Plan,Wykonanie,Odchylenie procentowe" && s.rows[0][3][2] === "Q4" && !/Cykl/.test(JSON.stringify(s)), s.heads);
  // Każda wartość na swoim miejscu i dokładnie raz: wiersz × grupa zgodne z arkuszem.
  const src = sheetData("kwartaly").aoa.slice(2);
  const wantRows = src.flatMap((r) => [0, 1, 2, 3].map((q) => [r[0], r[1], `Q${q + 1}`, ...r.slice(2 + q * 3, 5 + q * 3)]).filter((x) => x.slice(3).some(Boolean)));
  check("Kwartały: każda wartość raz i we właściwej grupie", JSON.stringify(s.rows[0]) === JSON.stringify(wantRows), [s.rows[0].length, wantRows.length, s.rows[0].find((x, i) => x.join() !== wantRows[i]?.join())]);

  // Dwa wiersze scaleń nad nagłówkiem: bez podwojonych kolumn, nazwy z najbliższego pasującego wiersza.
  await load("dwa-wiersze");
  await report({ layout: "blocks" });
  s = await state();
  const heads = s.heads.map((h) => h.at(-1)).flatMap((h, i) => (i ? h.slice(1) : h));
  check("Dwa wiersze scaleń: każda kolumna raz", heads.length === 13 && new Set(heads).size === 13 && heads[3] === "Plan 1x", heads);
  check("Dwa wiersze scaleń: etykiety Q1–Q6", s.heads.flatMap((h) => h[0]).filter(Boolean).join() === "Q1,Q2,Q3,Q4,Q5,Q6", s.heads.map((h) => h[0]));
  await load("podtytuly");
  await report();
  s = await state();
  check("Podtytuł części grupy nie jest nazwą grupy", s.rows[0].slice(0, 2).map((x) => x[1]).join() === "Rok 2021,Rok 2022", s.rows[0].slice(0, 2));

  await load("szeroka");
  await report();
  s = await state();
  check("Zwykła szeroka: bez „jako wiersz”, bloki po kolumnach", s.layouts.join() === "Bloki pod spodem,Tylko pierwsze kolumny" && /^Kolumny 2–\d+$/.test(s.titles[0]) && s.heads.every((h) => h[0][0] === "Kod"), [s.layouts, s.titles]);
  check("Zwykła szeroka: komplet 18 kolumn", new Set(s.heads.flatMap((h) => h[0])).size === 18, s.heads);
  clean("Zwykła szeroka, bloki", s);
  await printOk("Zwykła szeroka, bloki", s);
  await pick("#rpLayout", "short");
  s = await state();
  check("Tylko pierwsze kolumny: jeden blok i notka", s.heads.length === 1 && /z 18 kolumn/.test(s.notes[0]), s.notes);
  await load("waska");
  await report();
  s = await state();
  check("Wąska: bez przełączników i pasm, pionowo", !s.layouts.length && !s.skipShown && !s.titles.length && s.orient === "portrait" && s.heads[0].length === 1 && s.rows[0].length === 30, s);
  await printOk("Wąska", s);

  // ── PDF / druk tabeli ─────────────────────────────────────────────────────
  const table = (opts = {}) => page.evaluate((o) => { window.__report.close(); window.__report.openTable(o); }, opts);
  // Każda wartość z arkusza jest na którejś kartce (sprawdzamy sumę po pasmach).
  const allCells = (st) => new Set(st.rows.flat(2));
  const sheetTops = () => page.evaluate(() => {
    const byRows = {};
    document.querySelectorAll("#rpPage .rp-band-page").forEach((el) => {
      const key = el.querySelector(".rp-band-info").textContent.split("·")[1];
      (byRows[key] ||= []).push([...el.querySelectorAll("tbody tr")].map((r) => Math.round(r.getBoundingClientRect().height * 4) / 4).join());
    });
    return Object.values(byRows).filter((x) => x.length > 1);
  });
  await table();
  s = await state(); // wąska
  check("PDF wąska: bez przełączników i pasm", !s.layouts.length && !s.skipShown && !s.titles.length && s.orient === "portrait" && s.rows[0].length === 30, s.layouts);
  await printOk("PDF wąska", s);

  await load("obieg");
  await table();
  s = await state();
  check("PDF: domyślnie „Podziel na strony”, poziomo", s.layouts.join() === "Podziel na strony,Cykl jako wiersz,Zmieść na szerokość" && s.layout === "split" && s.orient === "landscape" && s.skipShown, [s.layouts, s.orient]);
  check("PDF: pasma po całych cyklach, Nr. i nagłówek grupy na każdej kartce", s.heads.length === s.pages && s.heads.every((h) => h.length === 2 && h[1][0] === "Nr." && (h[1].length - 1) % 4 === 0 && /\d Cykl/.test(h[0][1])), s.heads.at(-1));
  check("PDF: kolejność w dół, potem w prawo", s.titles[0] === "1 Cykl – 2 Cykl" && s.titles.at(-1) === "7 Cykl – 8 Cykl" && s.titles.join() === [...s.titles].sort().join(), s.titles);
  check("PDF: puste kartki pominięte i policzone w notce", /Pominięte puste strony: \d+/.test(s.notes[0]), s.notes);
  check("PDF: błąd formuły i emoji widać", allCells(s).has("#ARG!") && allCells(s).has("4m 13d 🛡️"));
  const tops = await sheetTops();
  check("PDF: te same wiersze mają równe wysokości w każdym paśmie", tops.length > 0 && tops.every((x) => new Set(x).size === 1), tops[0]);
  clean("PDF, podział", s);
  await printOk("PDF, podział", s);
  await shot("pdf-podziel-czesc-1");
  await page.evaluate(() => [...document.querySelectorAll("#rpPage .rp-band-page")].find((x) => /3 Cykl/.test(x.textContent.slice(0, 20))).scrollIntoView());
  await shot("pdf-podziel-dalsza-czesc");
  const withSkip = s.pages;
  await openLook();
  await page.click("#rpSkipEmpty");
  s = await state();
  check("PDF: „Pomijaj puste” wyłączone = komplet kartek", s.pages > withSkip && !/Pominięte/.test(s.notes[0]) && s.pages % 4 === 0, [withSkip, s.pages]);
  await page.click("#rpSkipEmpty");

  await pick("#rpOrient", "portrait");
  s = await state();
  check("PDF pionowo: jeden cykl na kartkę", s.orient === "portrait" && s.titles[0] === "1 Cykl", s.titles[0]);
  clean("PDF pionowo", s);
  await printOk("PDF pionowo", s);
  await pick("#rpOrient", "auto");
  await pick("#rpLayout", "rows");
  s = await state();
  check("PDF: „Cykl jako wiersz” = wąska tabela, pionowo", s.orient === "portrait" && s.heads[0][0].join() === "Nr.,Cykl,Imię i Nazwisko,od,do,Długość" && !s.titles.length, s.heads[0]);
  clean("PDF, cykl jako wiersz", s);
  await printOk("PDF, cykl jako wiersz", s);
  await pick("#rpLayout", "fit");
  s = await state();
  check("PDF: „Zmieść na szerokość” = wszystkie 33 kolumny obok siebie i procent w notce", s.heads.length === 1 && s.heads[0][1].length === 33 && !s.wide && !s.bad.length && /\d+%/.test(s.notes.join()), [s.wide, s.bad, s.notes]);
  await printOk("PDF, zmieść", s);

  // Filtr i sortowanie: drukujemy to, co widać, w tej kolejności.
  await page.evaluate(() => { window.__report.close(); setPrimarySort(currentHeaders[0], "desc"); renderTable(); searchQueryEl.value = "Aleksandra"; searchQueryEl.dispatchEvent(new Event("input", { bubbles: true })); searchQueryEl.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); });
  await page.waitForFunction(() => currentDisplayModel?.rows.length === 10); // podgląd bierze model narysowanej tabeli
  await tableSettled(page);
  await table();
  s = await state();
  check("PDF: filtr i sortowanie", s.rows[0].map((r) => r[0]).join() === "110,099,088,077,066,055,044,033,022,011", s.rows[0].map((r) => r[0]));
  await printOk("PDF, filtr", s);

  await load("kwartaly");
  await table();
  s = await state();
  const joined = src.map((r, i) => [r[0], r[1], ...["Q1 – Q2", "Q3 – Q4"].flatMap((name) => {
    const hits = s.rows.flatMap((rows, k) => (s.titles[k] === name ? rows : [])).filter((x) => x[0] === r[0]);
    return hits.length === 1 && hits[0][1] === r[1] ? hits[0].slice(2) : [`wiersz ${i}: ${hits.length} razy`];
  })]);
  check("PDF kwartały: pasma złożone obok siebie = arkusz", JSON.stringify(joined) === JSON.stringify(src), joined.find((x, i) => x.join() !== src[i].join()));
  check("PDF kwartały: etykiety z arkusza, bez „Cykl”", s.titles[0] === "Q1 – Q2" && s.layouts[1] === "Grupa jako wiersz" && s.heads.every((h) => h[1][0] === "Region" && h[1][1] === "Opiekun") && !/Cykl/.test(JSON.stringify(s)), s.titles);
  clean("PDF kwartały", s);
  await printOk("PDF kwartały", s);

  await load("szeroka");
  await table();
  s = await state();
  check("PDF zwykła szeroka: podział po kolumnach, Kod na każdej kartce", s.layouts.join() === "Podziel na strony,Zmieść na szerokość" && s.heads.every((h) => h[0][0] === "Kod") && new Set(s.heads.flatMap((h) => h[0])).size === 18 && /^Kolumny 2–/.test(s.titles[0]), s.titles);
  clean("PDF zwykła szeroka", s);
  await printOk("PDF zwykła szeroka", s);
  await page.evaluate(() => document.querySelector("#rpPage").scrollIntoView());
  await shot("pdf-zwykla-szeroka");
  const cols = await page.evaluate(() => { window.__report.close(); window.__report.openTable({ cols: [1, 5] }); return [...document.querySelectorAll("#rpPage thead th")].map((x) => x.textContent); });
  check("PDF: tylko kolumny wybrane w Eksporcie", cols.join() === "Klient,Mail", cols);

  // Opis dłuższy niż kartka: dzieli się na kolejne, nic nie ginie, podgląd = druk.
  const words = Array.from({ length: 2600 }, (_, i) => `słowo${i}`);
  await page.evaluate((v) => { window.__report.close(); workbook.Sheets.szeroka.R22 = { t: "s", v }; document.getElementById("loadBtn").click(); }, words.join(" "));
  await page.waitForFunction(() => /słowo9/.test(JSON.stringify(getDisplayModel().rows[20])));
  await tableSettled(page);
  await table();
  s = await state();
  const seen = s.rows.flat(2).filter((x) => /słowo/.test(x)).join(" ");
  check("PDF: olbrzymi opis w całości na kolejnych kartkach", seen === words.join(" "), seen.length);
  clean("PDF, olbrzymi opis", s);
  await printOk("PDF, olbrzymi opis", s);

  // Dwie wysokie komórki o różnej szerokości: krótszy tekst w wąskiej kolumnie też się dzieli.
  const sliced = await page.evaluate(() => {
    const table = document.createElement("table");
    table.style.cssText = "position:fixed;top:0;table-layout:fixed;width:500px";
    const row = table.insertRow();
    [["szeroki ".repeat(400), 440], ["wąski ".repeat(120), 60]].forEach(([text, w]) => { const td = row.insertCell(); td.style.width = `${w}px`; td.textContent = String(text); });
    document.body.append(table);
    const parts = rpSliceRow(row, 4).map((tr) => [...tr.cells].map((c) => c.textContent));
    table.remove();
    return parts.map((p) => p.map((x) => x.split(" ").filter(Boolean).length));
  });
  const sum = (c) => sliced.reduce((a, p) => a + p[c], 0);
  check("PDF: wysoka wąska komórka dzieli się tak samo jak szeroka", sum(0) === 400 && sum(1) === 120 && sliced.every((p) => p[1] > 0 && p[1] <= 32), sliced);

  // Wiersz 1 nie mieści się na 1. stronie: notka zostaje na niej sama, podgląd = PDF = druk.
  await load("dlugi-pierwszy");
  await table();
  await pick("#rpMargin", "wide");
  await pick("#rpOrient", "landscape");
  s = await state();
  const firstNew = await page.evaluate(() => document.querySelector("#rpPage .rp-band-page").classList.contains("is-new")
    && rpRelTop(document.querySelector("#rpPage .rp-data .rp-note")) < rpMmToPx(rpPageMm().h));
  check("PDF, długi wiersz 1: przechodzi na stronę 2, notka zostaje na 1., marginesy całe", firstNew && !s.bad.length, [firstNew, s.bad]);
  await printOk("PDF, długi wiersz 1", s);
  const firstPdf = await page.evaluate(async () => (await window.__report.downloadPdf({ deliver: false })).pages);
  check("PDF, długi wiersz 1: „Pobierz PDF” = podgląd", firstPdf === s.pages, [firstPdf, s.pages]);
  await pick("#rpMargin", "normal");

  // 7 kolumn i „Auto”: wybór układu nie znika, da się wrócić.
  await load("etapy");
  await report();
  s = await state();
  check("Etapy, Auto: pionowo, „Etap jako wiersz”", s.orient === "portrait" && s.layouts.join() === "Etap jako wiersz,Bloki pod spodem", [s.orient, s.layouts]);
  await pick("#rpLayout", "blocks");
  s = await state();
  check("Etapy, bloki: poziomo, a „Układ” zostaje", s.orient === "landscape" && s.layout === "blocks" && s.layouts.length === 2, [s.orient, s.layout, s.layouts]);
  await printOk("Etapy, bloki", s);
  await pick("#rpLayout", "rows");
  s = await state();
  check("Etapy: powrót do wierszy", s.orient === "portrait" && s.layout === "rows", [s.orient, s.layout]);
  await table();
  const back = [];
  for (const id of ["rows", "split"]) { await pick("#rpLayout", id); s = await state(); back.push(s.layout, s.layouts.join()); }
  check("Etapy, PDF: ta sama lista w obu układach", back[0] === "rows" && back[2] === "split" && back[1] === back[3] && back[1] === "Cała tabela,Etap jako wiersz", back);

  await load("numerowane");
  await report();
  s = await state();
  check("Plan1/Plan2 bez etykiet: „Grupa”, nie „Cykl”", s.layouts[0] === "Grupa jako wiersz" && s.rows[0][0][1] === "Grupa 1" && !/Cykl/.test(JSON.stringify(s)), [s.layouts, s.rows[0]?.[0]]);

  const titles = await page.evaluate(() => [62, 65].map((n) => t(rpPluralKey("rpPdfBigTitle", n), { n })));
  check("Duży PDF: „62 strony”, „65 stron”", / 62 strony$/.test(titles[0]) && / 65 stron$/.test(titles[1]), titles);

  // „Pobierz PDF”: tyle obrazów, ile stron; przy bardzo wielu stronach najpierw pytanie.
  await load("kwartaly");
  await table();
  s = await state();
  const saved = await page.evaluate(async () => { const r = await window.__report.downloadPdf({ deliver: false }); return { pages: r.pages, head: await r.blob.slice(0, 5).text(), left: [...document.querySelectorAll(".rp-band-page")].filter((x) => /** @type {any} */ (x).style.height).length }; });
  check("Pobierz PDF: tyle stron, co w podglądzie", saved.pages === s.pages && saved.head === "%PDF-" && saved.left === 0, [saved, s.pages]);
  // W trakcie zapisu nie da się przebudować podglądu; zamknięcie przerywa zapis bez błędu.
  const lock = await page.evaluate(async () => {
    const free = () => ["rpLook", "rpScopeBar", "rpContentBtn", "rpContentPanel"].map((id) => document.getElementById(id).inert);
    const saving = window.__report.downloadPdf({ deliver: false });
    const during = free();
    window.dispatchEvent(new Event("resize"));
    const pages = (await saving).pages;
    const after = free();
    const cancelled = window.__report.downloadPdf({ deliver: false });
    await new Promise((r) => setTimeout(r, 30));
    window.__report.close();
    const result = await cancelled;
    window.__report.openTable({});
    return { during, after, pages, now: window.__report.pageCount(), result, busy: /** @type {any} */ (document.getElementById("rpPdfBtn")).disabled, note: document.getElementById("rpFitNote").textContent };
  });
  check("Zapis PDF: opcje zablokowane tylko w trakcie, komplet stron", lock.during.every(Boolean) && !lock.after.some(Boolean) && lock.pages === lock.now, lock);
  check("Zapis PDF: zamknięcie podglądu przerywa zapis", lock.result === null && !lock.busy && /^Wydruk zajmie/.test(lock.note), lock);
  await load("obieg-dlugi");
  await table();
  await pick("#rpOrient", "portrait");
  await openLook();
  if (await page.isChecked("#rpSkipEmpty").catch(() => true)) await page.click("#rpSkipEmpty");
  s = await state();
  const many = await page.evaluate(() => { void window.__report.downloadPdf(); return window.__report.pageCount(); });
  if (many > 60) {
    await page.waitForSelector(".app-dialog", { state: "visible" });
    await page.keyboard.press("Escape");
    await page.waitForSelector(".app-dialog", { state: "hidden" });
    check("Pobierz PDF: pytanie przy wielu stronach; Esc zamyka tylko pytanie", await page.evaluate(() => window.__report.isOpen()));
  } else check("Pobierz PDF: dane testu mają ponad 60 stron", false, many);

  if (MOBILE) {
    await load("obieg");
    await report();
    await openLook();
    const small = await page.evaluate(() => ["rpLayoutField", "rpSkipField", "rpOrient", "rpLayout"].map((id) => { const r = document.getElementById(id).getBoundingClientRect(); return { id, h: r.height, right: r.right, left: r.left }; }));
    check("Telefon: „Układ” pod „Wygląd”, cele ≥ 36 px, nic poza ekranem", small.every((r) => r.h >= 36 && r.left >= 0 && r.right <= 390), small);
    check("Telefon: strona się nie rozjeżdża w bok", await page.evaluate(() => document.documentElement.scrollWidth <= 390));
    await shot("wyglad-szuflada");
    // Długa nazwa grupy i najwęższy telefon: nic z paska nie wychodzi za ekran.
    await load("dlugie-nazwy");
    for (const [width, height] of [[390, 844], [320, 568]]) {
      await page.setViewportSize({ width, height });
      for (const mode of ["raport", "pdf"]) {
        if (mode === "raport") await report(); else await table();
        await openLook();
        if (mode === "pdf") await page.selectOption("#rpLayout", "rows");
        const out = await page.evaluate(() => [...document.querySelectorAll(".rp-toolbar, .rp-toolbar button, .rp-toolbar select, .rp-toolbar label")]
          .map((el) => ({ id: el.id || el.className, r: el.getBoundingClientRect() })).filter((x) => x.r.width && (x.r.right > innerWidth + 0.5 || x.r.left < -0.5)).map((x) => [x.id, Math.round(x.r.right)]));
        const label = await page.evaluate(() => /** @type {any} */ (document.getElementById("rpLayout")).selectedOptions[0].text);
        check(`Telefon ${width} px, ${mode}: długa nazwa grupy mieści się w pasku`, !out.length && label === "Zapotrzebowanie jako wiersz", [out, label]);
        // Szkic Mateusza: „Pomijaj puste” przy tytule, A przy „Wygląd”, kolory przy „Styl”; pierwsze dwa także po zamknięciu.
        const place = () => page.evaluate(() => {
          const box = (sel) => document.querySelector(sel).getBoundingClientRect();
          const [title, skip, size, look, accents, style, close, last] = ["#rpHeading", "#rpSkipField", "#rpSizeBtn", "#rpLookBtn", "#rpAccents", "#rpStyle", "#rpCloseBtn", ".rp-swatch:last-child"].map(box);
          const row = (a, b) => a.width > 0 && b.width > 0 && a.right <= b.left + 0.5 && a.top < b.bottom && b.top < a.bottom;
          return { skip: row(box(".rp-toolbar-main"), skip) && skip.bottom <= size.top && title.top < skip.bottom, size: row(size, look) && look.left - size.right < 12,
            accents: row(accents, style) && last.right <= accents.right, oneRow: row(size, close) };
        });
        const open = await place();
        await page.evaluate(() => { document.getElementById("rpFitNote").textContent = "Zapisuję PDF: strona 128 z 256, to może chwilę potrwać"; });
        const long = await place();
        await page.click("#rpLookBtn");
        const closed = await place();
        check(`Telefon ${width} px, ${mode}: „Pomijaj puste” przy tytule, A przy „Wygląd”, kolory przy „Styl”`,
          open.skip && open.size && open.accents && long.skip && closed.skip && closed.size && !closed.accents && (width < 390 || mode === "raport" || open.oneRow), { open, long, closed });
        await page.click("#rpLookBtn");
        await shot(`szuflada-dluga-nazwa-${mode}`, String(width));
      }
    }
    await page.setViewportSize({ width: 820, height: 1180 });
    await table();
    const pad = await page.evaluate(() => ["rpSkipField", "rpSizeBtn", "rpLayout"].map((id) => { const r = document.getElementById(id).getBoundingClientRect(); return [id, r.width, r.height]; }));
    check("iPad: „Pomijaj puste”, A i „Układ” mają co najmniej 40 px", pad.every((x) => x[1] >= 40 && x[2] >= 40), pad);
  }

  if (!MOBILE) {
    await load("obieg");
    await table();
    const bar = await page.evaluate(() => ["rpLayout", "rpSkipEmpty", "rpStyle", "rpMargin", "rpAccents", "rpOrient", "rpSizeBtn", "rpPdfBtn", "rpPrintBtn", "rpCloseBtn"]
      .map((id) => { const r = document.getElementById(id).getBoundingClientRect(); return { id, x: r.left, y: r.top + r.height / 2, w: r.width }; }));
    check("Komputer: pasek bez zmian, wszystkie opcje w jednym rzędzie i w stałej kolejności", bar.every((b, i) => b.w > 0 && (!i || (b.x > bar[i - 1].x && Math.abs(b.y - bar[0].y) < 6))), bar);
  }

  check("brak błędów w konsoli", errors.length === 0, errors);
  await browser.close();
  console.log(failed ? `\n✗ report-wide: ${failed} z ${count} nie przeszło` : `\n✅ report-wide: ${count}/${count}`);
  process.exit(failed ? 1 : 0);
}

run().catch((e) => { console.error("✗", e); process.exit(1); });

// charts-edit-playwright.js — edycja wykresu w panelu, wykresy w Raporcie i w PDF, wykresy przy zmianie nazwy i usunięciu arkusza.
//   node scripts/charts-edit-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     TABLET=1 (820×1180)     SHOTS=folder (zrzuty)     SAVE=folder (pliki dla Excela)
// Co nie może się stać: edycja rusza inny wykres albo komórki; podgląd pokazuje co innego niż zapisany wykres; „Zapisz” bez zmian dokłada krok Cofnij;
// Cofnij albo Ponów gubi wykres lub wcześniejszy wpis; formularz zostaje przy wykresie, którego już nie ma; po zmianie nazwy arkusza wykres czyta stary;
// po usunięciu arkusza widać stare liczby, a Cofnij go nie przywraca; Raport bez wybranych wykresów różni się od dawnego; wykres w Raporcie
// ma kolory ciemnego motywu, pokazuje wiersze spoza zakresu Raportu, sam się zaznacza w innym pliku o tej samej nazwie albo po usuniętym wykresie, jest przecięty między stronami, wystaje poza kartkę albo wykonuje kod z komórki; coś nie mieści się na 390 px.
const pw = require("playwright");
require("./evaluate-reply.cjs");
const { autoAnswerAppDialogs } = require("./app-dialog-auto");
const JSZip = require("../lib/jszip.min.js");
const O = require("./row-ops-oracle/cf-ranges.js");
const F = require("./charts-fixtures.js");
const settled = require("./table-settled.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const TABLET = process.env.TABLET === "1";
const TOUCH = MOBILE || TABLET;
const LABEL = `edycja wykresów i Raport (${ENGINE}${MOBILE ? ", 390 px" : TABLET ? ", 820 px" : ""})`;
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${String(JSON.stringify(got)).slice(0, 900)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 230000).unref();

// Kwota: pusta, tekst, ujemna; Podwójny: formuły, jedna z #DZIEL/0!; A8:A9 scalone; wiersz 7 pusty; w A5 próba wstrzyknięcia kodu.
const EVIL = "&lt;img src=x onerror=window.__zle=1&gt;";
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
const SALE = [100.5, null, "brak", undefined, 80, 60, 20];
const NAMES = ["Warszawa Śródmieście", EVIL, "Wrocław Krzyki", "", "Poznań Stare Miasto", "", "Szczecin Pogodno"];
const cells = NAMES.map((n, i) => {
  const r = i + 4, v = SALE[i];
  if (v === undefined) return "";
  return `<row r="${r}">${n ? txt(`A${r}`, n) : ""}${v == null ? "" : typeof v === "string" ? txt(`B${r}`, v) : `<c r="B${r}"><v>${v}</v></c>`}<c r="C${r}"><v>${(i + 1) * 10}</v></c>${i === 6 ? `<c r="D${r}" t="e"><f>1/0</f><v>#DIV/0!</v></c>` : `<c r="D${r}"><f>C${r}*2</f><v>${(i + 1) * 20}</v></c>`}</row>`;
}).join("");
const data = `<sheetData><row r="1">${txt("A1", "Raport")}</row><row r="3">${["Oddział", "Kwota", "Koszt", "Podwójny"].map((h, i) => txt(`${"ABCD"[i]}3`, h)).join("")}</row>${cells}</sheetData>`;
const second = `<sheetData><row r="1">${txt("A1", "Kod")}${txt("B1", "Ile")}</row>${[2, 3, 4, 5].map((r) => `<row r="${r}">${txt(`A${r}`, `k${r}`)}<c r="B${r}"><v>${r * 11}</v></c></row>`).join("")}</sheetData>`;

(async () => {
  const buffer = await O.book([{ name: "Kwoty", tail: '<mergeCells count="1"><mergeCell ref="A8:A9"/></mergeCells>', data }, { name: "Drugi", tail: "", data: second }]);
  const fixtures = await F.books();
  const browser = await pw[ENGINE].launch();
  const errors = [];
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", acceptDownloads: true, viewport: MOBILE ? { width: 390, height: 844 } : TABLET ? { width: 820, height: 1180 } : { width: 1280, height: 860 }, ...(TOUCH ? { hasTouch: true, isMobile: true } : {}) });
  const page = await context.newPage();
  page.setDefaultTimeout(15000);
  page.on("pageerror", (e) => errors.push(e.message));
  await autoAnswerAppDialogs(page);
  await page.addInitScript(() => {
    localStorage.setItem("introPlayed", "true");
    window.__bledy = [];
    addEventListener("DOMContentLoaded", () => { const real = window.toast; window.toast = (...a) => { if (a[1] === "error") window.__bledy.push(a[0]); return real(...a); }; });
  });
  await page.goto(APP_URL);
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });

  // ── pomocnicze ──
  const load = async (name, buf) => {
    await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: buf });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), name);
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await settled(page);
  };
  const frames = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 30)))));
  const settle = async () => { await page.waitForTimeout(50); await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy()); await settled(page); await frames(); };
  const save = async () => Buffer.from(await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; }));
  const partsOf = async (buf) => { const zip = await JSZip.loadAsync(buf); const out = {}; for (const p of Object.keys(zip.files)) if (!zip.files[p].dir) out[p] = await zip.file(p).async("string"); return out; };
  const parts = async () => partsOf(await save());
  const keep = (name, buf) => { if (process.env.SAVE) require("fs").writeFileSync(`${process.env.SAVE}/${name}.xlsx`, buf); };
  const diff = (a, b) => [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((k) => a[k] !== b[k]);
  const tap = async (sel) => { const l = page.locator(sel).first(); await (TOUCH ? l.tap() : l.click()); await frames(); };
  const pick = async (r1, c1, r2, c2) => {
    await page.evaluate(([a, b, c, d]) => {
      setSelectionKind("cell", { repaint: false });
      const key = (r) => getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r - 1));
      setFocusedCell(key(a), b, { scroll: false });
      setSelectedCell(key(c), d, { scroll: false });
    }, [r1, c1, r2, c2]);
    await frames();
  };
  const openPanel = async () => { await page.evaluate(() => swbRail.show(["panel-charts"])); await page.waitForFunction(() => document.querySelector("#chForm, #chNew")); await page.waitForTimeout(400); };
  const type = (value) => tap(`#chForm .cf-pill:has(input[name="chType"][value="${value}"])`);
  const fill = async (id, value) => { await page.fill(id, value); await frames(); };
  const cards = () => page.$$eval("#chList > li", (l) => l.map((x) => (x.querySelector("#chForm") ? "FORMULARZ" : `${x.querySelector(".cf-name").textContent} | ${x.querySelector(".cf-range").textContent}`)));
  const inner = (sel) => page.evaluate((s) => document.querySelector(s)?.innerHTML || "", sel);
  const card = (n) => inner(`#chList > li:nth-child(${n}) .ch-plot svg`);
  const cancel = () => page.waitForFunction(() => !document.querySelector("#chForm.is-edit"));
  const edit = async (n) => { await tap(`#chList > li:nth-child(${n}) .cf-edit`); await page.waitForSelector("#chForm.is-edit"); await frames(); };
  const submit = async () => { await tap("#chAdd"); await settle(); await cancel(); await frames(); };
  const undo = async () => { await page.evaluate(() => undoLast()); await settle(); };
  const redo = async () => { await page.evaluate(() => redoLast()); await settle(); };
  const shot = async (name) => { if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/${MOBILE ? "telefon" : TABLET ? "ipad" : "komputer"}-${name}.png` }); };
  const add = async (kind, range, title) => {
    if (await page.$("#chNew")) await tap("#chNew");
    await page.waitForSelector("#chForm");
    await type(kind); await fill("#chRange", range); await fill("#chTitle", title);
    await tap("#chAdd"); await settle(); await page.waitForSelector("#chList .ch-card"); await frames();
  };
  const toSheet = async (name) => {
    await page.evaluate((n) => { setSidebarOpen(false); sheetSelect.value = n; loadBtn.click(); }, name);
    await page.waitForFunction((n) => currentSheetName === n, name);
    await settle();
  };

  // ── 1. edycja: podgląd od razu, zapis, tylko ta część ──
  await load("kwoty.xlsx", buffer);
  await pick(4, 0, 10, 1);
  await openPanel();
  await add("col", "A3:C10", "Pierwszy");
  await add("pie", "A3:B10", "Drugi");
  await page.evaluate(() => updateSheetCell(0, 0, { value: "Wpis przed edycją", type: "string" }));
  await settle();
  const start = await parts();
  const drawn = [await card(1), await card(2)];
  await edit(1);
  ok("formularz w miejscu karty, z danymi wykresu", (await cards()).join().startsWith("FORMULARZ,Drugi") && (await page.inputValue("#chTitle")) === "Pierwszy" && (await page.inputValue("#chRange")) === "A3:C10" && (await page.isChecked('input[name="chType"][value="col"]')) && (await page.isChecked("#chLegend")) && !(await page.isChecked("#chLabels")), [await cards(), await page.inputValue("#chRange")]);
  ok("nie ma drugiego formularza ani „Nowy wykres” obok", (await page.$$("#chForm")).length === 1, null);
  await shot("edycja");
  await tap("#chAdd");
  await cancel();
  ok("„Zapisz” bez zmian: ten sam plik", !diff(start, await parts()).length, diff(start, await parts()));
  await undo();
  ok("„Zapisz” bez zmian: bez kroku Cofnij (cofa się wpis)", !(await parts())["xl/worksheets/sheet1.xml"].includes("Wpis przed edycją"), null);
  await redo();
  await edit(1);
  const plotOf = () => inner("#chForm .ch-plot svg");
  let last = await plotOf();
  // iPad: bez formularza znika pasek przewijania i karta jest o 5 px szersza, więc tam liczą się tylko rodzaje i liczba elementów
  const shape = (svg) => (TABLET ? svg.replace(/<text[\s\S]*?<\/text>/g, "").replace(/ (?!fill|stroke)[\w-]+="[^"]*"/g, "") : svg);
  const live = [];
  const seen = async (what) => { const now = await plotOf(); if (now === last) live.push(what); last = now; };
  await type("bar"); await seen("typ słupkowy");
  await type("line"); await seen("typ liniowy");
  await tap(".ch-check:has(#chLabels)"); await seen("wartości");
  await tap(".ch-check:has(#chLegend)"); await seen("legenda");
  await fill("#chCatTitle", "Oddziały <b>"); await seen("oś pozioma");
  await fill("#chValTitle", "Złote & grosze"); await seen("oś pionowa");
  await fill("#chRange", "A3:D10"); await seen("zakres");
  await fill("#chTitle", "Po zmianie „ł” <x>");
  ok("każda zmiana od razu na podglądzie", !live.length, live);
  ok("do zapisania nic nie zmienia się w pliku", !diff(start, await parts()).length, diff(start, await parts()));
  await shot("edycja-zmiany");
  const fits = await page.evaluate(() => { const b = document.getElementById("chartsBody"); return [b.scrollWidth, b.clientWidth, document.documentElement.scrollWidth, innerWidth]; });
  ok("formularz nie wystaje w bok", fits[0] <= fits[1] && fits[2] <= fits[3], fits);
  const small = await page.$$eval("#chartsBody :is(.cf-pill span, .cf-act, .btn, .ch-check, input[type=text])", (l) => l.map((e) => { const b = e.getBoundingClientRect(); return [e.id || e.className, Math.round(b.width), Math.round(b.height)]; }).filter((b) => b[2] && b[2] < (matchMedia("(pointer: coarse)").matches ? 44 : 32)));
  ok("cele dotykowe wystarczająco duże", !small.length, small);
  await submit();
  const after = await parts();
  ok("w pliku zmienia się tylko ten wykres", diff(start, after).join() === "xl/charts/chart1.xml", diff(start, after));
  ok("karta po zapisie rysuje dokładnie to, co podgląd", shape(await card(1)) === shape(last) && (await card(2)) === drawn[1], [last, await card(1)]);
  ok("lista: nowa nazwa, typ i serie", (await cards())[0].startsWith("Po zmianie „ł” <x> | Liniowy"), await cards());
  if (!TOUCH) ok("fokus wraca na „Edytuj”", await page.evaluate(() => document.activeElement?.classList.contains("cf-edit")), null);
  ok("tekst z komórki nie wykonuje kodu", !(await page.evaluate(() => window.__zle)) && !(await page.$("#chartsBody img")), null);
  keep("wykresy-po-edycji", await save());

  // ── 2. Cofnij, Ponów, edycja w trakcie Cofnij, zmiana komórki po edycji ──
  await undo();
  ok("Cofnij: dawny wykres co do bajtu, wpis zostaje", !diff(start, await parts()).length && (await card(1)) === drawn[0], diff(start, await parts()));
  await redo();
  ok("Ponów: wykres po edycji", !diff(after, await parts()).length, diff(after, await parts()));
  await edit(1);
  await undo();
  ok("Cofnij przy otwartej edycji: formularz się zamyka, wykres jest dawny", !(await page.$("#chForm.is-edit")) && (await card(1)) === drawn[0], await cards());
  await redo();
  await page.evaluate(() => updateSheetCell(3, 1, { value: 777, type: "number" }));
  await frames();
  ok("po edycji wykres dalej żyje z komórkami", /777/.test(await card(1)), null);
  await undo();

  // wszystkie sześć typów po kolei na tym samym wykresie: podgląd = zapis, każdy krok się cofa
  const odd = [];
  for (const value of ["bar", "stacked", "pie", "scatter", "line", "col"]) {
    await edit(1);
    await type(value);
    const want = await plotOf();
    await submit();
    if (shape(await card(1)) !== shape(want) || /NaN|undefined/.test(want)) odd.push(value);
  }
  ok("sześć typów po kolei: podgląd taki sam jak zapisany wykres", !odd.length, odd);
  for (let i = 0; i < 6; i++) await undo();
  ok("sześć razy Cofnij: plik jak przed tym", !diff(after, await parts()).length, diff(after, await parts()));

  // „Użyj zaznaczenia” w edycji, zły zakres, Anuluj
  await edit(2);
  await pick(4, 2, 10, 2);
  ok("zaznaczanie komórek w trakcie edycji nie zmienia danych wykresu", (await page.inputValue("#chRange")) === "A3:B10", await page.inputValue("#chRange"));
  await tap("#chFollow");
  ok("„Użyj zaznaczenia” bierze zaznaczenie", (await page.inputValue("#chRange")) === "C4:C10", await page.inputValue("#chRange"));
  await fill("#chRange", "A3:B10");
  await page.evaluate(() => { window.__sel = swbRowOpsUi.target; swbRowOpsUi.target = () => ({ rows: [2, 9], c0: 0, c1: 1 }); });
  await tap("#chFollow");
  await page.evaluate(() => { swbRowOpsUi.target = window.__sel; });
  await tap("#chAdd");
  await cancel();
  ok("„Użyj zaznaczenia” z tym samym zakresem: zapis nie rusza pliku", !diff(after, await parts()).length, diff(after, await parts()));
  await edit(2);
  await fill("#chRange", "ala ma kota");
  ok("zły zakres: zdanie i nie da się zapisać", (await page.textContent("#chWhy")).startsWith("Nie rozumiem") && (await page.isDisabled("#chAdd")), await page.textContent("#chWhy"));
  await tap("#chCancel");
  ok("Anuluj: wykres bez zmian", (await card(2)) === drawn[1] && !diff(after, await parts()).length, await cards());

  // ── 3. wykres z Excela (kolory, obrazek i notatka obok) i odmowa dla złożonych ──
  await load("gotowy.xlsx", fixtures["wykres, obrazek, notatka i tabela"]);
  const raw = await partsOf(fixtures["wykres, obrazek, notatka i tabela"]);
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await edit(1);
  await fill("#chTitle", "Z Excela");
  await submit();
  const rich = await parts();
  ok("obok obrazka, notatki i tabeli: rusza się tylko wykres", Object.keys(raw).filter((k) => /drawings|media|comments|tables|charts/.test(k) && rich[k] !== raw[k]).join() === "xl/charts/chart1.xml" && rich["xl/charts/chart1.xml"].includes("Z Excela"), Object.keys(raw).filter((k) => rich[k] !== raw[k]));
  keep("wykresy-edycja-obok-obrazka", await save());
  // wartości tylko na jednej z dwóch serii: podgląd zmiany tytułu ich nie dokłada
  const LAB = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>';
  await load("jedna-seria.xlsx", await F.book({ tail: '<drawing r:id="rId1"/>', charts: [F.space(F.plot(F.bars("col", F.ser(0, "B", LAB) + F.ser(1, "C"), 1, 2) + F.axes(1, 2)))], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1)) }));
  await openPanel();
  await page.waitForSelector("#chList .ch-card svg");
  const onlyOne = await card(1);
  await edit(1);
  await fill("#chTitle", "Tytuł");
  const draft = await plotOf();
  await submit();
  ok("wartości na jednej serii: podgląd i zapis zostawiają je tylko tam", [draft, await card(1)].every((x) => x.match(/<text/g).length === onlyOne.match(/<text/g).length), [draft, onlyOne]);
  await load("zlozone.xlsx", fixtures["złożone wykresy"]);
  await openPanel();
  await page.waitForSelector("#chList .ch-other");
  ok("złożonych wykresów nie da się edytować", !(await page.$("#chList .cf-edit")), null);

  // ── 4. zmiana nazwy i usunięcie arkusza ──
  await load("kwoty.xlsx", buffer);
  await openPanel();
  await add("col", "A3:C10", "Własny");
  await toSheet("Drugi");
  await openPanel();
  await add("line", "Kwoty!A3:B10", "Z pierwszego");
  await add("col", "A1:B5", "Swój");
  const crossed = await card(1);
  const NEW = "Zł $& 'moje' d'Arc";
  await page.evaluate(async (n) => { await swbSheetOpsUi.apply((zip) => swbSheetOps.renameSheet(zip, { from: "Kwoty", to: n }), () => "ok"); }, NEW);
  await settle();
  await toSheet("Drugi");
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  ok("zmiana nazwy: wykres na innym arkuszu rysuje to samo", (await card(1)) === crossed, await cards());
  const renamed = await parts();
  ok("zmiana nazwy: w pliku nowa nazwa w apostrofach, starej nie ma", Object.entries(renamed).filter(([k]) => /charts\/chart/.test(k)).every(([, v]) => !v.includes("Kwoty!")) && Object.values(renamed).some((v) => v.includes("'Zł $&amp; ''moje'' d''Arc'!$B$4")), null);
  await page.evaluate((n) => updateSheetCell(1, 1, { value: 5, type: "number" }), NEW);
  await settle();
  const full = await parts();
  await toSheet(NEW);
  await page.evaluate(() => { window.__appDialogMode = "accept"; });
  await page.evaluate((n) => swbSheetOpsUi.deleteSheet(n), NEW);
  await page.waitForFunction(() => currentSheetName === "Drugi");
  await settle();
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  const plots = await page.$$eval("#chList > li", (l) => l.map((x) => x.querySelector(".ch-plot").textContent));
  ok("usunięty arkusz: zdanie zamiast starych liczb, drugi wykres się rysuje", (await page.textContent("#chList > li:nth-child(1)")).includes("zostały usunięte") && !/100,5/.test(plots[0]) && /<svg/.test(await page.$eval("#chList > li:nth-child(2) .ch-plot", (p) => p.innerHTML)), plots);
  await shot("bez-danych");
  const cut = await parts();
  ok("usunięty arkusz: w pliku #REF!, bez jego wykresu", Object.keys(cut).filter((k) => /charts\/chart\d/.test(k)).length === 2 && Object.values(cut).some((v) => v.includes("<c:f>#REF!</c:f>")), Object.keys(cut));
  keep("wykresy-bez-arkusza", await save());
  await undo();
  await page.waitForFunction((n) => currentSheetName === n, NEW);
  ok("Cofnij: arkusz i wszystkie wykresy wracają co do bajtu", !diff(full, await parts()).length, diff(full, await parts()));
  await redo();
  await page.waitForFunction(() => currentSheetName === "Drugi");
  ok("Ponów: znów bez arkusza", !diff(cut, await parts()).length, diff(cut, await parts()));
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await edit(1);
  await fill("#chRange", "A1:B5");
  await submit();
  ok("wykres bez danych da się naprawić zakresem", /<path|<circle/.test(await card(1)) && !Object.entries(await parts()).some(([k, v]) => /charts\/chart/.test(k) && v.includes("#REF!")), await cards());

  // wykres na nazwie zdefiniowanej: po usunięciu arkusza też mówi o utracie danych
  const named = await JSZip.loadAsync(await F.book({ tail: '<drawing r:id="rId1"/>', charts: [F.COLUMN.replace(/<c:val><c:numRef><c:f>[^<]*<\/c:f>/, '<c:val><c:numRef><c:f>plik.xlsx!Kwoty</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>111</c:v></c:pt><c:pt idx="1"><c:v>222</c:v></c:pt></c:numCache>')], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1)) }));
  named.file("xl/workbook.xml", (await named.file("xl/workbook.xml").async("string")).replace("</sheets>", '</sheets><definedNames><definedName name="Kwoty">Drugi!$B$2:$B$5</definedName></definedNames>'));
  await load("nazwa.xlsx", await named.generateAsync({ type: "nodebuffer" }));
  await openPanel();
  await page.waitForSelector("#chList .ch-card svg");
  const byName = await card(1);
  await page.evaluate(() => swbSheetOpsUi.deleteSheet("Drugi"));
  await page.waitForFunction(() => !workbook.SheetNames.includes("Drugi"));
  await settle();
  await toSheet("Dane");
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  ok("nazwa zdefiniowana z usuniętego arkusza: zdanie zamiast dawnych liczb", !!byName && !(await card(1)) && (await page.textContent("#chList > li:nth-child(1)")).includes("zostały usunięte"), await page.textContent("#chList > li:nth-child(1)"));

  // ── 5. Raport ──
  await load("bez.xlsx", buffer);
  const report = async () => { await page.evaluate(() => { setSidebarOpen(false); return window.__report.open(); }); await page.waitForFunction(() => document.querySelector("#rpPage > *")); await page.waitForTimeout(300); };
  const closeReport = () => page.evaluate(() => window.__report.close());
  const sheetText = () => page.evaluate(() => [...document.querySelectorAll("#rpPage > *")].map((x) => x.outerHTML).join("").replace(/\d{1,2}:\d\d(:\d\d)?/g, "").replace(/ tabindex="0"/g, "")); // godzina oraz tabindex, który aplikacja dopisuje przyciskom chwilę później
  const content = async (open) => { if ((await page.isVisible("#rpSectionList")) !== open) await tap("#rpContentBtn"); };
  await report();
  const plain = await sheetText();
  await content(true);
  ok("arkusz bez wykresów: w „Zawartości” nic nowego", !(await page.textContent("#rpChartPick")), await page.textContent("#rpChartPick"));
  await content(false);
  await closeReport();
  await openPanel();
  await add("col", "A3:C10", "Koszty <b> & „ł”");
  await add("pie", "A3:B10", "");
  await add("bar", "A3:D10", "Trzeci");
  await report();
  ok("wykresy w arkuszu, ale niewybrane: ten sam Raport co bez nich", (await sheetText()) === plain && !(await page.$(".rp-sheet-chart")), await sheetText().then((x) => { let i = 0; while (i < x.length && x[i] === plain[i]) i++; return [x.slice(i - 60, i + 80), plain.slice(i - 60, i + 80)]; }));
  await content(true);
  const picks = await page.$$eval("#rpChartPick label", (l) => l.map((x) => [x.textContent, Math.round(x.getBoundingClientRect().height)]));
  ok("„Zawartość”: lista wykresów z nazwami", picks.length === 3 && picks[0][0] === "Koszty <b> & „ł”" && picks.every((p) => p[1] >= (TOUCH ? 44 : 36)), picks);
  for (const n of [1, 2, 3]) await tap(`#rpChartPick label:nth-child(${n})`);
  await page.locator("#rpChartPick").scrollIntoViewIfNeeded();
  await shot("raport-wybor");
  ok("trzy wykresy na kartce, w kolejności", (await page.$$eval(".rp-sheet-chart", (l) => l.map((x) => x.querySelector("h2,h3,.rp-h2")?.textContent || x.textContent.slice(0, 20)))).length === 3 && (await page.$$(".rp-sheet-chart svg")).length === 3, null);
  await content(false);
  const layout = () => page.evaluate(() => ({
    margins: window.__report.marginViolations(), pages: window.__report.pageCount(),
    wide: [...document.querySelectorAll(".rp-sheet-chart svg")].filter((s) => { const a = s.getBoundingClientRect(), b = document.getElementById("rpPage").getBoundingClientRect(); return a.left < b.left || a.right > b.right + 1; }).length,
    out: [...document.querySelectorAll(".rp-sheet-chart svg")].flatMap((s) => { const b = s.getBoundingClientRect(); return [...s.querySelectorAll("text")].filter((x) => { const r = x.getBoundingClientRect(); return r.left < b.left - 2 || r.right > b.right + 2; }).map((x) => x.textContent); }),
  }));
  let l = await layout();
  ok("żaden wykres nie jest przecięty ani nie wystaje", !l.margins.length && !l.wide && !l.out.length && l.pages >= 2, l);
  ok("tekst z komórki i tytuł nie wykonują kodu", !(await page.evaluate(() => window.__zle)) && !(await page.$("#rpPage img, #rpPage script, .rp-sheet-chart b")), null);
  await page.locator(".rp-sheet-chart").first().scrollIntoViewIfNeeded();
  await shot("raport-wykres");
  const lightSvg = await inner(".rp-sheet-chart svg");
  await page.evaluate(() => document.documentElement.setAttribute("data-theme", "dark"));
  await closeReport(); await report();
  await page.waitForSelector(".rp-sheet-chart svg");
  ok("wybór pamiętany, w ciemnym motywie kartka i wykres dalej jasne", (await inner(".rp-sheet-chart svg")) === lightSvg && (await page.evaluate(() => getComputedStyle(document.getElementById("rpPage")).backgroundColor)) === "rgb(255, 255, 255)", await page.evaluate(() => getComputedStyle(document.getElementById("rpPage")).backgroundColor));
  await page.locator(".rp-sheet-chart").first().scrollIntoViewIfNeeded();
  await shot("raport-ciemny");
  await page.evaluate(() => document.documentElement.removeAttribute("data-theme"));

  // „Pobierz PDF” zaraz po otwarciu Raportu, gdy wykresy jeszcze się czytają: czeka na nie; później rusza od razu
  const early = await page.evaluate(async () => {
    window.__report.close(); window.__report.open();
    const before = document.querySelectorAll(".rp-sheet-chart").length;
    const out = await window.__report.downloadPdf({ deliver: false });
    return [before, document.querySelectorAll(".rp-sheet-chart").length, !!out];
  });
  ok("PDF tuż po otwarciu ma wybrane wykresy", early[0] === 0 && early[1] === 3 && early[2], early);
  // skrót druku w tym samym czasie też czeka, a zamknięty w międzyczasie Raport się nie drukuje
  const printed0 = await page.evaluate(async () => {
    const real = window.print, seen = [];
    window.print = () => { seen.push(document.querySelectorAll(".rp-sheet-chart").length); };
    const press = () => window.dispatchEvent(new KeyboardEvent("keydown", { key: "p", ctrlKey: !SWB_APPLE_KB, metaKey: SWB_APPLE_KB, bubbles: true, cancelable: true }));
    const wait = () => new Promise((r) => setTimeout(r, 600));
    window.__report.close(); window.__report.open();
    const held = !press();
    await wait();
    window.__report.close(); window.__report.open();
    window.__report.print();
    window.__report.close(); window.__report.open();
    await wait();
    window.print = real;
    return [held, seen];
  });
  ok("skrót druku tuż po otwarciu czeka na wykresy, a po zamknięciu nic się nie drukuje", printed0[0] && printed0[1].join() === "3", printed0);
  // PDF z przycisku i wydruk
  const pdf = await page.evaluate(async () => { const out = await window.__report.downloadPdf({ deliver: false }); const b = out?.bytes || out?.blob || out; const a = b instanceof Blob ? new Uint8Array(await b.arrayBuffer()) : b && new Uint8Array(b); window.__pdf = a && [...a]; return a ? [a.length, String.fromCharCode(...a.slice(0, 5)), window.__report.pageCount()] : [String(out), JSON.stringify(out)?.slice(0, 200)]; });
  if (process.env.SHOTS) require("fs").writeFileSync(`${process.env.SHOTS}/${ENGINE}-pobrany.pdf`, Buffer.from(await page.evaluate(() => window.__pdf || [])));
  ok("„Pobierz PDF” powstaje z wykresami", pdf[0] > 20000 && pdf[1] === "%PDF-", pdf);
  if (ENGINE === "chromium" && !TOUCH) {
    const printed = await page.pdf({ preferCSSPageSize: true, printBackground: true });
    if (process.env.SHOTS) require("fs").writeFileSync(`${process.env.SHOTS}/wydruk.pdf`, printed);
    ok("wydruk ma tyle stron co podgląd", (printed.toString("latin1").match(/\/Type\s*\/Page\b/g) || []).length === (await page.evaluate(() => window.__report.pageCount())), (printed.toString("latin1").match(/\/Type\s*\/Page\b/g) || []).length);
  }
  // zakres Raportu: tylko pasujące wiersze; tabela nieruszona
  await closeReport();
  await page.evaluate(() => { quickSearchEl.value = "Krzyki"; commitQuickSearch(); });
  await settle();
  await report();
  await page.waitForSelector(".rp-sheet-chart");
  const scoped = await page.textContent(".rp-sheet-chart");
  ok("Raport z przefiltrowanych wierszy: wykres też tylko z nich", scoped.includes("Wrocław") && !scoped.includes("Poznań"), scoped);
  await closeReport();
  await page.evaluate(() => resetFiltersBtn.click());
  await settle();
  await toSheet("Drugi");
  await report();
  ok("inny arkusz: bez cudzych wykresów", !(await page.$(".rp-sheet-chart")) && !(await page.textContent("#rpChartPick")), null);
  await closeReport();
  ok("Raport nie zmienia pliku", Object.keys(await parts()).filter((k) => /charts\/chart\d/.test(k)).length === 3, null);

  // ── 6. wybór wykresów nie przechodzi na inny wykres ani inny plik; „pokaż ukryte” nie omija zakresu Raportu ──
  const shown = () => page.evaluate(() => [document.querySelectorAll(".rp-sheet-chart").length, document.querySelectorAll("#rpChartPick input:checked").length]);
  const single = (xml) => F.book({ tail: '<drawing r:id="rId1"/>', charts: [xml], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1)) });
  await load("ten-sam.xlsx", await single(F.COLUMN.replace('plotVisOnly val="1"', 'plotVisOnly val="0"')));
  await report();
  await content(true);
  await tap("#rpChartPick label:nth-child(1)");
  await content(false);
  const whole = await page.textContent(".rp-sheet-chart");
  ok("wykres „pokaż ukryte” w całym Raporcie: wszystkie wiersze", /Sty.*Lut.*Mar.*Kwi/.test(whole), whole);
  await closeReport();
  await page.evaluate(() => { quickSearchEl.value = "Lut"; commitQuickSearch(); });
  await settle();
  await report();
  await page.waitForSelector(".rp-sheet-chart");
  const some = await page.textContent(".rp-sheet-chart");
  ok("wykres „pokaż ukryte” w przefiltrowanym Raporcie: tylko jego wiersze", some.includes("Lut") && !/Sty|Mar|Kwi/.test(some), some);
  await closeReport();
  await page.evaluate(() => resetFiltersBtn.click());
  await settle();
  const fileNo = await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); return swbFileId; });
  await page.setInputFiles("#fileInput", { name: "ten-sam.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: await single(F.COLUMN) });
  await page.waitForFunction((n) => swbFileId > n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), fileNo);
  await settled(page);
  await page.evaluate(() => sheetEditUi.setMode("edit"));
  await report();
  await content(true);
  ok("inny plik o tej samej nazwie: nic nie jest wybrane", (await shown()).join() === "0,0" && (await page.$$("#rpChartPick input")).length === 1, await shown());
  await tap("#rpChartPick label:nth-child(1)");
  ok("po zaznaczeniu wykres jest", (await shown()).join() === "1,1", await shown());
  await content(false);
  await closeReport();
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await tap("#chList > li:nth-child(1) .cf-trash");
  await settle();
  await add("col", "A1:C5", "Całkiem nowy");
  const spot = await page.evaluate(() => document.querySelector("#chList > li").dataset.chart);
  await report();
  await content(true);
  ok("nowy wykres po usuniętym (ta sama ścieżka): nie jest wybrany", spot === "xl/charts/chart1.xml" && (await shown()).join() === "0,0" && (await page.$$("#rpChartPick input")).length === 1, [spot, await shown()]);
  await content(false);
  await closeReport();

  errors.push(...await page.evaluate(() => window.__bledy));
  ok("bez błędów na stronie i czerwonych dymków", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });

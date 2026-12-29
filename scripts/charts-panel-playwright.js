// charts-panel-playwright.js — panel „Wykresy”: podgląd, dodawanie, odświeżanie, zapis, usuwanie, Cofnij.
//   node scripts/charts-panel-playwright.js     ENGINE=webkit …     MOBILE=1 (390×844)     TABLET=1 (820×1180)     SHOTS=folder (zrzuty)     SAVE=folder (pliki dla Excela)
// Co nie może się stać: znika albo zmienia się cudzy wykres; arkusz dostaje drugi <drawing>; wykres pokazuje stare liczby po zmianie komórki
// albo formuły; Cofnij gubi wcześniejszy wpis; dane wykresu idą z innych komórek niż zaznaczone (filtr, sortowanie, scalone, drugi arkusz);
// po sortowaniu na wykres trafiają wiersze spomiędzy zaznaczonych; ułamek „1,234” czyta się jako „1 234”; daty w pliku 1904 są o 4 lata za wczesne;
// zapis torem WASM i JSZip daje co innego; etykiety wychodzą poza ekran telefonu; CSV kończy się błędem; plik bez wykresów się zmienia.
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
const LABEL = `panel wykresów (${ENGINE}${MOBILE ? ", 390 px" : TABLET ? ", 820 px" : ""})`;
const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const fails = [];
const ok = (name, good, got) => { console.log(`${good ? "ok" : "✗ "} ${name}${good ? "" : ` | jest: ${String(JSON.stringify(got)).slice(0, 900)}`}`); if (!good) fails.push(name); };
setTimeout(() => { console.error(`✗ ${LABEL}: przekroczony czas`); process.exit(1); }, 230000).unref();

// Nagłówek w wierszu 3. Kwota: pusta, tekst, ujemna; Netto: formuły, jedna z #DZIEL/0!; A8:A9 scalone.
const txt = (ref, s) => `<c r="${ref}" t="inlineStr"><is><t>${s}</t></is></c>`;
const NAMES = ["Warszawa Śródmieście Północne", "Kraków Podgórze Duchackie", "Wrocław Krzyki Partynice", "Gdańsk Wrzeszcz Górny", "Poznań Stare Miasto Zachód", "Łódź Bałuty Radogoszcz", "Szczecin Pogodno"];
const SALE = [100.5, null, "brak", -40, 80, 60, 20];
const cells = NAMES.map((n, i) => {
  const r = i + 4, v = SALE[i];
  return `<row r="${r}">${i === 5 ? "" : txt(`A${r}`, n)}${v == null ? "" : typeof v === "string" ? txt(`B${r}`, v) : `<c r="B${r}"><v>${v}</v></c>`}<c r="C${r}"><v>${(i + 1) * 10}</v></c>${i === 6 ? `<c r="D${r}" t="e"><f>1/0</f><v>#DIV/0!</v></c>` : `<c r="D${r}"><f>C${r}*2</f><v>${(i + 1) * 20}</v></c>`}</row>`;
}).join("");
const data = `<sheetData><row r="1">${txt("A1", "Raport")}</row><row r="3">${["Oddział", "Kwota", "Koszt", "Podwójny"].map((h, i) => txt(`${"ABCD"[i]}3`, h)).join("")}</row>${cells}</sheetData>`;
const second = `<sheetData><row r="1">${txt("A1", "Kod")}${txt("B1", "Ile")}</row>${[2, 3, 4, 5].map((r) => `<row r="${r}">${txt(`A${r}`, `k${r}`)}<c r="B${r}"><v>${r}</v></c></row>`).join("")}</sheetData>`;

(async () => {
  const buffer = await O.book([{ name: "Kwoty", tail: '<mergeCells count="1"><mergeCell ref="A8:A9"/></mergeCells>', data }, { name: "Drugi", tail: "", data: second }]);
  const fixtures = await F.books();
  const browser = await pw[ENGINE].launch();
  const errors = [];
  async function open({ noWasm = false } = {}) {
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: MOBILE ? { width: 390, height: 844 } : TABLET ? { width: 820, height: 1180 } : { width: 1280, height: 860 }, ...(TOUCH ? { hasTouch: true, isMobile: true } : {}) });
    if (noWasm) await context.route("**/sheet-core.wasm*", (r) => r.abort());
    const page = await context.newPage();
    page.setDefaultTimeout(15000);
    page.on("pageerror", (e) => errors.push(e.message));
    await autoAnswerAppDialogs(page);
    await page.addInitScript(() => localStorage.setItem("introPlayed", "true"));
    await page.goto(APP_URL);
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); return ensureXlsxLibs(false); });
    return page;
  }
  let page = await open();
  const load = async (name, buf, mimeType = XLSX_TYPE) => {
    await page.evaluate(() => { setSidebarOpen(false); setDirtyState(false); });
    await page.setInputFiles("#fileInput", { name, mimeType, buffer: buf });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector('#dataTable tbody tr[data-row-key^="wide:"]'), name);
    await settled(page);
    await page.evaluate(() => sheetEditUi.setMode("edit"));
    await settled(page);
  };
  // ── pomocnicze ──
  const frames = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 30)))));
  const settle = async () => { await page.waitForFunction(() => document.body.getAttribute("aria-busy") !== "true" && !swbSheetOpsUi.isBusy()); await settled(page); await frames(); };
  const save = async () => Buffer.from(await page.evaluate(async () => { const out = await buildOutputBytes("xlsx"); return [...new Uint8Array(out.bytes || out)]; }));
  const partsOf = async (buf) => { const zip = await JSZip.loadAsync(buf); const out = {}; for (const p of Object.keys(zip.files)) if (!zip.files[p].dir) out[p] = await zip.file(p).async("string"); return out; };
  const parts = async () => partsOf(await save());
  const chartsIn = (p) => Object.keys(p).filter((k) => /^xl\/charts\/chart\d+\.xml$/.test(k)).length;
  const pick = async (r1, c1, r2 = r1, c2 = c1) => {
    await page.evaluate(([a, b, c, d]) => {
      setSelectionKind("cell", { repaint: false });
      const key = (r) => getRowSelectionKey(swbSelView().rows.find((x) => x.rowIndex0 === r - 1));
      setFocusedCell(key(a), b, { scroll: false });
      if (a !== c || b !== d) setSelectedCell(key(c), d, { scroll: false });
    }, [r1, c1, r2, c2]);
    await frames();
  };
  const tap = async (sel) => { const l = page.locator(sel).first(); await (TOUCH ? l.tap() : l.click()); await frames(); };
  const openPanel = async () => {
    if (!(await page.evaluate(() => isSidebarOpen() && document.getElementById("panel-charts").classList.contains("rb-pane-on")))) {
      if (MOBILE) { if (!(await page.isVisible("#phSheet"))) await page.tap("#phTabBtn"); await page.tap('#phSheet .rb-tab[data-rtab="ins"]'); }
      else await page.click("#rbTab-ins");
      const b = page.locator('#rbCmds [data-rb-panel="panel-charts"]').first();
      await b.scrollIntoViewIfNeeded();
      await (TOUCH ? b.tap() : b.click());
    }
    await page.waitForFunction(() => document.querySelector("#chForm, #chNew, #chNoFile"));
    await page.waitForTimeout(400); // wysunięcie panelu
  };
  const newForm = async () => { if (await page.$("#chNew")) await tap("#chNew"); await page.waitForSelector("#chForm"); };
  const type = (value) => tap(`#chForm .cf-pill:has(input[name="chType"][value="${value}"])`);
  const range = async (value) => { await page.fill("#chRange", value); await frames(); };
  const add = async () => { await tap("#chAdd"); await page.waitForTimeout(50); await settle(); await page.waitForSelector("#chList .ch-card"); await frames(); };
  const why = () => page.textContent("#chWhy");
  const cards = () => page.$$eval("#chList > li", (l) => l.map((x) => `${x.querySelector(".cf-name").textContent} | ${x.querySelector(".cf-range").textContent}`));
  const svg = (n) => page.evaluate((i) => document.querySelectorAll("#chList > li")[i - 1]?.querySelector(".ch-plot svg")?.outerHTML || "", n);
  const readAt = (n, i) => page.evaluate(([n, i]) => { const p = document.querySelectorAll("#chList .ch-plot")[n - 1]; p.focus({ preventScroll: true }); p.dataset.at = String(i - 1); p.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true })); return p.nextElementSibling.textContent; }, [n, i]);
  const undo = async () => { await page.evaluate(() => undoLast()); await settle(); };
  const redo = async () => { await page.evaluate(() => redoLast()); await settle(); };
  const shot = async (name) => { if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/${MOBILE ? "telefon" : TABLET ? "ipad" : "komputer"}-${name}.png` }); };

  // ── 1. plik bez wykresów: samo oglądanie panelu nic nie zmienia ──
  await load("kwoty.xlsx", buffer);
  const start = await parts();
  await pick(4, 0, 10, 1);
  await openPanel();
  ok("pusty arkusz: od razu formularz z zakresem z zaznaczenia", (await page.inputValue("#chRange")) === "A4:B10" && !(await page.$("#chNew")), await page.inputValue("#chRange"));
  ok("widać, co będzie na wykresie", (await why()) === "Dane na wykresie: Kwota.", await why());
  ok("jedna seria: legenda domyślnie wyłączona", !(await page.isChecked("#chLegend")), null);
  ok("podgląd się rysuje", (await page.$$("#chForm .ch-plot svg path")).length > 0, null);
  await shot("formularz");
  if (!TOUCH) {
    const at = await page.evaluate(() => [document.querySelector(".sidebar").getBoundingClientRect().right, document.querySelector(".main").getBoundingClientRect().left]);
    ok("komputer: panel obok tabeli, nie na niej", at[0] <= at[1] + 1, at);
    await page.click('#dataTable tr[data-row-key="wide:3"] td[data-col-index="2"]');
    await page.click('#dataTable tr[data-row-key="wide:8"] td[data-col-index="3"]', { modifiers: ["Shift"] });
    await frames();
    ok("zaznaczenie myszką w tabeli zmienia zakres, panel zostaje", (await page.inputValue("#chRange")) === "C4:D9" && (await page.evaluate(() => isSidebarOpen())), await page.inputValue("#chRange"));
    await pick(4, 0, 10, 1);
  }
  ok("otwarcie panelu nie zmienia pliku", JSON.stringify(await parts()) === JSON.stringify(start), null);

  // ── 2. zakres: zaznaczenie, ręczna poprawka, bzdura ──
  await range("ala ma kota");
  ok("zły zakres: zdanie i wyłączony przycisk", (await why()).startsWith("Nie rozumiem") && (await page.isDisabled("#chAdd")), await why());
  await range("a4:a6");
  ok("same teksty: zdanie", (await why()).includes("nie ma liczb"), await why());
  await range("a3:d10");
  ok("ręczny zakres z nagłówkiem: trzy serie, legenda sama się włącza", (await why()) === "Serie na wykresie (3): Kwota, Koszt, Podwójny." && (await page.isChecked("#chLegend")), await why());
  await tap("#chFollow");
  ok("„Użyj zaznaczenia” wraca do zaznaczenia", (await page.inputValue("#chRange")) === "A4:B10", await page.inputValue("#chRange"));

  // ── 3. sześć typów z danymi brzegowymi, po wcześniejszym wpisie ──
  await page.evaluate(() => updateSheetCell(0, 0, { value: "Wpis wcześniejszy", type: "string" }));
  const made = [["col", "Kolumnowy"], ["bar", "Słupkowy"], ["stacked", "Skumulowany kolumnowy"], ["line", "Liniowy"], ["pie", "Kołowy"], ["scatter", "Punktowy"]];
  for (const [i, [value, label]] of made.entries()) {
    await newForm();
    await type(value);
    await range(value === "scatter" ? "B3:C10" : value === "pie" ? "A3:B10" : "A3:D10");
    await page.fill("#chTitle", i % 2 ? "" : `Wykres <${value}> & „ł”`);
    await frames();
    await shot(`nowy-${value}`);
    await add();
    const list = await cards();
    ok(`${label}: jest na liście i narysowany`, list.length === i + 1 && list[i].includes(`${label} ·`) && list[i].includes(i % 2 ? "Wykres" : `<${value}>`) && /<(path|circle)/.test(await svg(i + 1)) && !/NaN|Infinity/.test(await svg(i + 1)), list);
  }
  ok("po dodaniu panel zostaje i widać nowy wykres", await page.evaluate(() => { const b = document.querySelector("#chList > li:last-child").getBoundingClientRect(); return isSidebarOpen() && b.top < innerHeight && b.bottom > 0; }), null);
  await shot("lista");
  const all = await parts();
  ok("plik: jeden <drawing>, sześć wykresów, wpis dalej jest", (all["xl/worksheets/sheet1.xml"].match(/<drawing\b/g) || []).length === 1 && chartsIn(all) === 6 && all["xl/worksheets/sheet1.xml"].includes("Wpis wcześniejszy"), [chartsIn(all)]);
  ok("plik: wykresy nie leżą na danych ani na sobie", await (async () => { const at = [...all["xl/drawings/drawing1.xml"].matchAll(/<xdr:from><xdr:col>(\d+)<[\s\S]*?<xdr:row>(\d+)<[\s\S]*?<xdr:to>[\s\S]*?<xdr:row>(\d+)</g)].map((m) => m.slice(1).map(Number)); return at.length === 6 && at.every((a, i) => a[0] >= 4 && (!i || a[1] > at[i - 1][2])); })(), all["xl/drawings/drawing1.xml"].slice(0, 700));
  ok("odczyt: pełna nazwa i wartości z komórek", (await readAt(1, 0)) === "Warszawa Śródmieście PółnocneKwota: 100,5Koszt: 10Podwójny: 20", await readAt(1, 0));
  ok("odczyt: pusta komórka i #DZIEL/0!", (await readAt(1, 1)).includes("Kwota: –") && (await readAt(1, 6)).includes("#DZIEL/0!"), [await readAt(1, 1), await readAt(1, 6)]);

  // ── 4. na żywo: komórka i formuła ──
  const before = [await svg(1), await svg(2), await svg(4), await svg(5), await svg(6)];
  await page.evaluate(() => updateSheetCell(3, 2, { value: 500, type: "number" })); // C4 → D4 = C4*2
  await page.waitForFunction(() => workbook.Sheets.Kwoty.D4.v === 1000);
  await frames();
  const read = await readAt(1, 0);
  ok("zmiana komórki i wynik formuły od razu na wykresie", read.includes("Koszt: 500") && read.includes("Podwójny: 1000"), read);
  ok("przerysowane wykresy z tą komórką", (await svg(1)) !== before[0] && (await svg(2)) !== before[1] && (await svg(4)) !== before[2] && (await svg(6)) !== before[4], null);
  ok("wykres bez tej komórki taki sam", (await svg(5)) === before[3], null);

  // ułamek z trzema cyframi po wpisaniu w aplikacji: dalej ułamek, nie tysiące
  for (const [v, want] of [[1.234, "1,234"], [0.001, "0,001"], [3.14159, "3,14159"]]) {
    await page.evaluate((x) => updateSheetCell(3, 2, { value: x, type: "number" }), v);
    await frames();
    const said = await readAt(1, 0);
    ok(`wpisane ${want}: tak samo na wykresie`, said.includes(`Koszt: ${want}Podwójny`), said);
  }
  await page.evaluate(() => updateSheetCell(3, 2, { value: 500, type: "number" }));
  await page.waitForFunction(() => workbook.Sheets.Kwoty.D4.v === 1000);
  await frames();

  // ── 5. zapis i ponowne otwarcie obiema ścieżkami ──
  const saved = await save();
  const savedParts = await partsOf(saved);
  const keep = (name, buf) => { if (process.env.SAVE) require("fs").writeFileSync(`${process.env.SAVE}/${name}.xlsx`, buf); }; // do scripts/excel-real-check.py
  keep("wykresy-szesc", saved);
  const texts = async (n) => { const out = []; for (let i = 1; i <= n; i++) out.push(await svg(i)); return out; };
  const drawn = await texts(6), listed = await cards();
  ok("zwykły zapis nie rusza części wykresów", Object.keys(all).filter((k) => /charts|drawings/.test(k)).every((k) => all[k] === savedParts[k]), null);
  await load("zapisany.xlsx", saved);
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  ok("po ponownym otwarciu te same wykresy", JSON.stringify(await cards()) === JSON.stringify(listed) && JSON.stringify(await texts(6)) === JSON.stringify(drawn), await cards());

  // ── 6. usunięcie, Cofnij i Ponów ──
  await page.evaluate(() => updateSheetCell(0, 0, { value: "Wpis drugi", type: "string" }));
  const six = await parts();
  await tap("#chList > li:nth-child(2) .cf-trash");
  await page.waitForTimeout(50);
  await settle();
  const five = await parts();
  ok("usunięty jeden, reszta co do bajta, panel dalej otwarty", (await cards()).length === 5 && chartsIn(five) === 5 && Object.keys(five).filter((k) => /charts\/chart/.test(k)).every((k) => five[k] === six[k]) && (await page.evaluate(() => isSidebarOpen())), await cards());
  await undo();
  ok("Cofnij: wykres wraca, wpis zostaje", JSON.stringify(await cards()) === JSON.stringify(listed) && JSON.stringify(await parts()) === JSON.stringify(six), await cards());
  await redo();
  ok("Ponów: znów pięć", (await cards()).length === 5 && chartsIn(await parts()) === 5, await cards());
  await undo(); await undo();
  ok("Cofnij sięga wpisu sprzed usunięcia", !(await parts())["xl/worksheets/sheet1.xml"].includes("Wpis drugi"), null);

  // ── 7. filtr i sortowanie widoku ──
  await page.evaluate(() => { quickSearchEl.value = "Krzyki"; commitQuickSearch(); });
  await settle();
  ok("filtr: tylko widoczne wiersze i informacja", (await readAt(1, 0)).startsWith("Wrocław") && (await page.textContent("#chNote")).includes("Filtr"), [await readAt(1, 0), await page.textContent("#chNote")]);
  await page.evaluate(() => resetFiltersBtn.click());
  await settle();
  ok("bez filtra wszystkie wiersze wracają", (await readAt(1, 0)).startsWith("Warszawa") && !(await page.isVisible("#chNote")), await readAt(1, 0));
  await page.evaluate(() => { setPrimarySort("Koszt", "desc"); applyCurrentSort(); });
  await settle();
  ok("sortowanie: kolejność z pliku i informacja", (await readAt(1, 1)).startsWith("Kraków") && (await page.textContent("#chNote")).includes("Sortowanie"), await page.textContent("#chNote"));
  // trzy sąsiednie wiersze posortowanego widoku (pod tekstem „brak”) nie stoją w pliku obok siebie
  await page.evaluate(() => { setPrimarySort("Kwota", "desc"); applyCurrentSort(); });
  await settle();
  const topRows = await page.evaluate(() => swbSelView().rows.filter((r) => r.rowIndex0 >= 3).slice(1, 4).map((r) => r.rowIndex0 + 1));
  await pick(topRows[0], 0, topRows[2], 1);
  await newForm();
  await frames();
  ok("po sortowaniu: w zakresie same zaznaczone wiersze", topRows.join() === "4,8,9" && (await page.inputValue("#chRange")) === "A4:B4,A8:B9", [topRows, await page.inputValue("#chRange")]);
  await shot("po-sortowaniu");
  await add();
  const picked = await page.evaluate(() => { const p = document.querySelector("#chList > li:last-child .ch-plot"); const out = []; for (let i = 0; i < 5; i++) { p.dataset.at = String(i - 1); p.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true })); out.push(p.nextElementSibling.textContent); } return out; });
  ok("po sortowaniu: na wykresie dokładnie trzy punkty", picked[0].includes("100,5") && picked[1].includes("80") && picked[2].includes("60") && picked[3] === picked[0], picked);
  const pieces = await parts();
  ok("po sortowaniu: w pliku zakres z kawałków", Object.values(pieces).some((x) => x.includes("<c:val><c:numRef><c:f>(Kwoty!$B$4,Kwoty!$B$8:$B$9)</c:f>")), null);
  keep("wykresy-kawalki", await save());
  await undo();
  await page.evaluate(() => swbResetSort());
  await settle();

  // ── 8. telefon i motyw: nic nie wystaje, cele, ciemne kolory, pełny ekran ──
  const outside = () => page.evaluate(() => [...document.querySelectorAll("#chartsBody .ch-plot, .ch-dialog .ch-plot")].flatMap((p) => { const b = p.getBoundingClientRect(); return [...p.querySelectorAll("svg text")].filter((x) => { const r = x.getBoundingClientRect(); return r.left < b.left - 2 || r.right > b.right + 2 || r.bottom > b.bottom + 2 || r.top < b.top - 2; }).map((x) => x.textContent); }));
  ok("żadna etykieta nie wychodzi poza wykres", !(await outside()).length, await outside());
  await newForm();
  const small = await page.$$eval("#chartsBody :is(.cf-pill span, .cf-act, .btn, .ch-check, input[type=text])", (l) => l.map((e) => { const b = e.getBoundingClientRect(); return [e.id || e.className, Math.round(b.width), Math.round(b.height)]; }).filter((b) => b[2] && b[2] < (matchMedia("(pointer: coarse)").matches ? 44 : 36)));
  ok("cele dotykowe wystarczająco duże", !small.length, small);
  ok("panel nie przewija się w bok", await page.evaluate(() => { const b = document.getElementById("chartsBody"); return b.scrollWidth <= b.clientWidth; }), null);
  await tap("#chCancel");
  ok("Anuluj: zwinięty formularz, panel otwarty", (await page.$("#chNew")) && !(await page.$("#chForm")) && (await page.evaluate(() => isSidebarOpen())), null);
  const light = await svg(1);
  await page.evaluate(() => { document.documentElement.setAttribute("data-theme", "dark"); });
  await frames();
  ok("ciemny motyw przerysowuje wykres", (await svg(1)) !== light, null);
  await shot("ciemny");
  await page.evaluate(() => { window.__appDialogMode = "off"; });
  await tap("#chList > li:nth-child(1) .cf-full");
  await page.waitForSelector(".ch-dialog .ch-plot svg");
  await frames();
  const big = await page.evaluate(() => { const box = document.querySelector(".ch-dialog .app-dialog-body"), b = document.querySelector(".ch-dialog .app-dialog-box").getBoundingClientRect(), s = document.querySelector(".ch-dialog .ch-plot svg").getBoundingClientRect(); return { fits: box.scrollHeight <= box.clientHeight + 1 && b.left >= 0 && b.right <= innerWidth + 1 && b.bottom <= innerHeight + 1, share: s.height / innerHeight, wide: s.width }; });
  ok("pełny ekran mieści się i jest duży", big.fits && big.share > 0.5 && big.wide > (MOBILE ? 300 : 640) && !(await outside()).length, [big, await outside()]);
  await shot("pelny-ekran");
  const plotBox = await page.locator(".ch-dialog .ch-plot").boundingBox();
  const [px, py] = [plotBox.x + plotBox.width / 2, plotBox.y + plotBox.height / 3];
  await (TOUCH ? page.touchscreen.tap(px, py) : page.mouse.move(px, py));
  ok("palec albo myszka czyta wartość", (await page.textContent(".ch-dialog .ch-read")).includes("Kwota:"), await page.textContent(".ch-dialog .ch-read"));
  await tap(".ch-dialog .modal-close");
  await page.waitForSelector(".ch-dialog", { state: "detached" });
  if (!TOUCH) {
    const at = () => page.evaluate(() => { const a = document.activeElement; return [!!a.closest(".ch-dialog"), a.className]; });
    await page.focus("#chList > li:nth-child(1) .cf-full");
    await page.keyboard.press("Enter");
    await page.waitForSelector(".ch-dialog .ch-plot svg");
    await frames();
    const first = await at();
    await page.keyboard.press("Enter");
    await page.waitForSelector(".ch-dialog", { state: "detached", timeout: 3000 }).catch(() => {});
    const left = await page.$(".ch-dialog");
    if (left) await page.keyboard.press("Escape");
    ok("pełny ekran z klawiatury: fokus na krzyżyku, Enter zamyka i fokus wraca na przycisk", first[0] && first[1] === "modal-close" && !left && /cf-full/.test((await at())[1]), [first, !!left, await at()]);
  }
  await page.evaluate(() => { window.__appDialogMode = "accept"; });
  ok("po pełnym ekranie wracam do panelu wykresów", await page.evaluate(() => isSidebarOpen()), null);
  await page.evaluate(() => { document.documentElement.removeAttribute("data-theme"); });

  // ── 9. drugi arkusz ──
  await page.evaluate(() => { setSidebarOpen(false); sheetSelect.value = "Drugi"; loadBtn.click(); });
  await page.waitForFunction(() => currentSheetName === "Drugi" && currentHeaders.includes("Kod"));
  await settle();
  const other = await parts();
  await openPanel();
  await page.waitForSelector("#chForm");
  ok("drugi arkusz: własna, pusta lista i cała tabela jako dane", !(await cards()).length && (await page.inputValue("#chRange")) === "A2:B5", await page.inputValue("#chRange"));
  await range("Kwoty!A3:B10");
  ok("zakres z innego arkusza działa", (await why()).includes("Kwota"), await why());
  await tap("#chFollow");
  await add();
  const two = await parts();
  ok("wykres trafia do drugiego arkusza, pierwszy bez zmian", two["xl/worksheets/sheet1.xml"] === other["xl/worksheets/sheet1.xml"] && two["xl/drawings/drawing1.xml"] === other["xl/drawings/drawing1.xml"] && two["xl/worksheets/sheet2.xml"].includes("<drawing") && chartsIn(two) === 7, Object.keys(two));

  // ── 10. szkic ──
  const id = await page.evaluate(async () => { await swbDrafts.saveImmediately(); await swbDrafts._flush(); return swbDrafts._id(); });
  await page.evaluate((x) => swbDrafts.restore(x), id);
  await settle();
  ok("szkic ma wszystkie wykresy", chartsIn(await parts()) === 7, null);

  // ── 11. złożone wykresy z Excela: opis, bajty, dodanie obok ──
  await load("zlozone.xlsx", fixtures["złożone wykresy"]);
  const complex = await partsOf(fixtures["złożone wykresy"]);
  await openPanel();
  await page.waitForSelector("#chList .ch-other");
  const named = await cards();
  ok("złożone: nazwa rodzaju i „zachowany w pliku bez zmian”, bez usuwania", (await cards()).length === 5 && (await cards()).every((x) => x.includes("zachowany w pliku bez zmian")) && ["3D", "kombinowany", "przestawny", "Warstwowy", "Nowy rodzaj"].every((w) => named.some((x) => x.includes(w))) && !(await page.$("#chList .cf-trash")), await cards());
  await shot("zlozone");
  await newForm();
  await add();
  await page.evaluate(() => updateSheetCell(1, 1, { value: 77, type: "number" }));
  const mixed = await parts();
  ok("złożone po dodaniu obok i zapisie bajt w bajt", Object.keys(complex).filter((k) => /charts\//.test(k)).every((k) => mixed[k] === complex[k]) && chartsIn(mixed) === chartsIn(complex) + 1, Object.keys(mixed));
  await load("gotowy.xlsx", fixtures["wykres, obrazek, notatka i tabela"]);
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await newForm();
  await add();
  const richFile = await save(), rich = await partsOf(richFile);
  keep("wykresy-obok-obrazka", richFile);
  const sheetXml = rich["xl/worksheets/sheet1.xml"];
  ok("obok obrazka, notatki i tabeli: jeden <drawing> przed <legacyDrawing> i <tableParts>", (sheetXml.match(/<drawing\b/g) || []).length === 1 && sheetXml.indexOf("<drawing") < sheetXml.indexOf("<legacyDrawing") && sheetXml.indexOf("<legacyDrawing") < sheetXml.indexOf("<tableParts") && (await cards()).length === 2, sheetXml.slice(-500));

  // ── 12. ten sam plik bez WASM (zapis torem JSZip) ──
  const wasmPage = page;
  page = await open({ noWasm: true });
  await load("zapisany.xlsx", saved);
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  ok("czytnik zapasowy: te same wykresy", JSON.stringify(await cards()) === JSON.stringify(listed), await cards());
  await page.evaluate(() => updateSheetCell(3, 2, { value: 7, type: "number" }));
  const js = await parts();
  ok("zapis JSZip: wykresy co do bajta jak w zapisie WASM", Object.keys(savedParts).filter((k) => /charts|drawings/.test(k)).every((k) => js[k] === savedParts[k]) && /<c r="C4"[^>]*><v>7<\/v>/.test(js["xl/worksheets/sheet1.xml"]), Object.keys(js));
  await newForm();
  await type("line");
  await add();
  const js7 = await partsOf(await save());
  ok("zapis JSZip: nowy wykres dopisany", chartsIn(js7) === 7 && (js7["xl/worksheets/sheet1.xml"].match(/<drawing\b/g) || []).length === 1, chartsIn(js7));
  page = wasmPage;

  // ── 13. CSV i .ods ──
  await load("lista.csv", Buffer.from("Kto;Ile\nAnna;3\nOla;5\n"), "text/csv");
  await openPanel();
  ok("CSV: jasne zdanie zamiast formularza", (await page.textContent("#chNoFile")).includes(".xlsx") && !(await page.$("#chForm")), null);
  const ods = await page.evaluate(() => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Kto", "Ile"], ["Anna", 3], ["Ola", 5]]), "A"); return [...new Uint8Array(XLSX.write(wb, { bookType: "ods", type: "array" }))]; });
  await load("lista.ods", Buffer.from(ods), "application/octet-stream");
  await openPanel();
  ok(".ods: jasne zdanie zamiast formularza", (await page.$("#chNoFile")) && !(await page.$("#chForm")), null);

  // ── 14. za dużo kawałków dla Excela: jasny komunikat ──
  const long = `<sheetData><row r="1">${txt("A1", "Kto")}${txt("B1", "Ile")}</row>${Array.from({ length: 2400 }, (_, i) => `<row r="${i + 2}">${txt(`A${i + 2}`, `w${i}`)}<c r="B${i + 2}"><v>${i % 2 ? 1 : 1000 - i / 10}</v></c></row>`).join("")}</sheetData>`;
  await load("dlugi.xlsx", await O.book([{ name: "Lista", tail: "", data: long }]));
  await page.evaluate(() => { setPrimarySort("Ile", "desc"); applyCurrentSort(); });
  await settle();
  const far = await page.evaluate(() => { const rows = swbSelView().rows.filter((r) => r.rowIndex0 >= 1); setSelectionKind("cell", { repaint: false }); setFocusedCell(getRowSelectionKey(rows[0]), 0, { scroll: false }); setSelectedCell(getRowSelectionKey(rows[1199]), 1, { scroll: false }); return rows.length; });
  await openPanel();
  await frames();
  ok("1200 kawałków: komunikat, które wiersze obejmie wykres", far === 2400 && (await why()).includes("wszystkie wiersze od 2 do 2400"), [far, await why()]);

  // ── 15. pisanie tytułu nie liczy danych od nowa ──
  const counted = await page.evaluate(async () => {
    const real = swbChartsDraw.suggest, field = document.getElementById("chTitle");
    let n = 0;
    swbChartsDraw.suggest = (...a) => { n++; return real(...a); };
    for (const text of ["S", "Sp", "Spr"]) { field.value = text; field.dispatchEvent(new Event("input", { bubbles: true })); await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); }
    const typed = n;
    document.querySelector('#chForm input[name="chType"][value="line"]').click();
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    swbChartsDraw.suggest = real;
    return [typed, n];
  });
  ok("pisanie tytułu nie przelicza danych, zmiana rodzaju tak", counted[0] === 0 && counted[1] > 0, counted);

  // ── 16. plik z datami od 1904 i tytuł z komórki ──
  const linked = F.COLUMN.replace('<c:autoTitleDeleted val="1"/>', '<c:title><c:tx><c:strRef><c:f>Dane!$A$2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sty</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title><c:autoTitleDeleted val="0"/>');
  await load("tytul.xlsx", await F.book({ tail: '<drawing r:id="rId1"/>', charts: [linked], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1)) }));
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await frames();
  const heads = () => page.evaluate(() => { const li = document.querySelector("#chList > li"); return [li.querySelector(".cf-name").textContent, li.querySelector(".ch-plot").getAttribute("aria-label").split(".")[0], ...[...li.querySelectorAll(".cf-act")].map((b) => b.getAttribute("aria-label").split(": ")[1])]; });
  const was = await heads();
  await page.evaluate(() => updateSheetCell(1, 0, { value: "Nowy tytuł", type: "string" }));
  await frames();
  ok("tytuł z komórki: nagłówek i podpisy zmieniają się razem z nią", was.every((x) => x === "Sty") && (await heads()).length === 4 && (await heads()).every((x) => x === "Nowy tytuł"), [was, await heads()]);
  const dates = await JSZip.loadAsync(await O.book([{ name: "Daty", tail: "", data: `<sheetData><row r="1">${txt("A1", "Kiedy")}${txt("B1", "Ile")}</row>${[0, 40, 80, 120, 160].map((d, i) => `<row r="${i + 2}"><c r="A${i + 2}" s="1"><v>${46023 - 1462 + d}</v></c><c r="B${i + 2}"><v>${i + 3}</v></c></row>`).join("")}</sheetData>` }]));
  dates.file("xl/workbook.xml", (await dates.file("xl/workbook.xml").async("string")).replace(/<workbookPr[^>]*\/>/, "").replace("<sheets>", '<workbookPr date1904="1"/><sheets>'));
  dates.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="d\\ mmmm\\ yyyy"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="170" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`);
  await load("daty1904.xlsx", await dates.generateAsync({ type: "nodebuffer" }));
  await openPanel();
  await type("scatter");
  await range("A1:B6");
  await add();
  const axis = await page.$$eval("#chList svg text", (l) => l.map((x) => x.textContent));
  ok("plik 1904: oś ma te same daty co komórki, w krótkim zapisie", axis.filter((x) => /^\d+\.\d\d\.202[56]$/.test(x)).length >= 2 && !axis.some((x) => /tys\.|202[12]/.test(x)), axis);
  const cell = (await page.textContent('#dataTable tr[data-row-key="wide:1"] td[data-col-index="0"]')).trim();
  ok("plik 1904: odczyt punktu to data z komórki", /^1 stycz\S+ 2026$/.test(cell) && (await readAt(1, 0)).startsWith(cell), [cell, await readAt(1, 0)]);

  // ── 17. nazwa arkusza innymi literami i nazwy zakresów: globalna przed lokalną (Excel woli lokalną) ──
  const mixedCase = F.COLUMN.replace(/<c:f>[^<]*<\/c:f>/g, (f) => f.replace("Dane!", "dANE!"));
  const local = mixedCase.replace(/(<c:val>.*?<c:f>)[^<]*/, "$1dane!Metric");
  const cased = await JSZip.loadAsync(await F.book({ tail: '<drawing r:id="rId1"/>', charts: [mixedCase, local], draw: F.drawing("xdr:", F.frame("xdr:", 2, "rId1", 1) + F.frame("xdr:", 3, "rId2", 20)) }));
  cased.file("xl/workbook.xml", (await cased.file("xl/workbook.xml").async("string")).replace("</sheets>", '</sheets><definedNames><definedName name="Metric">Drugi!$C$2:$C$5</definedName><definedName name="Metric" localSheetId="0">Dane!$B$2:$B$5</definedName></definedNames>'));
  await load("litery.xlsx", await cased.generateAsync({ type: "nodebuffer" }));
  await openPanel();
  await page.waitForSelector("#chList .ch-card");
  await page.evaluate(() => updateSheetCell(1, 1, { value: 4321, type: "number" }));
  await frames();
  ok("„dANE!” to arkusz „Dane”: wykres idzie za komórką", /4\s?321/.test(await readAt(1, 0)), await readAt(1, 0));
  ok("nazwa lokalna przed globalną, także gdy globalna stoi pierwsza", /4\s?321/.test(await readAt(2, 0)), await readAt(2, 0));

  // ── 18. inny panel boczny na wierzchu: wykresy nic nie liczą, po powrocie są aktualne ──
  const show = (id) => page.evaluate((x) => swbRail.show([x]), id);
  const drawsAfter = (value) => page.evaluate(async (v) => {
    const { resolve, suggest } = swbChartsDraw;
    let n = 0;
    swbChartsDraw.resolve = (...a) => { n++; return resolve(...a); };
    swbChartsDraw.suggest = (...a) => { n++; return suggest(...a); };
    updateSheetCell(1, 1, { value: v, type: "number" });
    await new Promise((r) => setTimeout(r, 200));
    Object.assign(swbChartsDraw, { resolve, suggest });
    return n;
  }, value);
  await newForm();
  const seenDraws = await drawsAfter(5000);
  await show("panel-sort-workbench");
  await page.waitForTimeout(400);
  const hiddenDraws = await drawsAfter(9876);
  await show("panel-charts");
  await page.waitForTimeout(400);
  ok("wykresy pod innym panelem nic nie liczą", seenDraws > 0 && hiddenDraws === 0, [seenDraws, hiddenDraws]);
  ok("po powrocie do wykresów widać nowe liczby", /9\s?876/.test(await readAt(1, 0)), await readAt(1, 0));

  // ── 19. nieczytelne wykresy: bez formularza ──
  await page.evaluate(() => { swbChartsFile._real = swbChartsFile.read; swbChartsFile.read = async () => { throw new Error("test"); }; });
  await load("kwoty2.xlsx", buffer);
  await show("panel-charts");
  await page.waitForSelector("#chReadFail");
  ok("nie udało się odczytać: samo zdanie, bez „Nowy wykres”", !(await page.$("#chForm")) && !(await page.$("#chNew")), null);
  await page.evaluate(() => { swbChartsFile.read = swbChartsFile._real; });

  ok("bez błędów na stronie", !errors.length, errors);
  await browser.close();
  if (fails.length) { console.error(`✗ ${LABEL}: ${fails.length} nie przeszło`); process.exit(1); }
  console.log(`✓ ${LABEL}`);
})().catch((e) => { console.error(`✗ ${LABEL}: ${e.stack}`); process.exit(1); });

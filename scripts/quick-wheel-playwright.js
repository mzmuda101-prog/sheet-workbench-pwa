// quick-wheel-playwright.js — szybkie koło poleceń (app/quick-wheel.js + quick-wheel-sheet.js).
//
// Środkowy przycisk: szybki klik zostawia koło otwarte (wybór kliknięciem po kącie, klik poza kołem zamyka),
// przeciągnięcie i puszczenie wybiera od razu, martwa strefa = nic. Przytrzymane Q (touchpad/iPad): wybór po
// puszczeniu, krótkie Q pisze jak zawsze (odtworzone), w polu edycji Q nie rusza. Esc, „ostatnio użyte”,
// wyszarzone polecenia bez pliku, klamra do okna (także telefon 390 px), ogranicz ruch, fokus po zamknięciu.
// Koło 2.0: układ 2 kotwice (góra Szukaj, dół Zapisz) + 4 miejsca zależne od miejsca (komórka, zakres, nagłówek kolumny,
// numer wiersza, domyślne) + 2 ostatnio użyte; wysuwanie wycinka pod kursorem, podpowiedź po 400 ms, ogranicz ruch.
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px (tylko klamra, API open i długie podpisy).
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const { hold, step } = require("./page-clock.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
let cur = null; // strona, na której trwa test: sleep() przesuwa JEJ zegar (page-clock.js)
const MOVING = ".qw, .qw-flash";
const sleep = (ms) => step(cur, ms, MOVING);

async function open(browser, { file = true, reduced = false } = {}) {
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport: MOBILE ? { width: 390, height: 844 } : { width: 1440, height: 900 },
    reducedMotion: reduced ? "reduce" : "no-preference",
  });
  await context.addInitScript(() => {
    if (!sessionStorage.getItem("__qw")) { sessionStorage.setItem("__qw", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true"); }
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  if (file) {
    await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
    await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); document.querySelectorAll(".toast").forEach((t) => t.remove()); });
  }
  await page.waitForTimeout(400);
  await hold(page);
  cur = page;
  return { context, page, errors };
}

const info = (page) => page.evaluate(() => {
  const root = document.querySelector(".qw");
  const items = [...document.querySelectorAll(".qw-item")];
  const disc = document.querySelector(".qw-disc");
  const r = disc?.getBoundingClientRect();
  return {
    state: root?.dataset.state || "none", ids: items.map((b) => b.dataset.id), active: document.querySelector(".qw-item[data-active]")?.dataset.id || "",
    center: document.querySelector(".qw-center-txt")?.textContent || "", off: items.filter((b) => b.getAttribute("aria-disabled") === "true").map((b) => b.dataset.id),
    rect: r ? { l: r.left, t: r.top, r: r.right, b: r.bottom, cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2 } : null, bodyOpen: document.body.classList.contains("qw-open"),
  };
});
const settle = async (page) => { await sleep(320); };
// Tabela przezroczysta dla myszy = pod kursorem nie ma komórki, więc koło ma układ domyślny (te same wycinki co dawniej);
// konteksty (komórka, nagłówek…) testuje osobna sekcja z tbl(page, true).
const tbl = (page, on) => page.evaluate((o) => { document.getElementById("dataTable").style.pointerEvents = o ? "" : "none"; }, on);
const CELL = '#dataTable tbody tr[data-row-key] td[data-col-index="1"]';
const clickCell = async (page) => { await tbl(page, true); await page.click(CELL); await tbl(page, false); };
const popupOpen = (page) => page.evaluate(() => !!quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden"));
const railKey = (page) => page.evaluate(() => (typeof swbRail !== "undefined" && swbRail.current() ? swbRail.current().key : ""));
const hist = (page) => page.evaluate(() => JSON.parse(localStorage.getItem("swb-quick-wheel-v1") || "[]"));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: (typeof detail === "string" ? detail : JSON.stringify(detail)) + (ok || !globalThis.__under ? "" : ` [pod kursorem: ${globalThis.__under}]`) });
  const mid = (page, type) => page.mouse[type]({ button: "middle" });

  // ── telefon: klamra do okna, API open(x, y), długie podpisy ──
  if (MOBILE) {
    const { context, page, errors } = await open(browser);
    await page.evaluate(() => {
      window.__long = SwbQuickWheel.createQuickWheel({
        anchors: [0, 1].map((i) => ({ id: "A" + i, label: "Extraordinarily-long-unbroken-label-" + i })),
        items: Array.from({ length: 4 }, (_, i) => ({ id: "L" + i, label: i % 2 ? "Podsumowanie miesięczne wszystkich oddziałów" : "Extraordinarily-long-unbroken-label-" + i, icon: "<circle cx='12' cy='12' r='8'/>" })),
        pool: [], storageKey: "qw-long-test", holdKey: null, middleButton: false,
      });
      window.__long.open(4, 4);
    });
    await sleep(350);
    const a = await info(page);
    check("telefon: koło w całości w oknie (róg 4,4)", a.rect && a.rect.l >= 0 && a.rect.t >= 0 && a.rect.r <= 390 && a.rect.b <= 844, a.rect);
    const fit = await page.evaluate(() => [...document.querySelectorAll(".qw-item")].map((b) => { const l = b.querySelector(".qw-lbl"); return { w: b.scrollWidth <= b.clientWidth + 1, h: l.getBoundingClientRect().height <= 30 /* 2 linie po ~12,6 px */ }; }));
    check("telefon: długie podpisy nie wychodzą poza wycinek", fit.every((f) => f.w && f.h), fit);
    await page.screenshot({ path: "/tmp/qw-shots/phone-long.png" }).catch(() => {});
    await page.keyboard.press("Escape");
    await settle(page);
    check("telefon: Esc zamyka", (await info(page)).state === "closed");
    check("telefon: bez błędów", errors.length === 0, errors);
    await context.close();
    await browser.close();
    return finish(results);
  }

  // ── bez pliku: polecenia wyszarzone ──
  {
    const { context, page } = await open(browser, { file: false });
    await page.evaluate(() => window.__w = true);
    await page.mouse.move(600, 400);
    await mid(page, "down"); await sleep(120); await mid(page, "up");
    await settle(page);
    const a = await info(page);
    check("bez pliku: koło się otwiera (klik zostawia je otwarte)", a.state === "open", a);
    check("bez pliku: polecenia zależne od pliku są wyszarzone", ["search", "filters", "report"].every((x) => a.off.includes(x)), a.off);
    await page.mouse.move(a.rect.cx, a.rect.cy - 100, { steps: 4 }); // góra = Szukaj, wyszarzone
    await sleep(300);
    const dis = await page.evaluate(() => ({ shown: [...document.querySelectorAll(".qw-hlwrap svg")].map((v) => v.style.opacity), active: !!document.querySelector(".qw-item[data-active]"), arc: getComputedStyle(document.querySelector(".qw-arc")).opacity }));
    check("wyszarzony wycinek się nie wysuwa: brak wskaźnika, brak łuku, brak podświetlenia", dis.shown.every((o) => o === "0") && !dis.active && dis.arc === "0", dis);
    await context.close();
  }

  // ── z plikiem ──
  const { context, page, errors } = await open(browser);
  await tbl(page, false);
  await page.evaluate(() => { window.__dp = null; window.addEventListener("mousedown", (e) => { if (e.button === 1) window.__dp = e.defaultPrevented; }); });

  // układ i środkowy klik
  await page.mouse.move(700, 450);
  await mid(page, "down"); await sleep(100);
  check("środkowy przycisk: mousedown ma preventDefault (bez autoprzewijania)", await page.evaluate(() => window.__dp), "");
  await mid(page, "up");
  await settle(page);
  let a = await info(page);
  check("szybki klik: koło zostaje otwarte", a.state === "open" && a.bodyOpen, a);
  check("układ domyślny: 8 wycinków (góra Szukaj, dół Zapisz, boki Filtry/Wpisywanie/Raport/Spisywanie, dolne skosy = ostatnie)", a.ids.join() === "search,filters,entry,sort,save,editTools,report,transcribe", a.ids);
  check("koło wycentrowane na punkcie kliknięcia", Math.abs(a.rect.cx - 700) < 2 && Math.abs(a.rect.cy - 450) < 2, a.rect);

  // wybór po kącie także daleko poza obręczą? w sticky tylko nad kołem — tu: nad kołem
  await page.mouse.move(700 + 90, 450 - 90, { steps: 4 }); // NE
  await sleep(120);
  a = await info(page);
  check("najazd: podświetla wycinek po kącie, nazwa w środku", a.active === "filters" && a.center === "Filtry", a);
  await page.mouse.move(700, 450 + 110, { steps: 4 }); // S
  await sleep(120);
  a = await info(page);
  check("najazd: S = Zapisz", a.active === "save", a);
  await page.mouse.move(700, 450 + 10, { steps: 3 });
  await sleep(100);
  a = await info(page);
  check("martwa strefa: nic nie jest podświetlone", a.active === "", a);
  await page.mouse.move(700, 450 + a.rect.b - a.rect.cy + 40, { steps: 3 }); // za obręczą w sticky
  await sleep(100);
  check("sticky: poza kołem nic nie jest podświetlone", (await info(page)).active === "", "");

  // klik wycinka: Filtry
  await page.mouse.click(700 + 90, 450 - 90);
  await settle(page);
  a = await info(page);
  check("klik wycinka wybiera polecenie (Filtry → panel filtrów) i zamyka koło", a.state === "closed" && (await railKey(page)) === "filters" && !a.bodyOpen, { s: a.state, rail: await railKey(page) });
  check("wybór trafia do historii (a stałe i tak nie dublują się w „ostatnich”)", (await hist(page)).includes("filters"), await hist(page));
  await page.evaluate(() => swbRail.close && swbRail.close());

  // przeciągnięcie: Szukaj (N)
  await page.mouse.move(700, 450);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(700, 450 - 120, { steps: 6 });
  await sleep(100);
  check("przeciągnięcie: koło widoczne i podświetla Szukaj", (await info(page)).active === "search", await info(page));
  await mid(page, "up");
  await settle(page);
  check("puszczenie po przeciągnięciu wybiera od razu (Szukaj → okno szukania)", (await popupOpen(page)) && (await info(page)).state === "closed", { popup: await popupOpen(page) });
  await page.keyboard.press("Escape");
  await sleep(200);

  // daleko poza obręczą — marking menu
  await page.mouse.move(700, 450);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(700 + 420, 450, { steps: 8 }); // E, 420 px od środka (R = 150)
  await sleep(100);
  const far = await info(page);
  await mid(page, "up");
  await settle(page);
  check("przeciągnięcie daleko poza obręcz: nadal wybiera po kącie (E = Wpisywanie)", far.active === "entry", far);
  // zamknij Wpisywanie, jeśli się otworzyło
  await page.keyboard.press("Escape"); await sleep(250);
  await page.evaluate(() => { const o = document.getElementById("entryOverlay"); if (o && !o.classList.contains("hidden")) document.querySelector("#entryOverlay [id$='CloseBtn'], #entryOverlay button")?.click(); });
  await sleep(200);

  // przeciągnięcie i powrót do środka = nic
  const before = await page.evaluate(() => JSON.parse(localStorage.getItem("swb-quick-wheel-v1") || "[]").length);
  await page.mouse.move(700, 450);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(700 + 100, 450, { steps: 5 });
  await page.mouse.move(700 + 5, 450, { steps: 5 });
  await mid(page, "up");
  await settle(page);
  check("wyjście z martwej strefy i powrót, puszczenie tam = nic (koło zamknięte)", (await info(page)).state === "closed" && (await hist(page)).length === before, await info(page));

  // Esc i klik poza kołem
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  await page.keyboard.press("Escape");
  await settle(page);
  check("Esc zamyka koło", (await info(page)).state === "closed", "");
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  await page.evaluate(() => { window.__clicked = 0; document.addEventListener("click", () => window.__clicked++); });
  await page.mouse.click(120, 780);
  await settle(page);
  check("klik poza kołem zamyka je i nie klika w to, co pod spodem", (await info(page)).state === "closed" && (await page.evaluate(() => window.__clicked)) === 0, await page.evaluate(() => window.__clicked));

  // klamra do okna
  await page.mouse.move(8, 8);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  a = await info(page);
  check("róg okna: koło przesunięte do środka, w całości widoczne", a.rect.l >= 0 && a.rect.t >= 0 && a.rect.r <= 1440 && a.rect.b <= 900, a.rect);
  // wysunięty wycinek też mieści się w oknie: najeżdżamy po kolei na skosy skierowane na zewnątrz (NW, NE, SW) przy rogu
  const edge = [];
  for (const dir of [[-70, -70], [70, -70], [-70, 70], [0, -100], [-100, 0]]) {
    await page.mouse.move(a.rect.cx + dir[0], a.rect.cy + dir[1], { steps: 3 }); await sleep(260);
    edge.push(await page.evaluate(() => { const v = [...document.querySelectorAll(".qw-hlwrap")].find((w) => w.firstElementChild.style.opacity === "1"); const r = v?.querySelector(".qw-hl").getBoundingClientRect(); return r ? { l: Math.round(r.left), t: Math.round(r.top), r: Math.round(r.right), b: Math.round(r.bottom) } : null; }));
  }
  check("róg okna: wysunięty wycinek też w całości w oknie (nie ucięty przez krawędź)", edge.every((r) => r && r.l >= 0 && r.t >= 0 && r.r <= 1440 && r.b <= 900), edge);
  await page.keyboard.press("Escape"); await settle(page);

  // klawiatura: strzałki, Enter, fokus wraca
  await clickCell(page);
  const focusBefore = await page.evaluate(() => document.activeElement?.tagName + "#" + (document.activeElement?.id || ""));
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  await page.keyboard.press("ArrowRight");
  await sleep(80);
  a = await info(page);
  const menuFocus = await page.evaluate(() => document.activeElement?.getAttribute("role"));
  check("strzałka: fokus przechodzi na wycinek (role=menuitem) i podświetla go", menuFocus === "menuitem" && !!a.active, { menuFocus, a: a.active });
  await page.keyboard.press("Escape");
  await settle(page);
  const focusAfter = await page.evaluate(() => document.activeElement?.tagName + "#" + (document.activeElement?.id || ""));
  check("Esc: fokus wraca tam, skąd go zabrano", focusAfter === focusBefore, { focusBefore, focusAfter });
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  await page.keyboard.press("ArrowRight"); await page.keyboard.press("ArrowRight");
  const kb = (await info(page)).active;
  await page.keyboard.press("Enter");
  await settle(page);
  check("Enter wybiera polecenie z klawiatury (dwie strzałki = Filtry)", kb === "filters" && (await railKey(page)) === "filters" && (await info(page)).state === "closed", { kb, rail: await railKey(page) });
  await page.evaluate(() => { swbRail.close && swbRail.close(); });
  await page.keyboard.press("Escape"); await sleep(250);

  // ostatnio użyte: wybór z koła + zgłoszenie z wstążki
  await page.evaluate(() => localStorage.removeItem("swb-quick-wheel-v1"));
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  a = await info(page);
  check("pusta historia: ostatnie = podpowiedzi z puli (Sortowanie, Narzędzia edycji)", a.ids[3] === "sort" && a.ids[5] === "editTools", a.ids);
  await page.mouse.click(700 + 70, 450 + 70); // SE = recent 1 (sort)
  await settle(page);
  check("wybór ostatniego polecenia otwiera jego panel", (await railKey(page)) === "sort", await railKey(page));
  await page.evaluate(() => swbRail.close && swbRail.close());
  const tab = await page.evaluate(() => document.querySelector('.rb-tab[aria-selected="true"]')?.id);
  await page.click("#rbTab-an"); // przycisk „Agregacje” stoi na karcie Analiza
  await page.click('#rbPanel-an [data-rb-panel="panel-aggregation-workbench"]');
  await sleep(200);
  await page.evaluate(() => swbRail.close && swbRail.close());
  await page.click(`#${tab}`);
  await page.mouse.move(700, 450);
  await mid(page, "down"); await mid(page, "up");
  await settle(page);
  a = await info(page);
  check("po użyciu poza kołem (wstążka) polecenie wchodzi na „ostatnie”, bez dubli stałych", a.ids[3] === "agg" && a.ids[5] === "sort" && new Set(a.ids).size === 8, a.ids);
  await page.keyboard.press("Escape"); await settle(page);

  // Q: przytrzymanie
  await page.mouse.move(700, 450);
  await page.keyboard.down("q");
  await sleep(450);
  a = await info(page);
  check("przytrzymane Q otwiera koło pod kursorem", a.state === "open" && Math.abs(a.rect.cx - 700) < 2, a);
  await page.mouse.move(700, 450 - 100, { steps: 4 });
  await sleep(100);
  check("Q przytrzymane: podświetlenie po kącie", (await info(page)).active === "search", await info(page));
  await page.keyboard.up("q");
  await settle(page);
  check("puszczenie Q wybiera wycinek pod kursorem (Szukaj)", (await popupOpen(page)) && (await info(page)).state === "closed", "");
  await page.keyboard.press("Escape"); await sleep(250);

  // Q: puszczenie w martwej strefie = nic
  await page.mouse.move(700, 450);
  await page.keyboard.down("q"); await sleep(450);
  await page.keyboard.up("q"); await settle(page);
  check("Q puszczone w martwej strefie: koło się zamyka, nic nie robi", (await info(page)).state === "closed" && !(await popupOpen(page)), "");

  // Q: krótkie stuknięcie na zaznaczonej komórce = pisanie (edytor z „q”)
  await clickCell(page);
  await page.keyboard.press("q");
  await sleep(250);
  const ed = await page.evaluate(() => { const i = document.querySelector("input.cell-editor"); return i ? i.value : null; });
  check("krótkie Q na zaznaczonej komórce otwiera edytor z „q” (nic nie ginie)", ed === "q", ed);
  await page.keyboard.press("Escape");
  await sleep(150);
  // Q w polu edycji = zwykłe pisanie
  await page.click("#quickSearch").catch(() => {});
  const qsOk = await page.evaluate(() => !!document.getElementById("quickSearch")?.getClientRects().length);
  if (qsOk) {
    await page.keyboard.down("q"); await sleep(400); await page.keyboard.up("q");
    await sleep(150);
    check("Q w polu edycji pisze jak zawsze i nie otwiera koła", (await page.evaluate(() => document.getElementById("quickSearch").value)).includes("q") && (await info(page)).state !== "open", "");
    await page.evaluate(() => { document.getElementById("quickSearch").value = ""; });
  }
  // Q z modyfikatorem i szybkie pisanie „qw”
  await clickCell(page);
  await page.keyboard.down("q"); await page.keyboard.down("w"); await page.keyboard.up("q"); await page.keyboard.up("w");
  await sleep(250);
  const ed2 = await page.evaluate(() => { const i = document.querySelector("input.cell-editor"); return i ? i.value : null; });
  check("szybkie „qw” (Q w locie): nic nie ginie, koło się nie otwiera", ed2 === "qw" && (await info(page)).state !== "open", ed2);
  await page.keyboard.press("Escape");
  await sleep(150);

  {
  // ══ Koło 2.0: konteksty, kotwice, ostatnie bez dubli ══════════════════════════════════════════════
  const { context: c3, page, errors: e3 } = await open(browser); // świeża strona: wcześniejsze kroki zostawiają otwarte okna (Wpisywanie, Spisywanie)
  await tbl(page, true);
  await page.evaluate(() => { localStorage.removeItem("swb-quick-wheel-v1"); });
  const pt = (sel) => page.evaluate((q) => { const b = document.querySelector(q).getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2) }; }, sel);
  const openOver = async (sel) => { const p = await pt(sel); await page.mouse.move(p.x, p.y); globalThis.__under = await page.evaluate(({ x, y }) => { const e = document.elementFromPoint(x, y); return e ? `${e.tagName}.${e.className}` : "null"; }, p); await mid(page, "down"); await mid(page, "up"); await settle(page); return p; };
  const closeW = async () => { await page.keyboard.press("Escape"); await settle(page); };
  // wycinki: N NE E SE S SW W NW → przesunięcie od środka koła (R = 150)
  const DIR = { N: [0, -100], NE: [70, -70], E: [100, 0], SE: [70, 70], S: [0, 100], SW: [-70, 70], W: [-100, 0], NW: [-70, -70] };
  const clickSlotLive = async (dir) => { const r = (await info(page)).rect; await page.mouse.click(r.cx + DIR[dir][0], r.cy + DIR[dir][1]); };
  const clickSlot = async (dir) => { await clickSlotLive(dir); await settle(page); };
  const hoverSlot = async (dir, steps = 4) => { const r = (await info(page)).rect; await page.mouse.move(r.cx + DIR[dir][0], r.cy + DIR[dir][1], { steps }); };
  const CELL2 = '#dataTable tbody tr[data-row-key] td[data-col-index="2"]';
  const HEAD2 = "#dataTable tr.header-row th[data-col-index=\"2\"]";
  const GUIDE2 = "#dataTable thead tr.guide-row th.guide-cell:nth-child(4)"; // litera kolumny nad nagłówkiem (kolumna 2 = 4. komórka wiersza)
  const ROWHEAD = "#dataTable tbody tr[data-row-key] td.row-head";
  const CTX = {
    cell: "search,copy,show,filters,save,entry,hide,edit",
    range: "search,copy,show,filters,save,entry,hide,clear",
    col: "search,hdrSortAsc,hdrSortDesc,filters,save,entry,hdrSearch,hdrRename",
    row: "search,rowSelect,rowInsAbove,filters,save,entry,rowInsBelow,rowCopy",
  };
  const seen = {};
  await openOver(CELL2); seen.cell = (await info(page)).ids; await closeW();
  check("kontekst: komórka = Kopiuj, Pokaż tylko takie, Ukryj takie, Edytuj", seen.cell.join() === CTX.cell, seen.cell);
  await openOver(HEAD2); seen.col = (await info(page)).ids; await closeW();
  check("kontekst: nagłówek kolumny = Sortuj rosnąco/malejąco, Szukaj w kolumnie, Zmień nazwę", seen.col.join() === CTX.col, seen.col);
  await openOver(GUIDE2); const guideIds = (await info(page)).ids; await closeW();
  check("kontekst: litera kolumny działa jak nagłówek kolumny", guideIds.join() === CTX.col, guideIds);
  await openOver(ROWHEAD); seen.row = (await info(page)).ids; await closeW();
  check("kontekst: numer wiersza = Zaznacz, Wstaw wyżej/niżej, Kopiuj wiersz (bez Usuń: wybór po puszczeniu gestu)", seen.row.join() === CTX.row, seen.row);
  // zakres: zaznacz kilka komórek, koło nad komórką W zaznaczeniu = zakres, nad komórką poza nim = zwykła komórka
  await page.click(CELL2);
  await page.click('#dataTable tbody tr[data-row-key]:nth-child(3) td[data-col-index="3"]', { modifiers: ["Shift"] });
  await openOver(CELL2); seen.range = (await info(page)).ids; await closeW();
  check("kontekst: zaznaczony zakres = Kopiuj, Pokaż tylko takie, Ukryj takie, Wyczyść", seen.range.join() === CTX.range, seen.range);
  await openOver('#dataTable tbody tr[data-row-key]:nth-child(7) td[data-col-index="1"]'); const outIds = (await info(page)).ids; await closeW();
  check("komórka poza zaznaczeniem zakresu = zwykła komórka", outIds.join() === CTX.cell, outIds);
  await page.click('#dataTable tbody tr[data-row-key]:nth-child(12) td[data-col-index="1"]'); // zdejmuje zaznaczenie zakresu
  await tbl(page, false);
  await page.mouse.move(700, 450); await mid(page, "down"); await mid(page, "up"); await settle(page);
  seen.def = (await info(page)).ids; await closeW();
  check("miejsce bez kontekstu (nie tabela) = polecenia domyślne", seen.def.join() === "search,filters,entry,sort,save,editTools,report,transcribe", seen.def);
  await tbl(page, true);
  const all = Object.values(seen);
  check("kotwice: góra = Szukaj, dół = Zapisz w KAŻDYM kontekście", all.every((ids) => ids[0] === "search" && ids[4] === "save"), all.map((x) => x[0] + "/" + x[4]));
  check("żaden kontekst nie dubluje poleceń (8 różnych wycinków)", all.every((ids) => new Set(ids).size === 8 && ids.length === 8), all);

  // „ostatnie” nie dublują kotwic ani poleceń kontekstowych: to, co w jednym kontekście stoi z boku, w innym może być „ostatnim”
  await page.evaluate(() => localStorage.setItem("swb-quick-wheel-v1", JSON.stringify(["filters", "report", "sort"])));
  await tbl(page, false);
  await page.mouse.move(700, 450); await mid(page, "down"); await mid(page, "up"); await settle(page);
  const defH = (await info(page)).ids; await closeW();
  check("ostatnie bez dubli (domyślny): Filtry i Raport stoją z boku, więc ostatnie to Sortowanie + kolejna podpowiedź", defH.join() === "search,filters,entry,sort,save,editTools,report,transcribe", defH);
  await tbl(page, true);
  await openOver(CELL2); const cellH = (await info(page)).ids; await closeW();
  check("ostatnie bez dubli (komórka): Filtry i Raport wskakują na dolne skosy", cellH.join() === "search,copy,show,filters,save,report,hide,edit", cellH);
  await page.evaluate(() => { localStorage.setItem("swb-quick-wheel-v1", JSON.stringify(["search", "save", "sort"])); });
  await openOver(CELL2); const cellH2 = (await info(page)).ids; await closeW();
  check("ostatnie bez dubli: kotwice (Szukaj, Zapisz) w historii nie zajmują dolnych skosów", cellH2[3] === "sort" && cellH2[5] === "filters" && new Set(cellH2).size === 8, cellH2);
  // wybór polecenia kontekstowego nie wypycha prawdziwych „ostatnich” z historii
  await page.evaluate(() => localStorage.setItem("swb-quick-wheel-v1", JSON.stringify(["sort", "agg"])));
  await openOver(HEAD2); await clickSlot("E");
  check("wybór polecenia kontekstowego (Sortuj malejąco) nie trafia do historii „ostatnich”", JSON.stringify(await hist(page)) === JSON.stringify(["sort", "agg"]), await hist(page));
  await page.evaluate(() => localStorage.removeItem("swb-quick-wheel-v1"));

  // ── polecenia kontekstowe naprawdę działają (te same funkcje co menu prawego przycisku) ──
  const colName = await page.evaluate(() => currentHeaders[2]);
  await openOver(HEAD2); await clickSlot("E");
  check("nagłówek → Sortuj malejąco: sortowanie po tej kolumnie malejąco", await page.evaluate((n) => sortState.col === n && sortState.dir === "desc", colName), await page.evaluate(() => sortState));
  await openOver(HEAD2); await clickSlot("NE");
  check("nagłówek → Sortuj rosnąco", await page.evaluate((n) => sortState.col === n && sortState.dir === "asc", colName), await page.evaluate(() => sortState));
  await openOver(HEAD2); await clickSlot("W");
  const qs = await page.evaluate(() => ({ open: !quickSearchPopupEl.classList.contains("hidden"), v: quickSearchPopupInput.value, ops: quickSearchPopupOperatorsEl.checked }));
  check("nagłówek → Szukaj w kolumnie: okno szukania z „Kolumna:” i włączonymi operatorami", qs.open && qs.v === colName + ":" && qs.ops, qs);
  await page.keyboard.press("Escape"); await sleep(250);
  await openOver(HEAD2); await clickSlot("NW");
  check("nagłówek → Zmień nazwę: pole nazwy w nagłówku", await page.evaluate(() => !!document.querySelector("th input.hdr-editor")), "");
  await page.keyboard.press("Escape"); await sleep(200);
  await page.evaluate(() => { setPrimarySort(""); renderActiveTable(); });
  await sleep(200);

  const textOf = () => page.evaluate((q) => String(document.querySelector(q).dataset.fullText ?? document.querySelector(q).textContent), CELL2);
  let cellText = await textOf();
  await openOver(CELL2); await clickSlot("NE");
  const clip = await page.evaluate(() => internalClipboard && { tsv: internalClipboard.tsv, rows: internalClipboard.rows, cols: internalClipboard.cols });
  check("komórka → Kopiuj: kopiuje komórkę pod kołem", clip && clip.tsv.trim() === cellText.trim() && clip.rows === 1 && clip.cols === 1, { clip, cellText });
  await openOver(CELL2); await clickSlot("E");
  const q1 = await page.evaluate(() => searchQueryEl.value);
  check("komórka → Pokaż tylko takie: filtr „Kolumna:=…” w szukaniu", q1.startsWith(colName + ":=") && q1.includes(cellText.trim()), q1);
  await page.evaluate(() => document.getElementById("resetFiltersBtn").click()); await sleep(250);
  cellText = await textOf();
  await openOver(CELL2); await clickSlot("W");
  const q2 = await page.evaluate(() => searchQueryEl.value);
  check("komórka → Ukryj takie: filtr „Kolumna:!=…”", q2.startsWith(colName + ":!=") && q2.includes(cellText.trim()), q2);
  await page.evaluate(() => document.getElementById("resetFiltersBtn").click()); await sleep(250);
  await page.click(CELL2); // zwykła komórka (bez zakresu)
  await openOver(CELL2); await clickSlot("NW");
  check("komórka → Edytuj komórkę: otwiera edytor tej komórki", await page.evaluate(() => !!document.querySelector("input.cell-editor")), "");
  await page.keyboard.press("Escape"); await sleep(200);

  await page.click(ROWHEAD);
  await openOver(ROWHEAD); await clickSlot("NE");
  const rs = await page.evaluate(() => { const r = getSelectionRectangle(); return r && { rows: r.rowCount, cols: r.colCount, all: r.colCount === currentDisplayModel.headers.length }; });
  check("numer wiersza → Zaznacz wiersz: zaznacza cały wiersz", rs && rs.rows === 1 && rs.all, rs);
  const rowsBefore = await page.evaluate(() => currentDisplayModel.rows.length);
  // wstawienie i cofnięcie wczytują plik od nowa w tle: zegar idzie wtedy sam, aż tabela stoi narysowana
  const reloaded = async (rows) => {
    await page.waitForFunction((n) => !!currentDisplayModel && currentDisplayModel.rows.length === n && !swbSheetOpsUi.isBusy() && document.body.getAttribute("aria-busy") !== "true"
      && !document.documentElement.classList.contains("vt-scene") && !_viewRefreshRaf && !!document.querySelector("#dataTable tbody tr[data-row-key]"), rows, { timeout: 15000 }).catch(() => {});
    await page.waitForTimeout(300);
    await page.clock.pauseAt(await page.evaluate(() => Date.now() + 1000));
  };
  await openOver(ROWHEAD); await page.clock.resume(); await clickSlotLive("E");
  await reloaded(rowsBefore + 1);
  const rowsIns = await page.evaluate(() => currentDisplayModel.rows.length);
  check("numer wiersza → Wstaw wyżej: w tabeli jest o jeden wiersz więcej", rowsIns === rowsBefore + 1, { rowsBefore, rowsIns });
  // Usuń wiersz celowo nie ma wycinka (wybór po puszczeniu gestu = ryzyko przypadkowego usunięcia): w kole nie ma żadnego polecenia usuwającego
  const rowIdsAll = (await (async () => { await openOver(ROWHEAD); const i = (await info(page)).ids; await closeW(); return i; })());
  check("numer wiersza: żaden wycinek nie usuwa wierszy", !rowIdsAll.some((x) => /del/i.test(x)), rowIdsAll);
  await page.clock.resume();
  await page.keyboard.press("ControlOrMeta+z"); // cofa wstawiony wiersz
  await reloaded(rowsBefore);
  await page.click(ROWHEAD);
  await page.evaluate(() => { internalClipboard = null; });
  await openOver(ROWHEAD); await clickSlot("NW");
  const rc = await page.evaluate(() => internalClipboard && { rows: internalClipboard.rows, cols: internalClipboard.cols, all: internalClipboard.cols === currentDisplayModel.headers.length });
  check("numer wiersza → Kopiuj wiersz: kopiuje cały wiersz", rc && rc.rows === 1 && rc.all, rc);

  // pusta komórka: napisy jak w menu komórki (Pokaż tylko puste / Ukryj puste), niepusta: Pokaż tylko takie / Ukryj takie
  const emptySel = await page.evaluate(() => { for (const td of document.querySelectorAll('#dataTable tbody tr[data-row-key] td[data-col-index="3"]')) if (!String(td.dataset.fullText ?? td.textContent).trim()) return `#dataTable tbody tr[data-row-key][data-row-key="${td.parentElement.dataset.rowKey}"] td[data-col-index="3"]`; return null; });
  check("jest pusta komórka do sprawdzenia", !!emptySel, emptySel);
  if (emptySel) {
    await page.click('#dataTable tbody tr[data-row-key]:nth-child(12) td[data-col-index="1"]');
    await openOver(emptySel);
    const lbl = () => page.evaluate(() => ({ show: document.querySelector('.qw-item[data-id="show"] .qw-lbl').textContent, hide: document.querySelector('.qw-item[data-id="hide"] .qw-lbl').textContent, t: [t("cellMenuShowEmpty"), t("cellMenuHideEmpty"), t("cellMenuShowOnly"), t("cellMenuHide")] }));
    let lb = await lbl();
    check("pusta komórka: na kole „Pokaż tylko puste” / „Ukryj puste” (jak w menu komórki)", lb.show === lb.t[0] && lb.hide === lb.t[1], lb);
    await closeW();
    await openOver(CELL2); lb = await lbl(); await closeW();
    check("niepusta komórka: „Pokaż tylko takie” / „Ukryj takie”", lb.show === lb.t[2] && lb.hide === lb.t[3], lb);
  }

  await page.click(CELL2);
  await page.click('#dataTable tbody tr[data-row-key]:nth-child(3) td[data-col-index="3"]', { modifiers: ["Shift"] });
  const rangeBefore = await page.evaluate(() => { const r = getSelectionRectangle(); return r.rowCount * r.colCount; });
  await openOver(CELL2); await clickSlot("NW");
  const cleared = await page.evaluate(() => [...document.querySelectorAll('#dataTable tbody tr[data-row-key]:nth-child(-n+3) td[data-col-index="2"], #dataTable tbody tr[data-row-key]:nth-child(-n+3) td[data-col-index="3"]')].every((td) => !String(td.dataset.fullText ?? td.textContent).trim()));
  check("zakres → Wyczyść zawartość: komórki zakresu są puste", rangeBefore >= 4 && cleared, { rangeBefore, cleared });
  await page.keyboard.press("ControlOrMeta+z"); await sleep(300);

  // ── puste miejsca i kontekst otwarcia w API modułu ──
  const apiRes = await page.evaluate(() => {
    let got = null;
    const w = SwbQuickWheel.createQuickWheel({
      anchors: [{ id: "a", label: "A" }, { id: "b", label: "B" }],
      items: (ctx) => { got = ctx; return [{ id: "c0", label: "C0" }, null, { id: "c2", label: "C2" }]; },
      pool: [], storageKey: "qw-api-test", holdKey: null, middleButton: false,
    });
    w.open({ x: 500, y: 400, mode: "sticky" });
    const roots = document.querySelectorAll(".qw");
    const mine = roots[roots.length - 1];
    const out = { ids: [...mine.querySelectorAll(".qw-item")].map((b) => b.dataset.i + ":" + b.dataset.id), ctx: got && { el: got.target instanceof Element, x: got.x, y: got.y, mode: got.mode } };
    w.destroy();
    return out;
  });
  check("API: puste miejsca zostają na swoich pozycjach (a=0, C0=1, B=4, C2=6)", apiRes.ids.join() === "0:a,1:c0,4:b,6:c2", apiRes.ids);
  check("API: items dostaje kontekst otwarcia (element pod kursorem, x, y, tryb)", apiRes.ctx && apiRes.ctx.el && apiRes.ctx.x === 500 && apiRes.ctx.y === 400 && apiRes.ctx.mode === "sticky", apiRes.ctx);

  // ══ Wysuwanie wycinka pod kursorem ═══════════════════════════════════════════════════════════════
  await tbl(page, false);
  await page.mouse.move(700, 450); await mid(page, "down"); await mid(page, "up"); await settle(page);
  const pop = async () => page.evaluate(() => {
    const act = document.querySelector(".qw-item[data-active]");
    const other = [...document.querySelectorAll(".qw-item:not([data-active])")][0];
    const tr = (e) => { const v = getComputedStyle(e.querySelector(".qw-in")).translate; const m = v.match(/-?[\d.]+/g); return v === "none" ? [0, 0] : [parseFloat(m[0]), parseFloat(m[1] ?? "0")]; };
    const disc = document.querySelector(".qw-disc").getBoundingClientRect();
    const live = [...document.querySelectorAll(".qw-hlwrap")].map((w) => ({ rot: w.style.transform, shift: w.firstElementChild.style.transform, op: w.firstElementChild.style.opacity, box: w.querySelector(".qw-hl").getBoundingClientRect() }));
    const on = live.find((w) => w.op === "1");
    return {
      id: act?.dataset.id || "", move: act ? tr(act) : null, otherMove: other ? tr(other) : null,
      ico: act ? getComputedStyle(act.querySelector(".qw-ico")).scale : "", icoOther: other ? getComputedStyle(other.querySelector(".qw-ico")).scale : "",
      rot: on?.rot || "", shift: on?.shift || "", R: disc.width / 2, cx: disc.left + disc.width / 2, cy: disc.top + disc.height / 2,
      reach: on ? Math.max(Math.hypot(on.box.right - (disc.left + disc.width / 2), 0), 0) : 0, boxRight: on?.box.right, boxTop: on?.box.top, discRight: disc.right, discTop: disc.top,
      arc: getComputedStyle(document.querySelector(".qw-arc")).opacity, arcRot: document.querySelector(".qw-arc").style.transform,
    };
  });
  await hoverSlot("E"); await sleep(400);
  let pp = await pop();
  const POPPX = Math.min(24, Math.max(10, Math.round(pp.R * 0.09))); // 9% promienia z granicami 10..24 px (R 150 → 14 px)
  const popVar = await page.evaluate(() => document.querySelector(".qw-disc").style.getPropertyValue("--qw-pop"));
  check("wysuwanie: zmienna --qw-pop ustawiona raz przy otwarciu z promienia (9%, granice 10..24 px)", popVar === `${POPPX}px` && POPPX === 14, { popVar, POPPX });
  check("wysuwanie: wycinek pod kursorem (E) wysunięty o 9% promienia (14 px) w prawo, ikona lekko urosła", pp.id === "entry" && Math.abs(pp.move[0] - POPPX) < 0.6 && Math.abs(pp.move[1]) < 0.3 && parseFloat(pp.ico) > 1.05, pp);
  check("wysuwanie: pozostałe wycinki stoją w miejscu, ikony bez powiększenia", pp.otherMove[0] === 0 && pp.otherMove[1] === 0 && (pp.icoOther === "none" || pp.icoOther === "1"), pp);
  check("wysuwanie: cały KSZTAŁT wycinka (wskaźnik) wysunięty poza obrys koła o ok. 11 px (14 px − 3% promienia na brzegu)", /rotate\(90deg\)/.test(pp.rot) && /translateY\(-14px\)/.test(pp.shift) && pp.boxRight - pp.discRight > 8 && pp.boxRight - pp.discRight < 15, { rot: pp.rot, shift: pp.shift, out: pp.boxRight - pp.discRight });
  check("łuk przy środku: widoczny i skierowany w stronę kursora (E = ok. 90°)", pp.arc === "1" && Math.abs(parseFloat((pp.arcRot.match(/-?[\d.]+/) || [0])[0]) - 90) < 12, pp.arcRot);
  await hoverSlot("NE"); await sleep(300);
  pp = await pop();
  check("wysuwanie: na skosie (NE) ruch idzie po skosie, ok. 14 px od środka", pp.id === "filters" && Math.abs(Math.hypot(...pp.move) - POPPX) < 0.8 && pp.move[0] > 7 && pp.move[1] < -7, pp);
  // przejście: poprzedni wycinek chowa się, a nowy wysuwa jednocześnie (przez chwilę widać oba w ruchu)
  await hoverSlot("E"); await sleep(350);
  // 150 ms bywa krótsze niż jedna klatka na zajętym komputerze, więc animacje wskaźników zatrzymujemy w połowie i tam mierzymy
  await page.evaluate(() => {
    const real = Element.prototype.animate; window.__half = [];
    window.__animateBack = () => { Element.prototype.animate = real; window.__half.forEach((x) => x.a.play()); };
    Element.prototype.animate = function (...args) {
      const a = real.apply(this, args);
      if (this.closest(".qw-hlwrap")) { const ms = Number(a.effect.getTiming().duration); a.pause(); a.currentTime = ms / 2; window.__half.push({ a, el: this, ms }); }
      return a;
    };
  });
  await hoverSlot("S", 1);
  await page.clock.runFor(32);
  const both = await page.evaluate(() => { const r = window.__half.map((x) => ({ o: +parseFloat(getComputedStyle(x.el).opacity).toFixed(2), ms: x.ms, el: [...document.querySelectorAll(".qw-hlwrap svg")].indexOf(x.el) })); window.__animateBack(); return r; });
  check("przejście między wycinkami: przez chwilę widać oba w ruchu (poprzedni gaśnie, nowy się wysuwa)", both.length === 2 && both[0].el !== both[1].el && both.every((x) => x.o > 0.02 && x.o < 0.98 && x.ms === 150), both);
  await sleep(300);
  const settled = await page.evaluate(() => [...document.querySelectorAll(".qw-hlwrap svg")].map((v) => ({ o: getComputedStyle(v).opacity, anims: v.getAnimations().length })));
  check("po przejściu zostaje jeden wskaźnik, bez wiszących animacji", settled.filter((x) => x.o === "1").length === 1 && settled.every((x) => x.anims === 0), settled);
  const timing = await page.evaluate(() => { const v = document.querySelector(".qw-item[data-active] .qw-in"); return getComputedStyle(v).transitionDuration; });
  check("przejście wycinka ok. 150 ms", timing === "0.15s", timing);
  await page.mouse.move((await info(page)).rect.cx + 6, (await info(page)).rect.cy + 4, { steps: 3 }); await sleep(250);
  const dead = await pop();
  check("w martwej strefie (środek) nie ma wskaźnika ani łuku", dead.id === "" && dead.arc === "0", dead);
  const props = await page.evaluate(() => { const bad = []; const okP = new Set(["transform", "opacity", "translate", "scale", "color"]); document.querySelectorAll(".qw, .qw *").forEach((e) => { const cs = getComputedStyle(e); const dur = cs.transitionDuration.split(",").map((x) => x.trim()); cs.transitionProperty.split(",").map((x) => x.trim()).forEach((p, i) => { if ((dur[i] ?? dur[0]) !== "0s" && !okP.has(p)) bad.push((e.className?.baseVal ?? e.className) + ":" + p); }); }); return bad; });
  check("ruch: koło animuje tylko transform / opacity / translate / scale (nic, co układa stronę od nowa)", props.length === 0, props);
  await hoverSlot("E"); await sleep(300);
  const dur = await page.evaluate(() => { const a = document.querySelector(".qw-item[data-active] .qw-in"); return getComputedStyle(a).transitionDuration + "|" + getComputedStyle(a).transitionProperty; });
  check("wysuwanie: płynne przejście (translate, 150 ms), nie skok", dur === "0.15s|translate", dur);

  // ══ Podpowiedź w środku po 400 ms ════════════════════════════════════════════════════════════════
  await hoverSlot("N", 3); // Szukaj
  await sleep(150);
  const tip = () => page.evaluate(() => ({ on: document.querySelector(".qw-center").hasAttribute("data-tip"), label: document.querySelector(".qw-center-txt").textContent, desc: document.querySelector(".qw-tip-desc").textContent, kbd: document.querySelector(".qw-tip-kbd").textContent, kbdHidden: document.querySelector(".qw-tip-kbd").hidden, vis: getComputedStyle(document.querySelector(".qw-tip")).opacity }));
  let tp = await tip();
  check("podpowiedź: po 150 ms jeszcze jej nie ma (tylko nazwa w środku)", !tp.on && tp.label === "Szukaj" && tp.vis === "0", tp);
  await sleep(450);
  tp = await tip();
  const expDesc = await page.evaluate(() => t("qwSearchDesc"));
  check("podpowiedź: po 400 ms w środku jedno zdanie opisu i skrót (Szukaj → „/”)", tp.on && tp.desc === expDesc && tp.kbd === "/" && !tp.kbdHidden && tp.vis === "1", tp);
  await hoverSlot("S", 3); // Zapisz: tip znika od razu, wraca po 400 ms
  await sleep(100);
  tp = await tip();
  check("podpowiedź: zmiana wycinka chowa ją od razu", !tp.on && tp.label === "Zapisz", tp);
  await sleep(450);
  tp = await tip();
  const expKbd = await page.evaluate(() => swbKeysText("Ctrl/⌘+S"));
  check("podpowiedź: dla Zapisz skrót z systemu (Ctrl/⌘+S)", tp.on && tp.kbd === expKbd && tp.desc === (await page.evaluate(() => t("qwSaveDesc"))), { tp, expKbd });
  // szybkie przesuwanie nie miga: przez wszystkie wycinki co 90 ms — podpowiedź ani razu
  let flicker = 0;
  for (const d of ["NE", "E", "SE", "SW", "W", "NW", "N"]) { await hoverSlot(d, 2); await sleep(90); if ((await tip()).on) flicker++; }
  check("podpowiedź: szybkie przesuwanie po wycinkach (90 ms na wycinek) nie wywołuje jej ani razu", flicker === 0, flicker);
  await hoverSlot("W", 2); await sleep(150);
  await page.mouse.move((await info(page)).rect.cx + DIR.W[0] + 5, (await info(page)).rect.cy + DIR.W[1] + 3, { steps: 2 }); // ruch W obrębie tego samego wycinka
  await sleep(330);
  check("podpowiedź: drobne ruchy w obrębie wycinka nie zerują odliczania", (await tip()).on, await tip());
  await hoverSlot("N", 2);
  await page.mouse.move((await info(page)).rect.cx, (await info(page)).rect.cy + 5, { steps: 2 }); // martwa strefa
  await sleep(100);
  check("podpowiedź: martwa strefa gasi ją i czyści środek", !(await tip()).on && (await info(page)).center === "", await tip());
  await closeW();
  const gone = await page.evaluate(() => document.querySelector(".qw-center").hasAttribute("data-tip"));
  check("podpowiedź: po zamknięciu koła nie zostaje", !gone, "");

  // długie opisy mieszczą się w środku (PL i EN: 6 najdłuższych każdego języka)
  const longest = await (async () => {
    const src = require("fs").readFileSync(require("path").join(__dirname, "..", "app", "language.js"), "utf8");
    const all = [...src.matchAll(/^\s+qw\w*Desc: "((?:[^"\\]|\\.)*)"/gm)].map((m) => m[1]).sort((x, y) => y.length - x.length);
    return all.slice(0, 12);
  })();
  const fitRes = [];
  for (const d of longest) {
    const at = await page.evaluate((desc) => {
      window.__fit = SwbQuickWheel.createQuickWheel({ anchors: [], items: () => [{ id: "t", label: "Etykieta", desc, hint: "Ctrl+Shift+E" }], pool: [], storageKey: "qw-fit-test", holdKey: null, middleButton: false });
      window.__fit.open({ x: 700, y: 450, mode: "sticky" });
      const roots = document.querySelectorAll(".qw");
      const r = roots[roots.length - 1].querySelector(".qw-disc").getBoundingClientRect();
      return { x: r.left + r.width / 2 + 45, y: r.top + r.height / 2 - 100 };
    }, d);
    await sleep(250);
    await page.evaluate(({ x, y }) => window.dispatchEvent(new PointerEvent("pointermove", { clientX: x, clientY: y, pointerType: "mouse", bubbles: true })), at);
    await sleep(520);
    const bad = await page.evaluate(() => {
      const roots = document.querySelectorAll(".qw"); const mine = roots[roots.length - 1];
      const box = mine.querySelector(".qw-center").getBoundingClientRect(), dsc = mine.querySelector(".qw-tip-desc"), kbd = mine.querySelector(".qw-tip-kbd");
      const cx = box.left + box.width / 2, cy = box.top + box.height / 2, rad = box.width / 2;
      // każda linia opisu i skrót leżą w kole środka (rogi prostokąta każdej linii, nie tylko jego kwadrat)
      const rg = document.createRange(); rg.selectNodeContents(dsc);
      const dr = dsc.getBoundingClientRect(); // linie poza oknem opisu (do przewinięcia) nie liczą się
      const rects = [...[...rg.getClientRects()].filter((q) => q.bottom <= dr.bottom + 1), kbd.getBoundingClientRect()];
      const corners = rects.every((q) => [[q.left, q.top], [q.right, q.top], [q.left, q.bottom], [q.right, q.bottom]].every(([x, y]) => Math.hypot(x - cx, y - cy) <= rad - 1));
      const on = mine.querySelector(".qw-center").hasAttribute("data-tip");
      const cut = dsc.scrollHeight > dsc.clientHeight + 1 && dsc.dataset.fade !== "b";
      window.__fit.destroy();
      return on && corners && !cut ? null : { on, corners, cut };
    });
    if (bad) fitRes.push({ d, ...bad });
  }
  check("podpowiedź: 12 najdłuższych opisów (PL/EN) + skrót mieści się w kole środka (długi: zanika i przewija się)", fitRes.length === 0, fitRes);

  check("koło 2.0: bez błędów strony", e3.length === 0, e3);
  await c3.close();
  }

  check("bez błędów strony", errors.length === 0, errors);
  await context.close();

  // ── ogranicz ruch ──
  {
    const { context: c2, page: p2, errors: e2 } = await open(browser, { reduced: true });
    await p2.mouse.move(700, 450);
    await mid(p2, "down"); await mid(p2, "up");
    await sleep(60);
    const css = await p2.evaluate(() => {
      const d = getComputedStyle(document.querySelector(".qw-disc")), i = getComputedStyle(document.querySelector(".qw-item")), h = getComputedStyle(document.querySelector(".qw-arc"));
      return { disc: d.transitionDuration, item: i.transitionDuration, hl: h.transitionDuration, tr: d.transform, op: i.opacity };
    });
    check("ogranicz ruch: bez przejść, samo pojawienie", /^0s(, 0s)*$/.test(css.disc) && /^0s(, 0s)*$/.test(css.item) && /^0s(, 0s)*$/.test(css.hl) && css.tr === "matrix(1, 0, 0, 1, 0, 0)" && css.op === "1", css);
    // wysuwanie i animacja podpowiedzi znikają, podświetlenie i sama podpowiedź zostają
    const rr = await p2.evaluate(() => { const r = document.querySelector(".qw-disc").getBoundingClientRect(); return { cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2 }; });
    await p2.mouse.move(rr.cx + 100, rr.cy, { steps: 3 });
    await sleep(500);
    const rm = await p2.evaluate(() => {
      const it = document.querySelector(".qw-item[data-active]");
      return { active: !!it, move: it && getComputedStyle(it.querySelector(".qw-in")).translate, ico: it && getComputedStyle(it.querySelector(".qw-ico")).scale, wedge: [...document.querySelectorAll(".qw-hlwrap")].map((w) => w.firstElementChild.style.transform + "|" + w.firstElementChild.style.opacity).join(), anims: document.querySelectorAll(".qw-hlwrap svg").length && [...document.querySelectorAll(".qw-hlwrap svg")].reduce((n, v) => n + v.getAnimations().length, 0), tip: document.querySelector(".qw-center").hasAttribute("data-tip"), tipDur: getComputedStyle(document.querySelector(".qw-tip")).transitionDuration };
    });
    check("ogranicz ruch: wycinek pod kursorem tylko podświetlony (kolor tak, ale bez wysunięcia, bez powiększenia ikony, bez przesunięcia i animacji wskaźnika)", rm.active && rm.move === "none" && rm.ico === "none" && /none\|1/.test(rm.wedge) && rm.anims === 0, rm);
    check("ogranicz ruch: podpowiedź nadal się pokazuje po 400 ms, ale bez przejścia", rm.tip && /^0s(, 0s)*$/.test(rm.tipDur), rm);
    await p2.keyboard.press("Escape");
    await sleep(30);
    check("ogranicz ruch: zamknięcie natychmiast", (await info(p2)).state === "closed", "");
    check("ogranicz ruch: bez błędów", e2.length === 0, e2);
    await c2.close();
  }
  await browser.close();
  return finish(results);
}

function finish(results) {
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel (${ENGINE}${MOBILE ? ", telefon" : ""}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); process.exit(1); });

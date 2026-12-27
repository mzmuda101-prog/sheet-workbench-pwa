// quick-wheel-editor-playwright.js — edytor koła poleceń (zębatka pod kołem; app/quick-wheel.js + quick-wheel-sheet.js).
//
// Sprawdza: otwarcie zębatką (mysz, klawiatura, dotyk na tablecie), zmiana kotwicy, zmiana boku w jednym miejscu (inne miejsca bez zmian),
// przeciąganie wycinka na wycinek (zamiana, odmowa, ruch poza koło), obsługa bez myszy (strzałki, Enter, lista z wyszukiwarką),
// brak dubli w kole (kotwice i boki liczą się razem), przywracanie miejsca i całości, zapis po przeładowaniu, nieznane polecenie w zapisie,
// polecenia niszczące (oznaczone, nadal chronione przed szybkim ruchem), działanie zmiany w szybkim ruchu, cele dotyku ≥ 44 px, „ogranicz ruch”,
// PL/EN bez ucinania podpisów oraz telefon 390 px (koła, więc i zębatki, nie ma).
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px; TOUCH=1 — tablet dotykowy 1024 px (stuknięcia i przeciąganie palcem).
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const playwright = require("playwright");
require("./evaluate-reply.cjs");
const { hold, step } = require("./page-clock.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const TOUCH = process.env.TOUCH === "1";
// sleep() przesuwa zegar strony, na której trwa test (page-clock.js); gesty palcem mają własne przerwy, więc tam zegar jest zwykły
const FAKE = !TOUCH && !MOBILE;
let cur = null;
const sleep = (ms) => (FAKE && cur ? step(cur, ms, ".qw, .qwe, .qw-flash") : new Promise((r) => setTimeout(r, ms)));
const KEY = "swb-quick-wheel-layout-v1";
const EXPERT_KEY = "swb-quick-wheel-expert-v1";

/** init: słownik localStorage ustawiany RAZ przed startem (przeładowanie go nie nadpisuje). */
async function open(browser, { init = {}, lang = "pl", reduced = false, file = true } = {}) {
  const phone = MOBILE;
  const context = await browser.newContext({
    serviceWorkers: "block", reducedMotion: reduced ? "reduce" : "no-preference",
    viewport: phone ? { width: 390, height: 844 } : TOUCH ? { width: 1024, height: 768 } : { width: 1440, height: 900 },
    hasTouch: TOUCH || phone, isMobile: (TOUCH || phone) && ENGINE === "chromium",
  });
  await context.addInitScript(([i, l, coarse]) => {
    if (coarse) {
      const real = window.matchMedia.bind(window);
      window.matchMedia = (q) => {
        const m = real(q);
        const over = q === "(pointer: coarse)" ? true : q === "(any-pointer: fine)" ? false : q === "(hover: hover)" ? false : null;
        return over === null ? m : new Proxy(m, { get: (t, k) => (k === "matches" ? over : typeof t[k] === "function" ? t[k].bind(t) : t[k]) });
      };
    }
    if (!sessionStorage.getItem("__qwe")) {
      sessionStorage.setItem("__qwe", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true");
      if (l === "en") localStorage.setItem("excel-workbench-lang", "en");
      for (const [k, v] of Object.entries(i)) localStorage.setItem(k, v);
    }
  }, [init, lang, TOUCH]);
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await load(page, file);
  return { context, page, errors };
}
async function load(page, file = true) {
  if (cur === page) await page.clock.resume(); // przeładowanie: start aplikacji na zwykłym zegarze
  await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  if (file) {
    await page.evaluate(() => document.getElementById("loadSampleBtn")?.click());
    await page.waitForFunction(() => document.querySelector("#dataTable tbody tr[data-row-key]"), null, { timeout: 30000 });
    await page.evaluate(() => { if (typeof setSidebarOpen === "function") setSidebarOpen(false); document.querySelectorAll(".toast").forEach((t) => t.remove()); });
  }
  await page.waitForTimeout(400);
  if (FAKE) { await hold(page); cur = page; }
}

// Tabela przezroczysta dla myszy = „reszta ekranu” (miejsce domyślne); komórki, nagłówki itd. testują osobne kroki.
const tbl = (page, on) => page.evaluate((o) => { document.getElementById("dataTable").style.pointerEvents = o ? "" : "none"; }, on);
const CELL = '#dataTable tbody tr[data-row-key] td[data-col-index="1"]';
const wheelState = (page) => page.evaluate(() => document.querySelector(".qw")?.dataset.state || "none");
const wheelIds = (page) => page.evaluate(() => [...document.querySelectorAll(".qw .qw-item")].map((b) => b.dataset.id));
const wheelBy = (page) => page.evaluate(() => Object.fromEntries([...document.querySelectorAll(".qw .qw-item")].map((b) => [b.dataset.i, b.dataset.id])));
const edBy = (page) => page.evaluate(() => Object.fromEntries([...document.querySelectorAll(".qwe .qw-item")].map((b) => [b.dataset.i, b.dataset.id])));
const edOpen = (page) => page.evaluate(() => !!document.querySelector(".qwe") && document.querySelector(".qwe").dataset.state === "open");
const saved = (page) => page.evaluate((k) => JSON.parse(localStorage.getItem(k) || "null"), KEY);
const placeVal = (page) => page.evaluate(() => document.querySelector(".qwe-place")?.value);
const popupOpen = (page) => page.evaluate(() => !!quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden"));
const rectOf = (page, sel) => page.evaluate((s) => { const r = document.querySelector(s)?.getBoundingClientRect(); return r ? { x: r.left + r.width / 2, y: r.top + r.height / 2, w: r.width, h: r.height, l: r.left, t: r.top, r: r.right, b: r.bottom } : null; }, sel);
const slot = (i) => `.qwe .qw-item[data-i="${i}"]`;

async function openWheel(page, x = 700, y = 450) {
  if (TOUCH) {
    await page.evaluate(async ([px, py]) => {
      const fire = (type, id, x2) => (document.elementFromPoint(x2, py) || document.body).dispatchEvent(new PointerEvent(type, { pointerType: "touch", pointerId: id, isPrimary: id === 1, clientX: x2, clientY: py, bubbles: true, cancelable: true, composed: true, button: 0 }));
      fire("pointerdown", 1, px - 40); await new Promise((r) => setTimeout(r, 15)); fire("pointerdown", 2, px + 40);
      await new Promise((r) => setTimeout(r, 60)); fire("pointerup", 1, px - 40); fire("pointerup", 2, px + 40);
    }, [x, y]);
  } else {
    await page.mouse.move(x, y);
    await page.mouse.down({ button: "middle" });
    await sleep(60);
    await page.mouse.up({ button: "middle" });
  }
  await sleep(380);
}
async function openEditorViaGear(page, x, y) {
  await openWheel(page, x, y);
  const g = await rectOf(page, ".qw-foot");
  if (TOUCH) await page.touchscreen.tap(g.x, g.y); else await page.mouse.click(g.x, g.y);
  await sleep(450);
}
const closeEditor = async (page) => { await page.click(".qwe-done"); await sleep(300); };

/** Przeciągnięcie wycinka na wycinek: mysz (prawdziwe zdarzenia) albo palec (syntetyczne PointerEvent typu touch). */
async function drag(page, from, to, { stop = false } = {}) {
  const a = await rectOf(page, slot(from));
  const b = typeof to === "number" ? await rectOf(page, slot(to)) : to;
  if (!TOUCH) {
    await page.mouse.move(a.x, a.y);
    await page.mouse.down();
    await page.mouse.move((a.x + b.x) / 2, (a.y + b.y) / 2, { steps: 4 });
    await page.mouse.move(b.x, b.y, { steps: 6 });
    if (stop) return;
    await page.mouse.up();
  } else {
    await page.evaluate(async ([ax, ay, bx, by, hold]) => {
      const ev = (type, x, y) => window.dispatchEvent(new PointerEvent(type, { pointerType: "touch", pointerId: 7, isPrimary: true, clientX: x, clientY: y, bubbles: true, cancelable: true, composed: true, button: 0 }));
      const el = document.elementFromPoint(ax, ay);
      el.dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", pointerId: 7, isPrimary: true, clientX: ax, clientY: ay, bubbles: true, cancelable: true, composed: true, button: 0 }));
      for (let k = 1; k <= 10; k++) { ev("pointermove", ax + ((bx - ax) * k) / 10, ay + ((by - ay) * k) / 10); await new Promise((r) => setTimeout(r, 12)); }
      if (!hold) { ev("pointerup", bx, by); el.dispatchEvent(new MouseEvent("click", { bubbles: true, detail: 1 })); }
    }, [a.x, a.y, b.x, b.y, stop]);
  }
  await sleep(120);
}

const results = [];
async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const uniq = (ids) => new Set(ids.filter(Boolean)).size === ids.filter(Boolean).length;

  // ── telefon: koła nie ma, więc zębatki i edytora też ──
  if (MOBILE) {
    const { context, page, errors } = await open(browser);
    await tbl(page, false);
    await page.mouse.move(195, 400);
    await page.mouse.down({ button: "middle" }); await page.mouse.up({ button: "middle" });
    await sleep(300);
    check("telefon: środkowy przycisk nie otwiera koła, więc nie ma zębatki", (await wheelState(page)) !== "open" && !(await page.$(".qw:not([hidden]) .qw-foot")), await wheelState(page));
    check("telefon: edytora nie ma w oknie", !(await page.$(".qwe")), "");
    // edytor wywołany z API nie ucina niczego na wąskim ekranie (zabezpieczenie; użytkownik telefonu go nie dostaje)
    await page.evaluate(() => swbQuickWheel.openEditor());
    await sleep(400);
    const box = await rectOf(page, ".qwe-box");
    const over = await page.evaluate(() => { const b = document.querySelector(".qwe-body"); return { sw: b.scrollWidth, cw: b.clientWidth, doc: document.documentElement.scrollWidth, vw: innerWidth }; });
    check("telefon 390 px (API): okno mieści się w ekranie, bez przewijania w poziomie", box && box.l >= 0 && box.r <= 390 && over.sw <= over.cw + 1 && over.doc <= over.vw, { box, over });
    await page.screenshot({ path: process.env.SHOT_DIR ? `${process.env.SHOT_DIR}/editor-390.png` : "/tmp/qwe-390.png" });
    await page.evaluate(() => swbQuickWheel.closeEditor());
    check("telefon: bez błędów", errors.length === 0, errors);
    await context.close();
    await browser.close();
    return finish(results);
  }

  // ── otwarcie zębatką; zmiana kotwicy; działanie w kole i w szybkim ruchu; zapis po przeładowaniu ──
  {
    const { context, page, errors } = await open(browser, { init: { [EXPERT_KEY]: "1" } });
    await tbl(page, false);
    await openWheel(page);
    const g = await rectOf(page, ".qw-foot");
    check("koło ma zębatkę pod tarczą", !!g && g.y > (await rectOf(page, ".qw-disc")).b, g);
    check(TOUCH ? "zębatka na tablecie ma ≥ 44 px" : "zębatka ma ≥ 32 px", g && g.w >= (TOUCH ? 44 : 32) && g.h >= (TOUCH ? 44 : 32), g);
    if (TOUCH) await page.touchscreen.tap(g.x, g.y); else await page.mouse.click(g.x, g.y);
    await sleep(450);
    check("zębatka otwiera edytor, koło się zamyka", (await edOpen(page)) && (await wheelState(page)) !== "open", { ed: await edOpen(page), w: await wheelState(page) });
    check("edytor pokazuje miejsce, w którym otwarto koło (reszta ekranu)", (await placeVal(page)) === "default", await placeVal(page));
    check("edytor: 5 miejsc na liście", (await page.evaluate(() => [...document.querySelectorAll(".qwe-place option")].map((o) => o.value))).join() === "cell,range,col,row,default", "");
    const by0 = await edBy(page);
    check("podgląd = to samo koło: ten sam układ co w kole (Szukaj, Filtry, Wpisywanie, Zapisz, Raport, Spisywanie)", by0[0] === "search" && by0[1] === "filters" && by0[2] === "entry" && by0[4] === "save" && by0[6] === "report" && by0[7] === "transcribe", by0);
    const cls = await page.evaluate(() => { const d = document.querySelector(".qwe .qw-disc"); return { disc: !!d, glass: !!d.querySelector(".qw-glass"), seps: d.querySelectorAll(".qw-seps line").length, items: d.querySelectorAll(".qw-item").length }; });
    check("podgląd używa klas koła (qw-disc, qw-glass, qw-item) i 8 wycinków", cls.disc && cls.glass && cls.seps === 8 && cls.items === 8, cls);

    // zmiana kotwicy: góra ← Raport (stoi z boku tego miejsca, więc zamienia się ze starą kotwicą Szukaj)
    await page.click(slot(0));
    check("kliknięcie wycinka wybiera go (lista poleceń dla kotwicy)", (await page.evaluate(() => document.querySelector(".qwe-sub").textContent)).includes("góra"), "");
    const optNames = await page.evaluate(() => [...document.querySelectorAll(".qwe-opt .qwe-opt-name")].map((n) => n.textContent));
    check("lista kotwicy zawiera tylko polecenia działające wszędzie (bez Kopiuj / Sortuj rosnąco)", optNames.includes("Raport") && !optNames.includes("Kopiuj") && !optNames.includes("Sortuj rosnąco"), optNames);
    await page.fill(".qwe-search", "rap");
    await sleep(100);
    const filtered = await page.evaluate(() => [...document.querySelectorAll(".qwe-opt .qwe-opt-name")].map((n) => n.textContent));
    check("wyszukiwarka zawęża listę (rap → Raport)", filtered.length >= 1 && filtered.includes("Raport") && filtered.length < optNames.length, filtered);
    await page.click('.qwe-opt[data-id="report"]');
    await sleep(200);
    const by1 = await edBy(page);
    check("kotwica zmieniona od razu w podglądzie: góra = Raport, a Szukaj zajęło dawne miejsce Raportu (bez dubla)", by1[0] === "report" && by1[6] === "search" && uniq(Object.values(by1)), by1);
    const sv = await saved(page);
    check("zapis z wersją schematu: { v: 1, anchors: [report, save], places.default… }", sv && sv.v === 1 && sv.anchors?.join() === "report,save" && sv.places?.default?.join() === "filters,entry,search,transcribe", sv);
    await closeEditor(page);
    check("edytor zamknięty (Gotowe)", !(await page.$(".qwe")), "");
    await openWheel(page);
    const w1 = await wheelBy(page);
    check("koło od razu pokazuje nową kotwicę (góra Raport) i nowy bok (lewo Szukaj)", w1[0] === "report" && w1[4] === "save" && w1[6] === "search", w1);
    check("w kole nie ma dubli", uniq(Object.values(w1)), w1);
    await page.keyboard.press("Escape"); await sleep(250);

    // szybki ruch (tryb ekspercki) też korzysta z nowego układu: w górę = Raport
    await page.evaluate(() => { window.__picks = []; document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert })); });
    if (!TOUCH) {
      await page.mouse.move(700, 450); await page.mouse.down({ button: "middle" });
      await page.mouse.move(700, 340, { steps: 3 }); await page.mouse.up({ button: "middle" });
      await sleep(400);
      const picks = await page.evaluate(() => window.__picks);
      check("szybki ruch w górę uruchamia nową kotwicę (Raport), bez rysowania koła", picks.length === 1 && picks[0].id === "report" && picks[0].expert, picks);
      await page.keyboard.press("Escape"); await sleep(200); await page.keyboard.press("Escape"); await sleep(250);
    }

    // przeładowanie: układ zostaje
    await load(page);
    await tbl(page, false);
    await openWheel(page);
    const w2 = await wheelBy(page);
    check("po przeładowaniu strony układ użytkownika zostaje", w2[0] === "report" && w2[6] === "search", w2);
    await page.keyboard.press("Escape"); await sleep(250);
    check("bez błędów (zmiana kotwicy)", errors.length === 0, errors);
    await context.close();
  }

  // ── zmiana boku w jednym miejscu; inne miejsca bez zmian; przeciąganie; brak dubli; przywracanie ──
  {
    const { context, page, errors } = await open(browser);
    await tbl(page, true);
    await page.click(CELL); // komórka zaznaczona: koło nad komórką = miejsce „Komórka”
    await tbl(page, true);
    await openEditorViaGear(page, ...(await page.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, CELL)));
    check("koło otwarte nad komórką: edytor startuje w miejscu „Komórka”", (await edOpen(page)) && (await placeVal(page)) === "cell", await placeVal(page));
    let by = await edBy(page);
    check("komórka domyślnie: Kopiuj, Pokaż tylko takie, Ukryj takie, Edytuj", by[1] === "copy" && by[2] === "show" && by[6] === "hide" && by[7] === "edit", by);

    // zmiana jednego boku: lewo (6) ← „Zaznacz wiersz” (polecenie wiersza działa też w komórce)
    await page.click(slot(6));
    const names = await page.evaluate(() => [...document.querySelectorAll(".qwe-opt .qwe-opt-name")].map((n) => n.textContent));
    check("lista boku komórki: polecenia komórki, kolumny, wiersza i wspólne (bez poleceń zakresu o innym sensie)", names.includes("Zaznacz wiersz") && names.includes("Sortuj rosnąco") && names.includes("Filtry") && names.includes("Kopiuj"), names);
    check("w liście bez dubli (każde polecenie raz)", uniq(names), names);
    await page.fill(".qwe-search", "zaznacz");
    await page.click('.qwe-opt[data-id="rowSelect"]');
    await sleep(200);
    by = await edBy(page);
    check("bok zmieniony: lewo = Zaznacz wiersz, reszta komórki bez zmian", by[6] === "rowSelect" && by[1] === "copy" && by[2] === "show" && by[7] === "edit", by);
    // inne miejsca bez zmian
    const others = {};
    for (const pid of ["range", "col", "row", "default"]) {
      await page.selectOption(".qwe-place", pid); await sleep(120);
      others[pid] = Object.values(await edBy(page)).join();
    }
    check("inne miejsca zostały domyślne", others.range === "search,copy,show,"+others.range.split(",")[3]+",save,"+others.range.split(",")[5]+",hide,clear" && others.col.startsWith("search,hdrSortAsc,hdrSortDesc,") && others.row.startsWith("search,rowSelect,rowInsAbove,") && others.default.startsWith("search,filters,entry,"), others);
    await page.selectOption(".qwe-place", "cell"); await sleep(150);

    // przeciąganie: NE(1) Kopiuj ↔ NW(7) Edytuj
    await drag(page, 1, 7);
    by = await edBy(page);
    check("przeciągnięcie wycinka na wycinek zamienia je miejscami (Kopiuj ↔ Edytuj)", by[1] === "edit" && by[7] === "copy", by);
    check("po przeciągnięciu nie zostaje duch ani znacznik", (await page.evaluate(() => document.querySelectorAll(".qwe-ghost, [data-drag], [data-drop]").length)) === 0, "");
    check("zamiana zapisana", (await saved(page))?.places?.cell?.join() === "edit,show,rowSelect,copy", await saved(page));
    // do dolnego skosu („ostatnie”) nie wolno
    const before = JSON.stringify(await edBy(page));
    await drag(page, 1, 3);
    check("upuszczenie na wycinek „ostatnie” nic nie zmienia", JSON.stringify(await edBy(page)) === before, await edBy(page));
    // poza koło
    await drag(page, 2, { x: 30, y: 30 });
    check("upuszczenie poza kołem nic nie zmienia", JSON.stringify(await edBy(page)) === before, await edBy(page));
    // kotwica ↔ bok, gdy wypierane polecenie (Kopiuj, tylko komórka) nie może zostać kotwicą: odmowa
    await drag(page, 0, 7);
    check("kotwica ↔ bok z poleceniem tylko-komórkowym: odmowa (kotwica musi działać wszędzie)", JSON.stringify(await edBy(page)) === before, await edBy(page));
    if (!TOUCH) {
      // w trakcie przeciągania cel dostaje znacznik ok/no
      await drag(page, 1, 3, { stop: true });
      const marks = await page.evaluate(() => ({ drop: document.querySelector('.qwe .qw-item[data-i="3"]')?.getAttribute("data-drop"), ghost: !!document.querySelector(".qwe-ghost"), src: document.querySelector('.qwe .qw-item[data-i="1"]')?.hasAttribute("data-drag") }));
      check("w trakcie przeciągania: duch sunie za kursorem, źródło przygaszone, niedozwolony cel oznaczony (no)", marks.ghost && marks.src && marks.drop === "no", marks);
      await page.mouse.up(); await sleep(300);
    }
    // sam transform (płynność): duch przesuwany transformem, nie left/top
    if (!TOUCH) {
      await drag(page, 2, 6, { stop: true });
      const gs = await page.evaluate(() => { const g = document.querySelector(".qwe-ghost"); const cs = getComputedStyle(g); return { tr: g.style.transform, pos: cs.position, will: cs.willChange }; });
      check("duch porusza się transformem (translate3d), position: fixed", /translate3d/.test(gs.tr) && gs.pos === "fixed", gs);
      await page.mouse.up(); await sleep(300);
    }

    // koło nad komórką używa układu użytkownika, a nad nagłówkiem i resztą — domyślnego
    await closeEditor(page);
    await tbl(page, true);
    await page.keyboard.press("Escape");
    await openWheel(page, ...(await page.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, CELL)));
    const wc = await wheelBy(page);
    const cellSaved = (await saved(page)).places.cell; // kolejność boków: NE, E, W, NW = wycinki 1, 2, 6, 7
    check("koło nad komórką ma układ użytkownika (dokładnie to, co zapisano w edytorze)", wc[1] === cellSaved[0] && wc[2] === cellSaved[1] && wc[6] === cellSaved[2] && wc[7] === cellSaved[3] && cellSaved.includes("rowSelect"), { wc, cellSaved });
    check("w kole nad komórką nie ma dubli", uniq(Object.values(wc)), wc);
    await page.keyboard.press("Escape"); await sleep(250);
    await tbl(page, false);
    await openWheel(page);
    const wd = await wheelBy(page);
    check("koło poza komórką (reszta ekranu) zostało domyślne", wd[0] === "search" && wd[1] === "filters" && wd[2] === "entry" && wd[6] === "report", wd);
    await page.keyboard.press("Escape"); await sleep(250);

    // wszystkie miejsca: brak dubli w podglądzie po serii zmian
    await tbl(page, true);
    await openEditorViaGear(page, ...(await page.evaluate((s) => { const r = document.querySelector(s).getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; }, CELL)));
    await page.selectOption(".qwe-place", "default"); await sleep(120);
    await page.click(slot(2)); // E (Wpisywanie) ← Szukaj, które stoi w kotwicy: kotwica dostaje Wpisywanie
    await page.fill(".qwe-search", "szukaj");
    const searchRow = await page.evaluate(() => [...document.querySelectorAll(".qwe-opt")].map((li) => ({ id: li.dataset.id, tags: li.querySelector(".qwe-tags")?.textContent })).find((r) => r.id === "search"));
    check("polecenie, które już stoi w kole, ma w liście znacznik miejsca („W kole: góra”)", searchRow && /góra/.test(searchRow.tags || ""), searchRow);
    await page.click('.qwe-opt[data-id="search"]');
    await sleep(200);
    by = await edBy(page);
    check("wybór polecenia z kotwicy zamienia je z bokiem: góra = Wpisywanie, prawo = Szukaj, bez dubli", by[0] === "entry" && by[2] === "search" && uniq(Object.values(by)), by);
    const allUnique = [];
    for (const pid of ["cell", "range", "col", "row", "default"]) { await page.selectOption(".qwe-place", pid); await sleep(100); allUnique.push(uniq(Object.values(await edBy(page)))); }
    check("brak dubli we wszystkich 5 miejscach (kotwice i boki liczą się razem)", allUnique.every(Boolean), allUnique);
    // kotwica zmieniona w jednym miejscu widoczna w innych
    await page.selectOption(".qwe-place", "col"); await sleep(120);
    check("kotwice są wspólne dla wszystkich miejsc (nagłówek kolumny też ma Wpisywanie u góry)", (await edBy(page))[0] === "entry", await edBy(page));

    // przywracanie jednego miejsca
    await page.selectOption(".qwe-place", "default"); await sleep(120);
    check("przycisk „Przywróć domyślne dla tego miejsca” aktywny po zmianie", (await page.getAttribute(".qwe-reset-place", "aria-disabled")) === "false", "");
    await page.click(".qwe-reset-place"); await sleep(200);
    by = await edBy(page);
    const svr = await saved(page);
    // Wpisywanie jest teraz kotwicą, więc jego domyślne miejsce (prawo) zostaje takie, jakie było; reszta wraca (bez dubli)
    check("przywrócenie miejsca: Filtry, Raport, Spisywanie na swoich miejscach, kotwice zostają jak ustawiono, bez dubli", by[1] === "filters" && by[6] === "report" && by[7] === "transcribe" && uniq(Object.values(by)) && svr.anchors?.[0] === "entry", { by, svr });
    // „Przywróć wszystko” wymaga potwierdzenia
    await page.click(".qwe-reset-all");
    const sure = await page.evaluate(() => ({ txt: document.querySelector(".qwe-reset-all").textContent, sure: document.querySelector(".qwe-reset-all").hasAttribute("data-sure") }));
    check("„Przywróć wszystko”: pierwsze kliknięcie tylko prosi o potwierdzenie", sure.sure && /Na pewno/.test(sure.txt) && !!(await saved(page)), sure);
    await page.click(".qwe-reset-all"); await sleep(250);
    check("drugie kliknięcie przywraca całość: zapis zniknął, układ domyślny", (await saved(page)) === null && (await edBy(page))[0] === "search", { saved: await saved(page), by: await edBy(page) });
    check("po przywróceniu oba przyciski przywracania nieaktywne", (await page.getAttribute(".qwe-reset-all", "aria-disabled")) === "true" && (await page.getAttribute(".qwe-reset-place", "aria-disabled")) === "true", "");
    await closeEditor(page);
    check("bez błędów (miejsce, przeciąganie, przywracanie)", errors.length === 0, errors);
    await context.close();
  }

  // ── bez myszy: zębatka z klawiatury, strzałki, Enter, lista z wyszukiwarką, Esc, fokus, klawisze nie uciekają do aplikacji ──
  if (!TOUCH) {
    const { context, page, errors } = await open(browser);
    await tbl(page, false);
    await page.mouse.move(700, 450);
    await page.keyboard.down("q"); await sleep(400); // Q przytrzymane: koło pod kursorem (tryb „key”)
    await page.keyboard.up("q"); await sleep(300); // puszczenie w martwej strefie zostawia koło? (tryb key zamyka)
    if ((await wheelState(page)) !== "open") await openWheel(page); // gdyby Q zamknęło, otwórz środkowym
    await page.keyboard.press("End"); await sleep(100); // End: ostatni punkt pierścienia klawiatury = zębatka
    const onGear = await page.evaluate(() => document.activeElement?.classList.contains("qw-foot"));
    check("klawiatura: End przenosi fokus na zębatkę (ostatni punkt pierścienia)", onGear, await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Home"); await sleep(60); // pierwszy wycinek (0); osiem Tabów dalej jest zębatka
    for (let k = 0; k < 8; k++) await page.keyboard.press("Tab");
    check("klawiatura: Tab po ostatnim wycinku dochodzi do zębatki", await page.evaluate(() => document.activeElement?.classList.contains("qw-foot")), await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Enter"); await sleep(450);
    check("Enter na zębatce otwiera edytor", await edOpen(page), "");
    const foc = await page.evaluate(() => ({ inBox: !!document.activeElement?.closest(".qwe-box"), sel: document.activeElement?.dataset?.i, cur: document.activeElement?.getAttribute("aria-current") }));
    check("fokus wchodzi do okna na wybrany wycinek (roving tabindex)", foc.inBox && foc.cur === "true", foc);
    const tabIdx = await page.evaluate(() => [...document.querySelectorAll(".qwe .qw-item")].filter((b) => b.tabIndex === 0).length);
    check("wycinki to jeden punkt Tab (roving tabindex)", tabIdx === 1, tabIdx);
    // strzałki zmieniają wybór i podpowiedź w liście
    await page.keyboard.press("ArrowRight"); await sleep(80);
    const sel2 = await page.evaluate(() => ({ cur: document.activeElement?.dataset?.i, sub: document.querySelector(".qwe-sub").textContent }));
    check("strzałka w prawo przechodzi do następnego wycinka i odświeża listę", sel2.cur === "2" && /prawo/.test(sel2.sub), sel2);
    await page.keyboard.press("Enter"); await sleep(80);
    check("Enter na wycinku przenosi fokus do wyszukiwarki", await page.evaluate(() => document.activeElement?.classList.contains("qwe-search")), "");
    await page.keyboard.type("raport"); await sleep(120);
    await page.keyboard.press("ArrowDown"); await page.keyboard.press("ArrowUp"); // lista ma aktywną pozycję (aria-activedescendant)
    const adesc = await page.evaluate(() => { const i = document.querySelector(".qwe-search"); const a = document.getElementById(i.getAttribute("aria-activedescendant") || ""); return { name: a?.querySelector(".qwe-opt-name")?.textContent, sel: a?.getAttribute("aria-selected") }; });
    check("wyszukiwarka: aktywna pozycja listy (aria-activedescendant) to Raport", adesc.name === "Raport" && adesc.sel === "true", adesc);
    await page.keyboard.press("Enter"); await sleep(200);
    const kb = await edBy(page);
    check("Enter wybiera polecenie dla wycinka: prawo = Raport, a Raport z lewej zamienił się na Wpisywanie (bez dubla)", kb[2] === "report" && kb[6] === "entry" && uniq(Object.values(kb)), kb);
    const live = await page.evaluate(() => document.querySelector(".qwe-live").textContent);
    check("zmianę ogłasza czytnik ekranu (aria-live)", /Raport/.test(live), live);
    // Esc: najpierw czyści zapytanie, potem zamyka okno i oddaje fokus
    await page.keyboard.press("Escape"); await sleep(100);
    check("Esc w wyszukiwarce najpierw czyści zapytanie (okno zostaje)", (await edOpen(page)) && (await page.inputValue(".qwe-search")) === "", "");
    // klawisze nie uciekają do aplikacji pod spodem: „/” (skrót Szukaj) przy fokusie na wycinku
    await page.focus(slot(2)); await page.keyboard.press("/"); await sleep(150);
    check("skróty aplikacji pod spodem nie dostają klawiszy (/ nie otwiera Szukaj)", !(await popupOpen(page)), "");
    // Tab krąży w oknie
    await page.focus(".qwe-done"); await page.keyboard.press("Tab");
    check("Tab krąży w obrębie okna (po „Gotowe” wraca do początku)", await page.evaluate(() => !!document.activeElement?.closest(".qwe-box")), await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Escape"); await sleep(300);
    check("Esc zamyka edytor", !(await page.$(".qwe")), "");
    check("zmiana z klawiatury zapisana", (await saved(page))?.places?.default?.includes("report") || (await saved(page))?.anchors?.includes("report"), await saved(page));
    check("bez błędów (klawiatura)", errors.length === 0, errors);
    await context.close();
  }

  // ── nieznane polecenie w zapisie; polecenia niszczące ──
  {
    const bad = JSON.stringify({ v: 1, anchors: ["nie-ma-takiego", "save"], places: { cell: ["copy", "zniklo", "show", "edit"], default: ["zniklo", "zniklo", "filters", "filters"], zniklemiejsce: ["x"] } });
    const { context, page, errors } = await open(browser, { init: { [KEY]: bad } });
    await tbl(page, false);
    await openWheel(page);
    const w = await wheelBy(page);
    check("nieznane polecenia w zapisie wracają do domyślnych bez błędu (kotwica Szukaj, dublowane boki naprawione)", w[0] === "search" && w[4] === "save" && uniq(Object.values(w)) && Object.values(w).filter(Boolean).length === 8, w);
    await page.keyboard.press("Escape"); await sleep(250);
    await page.evaluate(() => swbQuickWheel.openEditor("cell")); await sleep(300);
    const e1 = await edBy(page);
    check("edytor otwiera się z uszkodzonym zapisem; „Komórka” ma Kopiuj, Pokaż, Ukryj, Edytuj tam, gdzie zapis był poprawny", (await edOpen(page)) && e1[1] === "copy" && e1[2] === "show" && uniq(Object.values(e1)), e1);
    await page.click(".qwe-done"); await sleep(250);
    for (const junk of ["{bez json", "null", '{"v":99,"anchors":["save","search"]}', "[1,2]"]) {
      await page.evaluate(([k, v]) => localStorage.setItem(k, v), [KEY, junk]);
      await openWheel(page);
      const wj = await wheelBy(page);
      check(`śmieci w zapisie (${junk.slice(0, 14)}) = układ domyślny`, wj[0] === "search" && wj[4] === "save", wj);
      await page.keyboard.press("Escape"); await sleep(250);
    }
    check("bez błędów (zepsuty zapis)", errors.length === 0, errors);
    await context.close();
  }
  {
    // polecenie niszczące: oznaczone w liście i w podglądzie, w szybkim ruchu nadal tylko koło
    const init = { [EXPERT_KEY]: "1", [KEY]: JSON.stringify({ v: 1, places: { cell: ["clear", "show", "hide", "edit"] } }) };
    const { context, page, errors } = await open(browser, { init });
    await page.evaluate(() => swbQuickWheel.openEditor("cell")); await sleep(300);
    await page.click(slot(1));
    const dng = await page.evaluate(() => { const li = document.querySelector('.qwe-opt[data-id="clear"]'); return { tag: li?.querySelector(".is-danger")?.textContent, current: li?.hasAttribute("data-current"), mark: document.querySelector('.qwe .qw-item[data-i="1"]')?.hasAttribute("data-danger") }; });
    check("polecenie niszczące (Wyczyść zawartość) jest oznaczone w liście („Usuwa dane”) i w podglądzie", /Usuwa dane/.test(dng.tag || "") && dng.current && dng.mark, dng);
    await page.click(".qwe-done"); await sleep(250);
    if (!TOUCH) {
      await tbl(page, true);
      await page.click(CELL);
      const r = await rectOf(page, CELL);
      await page.evaluate(() => { window.__picks = []; document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert })); });
      await page.mouse.move(r.x, r.y); await page.mouse.down({ button: "middle" });
      await page.mouse.move(r.x + 90, r.y - 90, { steps: 3 }); await page.mouse.up({ button: "middle" }); // szybki ruch w prawo-górę (NE) = Wyczyść zawartość
      await sleep(450);
      const picks = await page.evaluate(() => window.__picks);
      check("szybki ruch w stronę polecenia niszczącego go NIE uruchamia — pokazuje koło", picks.length === 0 && (await wheelState(page)) === "open", { picks, st: await wheelState(page) });
      await page.keyboard.press("Escape"); await sleep(250);
    }
    check("bez błędów (polecenie niszczące)", errors.length === 0, errors);
    await context.close();
  }

  // ── polecenia wykryte automatycznie z wstążki: nowy przycisk sam trafia do edytora, działa z koła, ale nie z szybkiego ruchu ──
  {
    const addBtn = (page) => page.evaluate(() => {
      const b = document.createElement("button");
      b.type = "button"; b.className = "rb-btn"; b.dataset.rbAct = "qwTest"; b.setAttribute("aria-label", "Testowy przycisk");
      b.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 12h16M12 4v16"/></svg><span>Testowy przycisk</span>';
      document.getElementById("rbPanel-home").appendChild(b);
      window.__qwt = 0; b.addEventListener("click", () => { window.__qwt++; });
      return true;
    });
    const tapEl = async (page, sel) => { const r = await rectOf(page, sel); if (TOUCH) await page.touchscreen.tap(r.x, r.y); else await page.mouse.click(r.x, r.y); };
    const { context, page, errors } = await open(browser, { init: { [EXPERT_KEY]: "1" } });
    await tbl(page, false);
    await addBtn(page);
    await page.evaluate(() => swbQuickWheel.openEditor("default")); await sleep(350);
    const found = await page.evaluate(() => {
      const li = document.querySelector('.qwe-opt[data-id="rb-act-qwTest"]');
      return { name: li?.querySelector(".qwe-opt-name")?.textContent, tag: li?.querySelector(".is-auto")?.textContent, ids: [...document.querySelectorAll(".qwe-opt")].map((x) => x.dataset.id) };
    });
    check("sztuczny przycisk wstążki sam pojawia się w liście edytora (z podpisem), bez zmian w kole", found.name === "Testowy przycisk", found);
    check("wykryte polecenie ma znacznik „Bez szybkiego ruchu”", /Bez szybkiego ruchu/.test(found.tag || ""), found.tag);
    check("lista zawiera też zwykłe polecenia wstążki (Wypełnij w dół, Notatka) i nadpisania z rejestru (Raport) bez dubli", ["rb-act-fillDown", "rb-act-note", "report"].every((id) => found.ids.includes(id)) && !found.ids.includes("rb-id-reportBtn") && !found.ids.includes("rb-panel-panel-view") && new Set(found.ids).size === found.ids.length, found.ids);
    await page.click(slot(1));
    await page.fill(".qwe-search", "testowy");
    await page.click('.qwe-opt[data-id="rb-act-qwTest"]');
    await sleep(150);
    const by = await edBy(page);
    check("polecenie wykryte da się postawić w wycinku (Domyślne, NE)", by[1] === "rb-act-qwTest", by);
    await page.click(".qwe-done"); await sleep(300);
    const sv = await saved(page);
    check("zapis układu zawiera wykryte polecenie", !!sv && sv.places?.default?.includes("rb-act-qwTest"), sv);
    // z koła działa (kliknięcie wycinka)
    await openWheel(page);
    const wb = await wheelBy(page);
    check("wykryte polecenie stoi w kole po wybraniu w edytorze", wb[1] === "rb-act-qwTest", wb);
    await tapEl(page, '.qw .qw-item[data-id="rb-act-qwTest"]'); await sleep(450);
    check("wybrane z koła uruchamia przycisk wstążki (jedno kliknięcie)", (await page.evaluate(() => window.__qwt)) === 1, await page.evaluate(() => window.__qwt));
    if (!TOUCH) {
      // szybki ruch (tryb ekspercki) go NIE uruchamia: pokazuje koło
      await page.evaluate(() => { window.__picks = []; document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert })); });
      await page.mouse.move(700, 450); await page.mouse.down({ button: "middle" });
      await page.mouse.move(790, 360, { steps: 3 }); await page.mouse.up({ button: "middle" }); // NE
      await sleep(450);
      const picks = await page.evaluate(() => window.__picks);
      check("szybki ruch w stronę wykrytego polecenia go NIE uruchamia — pokazuje koło", picks.length === 0 && (await wheelState(page)) === "open" && (await page.evaluate(() => window.__qwt)) === 1, { picks, st: await wheelState(page), n: await page.evaluate(() => window.__qwt) });
      await page.keyboard.press("Escape"); await sleep(250);
    }
    // ukryte / wyłączone w danym stanie = wyszarzone
    await page.evaluate(() => { document.querySelector('[data-rb-act="qwTest"]').disabled = true; });
    await openWheel(page);
    check("wyłączony przycisk wstążki = wyszarzone polecenie w kole", await page.evaluate(() => document.querySelector('.qw .qw-item[data-id="rb-act-qwTest"]')?.getAttribute("aria-disabled") === "true"), "");
    await page.keyboard.press("Escape"); await sleep(250);
    await page.evaluate(() => { const b = document.querySelector('[data-rb-act="qwTest"]'); b.disabled = false; b.classList.add("hidden"); });
    await openWheel(page);
    check("ukryty przycisk wstążki = wyszarzone polecenie w kole", await page.evaluate(() => document.querySelector('.qw .qw-item[data-id="rb-act-qwTest"]')?.getAttribute("aria-disabled") === "true"), "");
    await page.keyboard.press("Escape"); await sleep(250);
    // polecenie zniknęło z wstążki (np. po aktualizacji): zapis wraca do domyślnego wycinka bez błędu
    await page.evaluate(() => document.querySelector('[data-rb-act="qwTest"]').remove());
    await openWheel(page);
    const wb2 = await wheelBy(page);
    check("po zniknięciu przycisku z wstążki wycinek wraca do domyślnego (Filtry), bez błędu", wb2[1] === "filters", wb2);
    await page.keyboard.press("Escape"); await sleep(250);
    check("bez błędów (polecenia wykryte)", errors.length === 0, errors);
    await context.close();
  }
  if (!MOBILE) {
    // użycie przycisku wstążki NIE wprowadza go do „ostatnich” (dolne skosy odpalają się bez potwierdzenia); Wklej jest „Zmienia dane”
    const { context, page, errors } = await open(browser, {});
    await tbl(page, false);
    await page.evaluate(() => {
      const b = document.createElement("button");
      b.type = "button"; b.className = "rb-btn"; b.dataset.rbAct = "qwTest"; b.setAttribute("aria-label", "Testowy przycisk");
      b.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 12h16M12 4v16"/></svg><span>Testowy przycisk</span>';
      document.getElementById("rbPanel-home").appendChild(b);
      b.click();
      const p = document.querySelector('#rbCmds [data-rb-act="paste"]'); p.disabled = false; p.addEventListener("click", (e) => e.stopImmediatePropagation(), true); p.click();
    });
    await openWheel(page);
    const w = await wheelBy(page);
    check("użyty przycisk wstążki (Testowy, Wklej) NIE trafia do „ostatnich” (dolne skosy zostają z puli rejestru)", !Object.values(w).some((id) => id === "rb-act-qwTest" || id === "rb-act-paste") && w[3] && w[5], w);
    await page.keyboard.press("Escape"); await sleep(250);
    await page.evaluate(() => swbQuickWheel.openEditor("default")); await sleep(300);
    const tags = await page.evaluate(() => Object.fromEntries(["rb-act-paste", "rb-act-fillDown", "rb-id-fmtClearBtn", "rb-act-qwTest", "rb-act-note"].map((id) => [id, document.querySelector(`.qwe-opt[data-id="${id}"] .qwe-tag`)?.textContent || ""])));
    check("Wklej, Wypełnij w dół i Wyczyść formatowanie mają w edytorze znacznik „Zmienia dane”, zwykłe wykryte „Bez szybkiego ruchu”", ["rb-act-paste", "rb-act-fillDown", "rb-id-fmtClearBtn"].every((k) => /Zmienia dane/.test(tags[k])) && /Bez szybkiego ruchu/.test(tags["rb-act-qwTest"]) && /Bez szybkiego ruchu/.test(tags["rb-act-note"]), tags);
    check("bez błędów (ostatnie z wstążki)", errors.length === 0, errors);
    await context.close();
  }
  {
    // zapis z poleceniem chwilowo nieznanym: zmiana INNEGO wycinka nie podmienia go na stałe; błąd zapisu daje uczciwy komunikat
    const init = { [KEY]: JSON.stringify({ v: 1, places: { cell: ["copy", "nowe-polecenie", "hide", "edit"] } }) };
    const { context, page, errors } = await open(browser, { init });
    await page.evaluate(() => swbQuickWheel.openEditor("cell")); await sleep(300);
    await page.click(slot(7));
    await page.fill(".qwe-search", "rap");
    await page.click('.qwe-opt[data-id="report"]'); // Raport do NW (zmiana innego wycinka)
    await sleep(200);
    const sv = await saved(page);
    check("zmiana innego wycinka zachowuje w zapisie nieznane polecenie (nowe-polecenie)", !!sv && sv.places?.cell?.[1] === "nowe-polecenie" && sv.places.cell[3] === "report", sv);
    // błąd zapisu: setItem rzuca → komunikat, wycinek bez zmian
    await page.evaluate(() => { Storage.prototype.setItem = function () { throw new DOMException("full", "QuotaExceededError"); }; });
    await page.click(slot(7));
    await page.fill(".qwe-search", "wpis");
    await page.click('.qwe-opt[data-id="entry"]');
    await sleep(200);
    const msg = await page.evaluate(() => document.querySelector(".qwe-live")?.textContent);
    const by = await edBy(page);
    check("pełny localStorage: komunikat o błędzie zapisu zamiast „umieszczono”, wycinek bez zmian", /Nie udało się zapisać/.test(msg || "") && by[7] === "report", { msg, by });
    check("bez błędów (zapis)", errors.length === 0, errors);
    await context.close();
  }
  {
    // fokus po zamknięciu edytora wraca tam, skąd otwarto koło (nie na schowaną zębatkę)
    const { context, page, errors } = await open(browser, {});
    await tbl(page, false);
    await page.evaluate(() => { const b = document.createElement("button"); b.id = "qwFocusBack"; b.textContent = "x"; b.style.cssText = "position:fixed;left:4px;bottom:4px;z-index:1"; document.body.appendChild(b); b.focus(); });
    await openWheel(page);
    const gear = await rectOf(page, ".qw-foot");
    check("zębatka na wskaźniku dokładnym ma co najmniej 36 px (na dotyku 44)", !!gear && (TOUCH ? gear.w >= 44 : gear.w >= 36 && gear.h >= 36), gear);
    if (TOUCH) await page.touchscreen.tap(gear.x, gear.y); else await page.mouse.click(gear.x, gear.y);
    await sleep(450);
    check("edytor otwarty zębatką", await edOpen(page), "");
    await closeEditor(page);
    const fb = await page.evaluate(() => document.activeElement?.id || document.activeElement?.className || document.activeElement?.tagName);
    check("po zamknięciu edytora fokus wraca na element, który go miał przed otwarciem koła", fb === "qwFocusBack", fb);
    check("bez błędów (fokus)", errors.length === 0, errors);
    await context.close();
  }

  // ── dotyk na tablecie: stuknięcie wycinka i polecenia (bez klawiatury ekranowej), cele ≥ 44 px ──
  if (TOUCH) {
    const { context, page, errors } = await open(browser);
    await tbl(page, false);
    await openEditorViaGear(page, 512, 330);
    check("tablet: zębatka (stuknięcie) otwiera edytor", await edOpen(page), "");
    const sizes = await page.evaluate(() => {
      const min = (sel) => Math.min(...[...document.querySelectorAll(sel)].map((e) => { const r = e.getBoundingClientRect(); return Math.round(Math.min(r.width, r.height)); }));
      return { select: min(".qwe-place"), search: min(".qwe-search"), buttons: min(".qwe-btn"), close: min(".qwe-x"), opts: min(".qwe-opt"), slots: min(".qwe .qw-item") };
    });
    check("tablet: wszystkie cele dotyku w edytorze ≥ 44 px", Object.values(sizes).every((v) => v >= 44), sizes);
    await page.touchscreen.tap((await rectOf(page, slot(2))).x, (await rectOf(page, slot(2))).y); await sleep(150);
    check("tablet: stuknięcie wycinka wybiera go i NIE wysuwa klawiatury ekranowej (fokus nie wchodzi do wyszukiwarki)", (await page.evaluate(() => document.querySelector(".qwe-sub").textContent)).includes("prawo") && !(await page.evaluate(() => document.activeElement?.classList.contains("qwe-search"))), "");
    await page.touchscreen.tap((await rectOf(page, '.qwe-opt[data-id="report"]')).x, (await rectOf(page, '.qwe-opt[data-id="report"]')).y); await sleep(250);
    const tb = await edBy(page);
    check("tablet: stuknięcie polecenia ustawia je w wycinku (prawo = Raport, zamiana z lewym)", tb[2] === "report" && tb[6] === "entry" && uniq(Object.values(tb)), tb);
    await drag(page, 1, 7); // palcem: Filtry ↔ Transcribe
    const tb2 = await edBy(page);
    check("tablet: przeciągnięcie palcem zamienia wycinki (Filtry ↔ Spisywanie)", tb2[1] === "transcribe" && tb2[7] === "filters", tb2);
    check("tablet: wycinki mają touch-action: none (palec przeciąga, a nie przewija okno)", (await page.evaluate(() => getComputedStyle(document.querySelector('.qwe .qw-item[data-i="1"]')).touchAction)) === "none", "");
    await page.touchscreen.tap((await rectOf(page, ".qwe-done")).x, (await rectOf(page, ".qwe-done")).y); await sleep(300);
    check("tablet: Gotowe zamyka edytor", !(await page.$(".qwe")), "");
    await context.close();
  }

  // ── ogranicz ruch, język EN, długie podpisy ──
  {
    const { context, page, errors } = await open(browser, { reduced: true });
    await tbl(page, false);
    await openEditorViaGear(page, 700, 400);
    const css = await page.evaluate(() => ({ box: getComputedStyle(document.querySelector(".qwe-box")).transitionDuration, item: getComputedStyle(document.querySelector(".qwe .qw-item")).transitionDuration, ov: getComputedStyle(document.querySelector(".qwe")).transitionDuration }));
    check("ogranicz ruch: okno edytora bez przejść", /^0s(, 0s)*$/.test(css.box) && /^0s(, 0s)*$/.test(css.ov), css);
    if (!TOUCH) {
      await drag(page, 1, 3, { stop: true });
      await page.mouse.up(); await sleep(60);
      check("ogranicz ruch: duch znika od razu po odmowie", (await page.evaluate(() => document.querySelectorAll(".qwe-ghost").length)) === 0, "");
    }
    await page.keyboard.press("Escape"); await sleep(80);
    check("ogranicz ruch: zamknięcie natychmiast", !(await page.$(".qwe")), "");
    check("bez błędów (ogranicz ruch)", errors.length === 0, errors);
    await context.close();
  }
  for (const lang of ["pl", "en"]) {
    const { context, page, errors } = await open(browser, { lang });
    await tbl(page, true);
    await page.evaluate(() => swbQuickWheel.openEditor("col"));
    await sleep(350);
    const walk = [];
    for (const pid of ["cell", "range", "col", "row", "default"]) {
      await page.selectOption(".qwe-place", pid); await sleep(100);
      for (let i = 0; i < 8; i++) {
        await page.focus(slot(i)); await page.keyboard.press("Home"); await page.focus(slot(i)); await sleep(30);
        // podpisy wycinków i listy mieszczą się (nic nie wystaje poza swoje pole)
        const bad = await page.evaluate(() => {
          const out = [];
          const fit = (e, what) => { if (e.scrollWidth > e.clientWidth + 1) out.push(`${what}: „${e.textContent.trim().slice(0, 40)}” ${e.scrollWidth}>${e.clientWidth}`); };
          document.querySelectorAll(".qwe-opt, .qwe-opt-name, .qwe-opt-desc, .qwe-tag, .qwe-sub, .qwe-note, .qwe-btn, .qwe-title, .qwe-lock").forEach((e) => fit(e, e.className));
          const box = document.querySelector(".qwe-box").getBoundingClientRect();
          if (box.right > innerWidth + 1 || box.bottom > innerHeight + 1) out.push("okno wystaje poza ekran");
          const body = document.querySelector(".qwe-body"); if (body.scrollWidth > body.clientWidth + 1) out.push("przewijanie w poziomie");
          return out;
        });
        for (const b of bad) if (!walk.includes(b)) walk.push(b);
      }
    }
    const texts = await page.evaluate(() => ({ title: document.querySelector(".qwe-title").textContent, done: document.querySelector(".qwe-done").textContent, place: document.querySelector(".qwe-cap").textContent }));
    check(`${lang.toUpperCase()}: teksty edytora w języku aplikacji`, lang === "pl" ? /Dostosuj koło/.test(texts.title) && texts.done === "Gotowe" : /Customize the command wheel/.test(texts.title) && texts.done === "Done", texts);
    check(`${lang.toUpperCase()}: żaden podpis, opis ani przycisk nie wystaje poza swoje pole (we wszystkich miejscach)`, walk.length === 0, walk.slice(0, 6));
    // wszystkie podpisy wycinków mają tłumaczenie (brak surowych kluczy qwe…)
    const raw = await page.evaluate(() => /\bqwe[A-Z]\w+/.test(document.querySelector(".qwe").textContent));
    check(`${lang.toUpperCase()}: brak surowych kluczy tłumaczeń w oknie`, !raw, "");
    if (process.env.SHOT_DIR && !TOUCH) { await page.selectOption(".qwe-place", "col"); await sleep(150); await page.screenshot({ path: `${process.env.SHOT_DIR}/editor-${lang}.png` }); }
    check(`${lang.toUpperCase()}: bez błędów`, errors.length === 0, errors);
    await context.close();
  }

  await browser.close();
  return finish(results);
}

function finish(results) {
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-editor (${ENGINE}${MOBILE ? ", telefon" : TOUCH ? ", tablet" : ""}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); results.push({ name: "test przerwany wyjątkiem", ok: false, detail: String(e && e.message).slice(0, 200) }); finish(results); process.exit(1); });

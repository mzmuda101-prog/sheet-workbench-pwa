// quick-wheel-playwright.js — szybkie koło poleceń (app/quick-wheel.js + quick-wheel-sheet.js).
//
// Środkowy przycisk: szybki klik zostawia koło otwarte (wybór kliknięciem po kącie, klik poza kołem zamyka),
// przeciągnięcie i puszczenie wybiera od razu, martwa strefa = nic. Przytrzymane Q (touchpad/iPad): wybór po
// puszczeniu, krótkie Q pisze jak zawsze (odtworzone), w polu edycji Q nie rusza. Esc, „ostatnio użyte”,
// wyszarzone polecenia bez pliku, klamra do okna (także telefon 390 px), ogranicz ruch, fokus po zamknięciu.
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px (tylko klamra, API open i długie podpisy).
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const playwright = require("playwright");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const MOBILE = process.env.MOBILE === "1";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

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
  await sleep(400);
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
const popupOpen = (page) => page.evaluate(() => !!quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden"));
const railKey = (page) => page.evaluate(() => (typeof swbRail !== "undefined" && swbRail.current() ? swbRail.current().key : ""));
const hist = (page) => page.evaluate(() => JSON.parse(localStorage.getItem("swb-quick-wheel-v1") || "[]"));

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const mid = (page, type) => page.mouse[type]({ button: "middle" });

  // ── telefon: klamra do okna, API open(x, y), długie podpisy ──
  if (MOBILE) {
    const { context, page, errors } = await open(browser);
    await page.evaluate(() => {
      window.__long = SwbQuickWheel.createQuickWheel({
        items: Array.from({ length: 8 }, (_, i) => ({ id: "L" + i, label: i % 2 ? "Podsumowanie miesięczne wszystkich oddziałów" : "Extraordinarily-long-unbroken-label-" + i, icon: "<circle cx='12' cy='12' r='8'/>" })),
        recentCount: 0, storageKey: "qw-long-test", holdKey: null, middleButton: false,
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
    await context.close();
  }

  // ── z plikiem ──
  const { context, page, errors } = await open(browser);
  await page.evaluate(() => { window.__dp = null; window.addEventListener("mousedown", (e) => { if (e.button === 1) window.__dp = e.defaultPrevented; }); });

  // układ i środkowy klik
  await page.mouse.move(700, 450);
  await mid(page, "down"); await sleep(100);
  check("środkowy przycisk: mousedown ma preventDefault (bez autoprzewijania)", await page.evaluate(() => window.__dp), "");
  await mid(page, "up");
  await settle(page);
  let a = await info(page);
  check("szybki klik: koło zostaje otwarte", a.state === "open" && a.bodyOpen, a);
  check("8 wycinków, kolejność: 6 stałych + 2 ostatnie (dolne skosy)", a.ids.join() === "search,filters,entry,sort,save,editTools,report,transcribe", a.ids);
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
  await page.keyboard.press("Escape"); await settle(page);

  // klawiatura: strzałki, Enter, fokus wraca
  await page.click("#dataTable tbody tr[data-row-key] td[data-col-index=\"1\"]");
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
  await page.click('#rbCmds [data-rb-panel="panel-aggregation-workbench"], #ribbon [data-rb-panel="panel-aggregation-workbench"]').catch(async () => { await page.evaluate(() => swbQuickWheel.noteUsed("agg")); });
  await sleep(200);
  await page.evaluate(() => swbRail.close && swbRail.close());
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
  await page.click("#dataTable tbody tr[data-row-key] td[data-col-index=\"1\"]");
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
  await page.click("#dataTable tbody tr[data-row-key] td[data-col-index=\"1\"]");
  await page.keyboard.down("q"); await page.keyboard.down("w"); await page.keyboard.up("q"); await page.keyboard.up("w");
  await sleep(250);
  const ed2 = await page.evaluate(() => { const i = document.querySelector("input.cell-editor"); return i ? i.value : null; });
  check("szybkie „qw” (Q w locie): nic nie ginie, koło się nie otwiera", ed2 === "qw" && (await info(page)).state !== "open", ed2);
  await page.keyboard.press("Escape");
  await sleep(150);

  check("bez błędów strony", errors.length === 0, errors);
  await context.close();

  // ── ogranicz ruch ──
  {
    const { context: c2, page: p2, errors: e2 } = await open(browser, { reduced: true });
    await p2.mouse.move(700, 450);
    await mid(p2, "down"); await mid(p2, "up");
    await sleep(60);
    const css = await p2.evaluate(() => {
      const d = getComputedStyle(document.querySelector(".qw-disc")), i = getComputedStyle(document.querySelector(".qw-item")), h = getComputedStyle(document.querySelector(".qw-hlwrap"));
      return { disc: d.transitionDuration, item: i.transitionDuration, hl: h.transitionDuration, tr: d.transform, op: i.opacity };
    });
    check("ogranicz ruch: bez przejść, samo pojawienie", /^0s(, 0s)*$/.test(css.disc) && /^0s(, 0s)*$/.test(css.item) && /^0s(, 0s)*$/.test(css.hl) && css.tr === "matrix(1, 0, 0, 1, 0, 0)" && css.op === "1", css);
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

// quick-wheel-expert-playwright.js — tryb ekspercki koła poleceń (app/quick-wheel.js, opcja `expert`):
// środkowy przycisk (albo Q) + szybki ruch w jedną stronę uruchamia polecenie bez rysowania koła; zawahanie pokazuje koło.
// Sprawdza: opcja wyłączona = koło jak dotąd, szybki ruch na kotwicę (góra) i na polecenie zależne od miejsca (komórka,
// nagłówek), ruch w stronę „ostatnio użytych” i polecenia `danger` otwiera koło zamiast uruchamiać, zawahanie, drobny ruch,
// wypad i powrót, Q, znak przy kursorze (też „ogranicz ruch”) oraz ustawienie w Widok → Tabela (zapis, domyślnie wyłączone).
// ENGINE=webkit — Safari. Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/).

const playwright = require("playwright");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const KEY = "swb-quick-wheel-expert-v1";

async function open(browser, { expert = false, reduced = false, file = true } = {}) {
  const context = await browser.newContext({
    serviceWorkers: "block", viewport: { width: 1440, height: 900 }, reducedMotion: reduced ? "reduce" : "no-preference",
  });
  await context.addInitScript((on) => {
    if (!sessionStorage.getItem("__qwe")) {
      sessionStorage.setItem("__qwe", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true");
      if (on) localStorage.setItem("swb-quick-wheel-expert-v1", "1");
    }
  }, expert);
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
  // dziennik: ile razy koło się pokazało i co zostało wybrane (zdarzenia modułu)
  await page.evaluate(() => {
    window.__opens = 0; window.__picks = [];
    document.addEventListener("quickwheel:open", () => window.__opens++);
    document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert }));
  });
  await sleep(400);
  return { context, page, errors };
}

const state = (page) => page.evaluate(() => document.querySelector(".qw")?.dataset.state || "none");
const log = (page) => page.evaluate(() => ({ opens: window.__opens, picks: window.__picks.slice() }));
const reset = (page) => page.evaluate(() => { window.__opens = 0; window.__picks = []; });
const popupOpen = (page) => page.evaluate(() => !!quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden"));
const flashInfo = (page) => page.evaluate(() => {
  const f = document.querySelector(".qw-flash");
  return f ? { text: f.textContent, shown: f.hasAttribute("data-show"), transform: getComputedStyle(f).transform } : null;
});
const tbl = (page, on) => page.evaluate((o) => { document.getElementById("dataTable").style.pointerEvents = o ? "" : "none"; }, on);

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const mid = (page, type) => page.mouse[type]({ button: "middle" });
  const closeAll = async (page) => { await page.keyboard.press("Escape"); await sleep(150); await page.keyboard.press("Escape"); await sleep(250); };
  /** Szybki ruch: wciśnij, od razu odjedź (kilka kroków, bez pauzy), puść. */
  const flick = async (page, x, y, dx, dy) => {
    await page.mouse.move(x, y);
    await mid(page, "down");
    await page.mouse.move(x + dx, y + dy, { steps: 3 });
    await mid(page, "up");
    await sleep(120);
  };

  // ── opcja wyłączona (domyślnie): zachowanie jak dotąd — koło rysuje się od razu ──
  {
    const { context, page, errors } = await open(browser, { expert: false });
    await tbl(page, false);
    check("ustawienie „Szybki ruch” jest domyślnie wyłączone", (await page.evaluate(() => document.getElementById("qwExpert").checked)) === false && (await page.evaluate((k) => localStorage.getItem(k), KEY)) === null, "");
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await sleep(60);
    check("wyłączone: koło jest widoczne już podczas przeciągania", (await state(page)) === "open", await state(page));
    await mid(page, "up");
    await sleep(300);
    check("wyłączone: puszczenie wybiera Szukaj jak dotąd (bez znaku przy kursorze)", (await popupOpen(page)) && !(await flashInfo(page)) && (await log(page)).picks[0]?.expert === false, await log(page));
    await closeAll(page);
    await reset(page);
    await page.mouse.move(700, 450); await mid(page, "down"); await sleep(80); await mid(page, "up"); await sleep(300);
    check("wyłączone: zwykłe kliknięcie zostawia koło otwarte", (await state(page)) === "open", await state(page));
    await closeAll(page);
    check("wyłączone: bez błędów", errors.length === 0, errors);
    await context.close();
  }

  // ── opcja włączona ──
  {
    const { context, page, errors } = await open(browser, { expert: true });
    await tbl(page, false);
    check("włączone: pole wyboru pokazuje zapisany stan", await page.evaluate(() => document.getElementById("qwExpert").checked), "");

    // szybki ruch w górę = Szukaj (kotwica), koła nie było
    await flick(page, 700, 450, 0, -110);
    let l = await log(page);
    check("szybki ruch w górę uruchamia Szukaj", (await popupOpen(page)) && l.picks.length === 1 && l.picks[0].id === "search" && l.picks[0].expert, l);
    check("szybki ruch: koło nie pojawiło się ani na chwilę (brak zdarzenia otwarcia, tarcza ukryta)", l.opens === 0 && ["none", "closed"].includes(await state(page)), { opens: l.opens, st: await state(page) });
    const f1 = await flashInfo(page);
    check("znak przy kursorze pokazuje nazwę polecenia", f1 && f1.shown && f1.text === "Szukaj", f1);
    await sleep(900);
    const f2 = await flashInfo(page);
    check("znak zanika po ok. 600 ms", f2 && !f2.shown, f2);
    await closeAll(page);

    // zawahanie: koło pojawia się, a gest działa jak zwykłe przeciągnięcie
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await sleep(450);
    check("zawahanie (brak ruchu przez ~220 ms): koło się pojawia", (await state(page)) === "open" && (await log(page)).opens === 1, await state(page));
    await page.mouse.move(700, 450 - 120, { steps: 4 });
    await mid(page, "up");
    await sleep(300);
    l = await log(page);
    check("po zawahaniu przeciągnięcie i puszczenie wybiera po staremu (Szukaj, bez znaku)", (await popupOpen(page)) && l.picks[0]?.id === "search" && !l.picks[0].expert && !(await flashInfo(page))?.shown, l);
    await closeAll(page);

    // szybki wypad, ale potem pauza: koło się pokazuje (zawahanie po ruchu)
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 340, { steps: 3 });
    await sleep(500);
    const paused = await state(page);
    await mid(page, "up");
    await sleep(300);
    check("szybki wypad i długa pauza z wciśniętym przyciskiem: koło się pokazuje", paused === "open", paused);
    await closeAll(page);

    // szybki klik bez ruchu: koło zostaje otwarte (sticky), jak dotąd
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down"); await sleep(60); await mid(page, "up");
    await sleep(300);
    check("szybki klik: koło pojawia się i zostaje otwarte", (await state(page)) === "open" && (await log(page)).opens === 1, await state(page));
    await closeAll(page);

    // drobny ruch (poniżej progu) i puszczenie: też zwykłe koło
    await reset(page);
    await flick(page, 700, 450, 0, -20);
    await sleep(200);
    check("ruch poniżej progu (20 px): koło zostaje otwarte, nic nie uruchomione", (await state(page)) === "open" && (await log(page)).picks.length === 0, { st: await state(page), l: await log(page) });
    await closeAll(page);

    // wypad i powrót do środka: koło + anulowanie po puszczeniu, nic nie uruchomione
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await page.mouse.move(700, 452, { steps: 3 });
    const back = await state(page);
    await mid(page, "up");
    await sleep(300);
    check("wypad i powrót do środka: koło się pokazuje, puszczenie w środku nic nie robi", back === "open" && (await state(page)) === "closed" && (await log(page)).picks.length === 0 && !(await popupOpen(page)), { back, l: await log(page) });

    // ruch w stronę „ostatnio użytych” (SE): koło, nie polecenie
    await reset(page);
    await flick(page, 700, 450, 100, 100);
    await sleep(250);
    l = await log(page);
    check("ruch w stronę „ostatnio użytych” otwiera koło i niczego nie uruchamia", (await state(page)) === "open" && l.picks.length === 0 && l.opens === 1, { st: await state(page), l });
    await closeAll(page);

    // konteksty: komórka (NE = Kopiuj), nagłówek kolumny (NE = Sortuj rosnąco)
    await tbl(page, true);
    await reset(page);
    const cell = await page.evaluate(() => { const b = document.querySelector('#dataTable tbody tr[data-row-key] td[data-col-index="2"]').getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2) }; });
    await flick(page, cell.x, cell.y, 90, -90);
    l = await log(page);
    check("szybki ruch NE nad komórką uruchamia Kopiuj (polecenie zależne od miejsca), bez koła", l.picks.length === 1 && l.picks[0].id === "copy" && l.picks[0].expert && l.opens === 0, l);
    const f3 = await flashInfo(page);
    check("znak po poleceniu kontekstowym ma jego nazwę", f3 && f3.shown && /Kopiuj|Copy/.test(f3.text), f3);
    await sleep(900);
    await reset(page);
    const head = await page.evaluate(() => { const b = document.querySelector('#dataTable tr.header-row th[data-col-index="2"]').getBoundingClientRect(); return { x: Math.round(b.left + b.width / 2), y: Math.round(b.top + b.height / 2) }; });
    await flick(page, head.x, head.y, 90, -90);
    l = await log(page);
    check("szybki ruch NE nad nagłówkiem kolumny uruchamia Sortuj rosnąco", l.picks.length === 1 && l.picks[0].id === "hdrSortAsc" && l.opens === 0, l);
    await tbl(page, false);
    await sleep(900);

    // Q: przytrzymaj Q, szybko ruszyć myszą, puść
    await reset(page);
    await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); });
    await closeAll(page);
    await page.mouse.move(700, 450);
    await page.keyboard.down("q");
    await page.mouse.move(700, 340, { steps: 3 });
    await page.keyboard.up("q");
    await sleep(300);
    l = await log(page);
    check("Q + szybki ruch w górę + puszczenie Q uruchamia Szukaj bez koła", (await popupOpen(page)) && l.picks[0]?.id === "search" && l.picks[0].expert && l.opens === 0, l);
    await closeAll(page);
    await reset(page);
    await page.mouse.move(700, 450);
    await page.keyboard.down("q");
    await sleep(450);
    const qh = await state(page);
    await page.keyboard.up("q");
    await sleep(300);
    check("Q przytrzymane bez ruchu: koło pojawia się jak dotąd, puszczenie w środku nic nie robi", qh === "open" && (await state(page)) === "closed" && (await log(page)).picks.length === 0, qh);

    // przełącznik w ustawieniach: wyłączenie zapisuje się i od razu działa
    await page.evaluate(() => document.getElementById("qwExpert").click());
    check("ustawienie: wyłączenie zapisuje się w pamięci", (await page.evaluate((k) => localStorage.getItem(k), KEY)) === "0", await page.evaluate((k) => localStorage.getItem(k), KEY));
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await sleep(60);
    const off = await state(page);
    await mid(page, "up");
    await sleep(250);
    check("po wyłączeniu w ustawieniach koło znów rysuje się od razu", off === "open", off);
    await closeAll(page);
    check("włączone: bez błędów", errors.length === 0, errors);
    await context.close();
  }

  // ── ustawienie: włączenie zapisuje się ──
  {
    const { context, page } = await open(browser, { expert: false });
    await page.evaluate(() => document.getElementById("qwExpert").click());
    check("ustawienie: włączenie zapisuje się w pamięci", (await page.evaluate((k) => localStorage.getItem(k), KEY)) === "1", "");
    await tbl(page, false);
    await flick(page, 700, 450, 0, -110);
    check("po włączeniu w ustawieniach szybki ruch działa od razu (bez przeładowania)", (await log(page)).picks[0]?.expert === true && (await log(page)).opens === 0, await log(page));
    await closeAll(page);
    await context.close();
  }

  // ── danger i „ostatnie” w samym module (osobne koło, własne polecenia) ──
  {
    const { context, page, errors } = await open(browser, { file: false });
    await page.evaluate(() => {
      window.__got = [];
      const mk = (id, extra) => ({ id, label: id, ...extra });
      window.__w = SwbQuickWheel.createQuickWheel({
        anchors: [mk("top"), mk("bottom")],
        items: [mk("ne"), mk("e", { danger: true }), mk("w"), mk("nw", { disabled: () => true })],
        pool: [mk("r1"), mk("r2")], storageKey: "qw-expert-mod", middleButton: false, holdKey: null, expert: true,
        onPick: (it, info) => window.__got.push({ id: it.id, expert: !!info.expert }),
      });
    });
    const probe = async (dx, dy) => {
      await page.evaluate(() => { window.__got = []; });
      await page.mouse.move(700, 450);
      await page.evaluate(() => window.__w.open({ x: 700, y: 450, mode: "drag", stealth: true }));
      await page.mouse.move(700 + dx, 450 + dy, { steps: 3 });
      await page.evaluate(([x, y]) => window.__w.release(x, y, "pointer"), [700 + dx, 450 + dy]);
      await sleep(250);
      return { got: await page.evaluate(() => window.__got), st: await page.evaluate(() => document.querySelector(".qw")?.dataset.state) };
    };
    const keep = async () => { await page.evaluate(() => window.__w.close()); await sleep(250); };
    let r = await probe(0, -110);
    check("moduł: kotwica (góra) uruchamia się szybkim ruchem", r.got.length === 1 && r.got[0].id === "top" && r.got[0].expert, r);
    r = await probe(0, 110);
    check("moduł: kotwica (dół) uruchamia się szybkim ruchem", r.got.length === 1 && r.got[0].id === "bottom" && r.got[0].expert, r);
    r = await probe(-110, 0);
    check("moduł: polecenie kontekstowe (W) uruchamia się szybkim ruchem", r.got.length === 1 && r.got[0].id === "w", r);
    r = await probe(110, 0);
    check("moduł: polecenie z danger: true NIE uruchamia się szybkim ruchem, otwiera koło", r.got.length === 0 && r.st === "open", r);
    await keep();
    r = await probe(100, 100);
    check("moduł: „ostatnio użyte” (SE) nie uruchamia się szybkim ruchem, otwiera koło", r.got.length === 0 && r.st === "open", r);
    await keep();
    r = await probe(-80, -80);
    check("moduł: wyszarzone polecenie (NW) nie uruchamia się, otwiera koło", r.got.length === 0 && r.st === "open", r);
    await keep();
    check("moduł: bez błędów", errors.length === 0, errors);
    await context.close();
  }

  // ── „ogranicz ruch”: znak bez przesunięcia ──
  {
    const { context, page } = await open(browser, { expert: true, reduced: true });
    await tbl(page, false);
    await flick(page, 700, 450, 0, -110);
    const f = await flashInfo(page);
    check("ogranicz ruch: znak pojawia się bez przesunięcia (transform: none)", f && f.shown && f.transform === "none", f);
    await sleep(900);
    const g = await flashInfo(page);
    check("ogranicz ruch: znak zanika", g && !g.shown, g);
    await closeAll(page);
    await context.close();
  }

  await browser.close();
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-expert (${ENGINE}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); process.exit(1); });

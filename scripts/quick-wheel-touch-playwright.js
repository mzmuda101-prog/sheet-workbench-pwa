// quick-wheel-touch-playwright.js — koło poleceń na dotyku: stuknięcie DWOMA palcami na tablecie (iPad bez myszy).
//
// Zasady (decyzja Mateusza): telefon = koła nie ma; tablet dotykowy = stuknięcie dwoma palcami naraz otwiera koło
// między palcami (dwa dotknięcia w ≤ 60 ms, oba puszczone w ≤ 250 ms, ruch każdego < 10 px), wybór stuknięciem wycinka.
// Palce, które się ruszają / trzymają dłużej / jest ich trzy / przeglądarka przejęła gest (przewijanie, powiększanie)
// — nic nie otwierają i nic nie psują. Zdarzenia: syntetyczne PointerEvent (oba silniki) + prawdziwy dotyk przez CDP
// (Chromium). Czego tu NIE ma: prawdziwego iPada (czasy dotyku iPadOS, Safari nie wystawia CDP).
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:4175/). ENGINE=webkit — Safari.

const playwright = require("playwright");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// profil urządzenia udawany przez matchMedia (Playwright hasTouch nie przestawia „pointer: coarse”)
async function open(browser, { w = 1024, h = 768, coarse = true, fine = false, file = true } = {}) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: w, height: h }, hasTouch: true, isMobile: ENGINE === "chromium" });
  await context.addInitScript(([c, f]) => {
    const real = window.matchMedia.bind(window);
    window.matchMedia = (q) => {
      const m = real(q);
      const over = q === "(pointer: coarse)" ? c : q === "(any-pointer: fine)" ? f : null;
      return over === null ? m : new Proxy(m, { get: (t, k) => (k === "matches" ? over : typeof t[k] === "function" ? t[k].bind(t) : t[k]) });
    };
    if (!sessionStorage.getItem("__qwt")) { sessionStorage.setItem("__qwt", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true"); }
  }, [coarse, fine]);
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

const state = (page) => page.evaluate(() => {
  const root = document.querySelector(".qw"), d = document.querySelector(".qw-disc")?.getBoundingClientRect();
  return { open: root?.dataset.state === "open", cx: d ? (d.left + d.right) / 2 : 0, cy: d ? (d.top + d.bottom) / 2 : 0 };
});

// dwa (lub więcej) palce jako syntetyczne PointerEvent: opisujemy zdarzenia z czasem (ms od startu)
function gesture(page, steps) {
  return page.evaluate(async (st) => {
    const t0 = performance.now();
    for (const s of st) {
      const wait = s.at - (performance.now() - t0);
      if (wait > 0) await new Promise((r) => setTimeout(r, wait));
      const target = document.elementFromPoint(s.x, s.y) || document.body;
      target.dispatchEvent(new PointerEvent(s.type, { pointerType: s.kind || "touch", pointerId: s.id, isPrimary: s.id === 1, clientX: s.x, clientY: s.y, bubbles: true, cancelable: true, composed: true, button: 0 }));
    }
  }, steps);
}
const tap2 = (over = {}) => [
  { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerdown", id: 2, x: 680, y: 420, at: 15, ...(over.second || {}) },
  { type: "pointerup", id: 1, x: 600, y: 400, at: over.up1 ?? 80 }, { type: "pointerup", id: 2, x: 680, y: 420, at: over.up2 ?? 90 },
];

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });

  const { context, page, errors } = await open(browser);
  const probe = await page.evaluate(() => ({ coarse: matchMedia("(pointer: coarse)").matches, fine: matchMedia("(any-pointer: fine)").matches, side: Math.min(screen.width, screen.height) }));
  check("profil: tablet dotykowy (coarse, bez myszy, krótszy bok ≥ 700)", probe.coarse && !probe.fine && probe.side >= 700, probe);

  // stuknięcie dwoma palcami
  await gesture(page, tap2());
  await sleep(350);
  let st = await state(page);
  check("stuknięcie dwoma palcami otwiera koło", st.open, st);
  check("koło w środku między palcami (640, 410)", Math.abs(st.cx - 640) < 3 && Math.abs(st.cy - 410) < 3, st);
  // wybór stuknięciem wycinka (prawdziwy dotyk): N = Szukaj
  await page.touchscreen.tap(640, 410 - 100);
  await sleep(400);
  check("stuknięcie wycinka wybiera polecenie (Szukaj → okno szukania)", (await state(page)).open === false && (await page.evaluate(() => !quickSearchPopupEl.classList.contains("hidden"))), "");
  await page.keyboard.press("Escape"); await sleep(250);

  // to samo pointerup, które kończy gest, nie wybiera wycinka w świeżo otwartym kole
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 150, y: 120, at: 0 }, { type: "pointerdown", id: 2, x: 200, y: 140, at: 10 },
    { type: "pointerup", id: 1, x: 150, y: 120, at: 70 }, { type: "pointerup", id: 2, x: 200, y: 140, at: 80 },
  ]);
  await sleep(350);
  st = await state(page);
  check("gest przy krawędzi (koło przesunięte do środka): zostaje otwarte, nic nie wybrało", st.open && (await page.evaluate(() => quickSearchPopupEl.classList.contains("hidden"))), st);
  await page.keyboard.press("Escape"); await sleep(250);

  // nie otwiera
  await gesture(page, tap2({ second: { at: 150 }, up1: 220, up2: 230 })); await sleep(300);
  check("drugi palec po > 60 ms: nic", !(await state(page)).open, "");
  await gesture(page, tap2({ up1: 450, up2: 460 })); await sleep(300);
  check("palce trzymane > 250 ms: nic (przytrzymanie)", !(await state(page)).open, "");
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerdown", id: 2, x: 680, y: 420, at: 15 },
    { type: "pointermove", id: 1, x: 600, y: 440, at: 40 }, { type: "pointermove", id: 2, x: 680, y: 460, at: 50 },
    { type: "pointerup", id: 1, x: 600, y: 440, at: 90 }, { type: "pointerup", id: 2, x: 680, y: 460, at: 100 },
  ]); await sleep(300);
  check("palce przesunięte o 40 px (przewijanie dwoma palcami): nic", !(await state(page)).open, "");
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerdown", id: 2, x: 680, y: 420, at: 15 },
    { type: "pointermove", id: 1, x: 560, y: 400, at: 40 }, { type: "pointermove", id: 2, x: 720, y: 420, at: 50 },
    { type: "pointerup", id: 1, x: 560, y: 400, at: 90 }, { type: "pointerup", id: 2, x: 720, y: 420, at: 100 },
  ]); await sleep(300);
  check("palce się rozchodzą (powiększanie): nic", !(await state(page)).open, "");
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerdown", id: 2, x: 680, y: 420, at: 15 },
    { type: "pointercancel", id: 1, x: 600, y: 400, at: 40 }, { type: "pointercancel", id: 2, x: 680, y: 420, at: 45 },
  ]); await sleep(300);
  check("przeglądarka przejęła gest (pointercancel): nic", !(await state(page)).open, "");
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerdown", id: 2, x: 680, y: 420, at: 15 }, { type: "pointerdown", id: 3, x: 640, y: 480, at: 25 },
    { type: "pointerup", id: 1, x: 600, y: 400, at: 80 }, { type: "pointerup", id: 2, x: 680, y: 420, at: 85 }, { type: "pointerup", id: 3, x: 640, y: 480, at: 90 },
  ]); await sleep(300);
  check("trzy palce: nic", !(await state(page)).open, "");
  await gesture(page, [{ type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerup", id: 1, x: 600, y: 400, at: 60 }]); await sleep(300);
  check("jeden palec: nic", !(await state(page)).open, "");
  await gesture(page, tap2().map((s) => ({ ...s, kind: "mouse" }))); await sleep(300);
  check("dwa „pointery” myszy nie są stuknięciem dwoma palcami", !(await state(page)).open, "");
  // dwa osobne stuknięcia jednym palcem po sobie to nie gest
  await gesture(page, [
    { type: "pointerdown", id: 1, x: 600, y: 400, at: 0 }, { type: "pointerup", id: 1, x: 600, y: 400, at: 40 },
    { type: "pointerdown", id: 2, x: 680, y: 420, at: 80 }, { type: "pointerup", id: 2, x: 680, y: 420, at: 120 },
  ]); await sleep(300);
  check("dwa szybkie stuknięcia po kolei (podwójne stuknięcie): nic", !(await state(page)).open, "");

  // prawdziwy dotyk (CDP, Chromium): stuknięcie, przewijanie i powiększanie dwoma palcami
  if (ENGINE === "chromium") {
    const cdp = await context.newCDPSession(page);
    const touch = (type, pts) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: pts.map((p, i) => ({ x: p[0], y: p[1], id: i + 1 })) });
    await touch("touchStart", [[600, 400], [680, 420]]);
    await sleep(70);
    await touch("touchEnd", []);
    await sleep(400);
    st = await state(page);
    check("CDP, prawdziwy dotyk: stuknięcie dwoma palcami otwiera koło", st.open && Math.abs(st.cx - 640) < 3, st);
    await page.keyboard.press("Escape"); await sleep(250);

    const top0 = await page.evaluate(() => document.getElementById("tableWrap").scrollTop);
    await touch("touchStart", [[600, 600], [680, 600]]);
    for (let i = 1; i <= 10; i++) { await touch("touchMove", [[600, 600 - i * 25], [680, 600 - i * 25]]); await sleep(16); }
    await touch("touchEnd", []);
    await sleep(500);
    const top1 = await page.evaluate(() => document.getElementById("tableWrap").scrollTop);
    check("CDP: przewijanie dwoma palcami działa i nie otwiera koła", top1 > top0 && !(await state(page)).open, { top0, top1 });

    const sc0 = await page.evaluate(() => visualViewport.scale);
    await cdp.send("Input.synthesizePinchGesture", { x: 600, y: 400, scaleFactor: 1.8, relativeSpeed: 400 }).catch(() => {});
    await sleep(500);
    const sc1 = await page.evaluate(() => visualViewport.scale);
    check("CDP: powiększanie dwoma palcami działa jak bez koła i nie otwiera koła", !(await state(page)).open && sc1 >= sc0, { sc0, sc1 });
  }
  check("bez błędów strony", errors.length === 0, errors);
  await context.close();

  // wyłączone: z myszą (iPad z Magic Keyboard / komputer) i na telefonie
  {
    const o2 = await open(browser, { fine: true });
    await gesture(o2.page, tap2()); await sleep(300);
    check("z myszą/gładzikiem (any-pointer: fine) stuknięcie dwoma palcami jest wyłączone", !(await state(o2.page)).open, "");
    await o2.context.close();
    const o3 = await open(browser, { w: 390, h: 844 });
    await gesture(o3.page, tap2()); await sleep(300);
    check("telefon (390 px, dotyk): stuknięcie dwoma palcami nie otwiera koła", !(await state(o3.page)).open, "");
    await o3.page.mouse.move(200, 400);
    await o3.page.mouse.down({ button: "middle" }); await o3.page.mouse.up({ button: "middle" }); await sleep(300);
    check("telefon: środkowy przycisk (klawiatura/mysz Bluetooth) też nie otwiera koła", !(await state(o3.page)).open, "");
    await o3.page.keyboard.down("q"); await sleep(400); await o3.page.keyboard.up("q"); await sleep(200);
    check("telefon: przytrzymane Q też nie", !(await state(o3.page)).open, "");
    check("telefon: bez błędów", o3.errors.length === 0, o3.errors);
    await o3.context.close();
  }
  await browser.close();

  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-touch (${ENGINE}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); process.exit(1); });

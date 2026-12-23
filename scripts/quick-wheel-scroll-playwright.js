// quick-wheel-scroll-playwright.js — przewijanie długiego opisu w środku koła poleceń.
// Kółko myszy i touchpad (zdarzenie wheel) przewijają opis tylko nad środkiem, płynnie; palec w środku przewija 1:1;
// przy krawędzi, za którą jest więcej tekstu, opis zanika (data-fade); krótki opis wygląda jak dawniej.
// Przewijanie nie zamyka koła, nie zmienia wycinka i nie wybiera polecenia; strona pod kołem stoi.
// ENGINE=chromium|webkit; REDUCED=1 — „ogranicz ruch” (przewijanie od razu). APP_URL jak w innych testach koła.
const playwright = require("playwright");
require("./evaluate-reply.cjs");
const { hold, step } = require("./page-clock.js");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
let cur = null; // strona, na której trwa test: sleep() przesuwa JEJ zegar (page-clock.js)
const sleep = (ms) => step(cur, ms, ".qw");
const LONG = Array.from({ length: 14 }, (_, i) => `Zdanie numer ${i + 1} długiego opisu, które nie mieści się w środku koła.`).join(" ");

(async () => {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: JSON.stringify(detail) });
  for (const reduced of [false, true]) {
    const tag = reduced ? "ogranicz ruch: " : "";
    const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1180, height: 820 }, reducedMotion: reduced ? "reduce" : "no-preference", hasTouch: true });
    await context.addInitScript(() => { if (!sessionStorage.getItem("__qw")) { sessionStorage.setItem("__qw", "1"); localStorage.clear(); localStorage.setItem("introPlayed", "true"); } });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL + "?sample=300", { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await page.waitForTimeout(300);
    await hold(page);
    cur = page;

    await page.evaluate((long) => {
      window.__picked = [];
      window.__w = SwbQuickWheel.createQuickWheel({
        anchors: [], pool: [], storageKey: "qw-scroll-test", holdKey: null, middleButton: false,
        items: () => [{ id: "long", label: "Długi", desc: long, hint: "Cmd+L" }, { id: "short", label: "Krótki", desc: "Krótki opis." }],
        onPick: (it) => window.__picked.push(it.id),
      });
      window.__w.open({ x: 590, y: 410, mode: "sticky" });
    }, LONG);
    await sleep(300);
    const geo = await page.evaluate(() => { const r = document.querySelector(".qw-disc").getBoundingClientRect(); return { cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2, R: r.width / 2 }; });
    const st = () => page.evaluate(() => { const d = document.querySelector(".qw-tip-desc"); return { on: document.querySelector(".qw-center").hasAttribute("data-tip"), top: Math.round(d.scrollTop), max: d.scrollHeight - d.clientHeight, fade: d.dataset.fade || "", label: document.querySelector(".qw-center-txt").textContent, open: document.querySelector(".qw").dataset.state, picked: window.__picked.length, pageY: scrollY, fs: getComputedStyle(d).fontSize }; });
    const slot = async (id) => { // środek wycinka z danym poleceniem
      const b = await page.evaluate((i) => { const r = document.querySelector(`.qw-item[data-id="${i}"]`).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }, id);
      return b;
    };
    const long = await slot("long");
    await page.mouse.move(long.x, long.y, { steps: 4 });
    await sleep(560);
    let a = await st();
    check(tag + "długi opis: pokazuje się, zanika na dole, zaczyna od góry, czcionka bez zmian", a.on && a.fade === "b" && a.top === 0 && a.max > 20 && a.fs === "10.5px", a);

    await page.mouse.move(geo.cx + geo.R * 0.5, geo.cy - geo.R * 0.5, { steps: 3 }); // poza środkiem, nad wycinkiem „long”
    await page.mouse.move(long.x, long.y);
    await page.mouse.wheel(0, 120);
    await sleep(300);
    let b = await st();
    check(tag + "kółko poza środkiem nie przewija opisu", b.top === 0, b);

    await page.mouse.move(geo.cx, geo.cy, { steps: 6 }); // do środka: opis zostaje
    await sleep(150);
    a = await st();
    check(tag + "po zjechaniu do środka opis i wycinek zostają", a.on && a.label === "Długi", a);
    await page.mouse.wheel(0, 60);
    if (!reduced) { await sleep(40); const mid = await st(); check("kółko: ruch płynny (po chwili jeszcze nie na miejscu)", mid.top < 60 || mid.top === 0, mid); }
    await sleep(500);
    b = await st();
    check(tag + "kółko w środku przewija opis w dół, dół i góra zanikają, koło otwarte, nic nie wybrane, strona stoi", b.top > 30 && b.fade === "tb" && b.open === "open" && b.picked === 0 && b.pageY === 0 && b.on && b.label === "Długi", b);
    await page.mouse.wheel(0, 3000);
    await sleep(900);
    b = await st();
    check(tag + "przewinięcie do końca: zanika tylko góra", b.top >= b.max - 1 && b.fade === "t", b);
    await page.mouse.wheel(0, -3000);
    await sleep(900);
    b = await st();
    check(tag + "przewinięcie z powrotem na początek: zanika tylko dół", b.top === 0 && b.fade === "b", b);
    await page.mouse.wheel(0, 2);
    await sleep(100);

    // zmiana polecenia: nowy opis od góry, krótki bez zanikania
    await page.mouse.wheel(0, 3000); await sleep(700);
    const shortP = await slot("short");
    await page.mouse.move(shortP.x, shortP.y, { steps: 6 });
    await sleep(560);
    b = await st();
    check(tag + "krótki opis: bez zanikania, bez przewijania, od góry", b.on && b.label === "Krótki" && b.fade === "" && b.max <= 1 && b.top === 0, b);
    await page.mouse.move(geo.cx, geo.cy, { steps: 6 });
    await page.mouse.wheel(0, 200); await sleep(300);
    b = await st();
    check(tag + "krótki opis w środku: kółko nic nie robi, koło zostaje", b.top === 0 && b.open === "open" && b.picked === 0, b);
    await page.mouse.move(long.x, long.y, { steps: 6 });
    await sleep(560);
    b = await st();
    check(tag + "powrót do długiego: opis znów od góry", b.top === 0 && b.fade === "b", b);

    // dotyk: palec z wycinka do środka i przeciąganie
    const touch = (type, x, y) => page.evaluate(([t, px, py]) => window.dispatchEvent(new PointerEvent(t, { pointerType: "touch", pointerId: 7, isPrimary: true, clientX: px, clientY: py, bubbles: true, button: 0, buttons: t === "pointerup" ? 0 : 1 })), [type, x, y]);
    await touch("pointerdown", long.x, long.y);
    await touch("pointermove", long.x, long.y);
    await sleep(560);
    await touch("pointermove", geo.cx, geo.cy + 12);
    await sleep(120);
    for (let i = 1; i <= 5; i++) { await touch("pointermove", geo.cx, geo.cy + 12 - i * 8); await sleep(16); }
    b = await st();
    check(tag + "dotyk: przeciągnięcie palcem w środku przewija opis 1:1 (40 px = 40 px)", b.on && Math.abs(b.top - 40) <= 2 && b.label === "Długi", b);
    await touch("pointerup", geo.cx, geo.cy - 28);
    await sleep(100);
    b = await st();
    check(tag + "dotyk: puszczenie palca w środku nie wybiera i nie zamyka koła", b.open === "open" && b.picked === 0, b);

    check(tag + "bez błędów strony", errors.length === 0, errors);
    await page.screenshot({ path: `/tmp/qw-shots/scroll-${ENGINE}${reduced ? "-rm" : ""}.png` }).catch(() => {});
    await context.close();
  }
  await browser.close();
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-scroll (${ENGINE}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
})().catch((e) => { console.error(e); process.exit(1); });

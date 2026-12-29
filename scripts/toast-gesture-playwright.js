// toast-gesture-playwright.js — dymki palcem, myszą i klawiaturą (app/toast-stack.js, wspólny moduł Sheet + Docs;
// ten plik też jest identyczny w obu repo).
// Czeka na stan, nie na czas. ENGINE=webkit — Safari (tam dotyk jest udawany zdarzeniami, w Chromium prawdziwy z CDP).
const pw = require("playwright");
require("./evaluate-reply.cjs");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:4175/";
const ENGINE = process.env.ENGINE || "chromium";
const PHONE = { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 };
const LONG = "Nic nie wklejono: filtr ukrywa część wierszy, a w schowku jest o 12 wierszy więcej, niż widać. Wyczyść filtr lub szukanie i wklej ponownie, a potem sprawdź wynik i zapisz.";
let failed = 0;
const check = (name, ok, info) => { if (!ok) failed++; console.log(`${ok ? "✓" : "✗"} [${ENGINE}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };

/** Otwarty plik i zaznaczone dwa znaki w polu, które ma je zachować (Sheet: pole obok tabeli, Docs: akapit). */
async function openEditor(page) {
  if (await page.evaluate(() => typeof loadSampleFile === "function")) {
    await page.evaluate(() => loadSampleFile());
    await page.waitForSelector(CELL);
    await page.evaluate(() => {
      const i = Object.assign(document.createElement("input"), { id: "probe", value: "abcdef" });
      i.style.cssText = "position:fixed;left:0;top:50%;z-index:9";
      document.body.append(i);
    });
  } else {
    await page.evaluate(() => composeUi.createNew("blank"));
    await page.waitForSelector(PARA);
    await page.click(PARA);
    await page.keyboard.insertText("abcdef");
    await page.waitForFunction((p) => document.querySelector(p).textContent.includes("abcdef"), PARA);
  }
  await aim(page);
}
const CELL = "#dataTable tbody td[data-col-index]", PARA = ".docx-editable-p";
const aim = (page) => page.evaluate((PARA) => {
  const i = /** @type {any} */ (document.getElementById("probe"));
  if (i) { i.focus(); i.setSelectionRange(2, 4); return; }
  const p = /** @type {any} */ (document.querySelector(PARA));
  /** @type {any} */ (p.closest("[contenteditable=true]") || p).focus();
  const text = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let n = text.nextNode();
  while (n && n.data.length < 4) n = text.nextNode();
  getSelection().setBaseAndExtent(n, 2, n, 4);
}, PARA);

/** Miejsce, z którego F6 prowadzi prosto do dymka. */
const startRegion = (page) => page.click(`${CELL}, ${PARA}`);

async function finger(page) {
  const cdp = ENGINE === "chromium" ? await page.context().newCDPSession(page) : null;
  const names = { down: "touchStart", move: "touchMove", up: "touchEnd" };
  const send = (type, x, y, at) => cdp
    ? cdp.send("Input.dispatchTouchEvent", { type: names[type], touchPoints: type === "up" ? [] : [{ x, y }], ...(at && { timestamp: at / 1000 }) })
    : page.evaluate(([type, x, y, at]) => {
      if (type === "down") window.__hit = document.elementFromPoint(x, y);
      const o = { pointerId: 7, pointerType: "touch", bubbles: true, cancelable: true, clientX: x, clientY: y };
      const ev = new PointerEvent(`pointer${type}`, o);
      if (at) Object.defineProperty(ev, "timeStamp", { value: at });
      window.__hit.dispatchEvent(ev);
    }, [type, x, y, at]);
  // przeglądarka oddaje ruch palca raz na klatkę: pomiar dopiero po niej
  const frame = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  let at = [0, 0];
  return {
    down: (x, y) => { at = [x, y]; return send("down", x, y); },
    by: (dy) => { at[1] += dy; return send("move", ...at); },
    up: () => send("up", ...at),
    async to(dy) { await this.by(dy); await frame(); },
    /** Szybki ruch: `steps` kroków co 16 ms. Czas niosą zdarzenia, więc zajęty serwer go nie spowolni. */
    async flick(x, y, dy, steps = 3) {
      const t0 = Date.now();
      await send("down", x, y, t0);
      for (let i = 1; i <= steps; i++) await send("move", x, y + dy * i / steps, t0 + 16 * i);
      await send("up", x, y + dy, t0 + 16 * steps + 2);
    },
  };
}
const clear = (page) => page.evaluate(() => { document.querySelectorAll(".toast").forEach((x) => x.remove()); _lastMergeToast = null; toastNudged = true; });
/** Nic się nie rusza. */
const still = (page) => page.waitForFunction(() => !toastRaf && !document.getElementById("toastContainer").getAnimations({ subtree: true }).length);
/** Klawiatura ekranowa na niby: widoczny kawałek strony od `top`, wysoki na `height`; bez argumentów = schowana. */
const keyboard = (page, top, height) => page.evaluate(([top, height]) => {
  const vv = /** @type {any} */ (visualViewport);
  delete vv.offsetTop; delete vv.height;
  if (height) for (const [k, v] of [["offsetTop", top], ["height", height]]) Object.defineProperty(vv, k, { configurable: true, value: v });
  vv.dispatchEvent(new Event("resize"));
}, [top, height]);
const live = (page) => page.evaluate(() => liveToasts().length);
const box = (page, n = 0) => page.evaluate((n) => { const r = liveToasts()[n]?.getBoundingClientRect(); return r && { x: r.left + 60, y: r.top + r.height / 2, top: r.top, bottom: r.bottom, h: r.height }; }, n);
const show = async (page, msg, type, opts) => { await page.evaluate(([m, t, o]) => { window.undone = 0; toast(m, t, { duration: 60000, ...o, onAction: () => { window.undone++; } }); }, [msg, type, opts || {}]); await still(page); };
const gone = (page, n = 0) => page.waitForFunction((n) => document.querySelectorAll(".toast").length === n, n, { timeout: 4000 }).then(() => true, () => false);
/** Mgła: przy której krawędzi ją widać, gdy już się ustali (góra, dół). `at` = najpierw przewiń treść (1 = koniec). */
const fog = async (page, at) => {
  if (at !== undefined) await page.evaluate((at) => { const b = document.querySelector(".toast-body"); b.scrollTop = at * (b.scrollHeight - b.clientHeight); return new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); }, at);
  await still(page);
  return page.evaluate(() => { const c = getComputedStyle(document.querySelector(".toast-body")); return c.maskImage === "none" ? "brak" : ["--fog-top", "--fog-bottom"].map((k) => (parseFloat(c.getPropertyValue(k)) > 10 ? 1 : 0)).join(""); });
};
const opened = (page, yes = true) => page.waitForFunction((yes) => document.querySelector(".toast-more")?.getAttribute("aria-expanded") === String(yes) && !toastRaf, yes, { timeout: 4000 }).then(() => true, () => false);

async function touchPart(browser) {
  const ctx = await browser.newContext({ ...PHONE, locale: "pl-PL", serviceWorkers: "block" });
  await ctx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await openEditor(page);
  await clear(page);
  const f = await finger(page);
  const keep = () => page.evaluate(() => { const a = /** @type {any} */ (document.activeElement); return JSON.stringify([a.id || a.className, a.selectionStart ?? getSelection().anchorOffset, a.selectionEnd ?? getSelection().focusOffset, scrollX, scrollY, ...[...document.querySelectorAll(".table-wrap, .doc-viewport")].map((e) => e.scrollTop)]); });
  const before = await keep();
  const keeps = (name, now) => check(`${name}: kursor, zaznaczenie, przewinięcie i fokus bez zmian`, now === before, { before, now });

  // u góry: w górę wyrzucam, w dół wyciągam. up = w stronę krawędzi
  for (const [edge, up] of [["góra", -1], ["nad dolnym paskiem", 1]]) {
    if (up > 0) await page.addStyleTag({ content: ".toast-container { top: auto !important; bottom: 90px !important; }" });
    const n = (s) => `${edge}: ${s}`;

    await show(page, "Zapisano plik", "success", { action: "Cofnij" });
    let a = await box(page);
    await f.down(a.x, a.y); await f.by(6 * up); await f.to(10 * up);
    const b1 = await box(page); await f.to(17 * up); const b2 = await box(page);
    check(n("dymek idzie za palcem 1:1"), Math.abs(b2.top - b1.top - 17 * up) < 0.6 && Math.abs(b1.top - a.top - 10 * up) < 0.6, { a, b1, b2 });
    await f.by(-15 * up); await f.by(-12 * up); await f.up(); await still(page);
    check(n("niedociągnięty wraca na miejsce"), Math.abs((await box(page))?.top - a.top) < 0.6, await box(page));

    await f.down(a.x, a.y); for (let i = 0; i < 6; i++) await f.by(-20 * up); await f.to(0);
    const r = await box(page);
    check(n("bez niczego więcej do pokazania stawia opór"), Math.abs(r.top - a.top) > 5 && Math.abs(r.top - a.top) < 60 && Math.abs(r.h - a.h) < 1, { a, r });
    await f.up(); await still(page);
    check(n("i wraca, nic nie rozwijając"), Math.abs((await box(page)).top - a.top) < 0.6 && !(await page.evaluate(() => !!document.querySelector(".is-expanded"))), await box(page));

    await f.flick(a.x, a.y, 30 * up);
    const fly = await page.evaluate(() => { const t = document.querySelector(".toast"); return !t || t.classList.contains("out"); });
    check(n("krótki szybki ruch wyrzuca, „Cofnij” się nie wykonuje"), fly && await gone(page) && (await page.evaluate(() => window.undone)) === 0, { fly });

    await show(page, "Zapisano plik", "success");
    await f.flick(a.x, a.y, 30 * up, 1);
    check(n("machnięcie oddane jako jeden ruch też wyrzuca"), await gone(page), await box(page));
    await clear(page);

    // klawiatura ekranowa: widać tylko kawałek strony (na iPhonie `fixed` o tym nie wie)
    await show(page, "Wpisano do wiersza 6", "success", { action: "Cofnij" });
    const rest = await box(page);
    const seen = [];
    for (const top of [0, 150]) { // 150 = Safari przesunęło stronę do pola
      await keyboard(page, top, 391); await still(page);
      const b = await box(page);
      seen.push({ top: b.top - top, bottom: top + 391 - b.bottom });
    }
    check(n("nad klawiaturą ekranową widać cały dymek"), seen.every((x) => x.top >= 0 && x.bottom >= 0), seen);
    await keyboard(page); await still(page);
    check(n("po schowaniu klawiatury dymek wraca na miejsce"), Math.abs((await box(page)).top - rest.top) < 0.6, [rest, await box(page)]);
    await clear(page);

    // złapanie w locie: dymek wyrzucany, zatrzymany w pół drogi. Klatki przychodzą co 16 ms z zegara testu,
    // a czas gestu niosą zdarzenia: na zajętym serwerze jedna klatka trwała dłużej niż cały lot i nie było czego łapać.
    await show(page, "Zapisano plik", "success");
    const home = await box(page);
    const caught = await page.evaluate(async ([x, y, up]) => {
      const el = liveToasts()[0], raf = window.requestAnimationFrame;
      let now = performance.now();
      performance.now = () => now;
      window.requestAnimationFrame = (f) => raf.call(window, () => f(now));
      const frame = () => new Promise((r) => { now += 16; window.requestAnimationFrame(r); });
      const ev = (t, dy, at) => { const e = new PointerEvent(`pointer${t}`, { pointerId: 3, pointerType: "touch", bubbles: true, clientX: x, clientY: y + dy }); Object.defineProperty(e, "timeStamp", { value: at }); el.dispatchEvent(e); };
      const top = () => el.getBoundingClientRect().top;
      ev("down", 0, 0); ev("move", 8 * up, 2); ev("move", 30 * up, 4); ev("move", 34 * up, 24); ev("up", 34 * up, 24);
      const t0 = top();
      await frame();
      const out = el.classList.contains("out");
      ev("down", 34 * up, 40);
      const t1 = top();
      for (let i = 0; i < 4; i++) await frame();
      const t2 = top();
      ev("up", 34 * up, 104);
      window.requestAnimationFrame = raf;
      delete (/** @type {any} */ (performance).now);
      return { out, alive: el.isConnected && !el.classList.contains("out"), hold: Math.abs(t2 - t1) < 0.6, on: (t1 - t0) * up > 0 };
    }, [a.x, a.y, up]);
    await still(page);
    check(n("wyrzucony da się złapać w locie i zostaje"), caught.out && caught.alive && caught.hold && caught.on && Math.abs((await box(page))?.top - home.top) < 0.6, caught);
    await clear(page);

    // długi tekst + szczegóły
    await show(page, LONG, "warning", { action: "Cofnij", details: "Wiersze 14–25" });
    check(n("zwinięty nie ma mgły"), await fog(page) === "brak", await fog(page));
    a = await box(page);
    const cut = () => page.evaluate(() => { const m = document.querySelector(".toast-msg"), d = document.querySelector(".toast-details"); return { cut: m.scrollHeight > m.clientHeight + 2, details: d.getBoundingClientRect().height > 10, open: document.querySelector(".toast-more").getAttribute("aria-expanded") }; });
    const c0 = await cut();
    const free = await page.evaluate(() => { const r = document.querySelector(".toast-icon").getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
    const far = (r) => up < 0 ? r.bottom : r.top;
    await f.down(free.x, free.y); await f.by(-6 * up); await f.to(-20 * up); const g1 = await box(page); await f.to(-15 * up); const g2 = await box(page);
    check(n("rozwijany brzeg idzie za palcem 1:1"), Math.abs(far(g2) - far(g1) + 15 * up) < 0.6 && Math.abs(far(g1) - far(a) + 20 * up) < 0.6, { a, g1, g2 });
    await f.by(-15 * up); await f.up(); await still(page);
    const c1 = await cut();
    check(n("rozwinięty w całości nie ma mgły"), await fog(page) === "brak", await fog(page));
    check(n("pociągnięcie pokazuje pełny tekst i szczegóły"), c0.cut && !c0.details && c0.open === "false" && !c1.cut && c1.details && c1.open === "true", { c0, c1 });
    const e = await page.evaluate(() => { const r = document.querySelector(".toast-icon").getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
    await f.flick(e.x, e.y, 36 * up);
    check(n("rozwinięty też wylatuje od szybkiego ruchu"), await gone(page), await live(page));

    // bardzo długi: zostawia miejsce, przewija się w środku i nie myli krawędzi następnym
    await show(page, LONG.repeat(12), "error"); await page.evaluate(() => document.querySelector(".toast-more").click()); await still(page);
    const huge = await page.evaluate(() => { const r = document.querySelector(".toast").getBoundingClientRect(), b = document.querySelector(".toast-body"); return { in: r.top >= 0 && r.bottom <= innerHeight, part: r.height / innerHeight, scroll: b.scrollHeight > b.clientHeight && getComputedStyle(b).overflowY === "auto" }; });
    check(n("bardzo długi dymek przewija się w środku i nie zajmuje całego ekranu"), huge.in && huge.scroll && huge.part < 0.7, huge);
    const fogs = [await fog(page), await fog(page, 0.5), await fog(page, 1), await fog(page, 0)];
    check(n("mgła tylko przy krawędzi, za którą jest jeszcze treść"), fogs.join() === "01,11,10,01", fogs);
    await show(page, "Następny", "warning");
    const next = await page.evaluate(() => ({ lift: toastLift, all: liveToasts().map((x) => { const r = x.getBoundingClientRect(); return [r.top, r.bottom]; }) }));
    check(n("następny staje przy tej samej krawędzi, oba na ekranie"), next.lift === -up && next.all.length === 2 && next.all.every((x) => x[0] >= 0 && x[1] <= PHONE.viewport.height) && (up < 0 ? next.all[1][0] >= next.all[0][1] : next.all[1][1] <= next.all[0][0]), next);
    await clear(page);

    // stos
    for (const [m, t] of [["A", "warning"], ["B", "error"], ["C", "warning"]]) await show(page, m, t);
    a = await box(page);
    await f.down(a.x, a.y); await f.by(-6 * up); await f.to(-30 * up);
    const last = await page.evaluate(() => liveToasts().map((x) => { const r = x.getBoundingClientRect(); return [r.top, r.bottom]; }));
    await f.by(-30 * up); await f.up(); await still(page);
    const list = await page.evaluate(() => liveToasts().map((x) => { const r = x.getBoundingClientRect(); return [r.top, r.bottom]; }));
    check(n("stos rośnie za palcem i rozkłada się bez nakładania"), Math.abs(far({ top: Math.min(...last.map((x) => x[0])), bottom: Math.max(...last.map((x) => x[1])) }) - far(a)) > 30 && list.length === 3 && list.every((x, i) => !i || (up < 0 ? x[0] >= list[i - 1][1] : x[1] <= list[i - 1][0])), { last, list });
    const mid = await box(page, 1);
    await f.flick(mid.x, mid.y, 30 * up);
    check(n("z rozłożonego stosu wylatuje tylko ten pod palcem"), await gone(page, 2) && (await page.evaluate(() => liveToasts().map((x) => x.querySelector(".toast-msg").textContent).join(""))) === "CA", await live(page));
    await still(page);
    keeps(n("wyrzucanie i rozwijanie"), await keep());
    await f.down(200, 600); await f.up(); await still(page);
    check(n("stuknięcie obok składa stos"), await page.evaluate(() => !toastStackOpen && liveToasts()[1].classList.contains("is-behind")), null);
    await aim(page); // tamto stuknięcie trafiło w tabelę albo tekst
    a = await box(page);
    await f.down(a.x, a.y); await f.up(); await still(page);
    check(n("stuknięcie w stos rozkłada go"), await page.evaluate(() => toastStackOpen), null);
    await clear(page);

    // przyciski
    for (const [m, t] of [["A", "warning"], ["B", "error"]]) await show(page, m, t, { action: "Cofnij" });
    const btn = await page.evaluate(() => { const r = liveToasts()[0].querySelector(".toast-action").getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
    await f.down(btn.x, btn.y); await f.by(8 * up); await f.by(3 * up); await f.by(-8 * up); await f.up(); await still(page);
    check(n("ruch zaczęty na przycisku go nie klika"), (await page.evaluate(() => window.undone)) === 0 && (await live(page)) === 2, await page.evaluate(() => window.undone));
    await page.waitForFunction(() => performance.now() - toastDragEnd > 360);
    await page.touchscreen.tap(btn.x, btn.y);
    await gone(page, 1);
    check(n("przycisk działa od pierwszego stuknięcia, także na złożonym stosie"), (await page.evaluate(() => window.undone)) === 1 && (await live(page)) === 1, await page.evaluate(() => window.undone));
    await clear(page);
  }

  // trzymany nie znika; puszczony wraca do odliczania
  await page.evaluate(() => toast("Krótki", "warning", { duration: 250 }));
  const s = await box(page);
  await f.down(s.x, s.y); await page.waitForTimeout(700);
  check("trzymany palcem nie znika", (await live(page)) === 1, await live(page));
  await f.up();
  check("puszczony znika sam", await gone(page), await live(page));
  await page.evaluate((m) => toast(m, "warning", { duration: 250 }), LONG);
  await page.evaluate(() => document.querySelector(".toast-more").click());
  await page.waitForTimeout(700);
  check("rozwinięty nie znika", (await live(page)) === 1, await live(page));
  await clear(page);

  keeps("przyciski i przytrzymanie", await keep());

  // Sheet: w Spisywaniu na telefonie dymek stoi nad dolnym paskiem, nie na nim ani u góry
  if (await page.evaluate(() => typeof openTranscribe === "function")) {
    await page.evaluate(() => openTranscribe());
    await page.waitForSelector(".tr-bar", { state: "visible" });
    await clear(page); await show(page, "Komunikat", "warning");
    const t = await page.evaluate(() => [liveToasts()[0].getBoundingClientRect().bottom, document.querySelector(".tr-bar").getBoundingClientRect().top, toastLift]);
    check("Spisywanie: dymek nad dolnym paskiem, wyrzuca się w dół", t[0] <= t[1] && t[1] - t[0] < 40 && t[2] === -1, t);
    await page.evaluate(() => closeTranscribe());
    await clear(page);
  }

  for (let i = 0; i < 14; i++) await page.evaluate(([m, i]) => toast(m + i, "warning", { duration: 60000 }), [LONG, i]);
  await page.evaluate(() => setToastStack(true)); await still(page);
  const fit = await page.evaluate(() => liveToasts().every((x) => { const r = x.getBoundingClientRect(); return r.top >= 0 && r.bottom <= innerHeight; }));
  check("14 dymków naraz mieści się na ekranie", fit, null);
  await clear(page);

  // stojący palec to nie kursor: nic się samo nie rozwija
  await show(page, LONG, "warning");
  check("dotyk: najechanie nie działa", await page.evaluate(() => {
    const b = document.querySelector(".toast-body"), r = b.getBoundingClientRect();
    b.dispatchEvent(new PointerEvent("pointermove", { pointerId: 9, pointerType: "touch", bubbles: true, clientX: r.left + 20, clientY: r.top + 20 }));
    return typeof toastDwell === "number" && !toastDwell;
  }), null);
  await clear(page);

  // ogranicz ruch: samo przenikanie
  await page.emulateMedia({ reducedMotion: "reduce" });
  await show(page, "Spokojnie", "success");
  {
    const a = await box(page);
    await f.flick(a.x, a.y, 40);
    const x = await page.evaluate(async () => { const el = document.querySelector(".toast"); if (!el) return { ok: true }; const y = el.getBoundingClientRect().top; await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))); return { ok: !el.isConnected || Math.abs(el.getBoundingClientRect().top - y) < 0.6 }; });
    check("ogranicz ruch: dymek przenika bez lotu", x.ok && await gone(page), x);
  }
  await ctx.close();
}

async function mousePart(browser) {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 800 }, locale: "pl-PL", serviceWorkers: "block" });
  await ctx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await openEditor(page);
  await clear(page);
  await show(page, LONG, "info", { details: "Wiersze 14–25" });
  await page.click(".toast-more"); await still(page);
  check("mysz: strzałka rozwija", await page.evaluate(() => { const m = document.querySelector(".toast-msg"); return m.scrollHeight <= m.clientHeight + 2 && document.querySelector(".toast-details").offsetHeight > 10; }), null);
  await page.click(".toast-close");
  check("mysz: ✕ zamyka także zwykłą informację", await gone(page), null);
  check("mysz: kursor zostaje w polu", (await page.evaluate(() => { const a = /** @type {any} */ (document.activeElement); return a.selectionStart ?? getSelection().anchorOffset; })) === 2, null);

  // rozwinięty i zostawiony: następne znikają o czasie, kliknięcie obok go zwija i też znika
  await show(page, LONG, "info", { duration: 1500, details: "Wiersze 14–25" });
  await page.click(".toast-more"); await still(page);
  await page.evaluate(() => toast("Nowa informacja", "info", { duration: 250 }));
  check("mysz: nowa informacja nie podmienia rozwiniętej, którą ktoś czyta", await page.evaluate(() => liveToasts().length === 2 && !!document.querySelector(".toast.is-expanded")), await live(page));
  await page.evaluate(() => { for (const m of ["A", "B", "C"]) toast(m, "warning", { duration: 250 }); });
  await page.mouse.move(300, 500);
  check("mysz: rozwinięty nie zatrzymuje następnych", await gone(page, 1) && await page.evaluate(() => liveToasts()[0]._t.open), await live(page));
  await startRegion(page); await still(page);
  check("mysz: kliknięcie obok zwija, potem dymek sam znika", await page.evaluate(() => !document.querySelector(".toast.is-expanded")) && await gone(page), await live(page));
  await clear(page);

  // kursor, który stanął na uciętym tekście
  const at = (sel, dx = 0.5) => page.evaluate(([sel, dx]) => { const r = document.querySelector(sel).getBoundingClientRect(); return [r.left + r.width * dx, r.top + r.height / 2]; }, [sel, dx]);
  const armed = () => page.evaluate(() => typeof toastDwell !== "number" || !!toastDwell);
  await show(page, LONG, "warning", { action: "Cofnij", details: "Wiersze 14–25" });
  check("mysz: przejechanie przez tekst i przeciąganie nic nie robią", await page.evaluate(() => {
    const b = document.querySelector(".toast-body"), r = b.getBoundingClientRect();
    const move = (to, x, buttons = 0) => { to.dispatchEvent(new PointerEvent("pointermove", { pointerType: "mouse", bubbles: true, clientX: x, clientY: r.top + 20, buttons })); return typeof toastDwell === "number" && !!toastDwell; };
    const over = move(b, r.left + 10); move(b, r.left + 90);
    const off = move(document.body, 10), drag = move(b, r.left + 10, 1);
    move(document.body, 10);
    return over && !off && !drag && !toastBox.querySelector(".is-expanded");
  }), null);
  for (const sel of [".toast-more", ".toast-close", ".toast-action", ".toast-icon"]) {
    await page.mouse.move(...await at(sel));
    check(`mysz: ${sel} nie rozwija`, !(await armed()), null);
  }
  await page.evaluate(() => {
    const all = [...document.querySelectorAll(".toast button")], y = () => all.map((b) => b.getBoundingClientRect().top), from = y();
    window.__run = 0; window.__on = true;
    const look = () => { y().forEach((v, i) => { window.__run = Math.max(window.__run, Math.abs(v - from[i])); }); if (window.__on) requestAnimationFrame(look); };
    look();
  });
  await page.mouse.move(...await at(".toast-body", 0.3));
  check("mysz: kursor na tekście rozwija go razem ze szczegółami", await opened(page) && await page.evaluate(() => { const m = document.querySelector(".toast-msg"); return m.scrollHeight <= m.clientHeight + 2 && document.querySelector(".toast-details").offsetHeight > 10; }), null);
  await page.mouse.move(...await at(".toast-action"));
  check("mysz: na przycisku zostaje rozwinięty, a przyciski stoją w miejscu", await opened(page) && await page.evaluate(() => { window.__on = false; return window.__run < 1; }), await page.evaluate(() => window.__run));
  await page.mouse.move(300, 500);
  check("mysz: po zjechaniu się zwija", await opened(page, false), null);
  await clear(page);

  // otworzył go sam kursor: strzałka (mysz, Enter) najpierw przypina, potem zwija
  for (const how of ["kliknięcie", "Enter"]) {
    const arrow = async () => {
      if (how === "Enter") { await page.focus(".toast-more"); await page.keyboard.press("Enter"); return; }
      await page.mouse.move(...await at(".toast-more")); await page.mouse.down(); await page.mouse.up();
    };
    await show(page, LONG, "warning", { details: "Wiersze 14–25" });
    await page.mouse.move(...await at(".toast-body", 0.3)); await opened(page);
    await arrow(); await still(page);
    const pinned = await opened(page);
    await page.mouse.move(300, 500); await still(page);
    check(`mysz: ${how} na strzałce przypina dymek otwarty kursorem, po zjechaniu zostaje`, pinned && await page.evaluate(() => liveToasts()[0]._t.open), pinned);
    await arrow();
    check(`mysz: drugie (${how}) zwija`, await opened(page, false), null);
    if (how !== "Enter") {
      // zegar strony: nasz odlicza po tym od najechania, więc gdy minie, tamten już zadziałał
      const rest = async () => { await page.mouse.move(...await at(".toast-body", 0.3)); await page.evaluate(() => new Promise((r) => setTimeout(r, 400))); await still(page); return page.evaluate(() => liveToasts()[0]._t.open); };
      const back = await rest();
      await page.mouse.move(300, 500);
      const again = await rest();
      check("mysz: zwinięty strzałką otwiera się od kursora dopiero po zjechaniu", !back && again, { back, again });
    }
    await page.mouse.move(300, 500);
    await clear(page);
  }

  // stos: kursor trzyma otwarty tylko ten dymek, na którym stoi (w obie strony)
  for (let i = 0; i < 3; i++) await show(page, LONG + i, "warning");
  const only = [];
  for (const n of [0, 1, 2, 1, 0]) {
    const p = await page.evaluate((n) => { const r = liveToasts()[n]._t.body.getBoundingClientRect(); return [r.left + 60, r.top + r.height / 2]; }, n);
    await page.mouse.move(p[0], p[1]);
    if (!only.length) { await page.waitForFunction(() => toastStackOpen && !toastRaf); const q = await box(page, n); await page.mouse.move(q.x, q.y); }
    await page.waitForFunction((n) => liveToasts()[n]._t.open && !toastRaf, n, { timeout: 4000 }).catch(() => {});
    only.push(await page.evaluate(() => { const el = document.querySelectorAll(".toast:hover")[0]; return liveToasts().map((x) => (x._t.open ? (x === el ? "X" : "o") : "-")).join(""); }));
  }
  check("mysz: w stosie otwarty jest tylko dymek pod kursorem", only.join() === "X--,-X-,--X,-X-,X--", only);
  await page.mouse.move(300, 500);
  await clear(page);

  // kółko: tylko wnętrze długiego dymka, także na jego końcu
  const under = () => page.evaluate(() => [scrollX, scrollY, ...[...document.querySelectorAll(".table-wrap, .doc-viewport")].map((e) => e.scrollTop)].join());
  await show(page, LONG.repeat(12), "error");
  await page.mouse.move(...await at(".toast-body", 0.3));
  await opened(page);
  const still0 = await under();
  for (const dy of [120, 9000, 400]) await page.mouse.wheel(0, dy);
  await page.waitForFunction(() => { const b = document.querySelector(".toast-body"); return b.scrollTop >= b.scrollHeight - b.clientHeight - 1; }, null, { timeout: 4000 }).catch(() => {});
  check("mysz: kółko dojeżdża do końca, mgła zostaje tylko u góry, pod spodem nic się nie rusza", await fog(page) === "10" && await under() === still0, [await fog(page), still0, await under()]);
  check("mysz: kółko poza treścią długiego dymka nic nie przewija", await page.evaluate(() => [".toast-icon", ".toast-close"].every((s) => !document.querySelector(s).dispatchEvent(new WheelEvent("wheel", { deltaY: 50, bubbles: true, cancelable: true })))), null);
  await page.mouse.move(300, 500);
  check("mysz: zwinięty znów pokazuje początek, bez mgły", await opened(page, false) && await fog(page) === "brak" && await page.evaluate(() => document.querySelector(".toast-body").scrollTop) === 0, await fog(page));

  await page.emulateMedia({ reducedMotion: "reduce" });
  await page.evaluate(() => { new MutationObserver(() => { window.__steps = (window.__steps || 0) + (document.querySelector(".toast-body").style.height ? 1 : 0); }).observe(document.querySelector(".toast-body"), { attributes: true }); });
  await page.mouse.move(...await at(".toast-body", 0.3));
  check("ogranicz ruch: kursor rozwija od razu, bez animacji", await opened(page) && await page.evaluate(() => !window.__steps && getComputedStyle(document.querySelector(".toast-body")).transitionDuration === "0s"), await page.evaluate(() => window.__steps));
  await page.emulateMedia({ reducedMotion: null });
  await page.mouse.move(300, 500);
  await clear(page);

  await startRegion(page);
  await show(page, LONG, "info", { duration: 3000 });
  await page.keyboard.press("F6");
  check("klawiatura: F6 wchodzi do dymka", await page.evaluate(() => document.activeElement?.className === "toast-more"), await page.evaluate(() => document.activeElement?.className));
  await page.keyboard.press("Enter"); await still(page);
  check("klawiatura: Enter rozwija", await page.evaluate(() => document.querySelector(".toast-more")?.getAttribute("aria-expanded") === "true"), null);
  await page.keyboard.press("Escape");
  check("klawiatura: Esc zamyka, fokus wraca do pracy", await gone(page) && await page.evaluate(() => document.activeElement !== document.body && !toastBox.contains(document.activeElement)), await page.evaluate(() => document.activeElement?.outerHTML.slice(0, 80)));

  await show(page, "Jeden", "error");
  const regions = await page.evaluate(() => { const el = document.querySelector(".toast"); let n = 0; for (let x = el; x; x = x.parentElement) if (x.matches("[aria-live], [role=alert], [role=status], [role=log]")) n++; return n + el.querySelectorAll("[aria-live], [role=alert], [role=status]").length; });
  check("czytnik: jeden obszar „na żywo” na dymek", regions === 1, regions);
  await ctx.close();
}

(async () => {
  const browser = await pw[ENGINE].launch();
  await touchPart(browser);
  await mousePart(browser);
  await browser.close();
  console.log(failed ? `✗ ${failed} niezaliczonych` : "wszystko przeszło");
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("✗", e); process.exit(1); });

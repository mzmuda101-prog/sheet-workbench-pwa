// @ts-check
// toast-stack.js — zachowanie dymków: stos, gest palcem, rozwijanie, czas znikania, klawiatura.
// WSPÓLNY moduł Sheet Workbench + Documents Workbench: ten plik i styles/toast-stack.css mają być
// IDENTYCZNE w obu repo (jak quick-wheel.js). Zmianę robi się w jednym i kopiuje 1:1.
//
// Aplikacja (toast() w core.js) buduje dymek: .toast > .toast-icon + .toast-body > .toast-msg, przyciski
// .toast-action, i woła:
//   toastAdd(el, ms, { details, plain })  pokaż na `ms`; details = szczegóły po rozwinięciu; plain = ✕ tylko dla
//                                         myszy i klawiatury (palcem się wyrzuca)
//   toastTouched(el, ms, details)         treść się zmieniła: zmierz od nowa, zegar od początku
//   toastClose(el)                        zamknij (przycisk, kod)
//
// Kierunki zależą od krawędzi, przy której stoją dymki (toastLift: 1 = góra, -1 = dół). Położenie dymka to jedna
// liczba `x` w pikselach: ujemna = w stronę krawędzi (wyrzucanie), 0..extra = rozwinięcie, dalej opór. Stos ma tak
// samo `toastQ`: 0 = złożony, 1 = rozłożony. Palec zmienia te liczby 1:1, po puszczeniu kończy sprężyna z prędkością
// palca. Wszystko rysuje toastPlace(), więc każdy ruch da się złapać w dowolnej chwili.

const TOAST_GAP = 8, TOAST_PEEK = 10, TOAST_VISIBLE = 3;
const TOAST_SLOP = 6; // px: mniej = stuknięcie
const TOAST_DIST = 40; // px: tyle wystarczy pociągnąć powoli
const TOAST_FLICK = 0.3; // px/ms: szybki ruch wystarczy krótki
const TOAST_DWELL_MS = 300, TOAST_JITTER = 4; // tyle ms kursor stoi na tekście (drży najwyżej o tyle px), zanim dymek się rozwinie
const TOAST_REST_MS = 1600; // po puszczeniu / zjechaniu myszą dymek wisi jeszcze co najmniej tyle

const toastBox = /** @type {HTMLElement} */ (document.getElementById("toastContainer"));
const toastCalm = matchMedia("(prefers-reduced-motion: reduce)");
let toastStackOpen = false;
let toastQ = 0, toastQV = 0, toastQMoving = false;
let toastSpread = 1; // o ile px rośnie stos przy rozkładaniu
let toastLift = -1;
let toastShift = 0; // przesunięcie całego stosu do widocznego kawałka strony (klawiatura ekranowa)
let toastNudge = false, toastNudged = false; // jednorazowa podpowiedź „to stos, da się rozłożyć”
let toastMouse = false; // mysz RUSZYŁA się nad dymkami
let toastPointer = "mouse";
let toastDwell = 0, toastDwellX = 0, toastDwellY = 0;
/** @type {any} */ let toastShut = null; // zwinięty strzałką: kursor go nie otworzy, dopóki z niego nie zjedzie
/** @type {any} */ let toastDrag = null;
let toastDragEnd = -1e9;
let toastRaf = 0, toastFrameAt = 0;
/** @type {any} */ let toastFocusBack = null;

const toastAll = () => /** @type {any[]} */ ([...toastBox.children]).filter((el) => el._t);
/** Żywe dymki, najnowszy pierwszy; dymek pod palcem nie traci miejsca, gdy przyjdzie nowy. */
function liveToasts() {
  const list = toastAll().filter((el) => !el.classList.contains("out")).reverse();
  if (toastDrag?.order) {
    const at = (el) => { const i = toastDrag.order.indexOf(el); return i < 0 ? 1e3 : i; };
    list.sort((a, b) => at(a) - at(b));
  }
  return list;
}

// ── rozmiary i miejsca ───────────────────────────────────────────────────────────────────────
/** Wysokość zwinięta, pełna i czy jest co rozwijać. Czyta układ, więc tylko po zmianie treści lub szerokości. */
function toastMeasure(el) {
  const T = el._t;
  el.style.height = T.body.style.height = T.body.style.maxHeight = "";
  el.classList.remove("is-more", "is-expanded", "is-scroll", "is-wide");
  const msg = T.body.querySelector(".toast-msg");
  T.more.hidden = true;
  const cut = () => msg.scrollHeight > msg.clientHeight + 2;
  if (cut()) el.classList.toggle("is-wide", !!el.querySelector(".toast-action")); // najpierw przyciski pod tekst, dopiero potem ucinanie
  T.more.hidden = !T.details.textContent && !cut();
  el.classList.toggle("is-more", !T.more.hidden);
  T.h = el.offsetHeight;
  T.full = T.h;
  if (!T.more.hidden) {
    el.classList.add("is-expanded");
    T.full = Math.max(T.h, el.offsetHeight);
    T.bodyFull = T.body.offsetHeight;
    el.classList.remove("is-expanded");
  }
  T.dirty = false;
}

/** Krawędź z CSS (kontener ma zawsze zerową wysokość, więc długi dymek jej nie zmieni) i miejsce od niej w głąb ekranu.
    Nie zerować wysokości na chwilę do pomiaru: Safari na iPhonie gubi wtedy kliknięcie „Cofnij” (symulator, iOS 18.6).
    `fixed` nie wie o klawiaturze ekranowej: stos przesuwa się do tego, co naprawdę widać. */
function toastDock() {
  const top = parseFloat(getComputedStyle(toastBox).top), page = innerHeight;
  if (!toastDrag) toastLift = top < page / 2 ? 1 : -1;
  toastBox.classList.toggle("is-top", toastLift > 0);
  const vv = window.visualViewport;
  const all = !vv || vv.scale > 1.01; // powiększona strona: jak dotąd
  const from = all ? 0 : vv.offsetTop, to = all ? page : from + vv.height;
  const shift = toastLift > 0 ? from : Math.min(0, to - TOAST_GAP - top);
  for (const el of toastAll()) if (el._t.y !== null) el._t.y += toastShift - shift; // dojeżdża, nie skacze
  toastShift = shift;
  toastBox.style.translate = shift ? `0 ${shift}px` : "";
  return toastLift > 0 ? to - top - shift : top + shift - from;
}

function layoutToasts() {
  const all = toastAll();
  if (!all.length) { toastStackOpen = toastMouse = false; toastQ = toastQV = 0; toastSync(); return; }
  const list = liveToasts();
  const avail = toastDock() - 24;
  const most = Math.round(avail * 0.6); // rozwinięty zostawia miejsce na pracę i następne dymki
  if (list.length < 2) { toastStackOpen = false; if (!toastDrag) toastQ = toastQV = 0; }
  list.forEach((el) => { if (el._t.dirty) toastMeasure(el); });
  let y = 0, last = 0, over = 0;
  list.forEach((el, i) => {
    const T = el._t;
    const need = T.h + Math.min(T.full - T.h, 60);
    // rozłożone nie mieszczą się na ekranie: reszta zostaje schowana pod ostatnim i wychodzi, gdy zrobi się miejsce
    T.over = i > 0 && (over > 0 || y + need > avail) ? ++over : 0;
    T.y0 = i * TOAST_PEEK * (toastNudge ? 2 : 1);
    T.y1 = T.over ? last + Math.min(T.over, TOAST_VISIBLE - 1) * TOAST_PEEK : y;
    T.extra = Math.max(0, Math.min(T.full, avail - y, most) - T.h);
    T.range = -1;
    T.cap = T.extra < T.full - T.h ? T.bodyFull - (T.full - T.h - T.extra) : 0; // za długi: treść się przewija
    if (T.open) { if (!T.extra) T.open = false; if (!T.moving && toastDrag?.el !== el) T.x = T.extra; }
    if (!T.over) { last = y; y += T.h + (T.open ? T.extra : 0) + TOAST_GAP; }
  });
  const peek = Math.min(list.length, TOAST_VISIBLE) - 1;
  toastSpread = Math.max(1, (over ? last + list[list.length - over - 1]._t.h : y - TOAST_GAP) - (list[0]?._t.h || 0) - peek * TOAST_PEEK);
  toastPlace(true);
  toastSync();
}

/** Rysuje stan. `glide` = układ się zmienił: dymek dojeżdża z miejsca, w którym go widać. */
function toastPlace(glide = false) {
  const list = liveToasts();
  const h0 = list[0] ? list[0]._t.h : 0;
  const q = toastQ, q01 = Math.min(1, Math.max(0, q));
  let push = 0; // o tyle rosnące dymki odsuwają następne
  let edge = h0;
  list.forEach((el, i) => {
    const T = el._t;
    const grow = Math.min(T.extra, Math.max(0, T.x));
    const behind = i > 0 && (q < 0.25 || T.over > 0);
    T.at = T.y0 + (T.y1 + push - T.y0) * q;
    if (!T.over) push += grow - (T.open ? T.extra : 0);
    const h = T.over ? list[i - T.over]._t.h : T.h + grow;
    el.style.scale = String(T.over ? 1 - 0.05 * Math.min(2, T.over) * q01 - 0.05 * i * (1 - q01) : 1 - 0.05 * i * (1 - q01));
    el.style.height = i > 0 && (q < 1 || T.over) ? `${h0 + (h - h0) * q01}px` : ""; // schowany = rozmiar przedniego, jak w Sonnerze
    el.style.zIndex = String(list.length - i);
    el.classList.toggle("is-behind", behind);
    el.classList.toggle("is-hidden", (q <= 0 && i >= TOAST_VISIBLE) || T.over >= TOAST_VISIBLE);
    el.toggleAttribute("inert", q >= 1 && T.over > 0);
    const between = grow > 0 && grow < T.extra;
    el.classList.toggle("is-expanded", grow > 0);
    el.classList.toggle("is-scroll", grow > 0 && !between && T.cap > 0);
    // rosnący do góry: przyciski z pierwszego rzędu stoją tam, gdzie były, kursor ich nie goni
    for (const b of el.querySelectorAll(el.matches(".is-wide, .toast-stack") ? ".toast-more, .toast-close" : "button")) b.style.translate = grow > 0 && toastLift < 0 ? `0 ${grow.toFixed(2)}px` : "";
    T.body.style.height = between ? `${T.bodyFull - (T.full - T.h - grow)}px` : "";
    T.body.style.maxHeight = grow > 0 && T.cap ? `${T.cap}px` : "";
    T.more.setAttribute("aria-expanded", String(T.open));
    toastFog(el, grow > 0 && T.cap > 0);
    edge = Math.max(edge, T.at + T.h + grow);
  });
  for (const el of toastAll()) {
    const T = el._t;
    const y = toastLift * (T.at + (T.x < 0 ? T.x : Math.max(0, T.x - T.extra)));
    if (glide && T.y !== null && !toastCalm.matches) { T.c = T.y - y; if (Math.abs(T.c) < 0.5) T.c = 0; }
    if (T.enter) { T.enter = false; T.c = toastCalm.matches ? 0 : -toastLift * 16; }
    T.y = y + T.c;
    el.style.translate = T.y ? `0 ${T.y.toFixed(2)}px` : "";
    const gone = Math.max(0, -T.x) / Math.max(T.h, 1);
    el.style.opacity = T.fade ? "0" : T.x < 0 ? String(gone < 1 ? 1 - 0.6 * gone : Math.max(0, 0.4 * (2 - gone))) : "";
  }
  toastBox.style.setProperty("--toast-reach", `${Math.max(edge, h0)}px`);
  toastBox.classList.toggle("is-open", toastStackOpen);
  if (glide) toastRun();
}

/** Mgła przy krawędzi, za którą jest jeszcze treść (za długi dymek). Zakres przewijania mierzy raz po zmianie układu. */
function toastFog(el, long = true) {
  const T = el._t;
  if (long && T.range < 0 && el.classList.contains("is-scroll")) { T.range = T.body.scrollHeight - T.body.clientHeight; T.top = T.body.scrollTop; }
  el.classList.toggle("is-long", long);
  el.classList.toggle("fog-top", long && T.top > 1);
  el.classList.toggle("fog-bottom", long && (T.range < 0 || T.top < T.range - 1));
}

// ── ruch ─────────────────────────────────────────────────────────────────────────────────────
/** Sprężyna: krok `dt` sekund; zwraca [położenie, prędkość px/s]. Liczona po 4 ms, więc długa klatka jej nie rozbuja. */
function toastSpring(x, v, to, dt, zeta) {
  const w = 18;
  for (let left = dt; left > 0; left -= 0.004) {
    const h = Math.min(left, 0.004);
    v += (-w * w * (x - to) - 2 * zeta * w * v) * h;
    x += v * h;
  }
  return [x, v];
}
function toastRun() {
  if (toastRaf) return;
  toastFrameAt = performance.now();
  toastRaf = requestAnimationFrame(toastFrame);
}
function toastFrame(now) {
  const dt = Math.max(0, now - toastFrameAt) / 1000;
  toastFrameAt = Math.max(now, toastFrameAt);
  toastRaf = 0;
  let busy = false;
  for (const el of toastAll()) {
    const T = el._t;
    if (T.fly) {
      T.v *= 1 + Math.min(1, dt * 8); // wylatuje z prędkością palca i lekko przyspiesza
      T.x += T.v * dt;
      if (T.x < -2 * T.h) { el.remove(); continue; }
      busy = true;
    } else if (T.moving) {
      const to = T.open ? T.extra : 0;
      [T.x, T.v] = toastSpring(T.x, T.v, to, dt, T.peek ? 1 : 0.8);
      if (Math.abs(T.x - to) < 0.3 && Math.abs(T.v) < 10) { T.x = to; T.v = 0; T.moving = false; } else busy = true;
    }
    if (T.c && toastDrag?.el !== el) {
      [T.c, T.cv] = toastSpring(T.c, T.cv, 0, dt, 1);
      if (Math.abs(T.c) < 0.3 && Math.abs(T.cv) < 10) T.c = T.cv = 0; else busy = true;
    }
  }
  if (toastQMoving) {
    const to = toastStackOpen ? 1 : 0;
    [toastQ, toastQV] = toastSpring(toastQ, toastQV, to, dt, 0.8);
    if (Math.abs(toastQ - to) * toastSpread < 0.3 && Math.abs(toastQV) * toastSpread < 10) { toastQ = to; toastQV = 0; toastQMoving = false; } else busy = true;
  }
  toastPlace();
  if (busy) toastRun();
}
/** Dojedź do stanu spoczynku (T.open); `v` w px/ms. */
function toastSettle(el, v = 0) {
  const T = el._t;
  if (!T.open && T.top) T.body.scrollTop = T.top = 0; // zwija się do początku tekstu, nie do środka
  T.moving = !toastCalm.matches;
  T.v = v * 1000;
  if (!T.moving) T.x = T.open ? T.extra : 0;
}
function toastSettleStack(v = 0) {
  toastQMoving = !toastCalm.matches;
  toastQV = v * 1000 / toastSpread;
  if (!toastQMoving) toastQ = toastStackOpen ? 1 : 0;
}

function setToastStack(open, v = 0) {
  const list = liveToasts();
  if (open && list.length < 2) return; // jeden dymek: nie ma czego rozkładać
  const same = open === toastStackOpen;
  toastStackOpen = open;
  if (!open) list.forEach((el) => { if (el._t.open) { el._t.open = false; toastSettle(el); } });
  if (!same || toastQ !== (open ? 1 : 0)) toastSettleStack(v);
  layoutToasts();
}
function toastExpand(el, open, v = 0, peek = false) {
  el._t.open = open && el._t.extra > 0;
  el._t.peek = peek; // sam kursor nie pcha dymka, więc bez odbicia: przyciski pod nim nie drgną
  toastSettle(el, v);
  layoutToasts();
}

// ── czas znikania: stoi, gdy ktoś trzyma dymek, rozłożył stos, jest nad nim myszą albo fokusem.
//    Rozwinięty zatrzymuje tylko siebie, inaczej zostawiony zbierałby pod sobą wszystkie następne ──
function toastSync() {
  const list = liveToasts();
  const held = toastMouse || !!toastDrag || toastBox.contains(document.activeElement) || (toastStackOpen && !list.some((el) => el._t.open));
  for (const el of list) {
    const T = el._t, paused = held || T.open;
    if (paused && T.timer) {
      clearTimeout(T.timer);
      T.timer = 0;
      T.left = Math.max(TOAST_REST_MS, T.end - performance.now());
    } else if (!paused && !T.timer) {
      T.end = performance.now() + T.left;
      T.timer = setTimeout(() => toastLeave(el, true), T.left);
    }
  }
}
/** Zwykłe zniknięcie. `catchable`: samo znikające da się jeszcze złapać palcem, zamknięte przyciskiem nie. */
function toastLeave(el, catchable = false) {
  const T = el._t;
  if (!T || el.classList.contains("out")) return;
  toastOut(el);
  el.classList.toggle("is-catchable", catchable);
  if (!toastCalm.matches) { T.at -= 8; T.c += toastLift * 8; }
  T.gone = setTimeout(() => el.remove(), 200);
  layoutToasts(); // reszta stosu dosuwa się od razu
}
function toastOut(el) {
  clearTimeout(el._t.timer);
  el._t.timer = 0;
  if (el.contains(document.activeElement)) toastFocusOut();
  el.classList.add("out");
}
const toastClose = (el) => toastLeave(el);
/** Fokus wraca tam, skąd przyszedł (np. do komórki), a nie na początek strony. */
function toastFocusOut() {
  const back = toastFocusBack;
  toastFocusBack = null;
  if (back?.isConnected) back.focus({ preventScroll: true });
  if (toastBox.contains(document.activeElement)) /** @type {HTMLElement} */ (document.activeElement).blur();
}
function toastRevive(el) {
  const T = el._t;
  clearTimeout(T.gone);
  T.fly = T.fade = false;
  T.dirty = true;
  T.v = 0;
  T.left = TOAST_REST_MS;
  el.classList.remove("out", "is-catchable", "is-flying");
}

// ── gest ─────────────────────────────────────────────────────────────────────────────────────
const TOAST_RUB = 60; // px: dalej niż tyle opór nie puści
const toastRub = (d) => TOAST_RUB * d / (d + TOAST_RUB / 0.55);
const toastUnrub = (d) => d * (TOAST_RUB / 0.55) / Math.max(1, TOAST_RUB - d);

toastBox.addEventListener("pointerdown", (e) => {
  toastPointer = e.pointerType;
  if (e.pointerType === "mouse" || toastDrag) return; // drugi palec ignorujemy
  const target = /** @type {HTMLElement} */ (e.target);
  let el = /** @type {any} */ (target.closest(".toast"));
  if (!el?._t) return;
  const out = el.classList.contains("out");
  if (!out && !toastStackOpen) el = liveToasts()[0]; // złożony stos: zawsze przedni
  if (target.closest(".toast.is-scroll .toast-body")) return; // treść dłuższa niż ekran przewija się palcem jak zwykły tekst
  if (out) toastRevive(el);
  toastDragEnd = -1e9; // nowe dotknięcie: jego stuknięcie jest prawdziwe
  toastDrag = { id: e.pointerId, el, y: e.clientY, sign: 0, base: 0, order: null, trail: [[e.timeStamp, e.clientY]], tap: !target.closest("button") && !out };
  const list = liveToasts();
  toastDrag.order = [el, ...list.filter((x) => x !== el)];
  if (toastStackOpen) toastDrag.order = list;
  el._t.moving = false; // zostaje tam, gdzie go złapano
  toastQMoving = false;
  layoutToasts();
});

/** Położenie ciągniętej rzeczy: stos (złożony, w górę 0) albo sam dymek. */
const toastWhole = (el) => !toastStackOpen && liveToasts().length > 1 && el._t.x >= 0;
function toastMove(p) {
  const { el } = toastDrag, T = el._t;
  if (toastDrag.whole) {
    const over = p > toastSpread ? toastSpread + toastRub(p - toastSpread) : p;
    toastQ = Math.max(0, over) / toastSpread;
    T.x = Math.min(0, p);
  } else T.x = p > T.extra ? T.extra + toastRub(p - T.extra) : p;
  toastPlace();
}
document.addEventListener("pointermove", (e) => {
  if (e.pointerType === "mouse") {
    // RUCH myszy nad dymkiem, nie samo wejście: dymek, który wyskoczył pod nieruchomym kursorem, też dostaje
    // „enter” i wisiałby bez końca nad przyciskami pod spodem
    const over = toastBox.childElementCount > 0 && toastBox.contains(/** @type {Node} */ (e.target));
    if (!over && toastMouse && e.buttons && liveToasts().some(toastPeeked)) return; // zaznaczanie tekstu wyjechało za brzeg
    if (over !== toastMouse || (over && !toastStackOpen)) toastHover(over);
    if (toastShut && !toastShut.contains(e.target)) toastShut = null;
    toastRest(e, over);
    return;
  }
  const D = toastDrag;
  if (!D || e.pointerId !== D.id) return;
  if (!D.el.isConnected) { toastDrag = null; layoutToasts(); return; }
  if (!D.sign) {
    if (Math.abs(e.clientY - D.y) < TOAST_SLOP) return;
    D.sign = Math.sign(e.clientY - D.y);
    D.y += D.sign * TOAST_SLOP; // bez skoku przy starcie
    D.whole = toastWhole(D.el);
    const at = D.whole ? toastQ * toastSpread : D.el._t.x;
    const end = D.whole ? toastSpread : D.el._t.extra;
    D.from = D.base = at > end ? end + toastUnrub(at - end) : at;
    toastBox.classList.add("is-pulling");
  }
  D.trail.push([e.timeStamp, e.clientY]);
  while (D.trail.length > 2 && e.timeStamp - D.trail[0][0] > 100) D.trail.shift();
  toastMove(D.base + (e.clientY - D.y) * toastLift);
});
function toastRelease(e) {
  const D = toastDrag;
  if (!D || e.pointerId !== D.id) return;
  toastDrag = null;
  toastBox.classList.remove("is-pulling");
  const { el } = D, T = el._t;
  if (!el.isConnected) { layoutToasts(); return; }
  if (!D.sign) {
    toastSettle(el);
    if (e.type === "pointerup" && D.tap && !toastStackOpen && liveToasts().length > 1) setToastStack(true); // stuknięcie w stos rozkłada go
    else { toastSettleStack(); layoutToasts(); }
    return;
  }
  toastDragEnd = performance.now();
  const p = D.base + (e.clientY - D.y) * toastLift;
  // prędkość z ostatnich 100 ms; palec zatrzymany przed puszczeniem = zero
  const a = D.trail[0], b = D.trail[D.trail.length - 1];
  const v = e.type === "pointerup" && b[0] > a[0] && e.timeStamp - b[0] < 80 ? (b[1] - a[1]) / (b[0] - a[0]) * toastLift : 0;
  const aim = p + v * 120; // dokąd by dojechał
  const size = D.whole ? toastSpread : T.extra;
  const wasOpen = D.whole ? toastStackOpen : T.open;
  if (e.type === "pointerup" && p < D.from && (v < -TOAST_FLICK || (aim < -TOAST_DIST && v <= 0))) {
    T.open = false;
    if (D.whole) toastSettleStack();
    toastOut(el);
    el.classList.add("is-catchable");
    if (toastCalm.matches) { T.fade = true; T.gone = setTimeout(() => el.remove(), 200); }
    else { T.fly = true; T.v = Math.min(v, -0.5) * 1000; el.classList.add("is-flying"); }
    T.h = el.offsetHeight; // rozwinięty odlatuje w całości
    T.x = Math.min(0, T.x);
    layoutToasts();
    return;
  }
  const step = Math.min(size / 2, TOAST_DIST);
  const open = e.type !== "pointerup" ? wasOpen : size > 1 && (v > TOAST_FLICK || (v > -TOAST_FLICK && aim > (wasOpen ? size - step : step)));
  if (D.whole) { toastSettle(el, T.x < 0 ? v : 0); setToastStack(open, T.x < 0 ? 0 : v); } else toastExpand(el, open, v);
}
document.addEventListener("pointerup", toastRelease);
document.addEventListener("pointercancel", toastRelease);
// ruch zaczęty na przycisku go nie klika (detail 0 = klawiatura i kod)
toastBox.addEventListener("click", (e) => {
  if (e.detail && performance.now() - toastDragEnd < 350) { e.preventDefault(); e.stopPropagation(); }
}, true);
// kursor, zaznaczenie i klawiatura ekranowa zostają, gdzie były; myszą da się zaznaczyć tekst dymka
toastBox.addEventListener("mousedown", (e) => {
  if (toastPointer !== "mouse" || !/** @type {HTMLElement} */ (e.target).closest(".toast-body")) e.preventDefault();
});

// ── mysz i klawiatura ────────────────────────────────────────────────────────────────────────
function toastHover(over) {
  toastMouse = over;
  if (over) setToastStack(true);
  else {
    toastRest(null, false);
    toastShut = null;
    const peeked = liveToasts().filter(toastPeeked);
    if (liveToasts().every((el) => !el._t.open || el._t.peek)) setToastStack(false);
    else peeked.forEach((el) => toastExpand(el, false, 0, true));
  }
  toastSync();
}
/** Rozwinięty samym kursorem: zwija się, gdy mysz zjedzie z dymków (ten otwarty strzałką zostaje). */
const toastPeeked = (el) => el._t.open && el._t.peek;
/** Kursor stanął na tekście: rozwiń. Ruch tylko przestawia zegar; w co trafia kursor, sprawdza się raz, na końcu. */
function toastRest(e, over) {
  const text = over && !e.buttons && e.target.closest(".toast-body");
  if (text && toastDwell && Math.hypot(e.clientX - toastDwellX, e.clientY - toastDwellY) <= TOAST_JITTER) return;
  clearTimeout(toastDwell);
  toastDwell = 0;
  if (!text) return;
  toastDwellX = e.clientX;
  toastDwellY = e.clientY;
  const wait = () => {
    toastDwell = setTimeout(() => {
      if (toastQMoving) { wait(); return; } // stos się jeszcze rozkłada
      const el = /** @type {any} */ (document.elementFromPoint(toastDwellX, toastDwellY)?.closest(".toast-body")?.closest(".toast"));
      if (!el?._t || el === toastShut || el._t.open || !el._t.extra || el.classList.contains("out")) return;
      // poprzedni otwarty kursorem się zwija; bliższy krawędzi tylko wtedy, gdy ten nie wyjedzie przez to spod kursora
      const list = liveToasts();
      const text = el._t.body.getBoundingClientRect();
      let room = el._t.extra + (toastLift < 0 ? toastDwellY - text.top : text.bottom - toastDwellY);
      for (const old of list.filter(toastPeeked)) if (list.indexOf(old) > list.indexOf(el) || (room -= old._t.extra) >= 0) toastExpand(old, false, 0, true);
      toastExpand(el, true, 0, true);
    }, TOAST_DWELL_MS);
  };
  wait();
}
document.addEventListener("pointerdown", () => toastRest(null, false), true);
// kółko nad dymkiem przewija najwyżej jego wnętrze (na końcu treści zatrzymuje je overscroll-behavior)
toastBox.addEventListener("wheel", (e) => {
  if (!e.ctrlKey && !/** @type {HTMLElement} */ (e.target).closest(".toast.is-scroll .toast-body")) e.preventDefault();
}, { passive: false });
document.documentElement.addEventListener("pointerleave", () => { if (toastMouse) toastHover(false); });
toastBox.addEventListener("focusin", (e) => {
  const from = /** @type {Node | null} */ (e.relatedTarget);
  if (!toastBox.contains(from)) toastFocusBack = from;
  setToastStack(true);
  toastSync();
});
toastBox.addEventListener("focusout", (e) => {
  if (toastBox.contains(/** @type {Node | null} */ (e.relatedTarget))) return;
  setTimeout(() => {
    if (toastBox.contains(document.activeElement)) return;
    if (!toastMouse && !liveToasts().some((el) => el._t.open)) setToastStack(false);
    toastSync();
  });
});
toastBox.addEventListener("keydown", (e) => {
  if (e.key !== "Escape") return;
  const el = /** @type {HTMLElement} */ (e.target).closest(".toast");
  if (!el) return;
  e.preventDefault();
  e.stopPropagation();
  toastClose(el);
});
// dotyk albo kliknięcie obok: zwija rozwinięte i składa stos
document.addEventListener("pointerdown", (e) => {
  if (toastDrag || toastBox.contains(/** @type {Node} */ (e.target))) return;
  if (toastStackOpen || liveToasts().some((el) => el._t.open)) setToastStack(false);
}, true);
/** F6 (obszary po kolei): wejście do najnowszego dymku. */
function focusToasts() {
  const el = liveToasts()[0];
  if (!el) return false;
  (el.querySelector(".toast-action, .toast-more:not([hidden])") || el._t.close).focus();
  return toastBox.contains(document.activeElement);
}

// ── dodawanie ────────────────────────────────────────────────────────────────────────────────
function toastAdd(el, ms, { details = "", plain = false } = {}) {
  const body = el.querySelector(".toast-body");
  const button = (cls, label, svg) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = cls;
    b.setAttribute("aria-label", label);
    b.innerHTML = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${svg}</svg>`;
    return b;
  };
  const more = button("toast-more", t("toastMore"), '<path d="M5 9l7 7 7-7"/>');
  const close = button(`toast-close${plain ? " is-quiet" : ""}`, t("toastClose"), '<path d="M18 6L6 18M6 6l12 12"/>');
  const det = document.createElement("div");
  det.className = "toast-details";
  body.append(det);
  body.after(more);
  el.append(close);
  more.addEventListener("click", (e) => {
    e.stopPropagation();
    if (toastPeeked(el)) { el._t.peek = false; return; } // otworzył go sam kursor: strzałka przypina, dopiero następna zwija
    toastExpand(el, !el._t.open);
    toastShut = toastMouse && !el._t.open ? el : null;
  });
  close.addEventListener("click", (e) => { e.stopPropagation(); toastClose(el); });
  body.addEventListener("scroll", () => { el._t.top = body.scrollTop; toastFog(el, el.classList.contains("is-long")); }, { passive: true });
  el._t = { body, details: det, more, close, x: 0, v: 0, c: 0, cv: 0, y: null, at: 0, open: false, peek: false, top: 0, range: -1, moving: false, fly: false, fade: false, enter: true, dirty: true, extra: 0, h: 0, full: 0, bodyFull: 0, timer: 0, left: ms, end: 0 };
  // ktoś czyta rozwinięty dymek: nowy staje obok, nie na nim
  const reading = liveToasts().some((x) => x._t.open);
  toastDetails(el, details);
  toastBox.append(el);
  if (reading) { toastStackOpen = true; toastQ = 1; }
  layoutToasts();
  // pierwszy stos w sesji: brzegi pod spodem raz się lekko rozchodzą i wracają
  if (!toastNudged && !toastCalm.matches && liveToasts().length === 2) {
    toastNudged = true;
    setTimeout(() => {
      if (toastStackOpen || toastDrag || liveToasts().length < 2) return;
      toastNudge = true; layoutToasts();
      setTimeout(() => { toastNudge = false; layoutToasts(); }, 260);
    }, 450);
  }
}
/** Szczegóły, które już są w komunikacie, nie powtarzają się. */
function toastDetails(el, details) {
  const text = String(details || "").trim();
  el._t.details.textContent = el._t.body.querySelector(".toast-msg").textContent.includes(text) ? "" : text;
}
function toastTouched(el, ms, details = "") {
  const T = el._t;
  toastDetails(el, details);
  T.dirty = true;
  T.left = ms;
  clearTimeout(T.timer);
  T.timer = 0;
  layoutToasts();
}

new MutationObserver(layoutToasts).observe(toastBox, { childList: true }); // także testy usuwające dymki
addEventListener("resize", () => { toastAll().forEach((el) => { el._t.dirty = true; }); layoutToasts(); });
for (const type of ["resize", "scroll"]) window.visualViewport?.addEventListener(type, layoutToasts); // klawiatura ekranowa

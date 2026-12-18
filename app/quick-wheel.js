// quick-wheel.js — szybkie koło poleceń (pie menu / marking menu). WSPÓLNY moduł rodziny
// Sheet Workbench + Documents Workbench: ten plik i styles/quick-wheel.css kopiuje się 1:1,
// bez zmian. Nie zna aplikacji — polecenia, język i zapis historii dostaje z zewnątrz.
//
// ── README ────────────────────────────────────────────────────────────────────────────────
// Użycie (klasyczny <script>, bez modułów; globalnie dostępne SwbQuickWheel):
//   const wheel = SwbQuickWheel.createQuickWheel({
//     anchors: [ SEARCH, SAVE ],                       // 2 stałe kotwice: [góra, dół] — zawsze te same, niezależnie od miejsca
//     items: (ctx) => ctx.target?.closest("th") ? [ A, B, C, D ] : [ E, F, G, H ],   // 4 polecenia ZALEŻNE OD MIEJSCA
//     pool: () => [ …wszystkie polecenia, które mogą trafić na „ostatnio użyte”… ],
//     onPick: (item, info) => run(item, info.context),
//     storageKey: "app-quick-wheel-v1",
//   });
//   wheel.noteUsed("filters");   // aplikacja zgłasza polecenie użyte POZA kołem (wstążka, skrót) → trafia do „ostatnich”
//
// Układ — JEDEN dla wszystkich aplikacji rodziny (8 wycinków, zgodnie z ruchem wskazówek od góry):
//        0 góra   = kotwica 1 (anchors[0])
//        1 NE     = items[0]            ← prawy górny skos
//        2 E      = items[1]            ← prawo
//        3 SE     = ostatnio użyte #1   (dolne skosy; z puli `pool`, nigdy nie dublują kotwic ani poleceń z items)
//        4 dół    = kotwica 2 (anchors[1])
//        5 SW     = ostatnio użyte #2
//        6 W      = items[2]            ← lewo
//        7 NW     = items[3]            ← lewy górny skos
//   Dlaczego tak: góra i dół to kierunki, które najłatwiej trafić na ślepo, więc stoją tam polecenia, których szuka się
//   zawsze (kotwice nie zmieniają się od miejsca). Cztery boczne miejsca są kontekstowe, a dolne skosy uczą się nawyków.
//   items może mieć mniej niż 4 pozycje albo `null` (pusty wycinek zostaje na swoim miejscu — pozycje się nie przesuwają).
//
// Kontekst otwarcia `ctx` (dostają go funkcje items / anchors / pool przy KAŻDYM otwarciu, a onPick w info.context):
//   { target: Element | null,   // element pod kursorem w chwili otwarcia (document.elementFromPoint) — aplikacja sama
//                               //   szuka najbliższego sensownego przodka (closest) i decyduje o zestawie poleceń
//     event: Event | null,      // zdarzenie, które otworzyło koło (mousedown / keydown / pointerup), gdy jest
//     x, y: number,             // punkt otwarcia (przed dosunięciem koła do krawędzi okna)
//     mode: "sticky" | "drag" | "key" }
//   Zestaw poleceń jest liczony raz, przy otwarciu: koło nie zmienia się pod kursorem.
//
// Polecenie (element items / anchors / pool):
//   { id, label: string | () => string, icon?: string (wnętrze <svg viewBox="0 0 24 24">),
//     desc?: string | () => string,   // JEDNO zdanie; po ~400 ms nad wycinkiem pokazuje się w środku koła
//     hint?: string,                  // skrót klawiszowy, pokazywany pod opisem (aplikacja sama składa napis, np. swbKeysText)
//     disabled?: () => boolean,       // wyszarzone: widać je, ale nie da się wybrać
//     danger?: boolean }              // niszczące (usuwa dane): nigdy nie uruchamia się trybem eksperckim; dowolne własne pola zostają (np. run)
//
// Wysuwanie i podpowiedź: wycinek pod kursorem (jeszcze niekliknięty) wysuwa się o 4 px na zewnątrz, a jego ikona lekko
//   rośnie; po 400 ms bez zmiany wycinka środek koła zamienia nazwę na `desc` + `hint`. Przy szybkim przesuwaniu nic nie
//   miga (każda zmiana wycinka zeruje odliczanie). „Ogranicz ruch”: bez wysuwania, tylko podświetlenie.
//
// Jak się otwiera (wszystkie tryby kończą się tym samym wyborem po KĄCIE od środka koła, jak w Blenderze):
//   • środkowy przycisk myszy (opcja middleButton, domyślnie włączona):
//       szybki klik  → koło zostaje otwarte (tryb „sticky”), wybór kliknięciem; klik poza kołem zamyka,
//       wciśnij → przeciągnij → puść → polecenie od razu (marking menu); puszczenie w martwej strefie = nic.
//   • przytrzymany klawisz zastępczy (opcja holdKey, domyślnie "q"; null wyłącza) — dla touchpada Maca / iPada,
//     gdzie nie ma środkowego przycisku: przytrzymanie ≥ holdDelay otwiera koło pod kursorem, puszczenie klawisza
//     wybiera wycinek pod kursorem. KRÓTKIE STUKNIĘCIE klawisza jest odtwarzane jako zwykłe naciśnięcie
//     (syntetyczny keydown/keyup na pierwotnym celu), więc pisanie „q” nie ginie; w polach edycji klawisz
//     działa jak zawsze (moduł go nie rusza). Skutek uboczny: znak pojawia się przy puszczeniu klawisza.
//   • stuknięcie dwoma palcami (opcja twoFingerTap: true | () => boolean, domyślnie wyłączona — dla tabletów):
//       dwa dotknięcia typu touch w odstępie ≤ 140 ms, oba puszczone w ≤ 400 ms, bez ruchu > 14 px → koło w środku
//       między palcami (tryb sticky: wybór stuknięciem). Przewijanie i powiększanie dwoma palcami nie są blokowane.
//       To, czy urządzenie jest tabletem, rozstrzyga aplikacja w twoFingerTap (moduł nie patrzy na mysz ani klawiaturę).
//   • diagnostyka: localStorage.setItem("qw-debug", "1") (potem odśwież stronę) — konsola wypisuje „[quick-wheel] …”:
//       dane urządzenia i powód odrzucenia każdego gestu dwoma palcami (za wolno, przesunięcie, pointercancel, 3 palce…).
//   • wheel.open(x, y) / wheel.open({ x, y, mode, event }) — miejsce na dodatkowe wyzwalacze (gest touchpada, długie przytrzymanie na dotyku…);
//     mode: "sticky" (domyślnie; wybór kliknięciem/stuknięciem) albo "drag" (jak środkowy przycisk — patrz
//     wheel.release(x, y), które aplikacja woła przy puszczeniu gestu).
//   Esc, klik poza kołem, przewinięcie, zmiana rozmiaru okna = zamknięcie. Klawiatura: strzałki / Tab / Home / End
//   przesuwają wybór (pierwsze naciśnięcie przenosi fokus na wycinek), Enter / Spacja wybiera, Esc zamyka;
//   po zamknięciu fokus wraca tam, skąd go zabrano (jeśli w ogóle zabrano — przy myszy edytor komórki nie traci fokusu).
//
// Tryb ekspercki (opcja expert, domyślnie WYŁĄCZONY) — szybki ruch bez rysowania koła, żeby „środkowy + w górę = Szukaj” wszedł w pamięć ręki:
//   • Środkowy przycisk: wciśnij i OD RAZU (w ≤ expertDelay, domyślnie 220 ms) odjedź na ≥ expertDistance (36 px) w jedną stronę,
//     puść → uruchamia się polecenie z tego kierunku, a koła nie widać. Kierunek liczy się od punktu wciśnięcia, 8 wycinków jak w kole.
//   • Klawisz Q: przytrzymaj Q, szybko ruszyć myszą o ≥ 36 px przed upływem holdDelay (230 ms), puść Q → to samo.
//   • Zawahanie (brak takiego wypadu w 220 ms, albo pauza ≥ 220 ms po OSTATNIM ruchu, także po wypadzie) = koło pojawia się jak dotąd i dalej działa po staremu
//     (przeciągnij i puść wybiera, szybki klik zostawia koło). Powrót do środka (< połowy progu) też pokazuje koło; wypad i powrót
//     puszczone w środku = anulowanie, jak w zwykłym kole. Puszczenie bez przekroczenia progu (klik, ruch < 36 px) zostawia
//     koło otwarte jak przy kliknięciu, a wybór bez widocznego koła nigdy nie omija reguł poniżej (także strzałki/Enter przy ukrytym kole nie wybierają).
//   • Tylko polecenia z kotwic (góra, dół) i 4 polecenia zależne od miejsca. NIE „ostatnio użyte” (zmieniają się, ręka ich nie zapamięta),
//     NIE polecenia z `danger: true` ani wyszarzone: ruch w ich stronę pokazuje koło (zostaje otwarte, wybór kliknięciem).
//   • Znak zwrotny: przy kursorze na ok. 600 ms pojawia się nazwa uruchomionego polecenia (div.qw-flash, role=status; tylko opacity/transform).
//   • Dotyk (dwa palce) bez zmian — trybu eksperckiego tam nie ma.
//   Dla aplikacji: wystarczy `expert: true | () => boolean` (np. odczyt ustawienia); progi `expertDelay`, `expertDistance` są opcjami.
//   onPick dostaje wtedy info.expert === true (via: "pointer" | "key"); zdarzenie "quickwheel:pick" ma detail.expert; zdarzeń
//   open/close NIE ma, bo koło nie było widać. Gest trwający, ale jeszcze niewidoczny, przerywa Esc, blur, zmiana rozmiaru okna i drugi klik (dowolnym przyciskiem).
//   Uwaga dla użytkownika (opisz w ustawieniu): przy Q szybki ruch myszy ≥ 36 px w czasie holdDelay jest gestem, a nie wpisaniem litery „q”.
//
// Opcje createQuickWheel(o):
//   anchors      [góra, dół] albo (ctx) => [góra, dół]
//   items        tablica ALBO (ctx) => tablica, do 4 poleceń kontekstowych (NE, E, W, NW); wołana przy każdym otwarciu
//   pool         (tablica lub (ctx) => tablica) kandydaci na „ostatnio użyte”; wszystko, co jest już na kole, jest z niej wykluczane.
//                Gdy historii brakuje, dolne skosy podpowiada początek puli (data-recent="suggested"). Do historii
//                trafiają TYLKO polecenia z puli (kontekstowe nie wypychają z niej ostatnich).
//   storageKey   klucz localStorage historii (domyślnie "quick-wheel-recent-v1"); storage: własny obiekt getItem/setItem
//   getRecent    () => [id…]  — własne źródło historii zamiast storageKey (najnowsze pierwsze)
//   onPick       (item, { via: "pointer"|"key"|"keyboard"|"api", index, recent, context }) => void
//   onOpen / onClose  ({ mode, x, y, context }) / ({ picked })
//   onCustomize  jeśli podane — pod kołem pojawia się mała zębatka wołająca tę funkcję (miejsce na własny wybór poleceń)
//   label        nazwa menu dla czytników ekranu ("Szybkie polecenia"; tekst albo funkcja); customizeLabel — opis zębatki
//   middleButton true | false; holdKey "q" | null; holdDelay 230 (ms); size 300 (px, zmniejsza się do okna)
//   canOpen      (event) => boolean — aplikacja może zablokować otwarcie (środkowy przycisk i klawisz), np. nad kartami
//   isEditable   (element) => boolean — DODATKOWA reguła „to pole edycji” dla klawisza zastępczego (obok wbudowanej:
//                input/textarea/select/contenteditable/role=textbox); klawisz nie otwiera też przy otwartym dialogu
//   expert       true | () => boolean — tryb ekspercki (patrz wyżej), domyślnie false; expertDelay 220 (ms), expertDistance 36 (px)
//   host         gdzie wstawić element koła (domyślnie document.body)
// Zwraca: { open, release, close, isOpen, noteUsed, destroy } oraz stałe SwbQuickWheel.pickSector / resolveLayout / recordUse / SLOTS.
// Zdarzenia (CustomEvent, bąbelkują z elementu .qw do document): "quickwheel:open" {mode,x,y,context}, "quickwheel:pick"
//   {item,index,via,context}, "quickwheel:close" {picked}. Klasa body.qw-open jest ustawiona, dopóki koło jest widoczne.
// Ruch: tylko transform/opacity (translate/scale); obsługa ruchu myszy w rAF; „ogranicz ruch” = samo pojawienie (CSS + JS).
// Testy: scripts/quick-wheel-test.js (logika układu), scripts/quick-wheel-playwright.js (mysz, klawisz, konteksty, wysuwanie, podpowiedź).
(function (root) {
  "use strict";

  // ── czysta logika (testowana w Node, bez DOM) ─────────────────────────────────────────────
  /** Wycinek pod wektorem (dx, dy) od środka. 0 = góra, zgodnie z ruchem wskazówek; -1 = martwa strefa. */
  function pickSector(dx, dy, count, deadRadius) {
    const r = Math.hypot(dx, dy);
    if (!(count > 0) || !(r > (deadRadius || 0))) return -1;
    const step = 360 / count;
    let a = (Math.atan2(dx, -dy) * 180) / Math.PI;
    if (a < 0) a += 360;
    return Math.floor((a + step / 2) / step) % count;
  }

  /** Nowa historia: id na początek, bez duplikatów, ucięta do max. */
  function recordUse(ids, id, max) {
    const list = Array.isArray(ids) ? ids.filter((x) => typeof x === "string" && x !== id) : [];
    list.unshift(id);
    return list.slice(0, max || 12);
  }

  /** Miejsca na kole (indeksy wycinków, 0 = góra, zgodnie z ruchem wskazówek). Wspólne dla całej rodziny aplikacji. */
  const SLOTS = { count: 8, anchors: [0, 4], context: [1, 2, 6, 7], recent: [3, 5] };

  /**
   * Układ koła (zawsze 8 miejsc): kotwice na górze i na dole, do 4 poleceń kontekstowych z boków, 2 „ostatnio użyte”
   * w dolnych skosach. Ostatnie nie dublują kotwic ani poleceń kontekstowych (kolejne z historii), a gdy historii
   * brakuje, uzupełnia je pula w jej kolejności (`suggested`). Brakujące miejsca to `null`.
   * Zwraca tablicę 8 elementów { item, recent, suggested, anchor } | null.
   */
  function resolveLayout(cfg) {
    const out = new Array(SLOTS.count).fill(null);
    const taken = new Set();
    const put = (pos, item, extra) => {
      if (!item || taken.has(item.id)) return;
      taken.add(item.id);
      out[pos] = Object.assign({ item, recent: false, suggested: false, anchor: false }, extra);
    };
    (cfg.anchors || []).slice(0, 2).forEach((it, k) => put(SLOTS.anchors[k], it, { anchor: true }));
    (cfg.context || []).slice(0, SLOTS.context.length).forEach((it, k) => put(SLOTS.context[k], it));
    const pool = (cfg.pool || []).filter(Boolean);
    const byId = new Map(pool.map((x) => [x.id, x]));
    const chosen = [];
    for (const id of cfg.recentIds || []) {
      if (chosen.length >= SLOTS.recent.length) break;
      const it = byId.get(id);
      if (it && !taken.has(id)) { taken.add(id); chosen.push({ item: it, recent: true, suggested: false, anchor: false }); }
    }
    for (const it of pool) {
      if (chosen.length >= SLOTS.recent.length) break;
      if (!taken.has(it.id)) { taken.add(it.id); chosen.push({ item: it, recent: true, suggested: true, anchor: false }); }
    }
    chosen.forEach((c, k) => { out[SLOTS.recent[k]] = c; });
    return out;
  }

  const api = { pickSector, recordUse, resolveLayout, SLOTS };
  root.SwbQuickWheel = api;
  if (typeof document === "undefined") return;

  // ── koło ──────────────────────────────────────────────────────────────────────────────────
  const SVG_NS = "http://www.w3.org/2000/svg";
  const DEAD = 0.34;     // martwa strefa w środku (ułamek promienia)
  const ITEM_R = 0.68;   // promień, na którym stoją ikony (ułamek promienia)
  const MOVE_PX = 6;     // poniżej tego ruchu przy środkowym przycisku to „klik”, nie przeciągnięcie
const POP_PX = 4;      // o tyle wysuwa się wycinek pod kursorem
const TIP_MS = 400;    // po tylu ms na jednym wycinku środek pokazuje opis i skrót
  const FLASH_MS = 600;  // tyle świeci znak z nazwą polecenia po szybkim ruchu (potem zanika)
  const reduceMq = typeof matchMedia === "function" ? matchMedia("(prefers-reduced-motion: reduce)") : { matches: false };

  const txt = (v) => (typeof v === "function" ? String(v() ?? "") : String(v ?? ""));
  const isOff = (it) => { try { return !!(it.disabled && it.disabled()); } catch { return false; } };
  const isEditable = (el) => {
    if (!(el instanceof Element)) return false;
    return !!el.closest('input:not([type="button"]):not([type="checkbox"]):not([type="radio"]):not([type="submit"]), textarea, select, [contenteditable=""], [contenteditable="true"], [role="textbox"], [role="combobox"], [role="searchbox"]');
  };

  /** Wycinek pierścienia (viewBox -100…100) o szerokości `step` stopni, wycentrowany na górze. */
  function sectorPath(step, rIn, rOut) {
    const h = (Math.min(step, 359) / 2 - 0.6) * Math.PI / 180; // 0,6° przerwy między wycinkami
    const p = (r, a) => `${(r * Math.sin(a)).toFixed(2)} ${(-r * Math.cos(a)).toFixed(2)}`;
    return `M ${p(rOut, -h)} A ${rOut} ${rOut} 0 0 1 ${p(rOut, h)} L ${p(rIn, h)} A ${rIn} ${rIn} 0 0 0 ${p(rIn, -h)} Z`;
  }

  function createQuickWheel(opts) {
    const o = Object.assign({
      anchors: [], items: [], pool: null, isEditable: null, twoFingerTap: false, storageKey: "quick-wheel-recent-v1", storage: null,
      getRecent: null, onPick: null, onOpen: null, onClose: null, onCustomize: null,
      label: "Quick commands", customizeLabel: "Customize", middleButton: true, holdKey: "q", holdDelay: 230,
      size: 300, canOpen: null, host: null, maxHistory: 12,
      expert: false, expertDelay: 220, expertDistance: 36,
    }, opts || {});
    const expertOn = () => (typeof o.expert === "function" ? !!o.expert() : !!o.expert);
    const holdKey = o.holdKey ? String(o.holdKey).toLowerCase() : "";
    const list = (v, ctx) => (typeof v === "function" ? v(ctx) : v) || []; // anchors / items / pool: tablica albo funkcja(ctx) wołana przy każdym otwarciu
    const editable = (t) => isEditable(t) || (typeof o.isEditable === "function" && !!o.isEditable(t));
    const dialogOpen = () => Array.from(document.querySelectorAll('dialog[open], [aria-modal="true"]')).some((d) => d.getClientRects().length > 0);

    // pamięć „ostatnich”
    const store = () => { try { return o.storage || root.localStorage; } catch { return null; } };
    function readHistory() {
      if (typeof o.getRecent === "function") { try { return o.getRecent() || []; } catch { return []; } }
      try { const v = JSON.parse(store()?.getItem(o.storageKey) || "[]"); return Array.isArray(v) ? v.filter((x) => typeof x === "string") : []; } catch { return []; }
    }
    function noteUsed(id) {
      if (typeof o.getRecent === "function" || typeof id !== "string") return;
      try { store()?.setItem(o.storageKey, JSON.stringify(recordUse(readHistory(), id, o.maxHistory))); } catch { /* pełny zapis / tryb prywatny */ }
    }

    // stan
    const s = {
      open: false, mode: "", cx: 0, cy: 0, R: 150, x0: 0, y0: 0, px: 0, py: 0, travel: 0, leftDead: false,
      layout: [], ctx: null, poolIds: new Set(), active: -1, kbd: false, tipTimer: 0, raf: 0, hlRot: 0, hlOn: false, hideTimer: 0,
      prevFocus: null, movedFocus: false, downs: new Set(),
      keyState: "", keyTimer: 0, keyEvt: null, keyTarget: null,
      stealth: false, crossed: false, revealTimer: 0, ax: 0, ay: 0, keyOrigin: null,
    };
    let last = { x: innerWidth / 2, y: innerHeight / 2 };
    let replaying = false;
    let el = null; // { root, disc, hlWrap, hl, items[], center, foot }

    // ── DOM ──
    function ensureDom() {
      if (el) return el;
      const host = o.host || document.body;
      const rootEl = document.createElement("div");
      rootEl.className = "qw";
      rootEl.hidden = true;
      rootEl.dataset.state = "closed";
      rootEl.innerHTML = '<div class="qw-disc" role="menu" tabindex="-1"><div class="qw-glass"></div><svg class="qw-seps" viewBox="-100 -100 200 200" aria-hidden="true"></svg>' +
        '<div class="qw-hlwrap" aria-hidden="true"><svg viewBox="-100 -100 200 200"><path class="qw-hl"/></svg></div><div class="qw-center" aria-hidden="true"><span class="qw-center-txt"></span><span class="qw-tip"><span class="qw-tip-desc"></span><kbd class="qw-tip-kbd"></kbd></span></div></div>';
      host.appendChild(rootEl);
      const disc = /** @type {HTMLElement} */ (rootEl.querySelector(".qw-disc"));
      el = { root: rootEl, disc, hlWrap: rootEl.querySelector(".qw-hlwrap"), hl: rootEl.querySelector(".qw-hl"), seps: rootEl.querySelector(".qw-seps"), center: rootEl.querySelector(".qw-center-txt"), centerBox: rootEl.querySelector(".qw-center"), tipDesc: rootEl.querySelector(".qw-tip-desc"), tipKbd: rootEl.querySelector(".qw-tip-kbd"), items: [], foot: null };
      return el;
    }

    function buildItems(ctx) {
      const d = ensureDom();
      d.disc.setAttribute("aria-label", txt(o.label));
      const anchors = list(o.anchors, ctx), context = list(o.items, ctx), pool = list(o.pool, ctx).filter(Boolean);
      s.layout = resolveLayout({ anchors, context, pool: pool.length ? pool : [...anchors, ...context].filter(Boolean), recentIds: readHistory() });
      s.poolIds = new Set(pool.map((x) => x.id));
      const n = s.layout.length;
      const step = 360 / Math.max(n, 1);
      d.items.forEach((b) => b?.remove());
      d.items = [];
      d.hl.setAttribute("d", sectorPath(step, DEAD * 100, 98));
      d.seps.innerHTML = "";
      for (let k = 0; k < n && n > 1; k++) {
        const a = ((k + 0.5) * step * Math.PI) / 180;
        const ln = document.createElementNS(SVG_NS, "line");
        ln.setAttribute("x1", (DEAD * 100 * Math.sin(a)).toFixed(2)); ln.setAttribute("y1", (-DEAD * 100 * Math.cos(a)).toFixed(2));
        ln.setAttribute("x2", (97 * Math.sin(a)).toFixed(2)); ln.setAttribute("y2", (-97 * Math.cos(a)).toFixed(2));
        d.seps.appendChild(ln);
      }
      s.layout.forEach((slot, i) => {
        if (!slot) { d.items.push(null); return; } // puste miejsce: pozycje pozostałych wycinków się nie przesuwają
        const it = slot.item;
        const a = (i * step * Math.PI) / 180;
        const b = document.createElement("button");
        b.type = "button";
        b.className = "qw-item";
        b.setAttribute("role", "menuitem");
        b.tabIndex = -1;
        b.dataset.i = String(i);
        b.dataset.id = it.id;
        if (slot.recent) b.dataset.recent = slot.suggested ? "suggested" : "used";
        b.style.setProperty("--i", String(i));
        b.style.setProperty("--ox", Math.sin(a).toFixed(3)); // kierunek „na zewnątrz” dla wysuwania wycinka
        b.style.setProperty("--oy", (-Math.cos(a)).toFixed(3));
        b.style.left = `${(50 + ITEM_R * 50 * Math.sin(a)).toFixed(2)}%`;
        b.style.top = `${(50 - ITEM_R * 50 * Math.cos(a)).toFixed(2)}%`;
        const ico = document.createElement("span");
        ico.className = "qw-ico";
        ico.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${it.icon || '<circle cx="12" cy="12" r="3"/>'}</svg>`;
        const lbl = document.createElement("span");
        lbl.className = "qw-lbl";
        lbl.textContent = txt(it.label);
        const inner = document.createElement("span"); // to się wysuwa; sam przycisk zostaje na miejscu (cel dotyku, wejście z opóźnieniem)
        inner.className = "qw-in";
        inner.append(ico, lbl);
        b.append(inner);
        b.setAttribute("aria-label", it.hint ? `${txt(it.label)} (${it.hint})` : txt(it.label));
        const desc = txt(it.desc);
        if (desc) b.setAttribute("aria-description", desc);
        if (isOff(it)) b.setAttribute("aria-disabled", "true");
        // klawiatura (Enter/Spacja na fokusie) → click z detail 0; kliknięcia myszą obsługuje pointerup po kącie
        b.addEventListener("click", (e) => { if (e.detail === 0 && s.open) pick(i, "keyboard"); });
        d.disc.appendChild(b);
        d.items.push(b);
      });
      if (d.foot) d.foot.remove();
      d.foot = null;
      if (typeof o.onCustomize === "function") {
        const g = document.createElement("button");
        g.type = "button";
        g.className = "qw-foot";
        g.setAttribute("aria-label", o.customizeLabel);
        g.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>';
        g.addEventListener("click", () => { close(); o.onCustomize(); });
        d.disc.appendChild(g);
        d.foot = g;
      }
      d.center.textContent = "";
      hideTip();
      s.active = -1;
      s.hlOn = false;
      d.root.classList.remove("qw-hl-on");
    }

    // ── podświetlenie, wysuwanie i podpowiedź ──
    // Środek koła: nazwa wycinka od razu, a po TIP_MS bez zmiany wycinka — jedno zdanie opisu i skrót.
    function hideTip() {
      clearTimeout(s.tipTimer);
      el?.centerBox.removeAttribute("data-tip");
    }
    function armTip(it) {
      hideTip();
      const desc = txt(it.desc);
      if (!desc) return;
      const slot = s.active;
      s.tipTimer = setTimeout(() => {
        if (!s.open || s.active !== slot) return;
        el.tipDesc.textContent = desc;
        el.tipKbd.textContent = it.hint || "";
        el.tipKbd.hidden = !it.hint;
        el.centerBox.setAttribute("data-tip", "");
      }, TIP_MS);
    }
    // wskaźnik rośnie od środka tak, żeby jego zewnętrzny brzeg wysunął się o POP_PX (przy „ogranicz ruch” bez wysuwania)
    const popScale = () => (reduceMq.matches ? 1 : 1 + POP_PX / (0.98 * s.R));
    const hlTransform = (sc) => `rotate(${s.hlRot}deg) scale(${sc})`;

    function setActive(idx) {
      if (idx === s.active) return;
      const d = el;
      if (s.active >= 0) d.items[s.active]?.removeAttribute("data-active");
      s.active = idx;
      const it = idx >= 0 ? s.layout[idx]?.item : null;
      const off = !!it && isOff(it);
      if (it) {
        if (!off) d.items[idx].setAttribute("data-active", "");
        d.center.textContent = txt(it.label);
        d.center.classList.toggle("qw-off", off);
      } else d.center.textContent = "";
      if (it && !off) armTip(it); else hideTip();
      const show = !!it && !off;
      if (show) {
        const step = 360 / s.layout.length;
        const dlt = ((((idx * step - s.hlRot) % 360) + 540) % 360) - 180; // najkrótszą drogą
        s.hlRot += dlt;
        if (!s.hlOn) {
          // pojawiający się wskaźnik nie „dojeżdża” ze starego kąta (tylko opacity), a wysuwa się z rozmiaru 1 w następnej klatce
          d.hlWrap.style.transitionProperty = "opacity";
          d.hlWrap.style.transform = hlTransform(1);
          requestAnimationFrame(() => { d.hlWrap.style.transitionProperty = ""; d.hlWrap.style.transform = hlTransform(popScale()); });
        } else d.hlWrap.style.transform = hlTransform(popScale());
      }
      if (show !== s.hlOn) { s.hlOn = show; d.root.classList.toggle("qw-hl-on", show); }
    }

    function sectorAt(x, y) {
      const dx = x - s.cx, dy = y - s.cy;
      if (s.mode === "sticky" && Math.hypot(dx, dy) > s.R) return -1; // w trybie sticky klik działa tylko nad kołem
      const i = pickSector(dx, dy, s.layout.length, DEAD * s.R);
      return s.layout[i] ? i : -1; // puste miejsce = jak martwa strefa
    }

    // droga i „wyjście z martwej strefy” liczymy przy KAŻDYM ruchu (rAF zlewa szybkie ruchy w jeden, a szybki wypad i powrót to też gest)
    function noteMove() {
      if (Math.hypot(s.px - s.cx, s.py - s.cy) > DEAD * s.R) s.leftDead = true;
      s.travel = Math.max(s.travel, Math.hypot(s.px - s.x0, s.py - s.y0));
    }

    function tick() {
      s.raf = 0;
      if (!s.open || s.stealth) return;
      setActive(sectorAt(s.px, s.py));
    }

    // ── otwieranie / zamykanie ──
    function open(p, y2, opts2) {
      p = typeof p === "number" ? Object.assign({}, opts2, { x: p, y: y2 }) : p || {}; // open(x, y[, {mode}]) albo open({x, y, mode})
      if (s.open) return false;
      const mode = p.mode || "sticky";
      const stealth = !!p.stealth && (mode === "drag" || mode === "key"); // tryb ekspercki: koło policzone, ale jeszcze nie narysowane
      const x = Number.isFinite(p.x) ? p.x : last.x, y = Number.isFinite(p.y) ? p.y : last.y;
      // kontekst otwarcia: co jest pod kursorem (aplikacja sama wybiera zestaw poleceń), liczony raz, zanim koło zasłoni stronę
      let target = null;
      try { target = document.elementFromPoint(x, y); } catch { /* poza oknem */ }
      if (target && target.closest(".qw")) target = null;
      s.ctx = { target, event: p.event || null, x, y, mode };
      buildItems(s.ctx);
      const d = el;
      clearTimeout(s.hideTimer);
      const foot = d.foot ? 40 : 0, pad = 8;
      const size = Math.max(180, Math.min(o.size, innerWidth - 2 * pad, innerHeight - 2 * pad - foot));
      s.R = size / 2;
      s.cx = Math.min(Math.max(x, s.R + pad), Math.max(s.R + pad, innerWidth - s.R - pad));
      s.cy = Math.min(Math.max(y, s.R + pad), Math.max(s.R + pad, innerHeight - s.R - pad - foot));
      Object.assign(d.disc.style, { width: `${size}px`, height: `${size}px`, left: `${s.cx - s.R}px`, top: `${s.cy - s.R}px`, transformOrigin: `${x - (s.cx - s.R)}px ${y - (s.cy - s.R)}px` });
      d.disc.style.setProperty("--qw-size", `${size}px`);
      s.downs.clear();
      Object.assign(s, { open: true, mode, x0: x, y0: y, px: x, py: y, travel: 0, leftDead: false, kbd: false, movedFocus: false, prevFocus: document.activeElement,
        stealth, crossed: !!p.crossed });
      if (stealth) { armReveal(); return true; }
      showWheel();
      return true;
    }

    /** Pokazanie koła (zwykłe otwarcie albo wyjście z trybu eksperckiego). */
    function showWheel() {
      const d = el;
      s.stealth = false;
      clearTimeout(s.revealTimer);
      d.root.hidden = false;
      d.root.dataset.state = "enter";
      document.body.classList.add("qw-open");
      void d.root.offsetWidth; // jedno wymuszenie układu przy otwarciu (nie w pętli ruchu): stan początkowy animacji
      d.root.dataset.state = "open";
      s.hlRot = 0;
      d.hlWrap.style.transform = hlTransform(1);
      tick();
      emit("quickwheel:open", { mode: s.mode, x: s.cx, y: s.cy, context: s.ctx });
      if (o.onOpen) o.onOpen({ mode: s.mode, x: s.cx, y: s.cy, context: s.ctx });
    }

    // ── tryb ekspercki (opcja expert): gest trwa, ale koła nie widać, dopóki użytkownik się nie zawaha ──
    const armReveal = () => {
      clearTimeout(s.revealTimer);
      s.ax = s.px; s.ay = s.py; // gdzie ostatnio odnowiono zegar: drobne drżenie ręki go nie odnawia
      s.revealTimer = setTimeout(() => { if (s.open && s.stealth) showWheel(); }, o.expertDelay);
    };
    /** Koniec gestu bez rysowania koła (nic nie było widać, więc nie ma zdarzeń otwarcia/zamknięcia). */
    function quietEnd() {
      clearTimeout(s.revealTimer);
      Object.assign(s, { open: false, stealth: false, mode: "", crossed: false });
      cancelAnimationFrame(s.raf); s.raf = 0;
    }
    function stealthMove(e) {
      const r = Math.hypot(e.clientX - s.x0, e.clientY - s.y0);
      if (!s.crossed) {
        if (r >= o.expertDistance) { s.crossed = true; armReveal(); } // szybki wypad (czas pilnuje zegar z open): zawahanie liczy się od teraz
      } else if (r < o.expertDistance / 2) showWheel(); // powrót do środka = zwykłe koło
      else if (Math.hypot(e.clientX - s.ax, e.clientY - s.ay) >= 3) armReveal(); // dalszy ruch odnawia zegar: zawahanie liczy się od ostatniego ruchu
    }
    /** Puszczenie w trybie eksperckim: szybki ruch uruchamia polecenie z kierunku; reszta kończy się zwykłym kołem lub niczym. */
    function releaseStealth(x, y, via) {
      s.px = x; s.py = y;
      const dx = x - s.x0, dy = y - s.y0, r = Math.hypot(dx, dy);
      // zwykłe kliknięcie albo ruch poniżej progu: koło zostaje otwarte (jak przy kliknięciu). Żadnego wyboru bez widocznego koła
      // (wybór po kącie od przesuniętego środka koła, np. przy krawędzi okna, ominąłby ograniczenia poniżej).
      if (!s.crossed) { showWheel(); s.mode = "sticky"; return true; }
      if (r < o.expertDistance) { quietEnd(); return true; }  // wypad i powrót: jak anulowanie w zwykłym kole
      const i = pickSector(dx, dy, s.layout.length, 0);
      const slot = s.layout[i];
      // ostatnio użyte zmieniają się (ręka ich nie zapamięta), niszczące i wyszarzone wymagają widocznego koła
      if (!slot || slot.recent || slot.item.danger || isOff(slot.item)) { showWheel(); s.mode = "sticky"; setActive(sectorAt(x, y)); return true; }
      if (s.poolIds.has(slot.item.id)) noteUsed(slot.item.id);
      const info = { via: via || (s.mode === "key" ? "key" : "pointer"), index: i, recent: false, context: s.ctx, expert: true };
      const ctx = s.ctx;
      quietEnd();
      flash(txt(slot.item.label), x, y);
      emit("quickwheel:pick", { item: slot.item, index: i, via: info.via, context: ctx, expert: true });
      if (o.onPick) o.onPick(slot.item, info);
      return true;
    }

    // znak przy kursorze po poleceniu z trybu eksperckiego (nazwa, ok. 600 ms; tylko opacity/transform)
    let flashEl = null, flashTimer = 0;
    function flash(text, x, y) {
      if (!flashEl) {
        flashEl = document.createElement("div");
        flashEl.className = "qw-flash";
        flashEl.setAttribute("role", "status");
        (o.host || document.body).appendChild(flashEl);
      }
      flashEl.textContent = text;
      const w = Math.min(240, innerWidth - 16);
      flashEl.style.maxWidth = `${w}px`;
      flashEl.style.left = `${Math.max(8, Math.min(x + 14, innerWidth - w - 8))}px`;
      flashEl.style.top = `${Math.max(8, Math.min(y + 18, innerHeight - 44))}px`;
      flashEl.removeAttribute("data-show");
      void flashEl.offsetWidth; // ponowne uruchomienie przejścia, gdy poprzedni znak jeszcze świeci
      flashEl.setAttribute("data-show", "");
      clearTimeout(flashTimer);
      flashTimer = setTimeout(() => flashEl?.removeAttribute("data-show"), FLASH_MS);
    }

    function close(meta) {
      if (!s.open) return;
      if (s.stealth) { quietEnd(); return; }
      const picked = meta && Number.isInteger(meta.pulse) ? meta.pulse : -1;
      s.open = false;
      s.mode = "";
      cancelAnimationFrame(s.raf); s.raf = 0;
      hideTip();
      const d = el;
      if (s.movedFocus && s.prevFocus && s.prevFocus.isConnected) { try { /** @type {HTMLElement} */ (s.prevFocus).focus({ preventScroll: true }); } catch { /* element zniknął */ } }
      s.prevFocus = null; s.movedFocus = false;
      d.items[s.active]?.removeAttribute("data-active");
      if (picked >= 0) d.items[picked]?.classList.add("qw-picked");
      d.root.dataset.state = "closing";
      d.root.dataset.picked = picked >= 0 ? "1" : "";
      document.body.classList.remove("qw-open");
      clearTimeout(s.hideTimer);
      const finish = () => { if (!s.open) { d.root.hidden = true; d.root.dataset.state = "closed"; d.items.forEach((b) => b?.classList.remove("qw-picked")); } };
      if (reduceMq.matches) finish(); else s.hideTimer = setTimeout(finish, picked >= 0 ? 200 : 140);
      emit("quickwheel:close", { picked: picked >= 0 });
      if (o.onClose) o.onClose({ picked: picked >= 0 });
    }

    function pick(i, via) {
      if (s.stealth) return; // wybór tylko przy widocznym kole (tryb ekspercki ma własną ścieżkę z ograniczeniami)
      const slot = s.layout[i];
      if (!slot || isOff(slot.item)) { close(); return; }
      if (s.poolIds.has(slot.item.id)) noteUsed(slot.item.id); // polecenia kontekstowe spoza puli nie wypychają „ostatnich”
      const info = { via, index: i, recent: slot.recent, context: s.ctx };
      close({ pulse: i });
      emit("quickwheel:pick", { item: slot.item, index: i, via, context: s.ctx });
      if (o.onPick) o.onPick(slot.item, info);
    }

    function emit(name, detail) { el?.root.dispatchEvent(new CustomEvent(name, { bubbles: true, detail })); }

    /** Puszczenie gestu (środkowy przycisk / klawisz / gest aplikacji) w punkcie (x, y). */
    function release(x, y, via) {
      if (!s.open || (s.mode !== "drag" && s.mode !== "key")) return;
      s.px = x; s.py = y; noteMove();
      if (s.stealth && releaseStealth(x, y, via)) return;
      tick();
      const r = Math.hypot(x - s.cx, y - s.cy);
      const key = s.mode === "key";
      if (!key && s.travel < MOVE_PX) { s.mode = "sticky"; return; }                  // zwykły klik: koło zostaje
      if (r <= DEAD * s.R) { if (!key && !s.leftDead) s.mode = "sticky"; else close(); return; }
      const i = pickSector(x - s.cx, y - s.cy, s.layout.length, DEAD * s.R);
      if (i < 0) close(); else pick(i, via || (key ? "key" : "pointer"));
    }

    // ── stuknięcie dwoma palcami (opcja twoFingerTap; domyślnie wyłączona) ──
    // Dwa dotknięcia typu touch w odstępie ≤ 140 ms, oba puszczone w ≤ 400 ms od pierwszego, palce nie ruszyły się > 14 px.
    // (Progi „ludzkie”: na prawdziwym iPadzie palce rzadko lądują w 60 ms; wcześniejsze 60/250/10 były za wąskie.)
    // Niczego nie blokujemy (żadnego preventDefault): przewijanie i powiększanie dwoma palcami działa jak zawsze —
    // gdy palce się ruszą, przytrzymają dłużej albo przeglądarka przejmie gest (pointercancel), nic się nie dzieje.
    // Diagnostyka: localStorage.setItem("qw-debug", "1") → konsola wypisuje „[quick-wheel] …” z powodem odrzucenia gestu.
    const TAP2 = { gap: 140, hold: 400, slop: 14, stale: 1500 };
    const touchDown = new Map(); // pointerId → czas zdarzenia (zgubione pointerup nie może zablokować gestu na zawsze)
    let tt = null;
    const tapEnabled = () => (typeof o.twoFingerTap === "function" ? !!o.twoFingerTap() : !!o.twoFingerTap);
    const dbgOn = () => { try { return root.localStorage.getItem("qw-debug") === "1"; } catch { return false; } };
    let dbgIntro = false;
    function dbg(...a) {
      if (!dbgOn()) return;
      if (!dbgIntro) {
        dbgIntro = true;
        const mm = (q) => { try { return matchMedia(q).matches; } catch { return "?"; } };
        console.info("[quick-wheel] diagnostyka włączona (wyłączysz: localStorage.removeItem('qw-debug')). Urządzenie:", {
          ekran: `${screen.width}x${screen.height}`, okno: `${innerWidth}x${innerHeight}`, dpr: devicePixelRatio,
          pointerCoarse: mm("(pointer: coarse)"), pointerFine: mm("(pointer: fine)"), anyPointerFine: mm("(any-pointer: fine)"), anyHover: mm("(any-hover: hover)"),
          maxTouchPoints: navigator.maxTouchPoints, dwaPalce: tapEnabled(), ua: navigator.userAgent,
        });
      }
      console.info("[quick-wheel]", ...a);
    }
    const reject = (g, why) => { if (g && !g.bad) { g.bad = why; dbg("gest odrzucony:", why); } };
    function tapDown(e) {
      if (e.pointerType !== "touch") { if (dbgOn()) dbg(`dotyk pominięty: pointerType=${e.pointerType}`); return; }
      for (const [id, t] of touchDown) if (e.timeStamp - t > TAP2.stale) { touchDown.delete(id); dbg(`zgubione pointerup (id ${id}) — czyszczę`); }
      touchDown.set(e.pointerId, e.timeStamp);
      if (touchDown.size === 1) {
        const on = tapEnabled();
        tt = on ? { t0: e.timeStamp, pts: new Map(), bad: "" } : null;
        dbg(on ? `palec 1 w dół (${Math.round(e.clientX)},${Math.round(e.clientY)})` : "dwa palce wyłączone przez aplikację (twoFingerTap = false, np. telefon)");
      }
      if (!tt) return;
      const dt = Math.round(e.timeStamp - tt.t0);
      if (touchDown.size > 2) reject(tt, "trzeci palec");
      else if (dt > TAP2.gap) reject(tt, `drugi palec po ${dt} ms (limit ${TAP2.gap})`);
      else if (touchDown.size === 2) dbg(`palec 2 w dół po ${dt} ms`);
      tt.pts.set(e.pointerId, { x0: e.clientX, y0: e.clientY });
    }
    function tapMove(e) {
      const p = tt && e.pointerType === "touch" && tt.pts.get(e.pointerId);
      if (!p) return;
      const d = Math.round(Math.hypot(e.clientX - p.x0, e.clientY - p.y0));
      if (d > TAP2.slop) reject(tt, `palec przesunął się o ${d} px (limit ${TAP2.slop})`);
    }
    function tapUp(e, cancelled) {
      if (e.pointerType !== "touch") return;
      touchDown.delete(e.pointerId);
      if (!tt) return;
      if (cancelled) reject(tt, "przeglądarka przejęła gest (pointercancel — przewijanie/powiększanie)");
      if (touchDown.size) return;
      const g = tt; tt = null;
      const dur = Math.round(e.timeStamp - g.t0);
      if (!g.bad && g.pts.size !== 2) reject(g, `tylko ${g.pts.size} palec (drugi nie dotarł jako pointerdown)`);
      if (!g.bad && dur > TAP2.hold) reject(g, `palce puszczone po ${dur} ms (limit ${TAP2.hold})`);
      if (!g.bad && s.open) reject(g, "koło już jest otwarte");
      if (!g.bad && o.canOpen && !o.canOpen(e)) reject(g, "aplikacja zablokowała otwarcie (canOpen) w tym miejscu");
      if (g.bad) return;
      const [a, b] = [...g.pts.values()];
      const x = (a.x0 + b.x0) / 2, y = (a.y0 + b.y0) / 2;
      dbg(`OK, dwa palce po ${dur} ms — otwieram koło w (${Math.round(x)},${Math.round(y)})`);
      // po zakończeniu bieżącego zdarzenia, żeby to samo pointerup nie trafiło już w otwarte koło
      setTimeout(() => open({ x, y, mode: "sticky", event: e }), 0);
    }

    // ── wskaźnik ──
    const swallowOnce = (type) => { const h = (e) => { e.stopPropagation(); e.preventDefault(); }; window.addEventListener(type, h, { capture: true, once: true }); setTimeout(() => window.removeEventListener(type, h, true), 400); };

    function onMove(e) {
      last = { x: e.clientX, y: e.clientY };
      tapMove(e);
      if (!s.open) { keyFlick(e); return; }
      s.px = e.clientX; s.py = e.clientY;
      noteMove();
      if (s.stealth) { stealthMove(e); if (s.stealth) return; }
      s.kbd = false; // ruch myszy znów przejmuje wybór po strzałkach
      if (!s.raf) s.raf = requestAnimationFrame(tick);
    }
    function onMouseDown(e) {
      if (s.open) {
        e.preventDefault(); // nic pod kołem nie dostaje fokusu ani zaznaczenia
        if (e.button === 1 || s.stealth) close(); // drugi klik w trakcie niewidocznego gestu go przerywa
        return;
      }
      if (!o.middleButton || e.button !== 1 || (o.canOpen && !o.canOpen(e))) return;
      e.preventDefault(); // bez autoprzewijania przeglądarki i wklejania (Linux)
      open({ x: e.clientX, y: e.clientY, mode: "drag", event: e, stealth: expertOn() });
    }
    function onPointerDown(e) {
      tapDown(e);
      if (!s.open) return;
      s.downs.add(e.pointerId);
      if (s.mode === "sticky" && Math.hypot(e.clientX - s.cx, e.clientY - s.cy) > s.R + (el.foot ? 48 : 0) && !el.foot?.contains(/** @type {Node} */ (e.target))) {
        e.preventDefault(); e.stopPropagation();
        swallowOnce("click");
        close();
      }
    }
    function onPointerUp(e) {
      tapUp(e, false);
      if (!s.open) return;
      if (s.mode === "drag") { if (e.button === 1) release(e.clientX, e.clientY, "pointer"); return; }
      if (s.mode !== "sticky" || el.foot?.contains(/** @type {Node} */ (e.target))) return;
      if (!s.downs.delete(e.pointerId)) return; // wybiera dopiero dotknięcie, które zaczęło się przy otwartym kole
      if (e.button > 0) { close(); return; }
      s.px = e.clientX; s.py = e.clientY;
      const i = sectorAt(e.clientX, e.clientY);
      if (i >= 0) pick(i, "pointer");
    }
    function onAux(e) { if (e.button === 1 && (s.open || (o.middleButton && !(o.canOpen && !o.canOpen(e))))) e.preventDefault(); }

    // ── klawiatura ──
    function step(dir) {
      const n = s.layout.length;
      if (!n) return;
      let i = s.active;
      for (let k = 0; k < n; k++) {
        i = i < 0 ? (dir > 0 ? 0 : n - 1) : (i + dir + n) % n;
        if (s.layout[i] && !isOff(s.layout[i].item)) break;
      }
      focusItem(i);
    }
    function focusItem(i) {
      s.kbd = true;
      s.movedFocus = true;
      setActive(i);
      el.items[i]?.focus({ preventScroll: true });
    }
    function onOpenKey(e) {
      const k = e.key;
      const stop = () => { e.preventDefault(); e.stopImmediatePropagation(); };
      if (s.stealth) { // koła nie widać: wybierać nie wolno, przerywa tylko Esc; litery nadal nie lecą pod spód (autopowtarzanie Q)
        if (k === "Escape") { stop(); close(); } else if (k.length === 1 && !e.ctrlKey && !e.metaKey) stop();
        return;
      }
      if (k === "Escape") { stop(); close(); }
      else if (k === "ArrowRight" || k === "ArrowDown" || (k === "Tab" && !e.shiftKey)) { stop(); step(1); }
      else if (k === "ArrowLeft" || k === "ArrowUp" || (k === "Tab" && e.shiftKey)) { stop(); step(-1); }
      else if (k === "Home") { stop(); s.active = -1; step(1); }
      else if (k === "End") { stop(); s.active = -1; step(-1); }
      else if (k === "Enter" || k === " ") {
        if (s.active >= 0) { stop(); pick(s.active, s.kbd ? "keyboard" : "pointer"); }
      } else if (k.length === 1 && !e.ctrlKey && !e.metaKey) stop(); // litery nie lecą „pod spód” (np. do edytora komórki)
    }

    function dispatchKey(type) {
      const t = s.keyTarget && s.keyTarget.isConnected ? s.keyTarget : document.activeElement || document.body;
      replaying = true;
      try { t.dispatchEvent(new KeyboardEvent(type, { key: s.keyEvt.key, code: s.keyEvt.code, bubbles: true, cancelable: true, composed: true })); } finally { replaying = false; }
    }
    function endKey(replay, withUp) {
      clearTimeout(s.keyTimer);
      const was = s.keyState;
      s.keyState = "";
      if (was === "pending" && replay) { dispatchKey("keydown"); if (withUp) dispatchKey("keyup"); }
    }
    // Q + szybki ruch myszą, zanim minie holdDelay: koło otwiera się niewidocznie, a puszczenie Q wybiera polecenie z kierunku
    function keyFlick(e) {
      if (s.keyState !== "pending" || !s.keyOrigin || !expertOn()) return;
      if (Math.hypot(e.clientX - s.keyOrigin.x, e.clientY - s.keyOrigin.y) < o.expertDistance) return;
      clearTimeout(s.keyTimer);
      s.keyState = "held";
      if (!open({ x: s.keyOrigin.x, y: s.keyOrigin.y, mode: "key", stealth: true, crossed: true })) s.keyState = "";
    }
    function onKeyDown(e) {
      if (replaying) return;
      if (s.open) { onOpenKey(e); return; }
      if (!holdKey) return;
      const isHold = e.key.toLowerCase() === holdKey;
      if (s.keyState) {
        if (isHold) { e.preventDefault(); e.stopImmediatePropagation(); return; }  // autopowtarzanie przytrzymanego klawisza
        if (s.keyState === "pending") endKey(true, false);                          // inny klawisz w locie: najpierw oddaj „q”
        return;
      }
      if (!isHold || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey || e.isComposing) return;
      if (editable(e.target) || dialogOpen() || (o.canOpen && !o.canOpen(e))) return;
      e.preventDefault(); e.stopImmediatePropagation();
      s.keyState = "pending";
      s.keyTarget = e.target;
      s.keyEvt = { key: e.key, code: e.code };
      s.keyOrigin = { x: last.x, y: last.y };
      s.keyTimer = setTimeout(() => {
        if (s.keyState !== "pending") return;
        s.keyState = "held";
        if (!open({ x: last.x, y: last.y, mode: "key", event: e })) s.keyState = "";
      }, o.holdDelay);
    }
    function onKeyUp(e) {
      if (replaying || !holdKey || e.key.toLowerCase() !== holdKey || !s.keyState) return;
      e.preventDefault(); e.stopImmediatePropagation();
      if (s.keyState === "pending") { endKey(true, true); return; }                 // stuknięcie: zwykłe „q”
      s.keyState = "";
      if (s.open && s.mode === "key") release(last.x, last.y, "key");
    }
    const cancelKey = () => endKey(false, false);

    // ── podpięcie ──
    const closeIfOpen = () => { if (s.open) close(); };
    const noScroll = (e) => { if (s.open) e.preventDefault(); };
    /** @type {[string, any, any][]} */
    const L = [
      ["pointermove", onMove, { capture: true, passive: true }],
      ["mousedown", onMouseDown, true], ["auxclick", onAux, true], ["pointerdown", onPointerDown, true],
      ["pointerup", onPointerUp, true], ["pointercancel", (e) => { tapUp(e, true); closeIfOpen(); }, true],
      ["keydown", onKeyDown, true], ["keyup", onKeyUp, true],
      ["wheel", noScroll, { capture: true, passive: false }], ["contextmenu", (e) => { if (s.open) { e.preventDefault(); } }, true],
      ["blur", () => { cancelKey(); closeIfOpen(); }, false], ["resize", closeIfOpen, false],
    ];
    for (const [t, h, op] of L) window.addEventListener(t, h, op);

    return {
      open, release, close: () => close(), isOpen: () => s.open, noteUsed,
      destroy() {
        cancelKey(); closeIfOpen(); clearTimeout(flashTimer);
        for (const [t, h, op] of L) window.removeEventListener(t, h, op);
        el?.root.remove(); el = null;
        flashEl?.remove(); flashEl = null;
      },
    };
  }

  api.createQuickWheel = createQuickWheel;
})(typeof globalThis !== "undefined" ? globalThis : window);

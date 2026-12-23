// @ts-check
// virt-rows.js — „Nowy silnik tabeli”: wirtualizacja wierszy.
//
// Dlaczego: koszt każdej akcji (sort, filtr, przebudowa, przewijanie) rósł liniowo
// z liczbą wierszy w DOM — przy 5000 wierszach sort ~3 s na średnim telefonie
// (docs/notes/virt-baseline-cpu4.json). Excel/Google Sheets rysują tylko to, co widać.
// Tu robimy to samo: w <tbody> żyje okno widocznych wierszy + zapas (overscan)
// po obu stronach, a resztę wysokości udają dwa wiersze-wypełniacze (.vr-spacer).
// Przewijanie zostaje NATYWNE (ta sama fizyka iOS), zmienia się tylko zawartość.
//
// Zasady (każda z czegoś wynika):
// - Wiersze buduje ten sam buildTableRow() co stary render → identyczny wygląd.
// - Przejmujemy render tylko gdy: przełącznik włączony, wierszy > VIRT_MIN_ROWS,
//   brak scaleń (rowspan przecięty krawędzią okna) i brak zawijania tekstu (wysokości
//   nieprzewidywalne) — wtedy rysujemy wszystko po staremu, z limitem wierszy.
// - Wysokości: znane z góry (ręczne / z Excela) albo zmierzone po narysowaniu
//   (pamiętane po kluczu wiersza), reszta = typowa wysokość zmierzona na starcie.
// - KOTWICA: gdy dokładamy wiersze NAD widokiem, a ich prawdziwa wysokość różni się
//   od szacunku, górny wypełniacz koryguje się tak, by widoczny wiersz nie drgnął.
//   Różnicę (drift) wyrównujemy dopiero w spoczynku, razem ze scrollTop — w tej samej
//   klatce, więc niewidocznie. W trakcie gestu NIE ruszamy scrollTop (na iOS zabija
//   to rozpęd).
// - Wypełniacze mają w tle linie siatki: przy bardzo szybkim machnięciu, zanim
//   dorysujemy wiersze, widać pustą siatkę (jak w Excelu), a nie białą dziurę.
//
// Przełącznik: Widok → „Nowy silnik tabeli” (domyślnie włączony, zapamiętany na urządzeniu).
// `?virt=1` / `?virt=off` w adresie wymusza na tę sesję (testy, A/B).

const VIRT_PREF_KEY = "swb-virt-rows-v1";
const VIRT_MIN_ROWS = 200;       // do tylu wierszy stary render i tak jest tani
const VIRT_OVERSCAN = 1.0;       // zapas po każdej stronie, w wysokościach okna
const VIRT_MARGIN = 0.8;         // dorysuj, gdy do krawędzi okna zostało mniej niż tyle ekranów
const VIRT_POOL_MAX = 600;       // odłączone wiersze trzymane do ponownego użycia
const VIRT_MAX_MERGE_ROWS = 300; // wyższe scalenie = okno musiałoby mieścić je całe — wtedy stary render
const VIRT_IDLE_MS = 220;        // spoczynek po przewijaniu → wyrównanie driftu
// Zapas wg prędkości (2026-11-02, nagranie z szybkiego Maca: przy szybkim kółku/pasku tabela bywała
// chwilowo pusta — przeglądarka przesuwa obraz, zanim skrypt dorysuje wiersze, a stały zapas 1 ekranu
// był za mały na skoki 120 Hz). Z przodu: tyle, ile przejedzie się w VIRT_LOOKAHEAD_MS, do
// VIRT_MAX_AHEAD ekranów; z tyłu zostaje VIRT_BEHIND. Wolne przewijanie = jak dotąd (1 ekran).
const VIRT_LOOKAHEAD_MS = 250;
const VIRT_MAX_AHEAD = 4;
const VIRT_BEHIND = 0.6;
// Budżet komórek DOM w oknie: wąskie arkusze (3–6 kol.) dostają pełne 4 ekrany zapasu,
// a szerokie stylowane tabele (np. 33 kol.) utrzymują ~2 ekrany zapasu także na dużych ekranach
// (1608×1051) bez puchnięcia DOM powyżej ~5500 komórek naraz.
const VIRT_MAX_WINDOW_CELLS = 5500;

const swbVirt = (() => {
  const urlForced = (() => {
    try {
      const v = new URLSearchParams(location.search).get("virt");
      if (v === "1" || v === "on") return true;
      if (v === "0" || v === "off") return false;
    } catch (_) {}
    return null;
  })();
  // Domyślnie WŁĄCZONY od 2026-11-02 (plan „jeden silnik”: scalenia, zawijanie, zablokowane kolumny
  // i wymiary z Excela obsłużone; test Mateusza na iPhonie OK). Wyłączony tylko po świadomym
  // odznaczeniu w Widoku (zapisane „0”).
  let enabledPref = (() => { try { return localStorage.getItem(VIRT_PREF_KEY) !== "0"; } catch (_) { return true; } })();

  let st = null;           // stan zamontowanego okna (null = stary render)
  const heightCache = new Map(); // rowKey -> { h, f } (f = wysokość wymuszona przy pomiarze)
  let heightEnv = "";
  let defaultH = 28;       // typowa wysokość wiersza w tym środowisku
  let defaultMeasured = false;
  let touchActive = false;
  let lastScrollAt = 0;
  let idleTimer = 0;
  let measureRaf = 0;
  /** @type {Array<() => void>} */
  const idleCallbacks = [];
  let lastUserInputAt = 0; // kółko / klawisz (zdarzenie scroll tuż po nim)
  let pointerHeld = false;  // przeciąganie paska przewijania trwa, póki przycisk wciśnięty
  let hitBottom = false;
  let velocity = 0;        // px/ms, + = w dół (onScroll)
  let lastScrollTop = 0;
  const stats = { checks: 0, misses: 0 };   // przewijanie dotarło do samego dołu od ostatniego spoczynku (settle)
  // W ruchu (palec na ekranie albo rozpęd po jego zdjęciu) NIE piszemy scrollTop —
  // na iOS każdy zapis zatrzymuje rozpęd. Rozpęd = zdarzenia scroll wciąż napływają.
  const inMotion = () => touchActive || performance.now() - lastScrollAt < VIRT_IDLE_MS;

  function enabled() { return urlForced !== null ? urlForced : enabledPref; }
  function setEnabled(v) {
    enabledPref = !!v;
    try { localStorage.setItem(VIRT_PREF_KEY, v ? "1" : "0"); } catch (_) {}
  }
  function isForcedByUrl() { return urlForced !== null; }
  function isActive() { return !!st; }

  function fixedHeightOf(row, useExcelLayout) {
    let h = manualRowHeights[row.rowIndex0] || (manualRowHeightAll > 0 ? manualRowHeightAll : 0);
    // tylko WŁASNA wysokość wiersza z pliku — domyślną arkusza (excelFileRowHeight) wiersz po narysowaniu
    // przekracza o 1–2 px (czcionka, obramowanie), więc tu jej nie zakładamy: takie wiersze są mierzone.
    // Wysokość z Excela rośnie razem z powiększeniem (identycznie jak excelFileRowHeight w table.js) —
    // bez mnożenia przez zoom przy 110% model rozjeżdżał się o ~10% (>1000 px na 563 wierszach).
    if (!h && useExcelLayout) {
      const own = toPixelHeight(currentSheetRowHeights[row.rowIndex0]);
      if (own) {
        const zoom = (typeof zoomLevelEl !== "undefined" && parseFloat(zoomLevelEl.value)) || 1;
        h = Math.round(own * zoom);
      }
    }
    return h || 0;
  }

  // Układ scaleń dla WSZYSTKICH wierszy (render dostaje go tylko dla pierwszych „limit” wierszy).
  function mergeLayoutFor(rows, colCount, model) {
    if (model.mode !== "wide" || !Array.isArray(currentMerges) || !currentMerges.length) return null;
    const m = computeMergeLayout(rows, colCount);
    return m && (m.anchors.size || m.covered.size) ? m : null;
  }
  function tooTallMerge(layout) {
    if (!layout) return false;
    for (const a of layout.anchors.values()) if (a.rowspan > VIRT_MAX_MERGE_ROWS) return true;
    return false;
  }

  // Scalenia (2026-11-02): wiersze scalenia rysujemy zawsze razem — okno rozszerza się do całego
  // scalenia (spanStart/spanEnd), więc kotwica z rowspan nigdy nie znika spod przykrytych wierszy.
  function canVirtualize(rows, headers, model, layout) {
    return enabled()
      && rows.length > VIRT_MIN_ROWS
      && !tooTallMerge(layout); // zawijanie wszystkich komórek też (2026-11-02): wysokości są mierzone
  }
  function mergeSpans(layout, n) {
    if (!layout) return null;
    let any = false;
    const start = new Int32Array(n);
    const end = new Int32Array(n);
    for (let i = 0; i < n; i++) { start[i] = i; end[i] = i; }
    for (const [key, a] of layout.anchors) {
      if (!(a.rowspan > 1)) continue;
      const top = parseInt(key, 10);
      const bottom = Math.min(n - 1, top + a.rowspan - 1);
      for (let p = top; p <= bottom; p++) {
        if (start[p] > top) start[p] = top;
        if (end[p] < bottom) end[p] = bottom;
        any = true;
      }
    }
    return any ? { start, end } : null;
  }
  // Brzegi okna nie mogą przecinać scalenia (scalenia mogą się zazębiać — powtarzamy do skutku).
  function clampToMerges(ns, ne) {
    const sp = st && st.spans;
    if (!sp) return [ns, ne];
    for (let k = 0; k < 8; k++) {
      const s2 = sp.start[ns];
      const e2 = sp.end[ne];
      if (s2 === ns && e2 === ne) break;
      ns = s2; ne = e2;
    }
    return [ns, ne];
  }

  // ── wysokości i pozycje (prefix[i] = górna krawędź wiersza i w „modelu”) ──────
  // st.h[i] = najlepsza wiedza o wysokości wiersza i; st.known[i] = 1 gdy zmierzona
  // albo wymuszona (reszta = defaultH). Tablice typowane → przeliczenie pozycji przy
  // 100 000 wierszy to ułamek milisekundy.
  function heightAt(i) { return st.h[i]; }
  function fillHeights() {
    for (let i = 0; i < st.n; i++) {
      const c = heightCache.get(st.keys[i]);
      const f = st.fixed[i];
      if (c && c.f === f) { st.h[i] = c.h; st.known[i] = 1; }
      else if (f) { st.h[i] = f; st.known[i] = 1; }
      else { st.h[i] = defaultH; st.known[i] = 0; }
    }
  }
  function rebuildPrefix() {
    const n = st.n;
    const p = st.prefix;
    const h = st.h;
    let acc = 0;
    for (let i = 0; i < n; i++) { p[i] = acc; acc += h[i]; }
    p[n] = acc;
  }
  // największe i, dla którego prefix[i] <= y
  function indexAt(y) {
    const p = st.prefix;
    let lo = 0; let hi = st.n - 1;
    if (y <= 0) return 0;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (p[mid] <= y) lo = mid; else hi = mid - 1;
    }
    return lo;
  }

  function makeSpacer(cls) {
    const tr = document.createElement("tr");
    tr.className = `vr-spacer ${cls}`;
    tr.setAttribute("aria-hidden", "true");
    const td = document.createElement("td");
    td.colSpan = st.colCount + 1;
    tr.appendChild(td);
    return tr;
  }
  function setSpacer(which, px) {
    const tr = which === "top" ? st.topSpacer : st.bottomSpacer;
    const h = Math.max(0, Math.round(px * 100) / 100);
    if (h <= 0.5) {
      if (tr.isConnected) tr.remove();
    } else {
      tr.firstChild.style.height = `${h}px`;
      if (!tr.isConnected) {
        if (which === "top") tbodyEl.insertBefore(tr, tbodyEl.firstChild);
        else tbodyEl.appendChild(tr); // ostatni — żeby `tr:last-child` łapał go, a nie wiersz danych
      }
    }
    if (which === "top") st.topPx = h <= 0.5 ? 0 : h;
  }

  function buildRow(i) {
    return buildTableRow(st.buildCtx, st.rows[i], i);
  }

  function prunePool() {
    const pool = st.buildCtx.nextRowNodes;
    if (pool.size <= VIRT_POOL_MAX) return;
    for (const [key, tr] of pool) {
      if (pool.size <= VIRT_POOL_MAX * 0.8) break;
      if (!tr.isConnected) pool.delete(key);
    }
  }

  // Mierzy świeżo wstawione wiersze (jeden odczyt układu) i zapisuje w pamięci wysokości.
  // Zwraca true, gdy coś się różniło od założeń (trzeba przeliczyć pozycje).
  function measure(list) {
    let changed = false;
    for (let k = 0; k < list.length; k++) {
      const i = list[k];
      const tr = st.nodes[i - st.s];
      if (!tr) continue;
      const h = tr.getBoundingClientRect().height;
      if (!(h > 0)) continue;
      heightCache.set(st.keys[i], { h, f: st.fixed[i] });
      if (Math.abs(st.h[i] - h) > 0.01) changed = true;
      st.h[i] = h;
      st.known[i] = 1;
    }
    return changed;
  }

  function applyMeasuredHeights(changed) {
    if (!defaultMeasured) {
      const t = typicalHeight();
      if (t) {
        defaultMeasured = true;
        if (Math.abs(t - defaultH) > 0.01) {
          defaultH = t;
          for (let i = 0; i < st.n; i++) if (!st.known[i]) st.h[i] = defaultH;
          tbodyEl.style.setProperty("--vr-row-h", `${defaultH}px`);
          changed = true;
        }
      }
    }
    if (changed) rebuildPrefix();
  }

  // Odczyt wysokości po naturalnym layoucie przeglądarki (rAF) — bez wymuszania synchronicznego
  // reflow PRZED setSpacer() w trakcie przewijania w dół lub skoku (w WebKit oszczędza cały
  // podwójny przeliczenie układu tabeli na każdym kroku scrolla).
  function scheduleMeasure() {
    if (measureRaf || !st) return;
    measureRaf = requestAnimationFrame(() => {
      measureRaf = 0;
      if (!st) return;
      const list = [];
      for (let i = st.s; i <= st.e; i++) {
        if (!heightCache.has(st.keys[i])) list.push(i);
      }
      if (!list.length) return;
      if (!measure(list)) return;
      applyMeasuredHeights(true);
      st.drift = st.topPx - st.prefix[st.s];
      const wantBot = st.prefix[st.n] - st.prefix[st.e + 1];
      const curBot = st.bottomSpacer.isConnected ? parseFloat(st.bottomSpacer.firstChild.style.height) || 0 : 0;
      if (Math.abs(wantBot - curBot) > 1) setSpacer("bottom", wantBot);
      const { top: domTop, clientH } = viewport();
      fillViewport(domTop, clientH);
    });
  }

  // Ustawia DOM na wiersze [ns, ne]. anchor = { i, domTop } — wiersz, który ma zostać
  // dokładnie tam, gdzie był (y względem góry <tbody>), albo null (skok).
  function place(ns, ne, anchor, syncMeasure = false) {
    [ns, ne] = clampToMerges(ns, ne);
    const oldS = st.s; const oldE = st.e;
    const added = [];
    const spillFresh = [];
    const overlap = st.nodes.length && ns <= oldE && ne >= oldS;
    if (!overlap) {
      st.nodes.forEach((tr) => tr.remove());
      const frag = document.createDocumentFragment();
      const nodes = [];
      for (let i = ns; i <= ne; i++) { const tr = buildRow(i); nodes.push(tr); frag.appendChild(tr); added.push(i); }
      if (st.bottomSpacer.isConnected) tbodyEl.insertBefore(frag, st.bottomSpacer);
      else tbodyEl.appendChild(frag);
      spillFresh.push(...nodes);
      st.nodes = nodes;
    } else {
      // zdejmij to, co wyjeżdża (okna się nakładają, więc coś zawsze zostaje)
      while (st.s < ns) { st.nodes.shift().remove(); st.s++; }
      while (st.s + st.nodes.length - 1 > ne) st.nodes.pop().remove();
      // dołóż z góry
      if (ns < st.s) {
        const frag = document.createDocumentFragment();
        const fresh = [];
        for (let i = ns; i < st.s; i++) { const tr = buildRow(i); fresh.push(tr); frag.appendChild(tr); added.push(i); }
        tbodyEl.insertBefore(frag, st.nodes[0]);
        spillFresh.push(...fresh);
        st.nodes = fresh.concat(st.nodes);
        st.s = ns;
      }
      // dołóż z dołu
      const curE = st.s + st.nodes.length - 1;
      if (ne > curE) {
        const frag = document.createDocumentFragment();
        const fresh = [];
        for (let i = curE + 1; i <= ne; i++) { const tr = buildRow(i); st.nodes.push(tr); frag.appendChild(tr); added.push(i); fresh.push(tr); }
        if (st.bottomSpacer.isConnected) tbodyEl.insertBefore(frag, st.bottomSpacer);
        else tbodyEl.appendChild(frag);
        spillFresh.push(...fresh);
      }
    }
    st.s = ns; st.e = ne;

    // Pomiar synchroniczny PRZED setSpacer("top") jest potrzebny WYŁĄCZNIE gdy dokładamy
    // niezmierzone wiersze NAD kotwicą (przewijanie w górę w nieodwiedzone miejsce), na starcie
    // (kalibracja defaultH) albo gdy wywołujący jawnie tego potrzebuje (np. zawijanie przy dole).
    // Przy przewijaniu w dół i skokach górny wypełniacz NIE zależy od wysokości nowych wierszy,
    // więc mierzymy je w rAF (po naturalnym layoucie → zero wymuszonego reflow w onScroll).
    const unmeasured = added.length ? added.filter((i) => !heightCache.has(st.keys[i])) : [];
    const needSync = unmeasured.length > 0
      && (syncMeasure || !defaultMeasured || (!!anchor && unmeasured.some((i) => i < anchor.i)));
    if (needSync) {
      applyMeasuredHeights(measure(unmeasured));
    }

    // górny wypełniacz: kotwica trzyma widoczny wiersz w miejscu
    let top = st.prefix[ns];
    if (anchor && anchor.i >= ns && anchor.i <= ne) top = anchor.domTop - (st.prefix[anchor.i] - st.prefix[ns]);
    let shift = 0;
    // Ujemnego wypełniacza nie ma — wtedy (i na samej górze poza ruchem) oddajemy
    // różnicę przez scrollTop. Na górze W RUCHU zostaje chwilowa szczelina z siatką,
    // domknie ją settle() po zatrzymaniu.
    if (top < 0 || (ns === 0 && Math.abs(top) > 0.5 && !inMotion())) {
      shift = st.prefix[ns] - top;
      top = st.prefix[ns];
    }
    setSpacer("top", top);
    st.drift = st.topPx - st.prefix[ns];
    setSpacer("bottom", st.prefix[st.n] - st.prefix[ne + 1]);
    if (shift) tableWrapEl.scrollTop += shift;
    // Kolejność rAF: najpierw odczyt wysokości (scheduleMeasure), POTEM zapisy klas/spanów w swbSpill,
    // żeby odczyt getBoundingClientRect() nie wymuszał drugiego layoutu po mutacjach swbSpill.
    if (unmeasured.length > 0 && !needSync) scheduleMeasure();
    if (spillFresh.length && typeof swbSpill !== "undefined") swbSpill.scheduleRows(spillFresh);
    prunePool();
    return shift;
  }

  // Typowa wysokość = mediana zmierzonych wierszy bez wymuszonej wysokości
  // (a gdy wszystkie zmierzone wiersze mają wymuszoną wysokość z pliku — ich mediana,
  // żeby defaultH i budżet okna znały prawdziwą gęstość i defaultMeasured nie zostawało false).
  function typicalHeight() {
    const hs = [];
    const all = [];
    for (let i = st.s; i <= st.e && hs.length < 200; i++) {
      const c = heightCache.get(st.keys[i]);
      if (!c) continue;
      all.push(c.h);
      if (!st.fixed[i]) hs.push(c.h);
    }
    const src = hs.length ? hs : all;
    if (!src.length) return 0;
    src.sort((a, b) => a - b);
    return src[src.length >> 1];
  }

  function viewport() {
    const scrollTop = tableWrapEl.scrollTop;
    const clientH = tableWrapEl.clientHeight || 1;
    return { top: scrollTop - st.bodyTop, clientH };
  }

  // Zapas przed i za oknem w ekranach — wg prędkości przewijania (velocity: px/ms, + = w dół).
  function overscan(clientH) {
    const fast = Math.abs(velocity) * VIRT_LOOKAHEAD_MS / clientH; // ile ekranów przejedzie się zaraz
    // tylko przewijanie przez użytkownika — programowe skoki (panel analiz, przewinięcie do komórki)
    // liczą pozycję celu z modelu i duży zapas z przodu je rozjeżdżał (virt-guard 7–9)
    const byUser = pointerHeld || touchActive || performance.now() - lastUserInputAt < 500;
    if (!byUser || fast < 0.5 || performance.now() - lastScrollAt > 150) return { up: VIRT_OVERSCAN, down: VIRT_OVERSCAN };
    // słabsze urządzenia oraz szerokie tabele: mniejszy zapas z przodu, żeby jedno place()
    // nie blokowało głównego wątku w Safari/WebKit (co dawało białą siatkę podczas flingu)
    const baseCap = typeof IS_LOW_POWER !== "undefined" && IS_LOW_POWER ? 2.5 : VIRT_MAX_AHEAD;
    const rowsPerScreen = Math.max(1, clientH / Math.max(16, defaultH));
    const cols = Math.max(1, (st ? st.colCount : 10) + 1);
    const budgetCap = Math.max(1.0, (VIRT_MAX_WINDOW_CELLS / (cols * rowsPerScreen)) - 1 - VIRT_BEHIND);
    const cap = Math.min(baseCap, budgetCap);
    const ahead = Math.min(cap, Math.max(VIRT_OVERSCAN, 1 + fast));
    return velocity > 0 ? { up: VIRT_BEHIND, down: ahead } : { up: ahead, down: VIRT_BEHIND };
  }
  function desiredRange(modelTop, clientH) {
    const o = overscan(clientH);
    const ns = indexAt(modelTop - clientH * o.up);
    let ne = indexAt(modelTop + clientH * (1 + o.down));
    return [ns, Math.min(st.n - 1, ne)];
  }

  // Wiersz z otwartym edytorem nie może zniknąć z DOM (edytor = <input> w komórce).
  function editorIndex() {
    if (typeof activeCellEditor === "undefined" || !activeCellEditor || !activeCellEditor.td) return -1;
    const tr = activeCellEditor.td.closest("tr[data-row-key]");
    return tr ? st.keyIndex.get(tr.dataset.rowKey) ?? -1 : -1;
  }

  function update(force = false) {
    if (!st || !tableWrapEl) return;
    const { top: domTop, clientH } = viewport();
    const covTop = st.topPx;
    const covBottom = st.topPx + (st.prefix[st.e + 1] - st.prefix[st.s]);
    // licznik dla testów: ekran wyjechał poza narysowane wiersze (to widać jako chwilową pustkę)
    stats.checks++;
    if ((st.s > 0 && domTop < covTop) || (st.e < st.n - 1 && domTop + clientH > covBottom)) stats.misses++;
    // przy szybkim ruchu dorysowujemy wcześniej, ale zachowujemy histerezę (>= 0,35 ekranu),
    // żeby przyspieszanie kółka/gładzika nie wywoływało place() w każdej pojedynczej klatce
    const o = overscan(clientH);
    const trigUp = Math.min(Math.max(VIRT_MARGIN, o.up * 0.65), Math.max(VIRT_MARGIN, o.up - 0.35));
    const trigDown = Math.min(Math.max(VIRT_MARGIN, o.down * 0.65), Math.max(VIRT_MARGIN, o.down - 0.35));
    const needTop = st.s > 0 && domTop - clientH * trigUp < covTop;
    const needBottom = st.e < st.n - 1 && domTop + clientH + clientH * trigDown > covBottom;
    if (!force && !needTop && !needBottom) return;

    // Widok na samym dole (End, skok programu na koniec) zostaje na dole, gdy dorysowane wiersze okażą
    // się wyższe niż szacunek — inaczej ostatnie wiersze lądowały pod ekranem (zawijanie, virt-guard 8).
    // Dotyk ma na to settle() (zapis scrollTop w ruchu zatrzymuje rozpęd na iOS).
    const atBottom = !touchActive && tableWrapEl.scrollTop + clientH >= tableWrapEl.scrollHeight - 2;
    let modelTop = domTop - st.drift;
    const a = indexAt(Math.max(0, modelTop));
    const anchor = (a >= st.s && a <= st.e) ? { i: a, domTop: st.topPx + (st.prefix[a] - st.prefix[st.s]) } : null;
    // Skok poza narysowane okno: place() bez kotwicy stawia wiersze na pozycjach z modelu (drift = 0),
    // więc okno liczymy od domTop, nie od domTop − stary drift. Inaczej okno lądowało o drift niżej,
    // zapas nad widokiem znikał i pierwszy krok w górę wyjeżdżał poza wiersze — bez kotwicy wszystko
    // podskakiwało (virt-guard 11 przy gęstości Standardowej: drift −580 px, skok o 120 px).
    if (!anchor) modelTop = domTop;
    let [ns, ne] = desiredRange(modelTop, clientH);
    const ei = editorIndex();
    if (ei >= 0 && (ei < ns || ei > ne)) {
      if (Math.abs(ei < ns ? ns - ei : ei - ne) < 300) { ns = Math.min(ns, ei); ne = Math.max(ne, ei); }
      else if (activeCellEditor.input) swbLeaveEntryByScroll(); // za daleko — zatwierdź (ui-controls.js)
    }
    const syncAtBottom = atBottom && typeof tableEl !== "undefined" && tableEl && tableEl.classList.contains("wrap-cells");
    const shift = place(ns, ne, anchor, syncAtBottom);
    fillViewport(domTop + shift, clientH);
    if (atBottom && st.e === st.n - 1) {
      const max = tableWrapEl.scrollHeight - clientH;
      if (tableWrapEl.scrollTop < max - 1) tableWrapEl.scrollTop = max;
    }
    afterWindowChange();
  }

  // Po pomiarze dorysowanych wierszy model się zmienia (np. przy zawijaniu wiersze są wyższe albo niższe
  // niż szacunek) — okno mogło przestać pokrywać ekran. Dopełniamy od razu, zamiast czekać na kolejne
  // zdarzenie scroll (inaczej przy dole zostawała pusta siatka: virt-guard 8 z zawijaniem).
  // Pozycję widoku dostajemy z update() (plus przesunięcia z place) — ponowny odczyt scrollTop po
  // zapisach do DOM wymuszał drugie przeliczenie układu w każdej klatce (profil 2026-11-02).
  function fillViewport(top, clientH) {
    for (let k = 0; k < 4; k++) {
      const covTop = st.topPx;
      const covBottom = st.topPx + (st.prefix[st.e + 1] - st.prefix[st.s]);
      const holeBelow = st.e < st.n - 1 && top + clientH > covBottom;
      const holeAbove = st.s > 0 && top < covTop;
      if (!holeBelow && !holeAbove) return;
      const modelTop = top - st.drift;
      const [ns, ne] = desiredRange(modelTop, clientH);
      const ai = indexAt(Math.max(0, modelTop));
      const anchor = (ai >= st.s && ai <= st.e) ? { i: ai, domTop: st.topPx + (st.prefix[ai] - st.prefix[st.s]) } : null;
      top += place(Math.min(ns, holeAbove ? ns : st.s), Math.max(ne, holeBelow ? ne : st.e), anchor);
    }
  }

  // Nowe wiersze w oknie → te same stany co przy pełnym renderze (fokus, zakres).
  function afterWindowChange() {
    if (typeof syncFocusedCellInDom === "function") syncFocusedCellInDom({ clearMissing: false, passive: true });
    if (typeof syncSelectedCellInDom === "function") syncSelectedCellInDom({ clearMissing: false });
    if (typeof syncRangeHighlightInDom === "function") syncRangeHighlightInDom();
    swbForgetSeenEntry(); // ui-controls.js
  }

  // Przewinięcie na sam dół (pasek przewijania, End, „machnięcie”), gdy wysokości dalszych wierszy
  // są jeszcze tylko szacunkiem: model kończył się wcześniej niż prawdziwe wiersze i ostatnie ~60 wierszy
  // dochodziło dopiero przy kolejnych próbach (RODO 563 w., 2026-11-02: dół → wiersz 504 zamiast 564).
  // W spoczynku po dotarciu do dołu: dorysuj koniec, zmierz, wyzeruj drift i dociągnij widok do końca.
  function flushIdleCallbacks() {
    if (!idleCallbacks.length) return;
    const cbs = idleCallbacks.splice(0);
    for (const cb of cbs) { try { cb(); } catch { /* ignore */ } }
  }

  function settle() {
    if (!st) { flushIdleCallbacks(); return; }
    if (inMotion()) {
      // Safari podaje czas z dokładnością do 1 ms, więc licznik bywa o włos za wcześnie: bez ponowienia wynik formuły
      // czekający w onIdle nie wchodził na ekran aż do następnego przewinięcia. Palec na ekranie ponawia sam (touchend).
      if (!touchActive) { clearTimeout(idleTimer); idleTimer = setTimeout(settle, 20); }
      return;
    }
    if (measureRaf) {
      cancelAnimationFrame(measureRaf);
      measureRaf = 0;
      const list = [];
      for (let i = st.s; i <= st.e; i++) if (!heightCache.has(st.keys[i])) list.push(i);
      if (list.length) {
        applyMeasuredHeights(measure(list));
        st.drift = st.topPx - st.prefix[st.s];
        setSpacer("bottom", st.prefix[st.n] - st.prefix[st.e + 1]);
      }
    }
    // …chyba że użytkownik zdążył odjechać w górę dalej niż o dwa ekrany (przesunięcia kotwicy są mniejsze)
    const wantBottom = hitBottom
      && tableWrapEl.scrollTop + tableWrapEl.clientHeight >= tableWrapEl.scrollHeight - 2 * tableWrapEl.clientHeight;
    hitBottom = false;
    if (wantBottom) {
      const { clientH } = viewport();
      for (let k = 0; k < 4 && st.e < st.n - 1; k++) {
        const [ns] = desiredRange(st.prefix[st.n] - clientH, clientH);
        place(ns, st.n - 1, null, true);
      }
    }
    // W spoczynku zerujemy drift: wypełniacz i scrollTop w tej samej klatce = bez ruchu na ekranie.
    if (Math.abs(st.drift) >= 0.5) {
      const d = st.drift;
      setSpacer("top", st.topPx - d);
      st.drift = st.topPx - st.prefix[st.s];
      tableWrapEl.scrollTop -= d;
    }
    if (wantBottom) {
      const max = tableWrapEl.scrollHeight - tableWrapEl.clientHeight;
      if (tableWrapEl.scrollTop < max - 1) tableWrapEl.scrollTop = max;
      afterWindowChange();
    }
    flushIdleCallbacks();
  }

  function onScroll() {
    if (!st) return;
    // prędkość (wygładzona): ile px na ms i w którą stronę
    const now = performance.now();
    const top = tableWrapEl.scrollTop;
    const dt = now - lastScrollAt;
    if (dt > 0 && dt < 200) velocity = velocity * 0.5 + ((top - lastScrollTop) / dt) * 0.5;
    else velocity = 0;
    lastScrollTop = top;
    lastScrollAt = now;
    // dół sprawdzany PRZED dorysowaniem (po nim wysokość treści się zmienia). Flaga trzyma się do
    // spoczynku (settle): dorysowanie samo przesuwa scrollTop (kotwica) i kolejne zdarzenie scroll
    // nie jest już „przy dole”, choć użytkownik nic nie zrobił.
    // Tylko przewijanie przez użytkownika (kółko, pasek, klawisze, dotyk) — programowy skok do
    // wiersza blisko końca (panel analiz, virt-guard 7) nie może zostać „dociągnięty” do dołu.
    if ((pointerHeld || touchActive || performance.now() - lastUserInputAt < 500)
      && tableWrapEl.scrollTop + tableWrapEl.clientHeight >= tableWrapEl.scrollHeight - 2) hitBottom = true;
    update(false);
    clearTimeout(idleTimer);
    idleTimer = setTimeout(settle, VIRT_IDLE_MS);
  }

  let listenersOn = false;
  function ensureListeners() {
    if (listenersOn || !tableWrapEl) return;
    listenersOn = true;
    tableWrapEl.addEventListener("scroll", onScroll, { passive: true });
    tableWrapEl.addEventListener("touchstart", () => { touchActive = true; }, { passive: true });
    const userInput = () => { lastUserInputAt = performance.now(); };
    tableWrapEl.addEventListener("wheel", userInput, { passive: true });
    document.addEventListener("keydown", userInput, { passive: true }); // End, PageDown, Ctrl+↓
    tableWrapEl.addEventListener("pointerdown", () => { pointerHeld = true; }, { passive: true }); // pasek przewijania
    const release = () => { if (pointerHeld) { pointerHeld = false; clearTimeout(idleTimer); idleTimer = setTimeout(settle, VIRT_IDLE_MS); } };
    window.addEventListener("pointerup", release, { passive: true });
    window.addEventListener("pointercancel", release, { passive: true });
    const end = () => { touchActive = false; clearTimeout(idleTimer); idleTimer = setTimeout(settle, VIRT_IDLE_MS); };
    tableWrapEl.addEventListener("touchend", end, { passive: true });
    tableWrapEl.addEventListener("touchcancel", end, { passive: true });
    if (typeof ResizeObserver === "function") {
      let lastH = 0;
      new ResizeObserver(() => {
        if (!st) return;
        const h = tableWrapEl.clientHeight;
        if (h === lastH) return;
        lastH = h;
        update(true);
      }).observe(tableWrapEl);
    }
  }

  function unmount() {
    if (measureRaf) { cancelAnimationFrame(measureRaf); measureRaf = 0; }
    if (idleCallbacks.length) { clearTimeout(idleTimer); idleTimer = setTimeout(flushIdleCallbacks, 0); }
    if (!st) return;
    st = null;
    if (tbodyEl) tbodyEl.classList.remove("is-virtual");
    if (tableWrapEl) tableWrapEl.classList.remove("virt-on");
  }

  // Wołane z renderTable() po zbudowaniu nagłówka, gdy <tbody> jest puste.
  // Zwraca true, gdy przejęliśmy render wierszy.
  function mount(ctx, rows, envKey) {
    const layout = mergeLayoutFor(rows, ctx.headers.length, ctx.model);
    if (!tbodyEl || !tableWrapEl || !canVirtualize(rows, ctx.headers, ctx.model, layout)) { unmount(); return false; }
    ensureListeners();
    if (envKey !== heightEnv) {
      heightCache.clear();
      heightEnv = envKey;
      defaultMeasured = false;
      defaultH = Math.round(28 * (parseFloat(zoomLevelEl && zoomLevelEl.value) || 1));
    }
    const n = rows.length;
    const keys = new Array(n);
    const keyIndex = new Map();
    const fixed = new Float32Array(n);
    for (let i = 0; i < n; i++) {
      const k = getRowSelectionKey(rows[i]);
      keys[i] = k;
      keyIndex.set(k, i);
      fixed[i] = fixedHeightOf(rows[i], ctx.useExcelLayout);
    }
    // Wiersze dobudowywane w trakcie przewijania: w tym samym środowisku, więc zawsze
    // wolno użyć ponownie tych, które już raz narysowaliśmy (wracają przy przewinięciu w górę).
    const buildCtx = { ...ctx, mergeLayout: layout || ctx.mergeLayout, canReuse: true, reuseMap: ctx.nextRowNodes };
    st = {
      rows, n, keys, keyIndex, fixed,
      prefix: new Float64Array(n + 1),
      h: new Float32Array(n),
      known: new Uint8Array(n),
      colCount: ctx.headers.length,
      s: 0, e: -1, nodes: [], topPx: 0, drift: 0, bodyTop: 0,
      buildCtx,
      spans: mergeSpans(layout, n),
    };
    st.topSpacer = makeSpacer("vr-top");
    st.bottomSpacer = makeSpacer("vr-bottom");
    tbodyEl.classList.add("is-virtual");
    // Własne kotwiczenie przewijania przeglądarki (Chromium) poprawiałoby scrollTop
    // RAZEM z naszą kotwicą → podwójna korekta. Wyłączone, gdy silnik działa.
    tableWrapEl.classList.add("virt-on");
    tbodyEl.style.setProperty("--vr-row-h", `${defaultH}px`);
    fillHeights();
    rebuildPrefix();

    // Pierwsze okno budujemy z WŁAŚCIWEGO ctx (ponowne użycie wierszy z poprzedniego renderu).
    const wrapRect = tableWrapEl.getBoundingClientRect();
    st.bodyTop = tbodyEl.getBoundingClientRect().top - wrapRect.top - tableWrapEl.clientTop + tableWrapEl.scrollTop;
    const clientH = tableWrapEl.clientHeight || 600;
    const maxTop = Math.max(0, st.prefix[n] - clientH);
    // ctx.scrollTop: przewinięcie sprzed opróżnienia <tbody> (renderTable) — odczyt teraz dałby 0.
    // ctx.viewAnchor: pierwszy widoczny wiersz sprzed przebudowy. Gdy stoi na tej samej pozycji listy
    // (edycja, przeliczenie — nie sortowanie), trzymamy WIERSZ, nie piksele: po edycji wysokości są
    // liczone od nowa, więc ten sam scrollTop pokazywałby inne wiersze.
    const keepTop = Number.isFinite(ctx.scrollTop) ? ctx.scrollTop : null;
    const va = ctx.viewAnchor;
    const follow = va && keyIndex.get(va.key) === va.i ? va : null;
    const modelTop = Math.min(Math.max(0, follow ? st.prefix[follow.i] - follow.off : (keepTop ?? tableWrapEl.scrollTop) - st.bodyTop), maxTop);
    const [ns, ne] = desiredRange(modelTop, clientH);
    const a = indexAt(modelTop);
    const anchor = { i: a, domTop: st.prefix[a] };
    // pierwszy przebieg: jak stary render (canReuse wg envKey), ale z układem scaleń CAŁEGO arkusza —
    // ctx.mergeLayout liczy tylko pierwsze „Limit wierszy” (200); dalej okno rysowało scalenia jako
    // zwykłe komórki, a te wracały potem z puli przy przewijaniu
    st.buildCtx = { ...ctx, mergeLayout: layout || ctx.mergeLayout };
    place(ns, ne, anchor);
    st.buildCtx = buildCtx;
    // wypełniacze mają już pełną wysokość, więc przewinięcie wraca bez ucięcia
    const node = follow && follow.i >= st.s && follow.i <= st.e ? st.nodes[follow.i - st.s] : null;
    if (node) tableWrapEl.scrollTop += node.getBoundingClientRect().top - tableWrapEl.getBoundingClientRect().top - follow.off;
    else if (keepTop != null && Math.abs(tableWrapEl.scrollTop - keepTop) > 0.5) tableWrapEl.scrollTop = keepTop;
    return true;
  }

  // Dla kodu, który chce DOTKNĄĆ wiersza spoza okna (strzałki, skok z analiz,
  // „następne trafienie”): przewiń tak, by był na środku, i dorysuj okno od razu.
  function ensureRowRendered(key) {
    if (!st) return null;
    const i = st.keyIndex.get(key);
    if (i == null) return null;
    if (i >= st.s && i <= st.e) return st.nodes[i - st.s];
    // Najpierw bez skoku: przewinięcie (np. scrollIntoView przy strzałkach) mogło już
    // się stać, tylko zdarzenie scroll jeszcze nie dotarło. Dorysuj okno dla BIEŻĄCEJ
    // pozycji — jeśli wiersz jest tuż za krawędzią, trafi do okna, a widok nie drgnie
    // (dalej zadziała zwykłe scrollIntoView „nearest”, o jeden wiersz, jak w Excelu).
    update(true);
    if (i >= st.s && i <= st.e) return st.nodes[i - st.s];
    settleNow();
    const clientH = tableWrapEl.clientHeight || 600;
    const target = st.bodyTop + st.drift + st.prefix[i] - Math.max(0, (clientH - heightAt(i)) / 2);
    tableWrapEl.scrollTop = Math.max(0, target);
    update(true);
    return (i >= st.s && i <= st.e) ? st.nodes[i - st.s] : null;
  }
  function settleNow() {
    if (!st || Math.abs(st.drift) < 0.5) return;
    // (celowo bez inMotion: wołane tylko przy jawnym skoku, który i tak ustawia scrollTop)
    const d = st.drift;
    setSpacer("top", st.topPx - d);
    st.drift = st.topPx - st.prefix[st.s];
    tableWrapEl.scrollTop -= d;
  }
  function ensureRowByIndex0(rowIndex0) {
    if (!st) return null;
    const i = st.rows.findIndex((r) => r.rowIndex0 === rowIndex0);
    return i < 0 ? null : ensureRowRendered(st.keys[i]);
  }

  // Pierwszy wiersz widoczny pod nagłówkiem: klucz, pozycja w liście i odległość od góry okna.
  // renderTable zapisuje go przed przebudową, a mount() stawia ten wiersz w tym samym miejscu ekranu.
  function viewAnchor() {
    if (!st || !st.nodes.length) return null;
    const wrapTop = tableWrapEl.getBoundingClientRect().top;
    const minTop = typeof theadEl !== "undefined" && theadEl ? theadEl.getBoundingClientRect().bottom : wrapTop; // nagłówek jest przyklejony
    for (let k = 0; k < st.nodes.length; k++) {
      const r = st.nodes[k].getBoundingClientRect();
      if (r.bottom > minTop + 1) return { key: st.keys[st.s + k], i: st.s + k, off: r.top - wrapTop };
    }
    return null;
  }

  function hasKey(key) { return !!(st && st.keyIndex.has(key)); }
  function indexOfKey(key) { return st ? (st.keyIndex.get(key) ?? -1) : -1; }
  function renderedRange() { return st ? { s: st.s, e: st.e, n: st.n, drift: st.drift } : null; }

  function onIdle(cb) {
    if (typeof cb !== "function") return;
    if (!st || !inMotion()) { cb(); return; }
    idleCallbacks.push(cb);
    clearTimeout(idleTimer);
    idleTimer = setTimeout(settle, VIRT_IDLE_MS);
  }

  return {
    enabled, setEnabled, isForcedByUrl, isActive, mount, unmount, update, stats,
    ensureRowRendered, ensureRowByIndex0, hasKey, indexOfKey, renderedRange, viewAnchor,
    isScrolling: () => !!st && inMotion(),
    onIdle,
  };
})();

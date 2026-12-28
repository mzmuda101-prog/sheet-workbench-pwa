// @ts-check
// app/cell-spill.js — TEKST WYLEWA SIĘ NA PUSTE KOMÓRKI OBOK, jak w Excelu (2026-10-31).
//
// Wyrocznia Excela (arkusz testowy → PDF z Excela, 2026-10-31):
//   • wylewa się tylko TEKST (także wynik formuły i liczba zapisana jako tekst); liczba,
//     data, PRAWDA/FAŁSZ i błąd (#N/D) — nigdy;
//   • do lewej / ogólne → w prawo; do prawej → w lewo (widać KONIEC tekstu); wyśrodkowane →
//     w obie strony, nadal wyśrodkowane na swojej komórce (zajęty bok obcina, środek zostaje);
//   • zatrzymuje się na pierwszej NIEPUSTEJ komórce — także spacji i formule dającej "";
//   • przechodzi nad wypełnieniem pustej komórki (tekst na żółtym tle sąsiada);
//   • nie wylewa się: zawijanie, scalenie, wyrównanie „Wypełnij” / „Wyjustuj” / „Rozłożone”;
//   • ukryte kolumny przeskakuje (u nas: kolumny poza widokiem po prostu nie są sąsiadami).
//
// ### (wyrocznia Excela 2026-12-15, kolumny 2/4/6/9 znaków): za wąska data, PRAWDA/FAŁSZ i liczba
// w formacie innym niż Ogólny („0”, „#,##0.00”, „0.00%”) → same „#” na całą szerokość; tekst nigdy.
//
// Jak: komórka dostaje .cell-spill (overflow: visible) i clip-path przycięty do pustych
// sąsiadów — szerokości kolumn z JEDNEGO pomiaru rzędu liter (A, B, C…) po renderze, nie
// z mierzenia tekstu. Tekst siedzi w <span class="spill-t"> (flex:
// flex-end / center), bo zwykły tekst za szeroki na komórkę zawsze wystaje w prawo;
// span ma pointer-events: none, żeby wylany tekst nie zabierał kliknięć pustym sąsiadom.
// clip-path robi z komórki osobny kontekst warstw → malowana PO tłach sąsiadów (żółte
// wypełnienie, zaznaczenie), czyli tekst leży na wierzchu, jak w Excelu.

const swbSpill = (() => {
  if (typeof document === "undefined" || typeof tableEl === "undefined" || !tableEl) {
    return { schedule() {}, scheduleRows() {}, invalidate() {}, refreshRow() {}, visibleWidth() { return 0; }, flush() {} };
  }
  const NO_SPILL_ALIGN = new Set(["fill", "justify", "distributed"]);
  const ERROR_RE = /^#(?:N\/[AD]|DZIEL\/0!|DIV\/0!|ARG!|VALUE!|ADR!|REF!|NAZWA\?|NAME\?|LICZBA!|NUM!|ZERO!|NULL!|SPILL!|CALC!|ROZLANIE!|OBL!)$/;
  // Wyrocznia Excela 2026-12-22 (Arial 10 pogrubiony, 5 dat, kolumna zwężana co 1 px): „29 paź 26” (44,5 px)
  // mieści się w 49 px, w 48 px jest już ###; próg wypada między 3,5 a 4,0 px ponad szerokość tekstu.
  const HASH_SPARE_PX = 3.75;
  // Tylko data: dwie liczby z tak małym odstępem („123 456” obok „789 012”) czyta się jak jedną, bo nie mamy
  // domyślnej siatki Excela. To samo dotyczy daty wyglądającej jak liczba („2026”, „13”, „9,2026”).
  const NUMBER_LIKE_RE = /^\d+(?:[.,]\d+)?$/;
  const MAX_REACH = 4000; // px — dalej i tak nikt nie czyta jednej linii
  /** @type {number[]} */
  let widths = []; // szerokości kolumn widoku (px), indeks = data-col-index
  let fontPx = 13;
  let raf = 0;
  let fullPending = false;       // przelicz wszystkie wiersze
  const pendingRows = new Set(); // albo tylko te (nowy silnik dorysowuje kilka wierszy naraz)

  function measure() {
    const guide = tableEl.querySelector("thead tr.guide-row");
    if (!guide) return false;
    widths = [];
    for (const th of guide.children) {
      const i = parseInt(/** @type {HTMLElement} */ (th).dataset.colIndex ?? "", 10);
      if (Number.isFinite(i)) widths[i] = th.getBoundingClientRect().width;
    }
    // litery nie mają data-col-index? — pozycja w rzędzie (0 = narożnik)
    if (!widths.length) [...guide.children].slice(1).forEach((th, i) => { widths[i] = th.getBoundingClientRect().width; });
    const sample = tableEl.querySelector("tbody td:not(.row-head)");
    if (sample) fontPx = parseFloat(getComputedStyle(sample).fontSize) || fontPx;
    return widths.length > 0;
  }

  const isText = (v) => typeof v === "string" && v !== "" && !ERROR_RE.test(v);
  const sheetNow = () => (typeof workbook !== "undefined" && workbook && workbook.Sheets ? workbook.Sheets[currentSheetName] : null);
  function emptyAt(row, td, i, sheet) {
    if (!td || td.classList.contains("cell-merged") || td.classList.contains("cell-editing")) return false;
    const v = row.values ? row.values[i] : null;
    if (v !== null && v !== undefined && v !== "") return false;
    if (td.textContent !== "") return false; // coś jednak widać (np. świeżo wpisane, model jeszcze stary)
    // formuła dająca "" też zatrzymuje (wyrocznia)
    if (sheet && typeof row.rowIndex0 === "number") {
      const cell = sheet[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + i })];
      if (cell && cell.f) return false;
    }
    return true;
  }

  function clear(td) {
    if (!td._swbSpill) return;
    td._swbSpill = null;
    td.classList.remove("cell-spill", "spill-right", "spill-center", "spill-no-l", "spill-no-r");
    td.style.removeProperty("--spill-l");
    td.style.removeProperty("--spill-r");
    const span = td.firstElementChild;
    // tylko sam <span> — w komórce może już siedzieć otwarty edytor (dawniej textContent kasował
    // pole w trakcie pisania: Shift+↓ na wylaną komórkę → edytor odłączony, wpis przepadał)
    if (span && span.classList.contains("spill-t")) span.replaceWith(document.createTextNode(span.textContent));
  }

  function apply(td, align, L, R) {
    const key = `${align}|${L}|${R}`;
    const prev = td._swbSpill;
    if (prev && prev.key === key && td.firstElementChild && td.firstElementChild.classList.contains("spill-t")) return;
    if (prev) clear(td);
    td._swbSpill = { key, align, L, R };
    td.classList.add("cell-spill");
    if (align !== "left") td.classList.add(align === "right" ? "spill-right" : "spill-center");
    // Excel nie rysuje ramki komórki na krawędzi, przez którą przechodzi wylany tekst
    // (wyrocznia: „<--- WYSZUKIWARKA” — Q38 ma prawą cienką ramkę, w Excelu jej nie widać)
    if (R > 0) td.classList.add("spill-no-r");
    if (L > 0) td.classList.add("spill-no-l");
    // tekst w <span> bez pointer-events: klik w pustą komórkę obok trafia w NIĄ, nie w tę
    // (clip-path rozszerza też obszar trafień, a ta komórka leży warstwą wyżej)
    const span = document.createElement("span");
    span.className = "spill-t";
    span.textContent = td.textContent;
    td.replaceChildren(span);
    td.style.setProperty("--spill-l", `${Math.round(L)}px`);
    td.style.setProperty("--spill-r", `${Math.round(R)}px`);
  }

  // ### zamiast za szerokiej liczby/daty. Szerokość tekstu z canvas (bez czytania układu strony).
  // Cache stylu tekstu i paddingu per (klasa szerokości + inline style): w arkuszu z wąskimi
  // kolumnami dat bez cache getComputedStyle(td) odpalało się 900–4000× na przewinięcie,
  // wymuszając w WebKit pełne przeliczenia stylów po każdej mutacji setHash().
  const ctx2d = document.createElement("canvas").getContext("2d");
  /** @type {Map<string, { font: string, fs: number, padX: number, hashW: number }>} */
  const hashStyleCache = new Map();
  function hashMetricsOf(td, /** @type {CanvasRenderingContext2D} */ ctx2d) {
    const padCls = td.classList.contains("cell-narrow") ? "n" : td.classList.contains("cell-tight") ? "t" : "d";
    const pre = td.classList.contains("pre-cell") ? "1" : "0";
    const tr = td.parentElement;
    const sub = tr && tr.classList.contains("row-subheader") ? "1" : "0";
    const st = td.style;
    const fontScale = st.getPropertyValue("--cell-font-scale").trim();
    const savedFs = td._swbHash ? td._swbHash.split("|")[1] || "" : "";
    const fit = td.classList.contains("cell-fit"); // mierzymy odstępy zwykłej komórki, nie tej już ściśniętej
    if (fit) td.classList.remove("cell-fit");
    const key = `${padCls}|${pre}|${sub}|${fontScale}|${st.fontStyle}|${st.fontWeight}|${st.fontSize}|${st.fontFamily}|${savedFs}`;
    let m = hashStyleCache.get(key);
    if (!m) {
      const cs = getComputedStyle(td);
      const fs = (savedFs ? parseFloat(savedFs) : parseFloat(cs.fontSize)) || fontPx;
      const font = `${cs.fontStyle} ${cs.fontWeight} ${fs}px ${cs.fontFamily}`;
      const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0);
      ctx2d.font = font;
      const hashW = ctx2d.measureText("#").width || (fs * 0.6);
      m = { font, fs, padX, hashW };
      hashStyleCache.set(key, m);
    }
    if (fit) td.classList.add("cell-fit");
    return m;
  }
  function hashFor(td, row, i, sheet) {
    const v = row.values[i];
    let num = v instanceof Date || typeof v === "boolean";
    if (!num && typeof v === "number") {
      const cell = sheet && typeof row.rowIndex0 === "number" ? sheet[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + i })] : null;
      const z = cell && cell.z;
      // shortcut: Ogólny Excel najpierw skraca (3,142 / 1E+08) i ### daje rzadko — tu zostaje ucięty tekst
      num = !!z && z !== "General";
    }
    const text = td.textContent;
    if (!num || !text || !ctx2d) return "";
    let w = widths[i] || 0;
    for (let k = 1; k < td.colSpan; k++) w += widths[i + k] || 0;
    const scale = parseFloat(td.style.getPropertyValue("--cell-font-scale")) || 1;
    if (text.length * fontPx * Math.max(1, scale) * 0.62 <= w - 6) return ""; // tani szacunek: na pewno się mieści
    const m = hashMetricsOf(td, ctx2d);
    ctx2d.font = m.font;
    const inner = w - m.padX;
    const textW = ctx2d.measureText(text).width;
    if (textW <= inner) return "";
    // Excel zostawia tylko ~4 px zapasu: data mieści się bez naszych odstępów → pokaż ją całą
    if (v instanceof Date && !NUMBER_LIKE_RE.test(text.replace(/\s/g, "")) && textW <= w - HASH_SPARE_PX * (parseFloat(getComputedStyleZoom()) || 1)) return "fit";
    return "#".repeat(Math.max(1, Math.floor(inner / m.hashW))) + "|" + m.fs;
  }
  function setHash(td, h) {
    if ((td._swbHash || "") === h) return;
    td._swbHash = h;
    td.classList.toggle("cell-fit", h === "fit");
    if (!h || h === "fit") { td.classList.remove("cell-hash"); td.removeAttribute("data-hash"); td.style.removeProperty("--hash-fs"); return; }
    const [marks, fs] = h.split("|");
    td.dataset.hash = marks;
    td.style.setProperty("--hash-fs", `${fs}px`);
    td.classList.add("cell-hash");
  }

  function spillRow(tr, row, opts) {
    const { sheet, frozen, off } = opts;
    const byCol = [];
    for (const td of tr.children) {
      const i = td.dataset.colIndex;
      if (i !== undefined && !td.classList.contains("row-head")) byCol[+i] = td;
    }
    const hashOps = [];
    for (let i = 0; i < byCol.length; i++) {
      const td = byCol[i];
      if (!td) continue;
      if (!off && row && !td.classList.contains("cell-editing")) {
        const nextHash = hashFor(td, row, i, sheet);
        if ((td._swbHash || "") !== nextHash) hashOps.push([td, nextHash]);
      }
    }
    for (let k = 0; k < hashOps.length; k++) setHash(hashOps[k][0], hashOps[k][1]);
    for (let i = 0; i < byCol.length; i++) {
      const td = byCol[i];
      if (!td) continue;
      const v = row && row.values ? row.values[i] : null;
      const style = row && row.cellStyles ? row.cellStyles[i] : null;
      const h = String((style && style.horizontal) || "").toLowerCase();
      // edycja wpisuje tekst prosto w <td> (i woła refreshRow) — przywróć zasady zawijania z table.js
      if (td.classList.contains("cell-wrap") && !td.classList.contains("cell-editing") && typeof applyExcelWrap === "function") applyExcelWrap(td, v, true);
      if (off || !row || !isText(v) || (i < frozen)
        || td.classList.contains("cell-merged") || td.classList.contains("cell-wrap") || td.classList.contains("cell-editing")
        || (style && style.userWrap) || NO_SPILL_ALIGN.has(h)) { clear(td); continue; }
      const text = td.textContent;
      const inner = (widths[i] || 0) - 24 * (parseFloat(getComputedStyleZoom()) || 1);
      // tani szacunek bez mierzenia tekstu: krótki tekst i tak się mieści
      if (!text || text.length * fontPx * 0.42 <= inner) { clear(td); continue; }
      const align = h === "right" ? "right" : (h === "center" || h === "centercontinuous") ? "center" : "left";
      let L = 0;
      let R = 0;
      if (align !== "right") for (let j = i + 1; j < byCol.length && R < MAX_REACH && emptyAt(row, byCol[j], j, sheet); j++) R += widths[j] || 0;
      if (align !== "left") for (let j = i - 1; j >= 0 && L < MAX_REACH && j >= frozen && emptyAt(row, byCol[j], j, sheet); j--) L += widths[j] || 0;
      if (!L && !R) clear(td);
      else apply(td, align, L, R);
    }
  }

  /** @type {string} */
  let zoomCache = "";
  function getComputedStyleZoom() {
    if (!zoomCache) zoomCache = getComputedStyle(tableEl).getPropertyValue("--table-zoom") || "1";
    return zoomCache;
  }

  function context() {
    return {
      sheet: sheetNow(),
      frozen: typeof getFrozenColCount === "function" ? getFrozenColCount() : 0, // ile kolumn danych zamrożonych
      off: tableEl.classList.contains("wrap-cells")
        || !(typeof currentDisplayModel !== "undefined" && currentDisplayModel && currentDisplayModel.mode === "wide"),
    };
  }

  function rowOf(tr) {
    return tr._swbRow || (typeof getRowByKey === "function" ? getRowByKey(tr.dataset.rowKey) : null);
  }

  function runAll() {
    raf = 0;
    const full = fullPending;
    const rows = full ? [] : [...pendingRows];
    fullPending = false;
    pendingRows.clear();
    if (!widths.length && !measure()) return;
    const opts = context();
    if (full) {
      for (const tr of tableEl.querySelectorAll("tbody > tr[data-row-key], thead > tr.pre-row[data-row-key]")) {
        spillRow(tr, rowOf(tr), opts);
      }
      return;
    }
    for (const tr of rows) if (tr.isConnected) spillRow(tr, rowOf(tr), opts);
  }

  function schedule() {
    fullPending = true;
    if (!raf) raf = requestAnimationFrame(runAll);
  }
  // Tylko podane wiersze (nowy silnik przy przewijaniu dokłada po kilka) — dawniej każde dorysowanie
  // przeliczało wszystkie wiersze okna (profil 2026-11-02: ~70 ms na 60 klatek przewijania, CPU ×6).
  function scheduleRows(trs) {
    if (fullPending) return;
    for (const tr of trs) pendingRows.add(tr);
    if (!raf) raf = requestAnimationFrame(runAll);
  }
  // nowy układ kolumn (render, zoom, zmiana szerokości, obrót ekranu) → zmierz od nowa
  function invalidate() {
    widths = [];
    zoomCache = "";
    hashStyleCache.clear();
    schedule();
  }
  // jedna komórka zmieniła treść w miejscu (edycja, Cofnij) — przelicz jej wiersz
  function refreshRow(tr) {
    if (!tr) return;
    if (tr._swbRow && typeof getRowByKey === "function") tr._swbRow = getRowByKey(tr.dataset.rowKey) || tr._swbRow;
    schedule();
  }

  // Szerokość, na której tekst komórki jest naprawdę widoczny (podpowiedź „ucięty tekst”).
  function visibleWidth(td) {
    const s = td && td._swbSpill;
    if (!s) return 0;
    if (s.align === "center") return 2 * Math.min(s.L, s.R);
    return s.L + s.R;
  }

  if (typeof ResizeObserver === "function") {
    let lastW = 0;
    new ResizeObserver((entries) => {
      const w = Math.round(entries[0].contentRect.width);
      if (w !== lastW) { lastW = w; invalidate(); }
    }).observe(tableEl);
  }

  // Zaległe przeliczenie TERAZ (nie w następnej klatce) — animacja sortowania kopiuje wiersze
  // od razu po przebudowie i bez tego kopie miałyby stary stan (przeskok na końcu animacji).
  function flush() {
    if (!raf) return;
    cancelAnimationFrame(raf);
    runAll();
  }

  return { schedule, scheduleRows, invalidate, refreshRow, visibleWidth, flush };
})();

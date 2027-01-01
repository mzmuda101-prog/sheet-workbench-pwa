// @ts-check
// UI controls, theming, picker UX, and auxiliary interactions.

function hexToRgba(hex, alpha = 0.35) {
  if (!hex || typeof hex !== "string") return null;
  const m = hex.replace(/^#/, "").replace(/^([A-Fa-f0-9]{6})[A-Fa-f0-9]*$/, "$1").match(/([A-Fa-f0-9]{2})([A-Fa-f0-9]{2})([A-Fa-f0-9]{2})/);
  if (!m) return null;
  return `rgba(${parseInt(m[1], 16)}, ${parseInt(m[2], 16)}, ${parseInt(m[3], 16)}, ${alpha})`;
}

// ── Wiersze sekcji („podnagłówki”), przebudowa 2026-10-31 ────────────────────────
// Wiersz sekcji to taki, który ODSTAJE od reszty tabeli: „Dział A”, „Tydzień 12”, „MATERIAŁY:”
// nad wierszami z kwotami. To wyłącznie PODPOWIEDŹ (szary pasek, podział na sekcje w analizach,
// pominięcie przy zmianach całej kolumny i granica „przenoszenia” w trybie spisywania) —
// edycji nie blokuje, bo Excel takiego pojęcia nie ma.
// Dawniej: tylko pierwsze 10 wierszy i reguła „≥2 teksty, zero liczb” — w tabeli z samym
// tekstem (grafik) łapała zwykłe wiersze, a „Dział B” w środku tabeli był niewidoczny.
// Teraz cała tabela i punkty za wskazówki — kształt wiersza sam nie wystarcza, potrzebny
// jest choć jeden SYGNAŁ autora (pogrubienie, wypełnienie, scalenie, etykieta, góra tabeli):
//   kształt:  brak liczb/dat tam, gdzie typowy wiersz je ma (+1) · mało wypełnionych komórek (+1)
//   sygnały:  scalenie w poprzek (+2) · pogrubienie (+1) · wypełnienie (+1) · etykieta (+1)
//             („Dział …”, „…:”, WERSALIKI, nazwa miesiąca/dnia) · druga linia nagłówka u góry (+2)
// Próg: ≥3 punkty i ≥1 sygnał. Bezpiecznik: gdy „sekcją” wyszłoby ponad 30% wierszy, to
// wzór danych, a nie sekcje — wtedy zostaje tylko ewentualna druga linia nagłówka.
const SECTION_LABEL_RE = /^(?:dział|dzial|sekcja|grupa|część|czesc|rozdział|rozdzial|etap|kategoria|tydzień|tydzien|miesiąc|miesiac|kwartał|kwartal|rok|zmiana|oddział|oddzial|section|group|part|chapter|category|week|month|quarter|stage)(?![\p{L}\d])/iu; // nie \b: dla JS „ł”/„ń” to nie litera
const SECTION_NAMES_RE = /^(?:styczeń|styczen|luty|marzec|kwiecień|kwiecien|maj|czerwiec|lipiec|sierpień|sierpien|wrzesień|wrzesien|październik|pazdziernik|listopad|grudzień|grudzien|poniedziałek|poniedzialek|wtorek|środa|sroda|czwartek|piątek|piatek|sobota|niedziela|january|february|march|april|may|june|july|august|september|october|november|december|monday|tuesday|wednesday|thursday|friday|saturday|sunday)(?![\p{L}\d])/iu;

function looksLikeSectionLabel(text) {
  const t = String(text || "").trim();
  if (!t || t.length > 60) return false;
  if (/[:：]$/.test(t)) return true;
  if (SECTION_LABEL_RE.test(t) || SECTION_NAMES_RE.test(t)) return true;
  const letters = t.replace(/[^\p{L}]/gu, "");
  return letters.length >= 3 && letters === letters.toLocaleUpperCase("pl") && letters !== letters.toLocaleLowerCase("pl");
}

function markSubheaderRows(rows, merges) {
  const n = rows.length;
  if (!n) return rows;
  const isNum = (v) => typeof v === "number" || v instanceof Date;
  const present = (v) => v != null && String(v).trim() !== "";
  // profil tabeli: typowa liczba wypełnionych komórek i kolumny „liczbowe”
  const SAMPLE = Math.min(n, 400);
  const step = n > SAMPLE ? n / SAMPLE : 1;
  const fills = [];
  const numHits = [];
  const colHits = [];
  for (let k = 0; k < SAMPLE; k++) {
    const vals = rows[Math.floor(k * step)]?.values || [];
    let f = 0;
    vals.forEach((v, c) => {
      if (!present(v)) return;
      f += 1;
      colHits[c] = (colHits[c] || 0) + 1;
      if (isNum(v)) numHits[c] = (numHits[c] || 0) + 1;
    });
    if (f) fills.push(f);
  }
  if (!fills.length) return rows;
  fills.sort((a, b) => a - b);
  const typicalFill = fills[Math.floor(fills.length / 2)];
  const numericCols = [];
  colHits.forEach((h, c) => { if (h && (numHits[c] || 0) / h >= 0.6) numericCols.push(c); });
  // scalenia w poprzek wiersza (≥2 kolumny) — klasyczny pasek sekcji w Excelu
  const mergedRows = new Set();
  (Array.isArray(merges) ? merges : []).forEach((m) => {
    if (m && m.s && m.e && m.e.c > m.s.c && m.s.r === m.e.r) mergedRows.add(m.s.r);
  });

  const flagged = [];
  let topHeader = -1;
  for (let i = 0; i < n; i++) {
    const row = rows[i];
    if (!row || !Array.isArray(row.values)) continue;
    if (row.isSubheader) row.isSubheader = false;
    const vals = row.values;
    let filled = 0;
    let nums = 0;
    let firstText = -1;
    for (let c = 0; c < vals.length; c++) {
      if (!present(vals[c])) continue;
      filled += 1;
      if (isNum(vals[c])) nums += 1;
      else if (firstText < 0) firstText = c;
    }
    if (!filled || firstText < 0) continue; // pusty albo bez tekstu — nie sekcja
    const textRatio = (filled - nums) / filled;
    if (textRatio < 0.8) continue;
    let shape = 0;
    let signal = 0;
    if (numericCols.length && !numericCols.some((c) => present(vals[c]) && isNum(vals[c]))) shape += 1;
    if (filled <= Math.max(1, Math.floor(typicalFill * 0.4))) shape += 1;
    const st = Array.isArray(row.cellStyles) ? row.cellStyles[firstText] : null;
    if (st && st.bold) signal += 1;
    if (st && st.hasCustomFill) signal += 1;
    if (typeof row.rowIndex0 === "number" && mergedRows.has(row.rowIndex0)) signal += 2;
    if (looksLikeSectionLabel(vals[firstText])) signal += 1;
    // druga linia nagłówka: na samej górze, sam tekst, a tabela niżej ma liczby
    if (i < 2 && topHeader === i - 1 && numericCols.length && nums === 0 && filled >= 2) { signal += 2; topHeader = i; }
    if (signal >= 1 && shape + signal >= 3) flagged.push(i);
  }
  const keep = flagged.length > Math.max(2, n * 0.3) ? flagged.filter((i) => i <= topHeader) : flagged;
  keep.forEach((i) => { rows[i].isSubheader = true; });
  return rows;
}

// Wiersz nagłówka = najbardziej „nagłówkowy” wiersz (dużo wypełnionych komórek, tekst,
// bez liczb), POD KTÓRYM są dane. Remis → WCZEŚNIEJSZY wiersz: w tabeli z samym tekstem
// (np. lista nazwisk) nagłówek i dane punktują tak samo, a dawna premia za dalsze wiersze
// wybierała wtedy ostatni wiersz (RODO „Baza danych” → 17 zamiast 1; 2026-10-11).
// Tytuł nad tabelą, wiersz KPI czy etykiety grup („1 Cykl”) przegrywają, bo mają mniej
// wypełnionych komórek albo liczby.
function detectHeaderRowSimple(sheet) {
  const range = computeEffectiveSheetRange(sheet, 1);
  const maxRow = Math.min(range.e.r, range.s.r + 100);
  const stats = [];
  for (let r = range.s.r; r <= Math.min(range.e.r, maxRow + 5); r++) {
    let filled = 0;
    let stringCount = 0;
    let numericCount = 0;
    let formulaCount = 0;
    const cols = new Set();
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (!cell) continue;
      const v = cell.v;
      if (v == null || v === "") continue; // także pusta komórka z samym formatem (v undefined)
      filled += 1;
      cols.add(c);
      if (typeof v === "string") stringCount += 1;
      if (typeof v === "number" || v instanceof Date) numericCount += 1;
      if (cell.f) formulaCount += 1;
    }
    stats.push({ r, filled, stringCount, numericCount, formulaCount, cols });
  }
  let bestRow = range.s.r;
  let bestScore = -Infinity;
  stats.forEach((st, i) => {
    if (st.r > maxRow || !st.filled) return;
    const { filled, stringCount, numericCount, formulaCount } = st;
    const textRatio = stringCount / filled;
    const numericRatio = numericCount / filled;
    let score = (filled * 5) + (stringCount * 4) - (numericCount * 3) - formulaCount;
    if (filled >= 4) score += 10;
    if (textRatio >= 0.7) score += 10;
    if (numericRatio === 0) score += 4;
    // pod nagłówkiem muszą być dane (choć jeden z 5 kolejnych wierszy z treścią)
    const need = filled >= 3 ? 2 : 1;
    const below = stats.slice(i + 1, i + 6).filter((x) => x.filled >= need).length;
    if (below === 0) score -= 40;
    // Nagłówek ZACZYNA blok danych. Gdy wiersz tuż nad (do 2 wyżej) wypełnia te same kolumny
    // i jest podobnie gęsty, ten wiersz jest w środku danych — np. nagłówek drugiej, mniejszej
    // tabeli obok pierwszej (RODO „Baza danych”, wiersz 17). Rzadkie etykiety grup nad
    // nagłówkiem („1 Cykl”, „Okres A”) tej kary nie dostają. Liczy się tylko wiersz TUŻ nad:
    // pusty wiersz odcina blok (np. „Suma 1234 Średnia 56,7” nad tabelą to nie są jej dane).
    const prev = i > 0 && stats[i - 1].filled > 0 ? stats[i - 1] : null;
    if (prev && prev.filled >= 2 && prev.filled >= filled * 0.5) {
      let shared = 0;
      prev.cols.forEach((c) => { if (st.cols.has(c)) shared += 1; });
      if (shared / prev.filled >= 0.8) score -= 60;
    }
    if (score > bestScore) {
      bestScore = score;
      bestRow = st.r;
    }
  });
  return bestRow + 1;
}

// „Auto wykryj wiersz nagłówka” — domyślnie WŁĄCZONE (2026-10-11): plik otwiera się od
// razu, więc wykrywanie musi zadziałać samo, jak Excel pokazujący od razu tabelę. Klucz
// trzyma świadomy wybór użytkownika; nowy plik startuje z tą preferencją.
const AUTO_HEADER_KEY = "swb-auto-header-v1";
function autoHeaderPreferred() {
  try { return localStorage.getItem(AUTO_HEADER_KEY) !== "0"; } catch { return true; }
}

function applyAutoHeaderRowIfEnabled() {
  if (!autoHeaderRowEl || !autoHeaderRowEl.checked) return false;
  if (!workbook) return false;
  const sheetName = sheetSelect.value;
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) return false;
  const frozen = frozenHeaderRowFor(sheetName, sheet);
  const detected = frozen || detectHeaderRowSimple(sheet);
  headerRowEl.value = String(detected);
  return true;
}

// Zablokowane okienka z pliku (Excel: Widok → Zablokuj okienka) — <pane ySplit="N"
// state="frozen"/> w arkuszu. Autor pliku sam wskazał, które wiersze mają stać u góry,
// więc ostatni zablokowany wiersz to najpewniejszy kandydat na nagłówek — pewniejszy niż
// zgadywanie po treści. Bierzemy go, gdy wygląda na nagłówek (≥2 wypełnione komórki,
// w tym tekst) i pod nim są dane; inaczej zwykłe wykrywanie.
let currentFrozenRowsBySheet = new Map(); // nazwa arkusza → liczba zablokowanych wierszy
let currentFrozenColsBySheet = new Map(); // nazwa arkusza → liczba zablokowanych kolumn (xSplit)
// Widok z Excela: gdzie arkusz był przewinięty (topLeftCell) i domyślna wysokość wiersza
// (<sheetFormatPr defaultRowHeight> w pt) — wiersze bez własnej wysokości mają właśnie tyle.
let currentSheetViewBySheet = new Map(); // nazwa arkusza → { topLeft: "H5", defaultRowPt: 14 }
let currentSheetDefaultRowPt = 0;
/** @type {Map<string, boolean>} arkusz → czy miał w pliku własne wysokości wierszy */
const sheetOwnRowHeights = new Map();
/** Zablokowane wiersze i kolumny oraz widok arkuszy, w tych samych polach co z czytnika WASM. @param {Uint8Array} bytes @param {any} wb */
async function readFrozenRows(bytes, wb) {
  /** @type {{ frozenRows: Map<string, number>, frozenCols: Map<string, number>, sheetViews: Map<string, any> }} */
  const out = { frozenRows: new Map(), frozenCols: new Map(), sheetViews: new Map() };
  if (typeof JSZip === "undefined" || !bytes || !wb) return out;
  try {
    const zip = await getSharedWorkbookZip(bytes);
    if (!zip) return out;
    const wbXml = await readSharedZipText(zip, "xl/workbook.xml");
    const relsXml = await readSharedZipText(zip, "xl/_rels/workbook.xml.rels");
    if (!wbXml || !relsXml || typeof cfSheetPathsFromRels !== "function") return out;
    const ridToPath = cfSheetPathsFromRels(relsXml);
    const sheetRe = /<(?:[\w-]+:)?sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"[^>]*?\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml))) {
      const path = ridToPath.get(sm[2]);
      const xml = path ? await readSharedZipText(zip, path) : null;
      if (!xml) continue;
      // <sheetViews> leży przed <sheetData> — wystarczy początek pliku
      const dataAt = xml.indexOf("sheetData");
      const head = dataAt > 0 ? xml.slice(0, dataAt) : xml.slice(0, 4000);
      const view = (head.match(/<(?:[\w-]+:)?sheetView\b([^>]*)>/) || [])[1] || "";
      const pane = head.match(/<(?:[\w-]+:)?pane\b([^>]*)\/?>/);
      // Przewinięcie: <sheetView topLeftCell> = lewa górna część; przy zablokowanych okienkach
      // przewijana część ma własne <pane topLeftCell> — kolumna z niego, gdy zablokowane są kolumny
      // (xSplit), wiersz — gdy wiersze (ySplit). RODO: widok A7 + pane B1 (xSplit=1) → B7.
      const viewTL = (view.match(/\btopLeftCell="([A-Z]+)(\d+)"/) || []).slice(1);
      const paneTL = pane ? (pane[1].match(/\btopLeftCell="([A-Z]+)(\d+)"/) || []).slice(1) : [];
      const paneX = pane && Number((pane[1].match(/\bxSplit="([\d.]+)"/) || [])[1]) > 0;
      const paneY = pane && Number((pane[1].match(/\bySplit="([\d.]+)"/) || [])[1]) > 0;
      const tlCol = (paneX && paneTL[0]) || viewTL[0] || "A";
      const tlRow = (paneY && paneTL[1]) || viewTL[1] || "1";
      const topLeft = viewTL.length || paneTL.length ? `${tlCol}${tlRow}` : "";
      const defPt = Number((head.match(/<(?:[\w-]+:)?sheetFormatPr\b[^>]*\bdefaultRowHeight="([\d.]+)"/) || [])[1]);
      const zoomPct = Number((view.match(/\bzoomScale="(\d+)"/) || [])[1]);
      out.sheetViews.set(decodeXmlEntities(sm[1]), { topLeft, defaultRowPt: defPt > 0 ? defPt : 0, frozen: !!(pane && /state="frozen/.test(pane[1])), zoom: zoomPct > 0 ? zoomPct / 100 : 1 });
      if (!pane) continue;
      const attrs = pane[1];
      const state = (attrs.match(/\bstate="([^"]+)"/) || [])[1] || "";
      if (!/^frozen/.test(state)) continue;
      const xSplit = Number((attrs.match(/\bxSplit="([\d.]+)"/) || [])[1]);
      if (Number.isInteger(xSplit) && xSplit >= 1) out.frozenCols.set(decodeXmlEntities(sm[1]), xSplit);
      const ySplit = Number((attrs.match(/\bySplit="([\d.]+)"/) || [])[1]);
      if (!Number.isInteger(ySplit) || ySplit < 1 || ySplit > 100) continue;
      out.frozenRows.set(decodeXmlEntities(sm[1]), ySplit);
    }
  } catch { /* uszkodzony XML — zwykłe wykrywanie */ }
  return out;
}

// Pierwsze otwarcie arkusza = ten sam widok co w Excelu: przewinięty tak, by komórka
// topLeftCell była w lewym górnym rogu (pod nagłówkiem i za zablokowanymi kolumnami).
// Raz na arkusz po otwarciu pliku — powrót do arkusza zostawia to, co przewinął użytkownik.
const excelStartViewDone = new Set();
// Pozycje BEZWZGLĘDNE (miejsce w treści − to, co przyklejone), więc kolejne wywołanie daje ten sam
// wynik — liczenie „o ile jeszcze” przy przyklejonym nagłówku narastało (RODO: 2195 px zamiast ~100).
function scrollToExcelTopLeft(cell, settle = false) {
  const wrapBox = tableWrapEl.getBoundingClientRect();
  const sticky = (el) => !!el && getComputedStyle(el).position === "sticky";
  const col = cell.c - currentStartCol;
  if (col > 0) {
    const td = tableWrapEl.querySelector(`tbody tr[data-row-key] td[data-col-index="${col}"]`);
    if (td) {
      const inContent = td.getBoundingClientRect().left - wrapBox.left + tableWrapEl.scrollLeft;
      // przyklejona lewa część (numer wiersza + zablokowane kolumny) ma stałą szerokość
      const stuck = [...(td.parentElement?.children || [])].filter((el) => el !== td && sticky(el) && el.getBoundingClientRect().left < td.getBoundingClientRect().left)
        .reduce((w, el) => w + el.getBoundingClientRect().width, 0);
      const target = Math.max(0, Math.round(inContent - stuck));
      // drobna różnica (zaokrąglenie) to nie przewinięcie — każde zdarzenie scroll zamyka otwarte menu
      if (Math.abs(target - tableWrapEl.scrollLeft) > 4) tableWrapEl.scrollLeft = target;
    }
  }
  if (cell.r >= (currentHeaderRow || 1)) {
    const tr = tableWrapEl.querySelector(`tbody tr[data-row-index="${cell.r}"]`);
    if (tr) {
      const inContent = tr.getBoundingClientRect().top - wrapBox.top + tableWrapEl.scrollTop;
      // przyklejony nagłówek: jego dolna krawędź po przyklejeniu = top (z CSS) + wysokość
      // Tylko przy zablokowanym (przyklejonym) nagłówku: bez blokady przewinięcie w dół schowałoby
      // nagłówki kolumn — a od nich zależą menu, sortowanie i filtry. Przy blokadzie wiersz staje pod nim.
      const th = tableWrapEl.querySelector("thead tr.header-row th");
      // …i tylko gdy wiersza nie widać: wiersz widoczny od razu (np. pierwszy wiersz danych) zostaje
      // w zwykłym widoku apki, z wierszami nad nagłówkiem
      // (dociągnięcie po chwili poprawia już ustawiony widok — wtedy wiersz bywa na ekranie, tylko krzywo)
      const offscreen = settle ? tableWrapEl.scrollTop > 0 : tr.getBoundingClientRect().bottom > wrapBox.bottom;
      if (th && sticky(th) && offscreen) {
        tableWrapEl.scrollTop = Math.max(0, Math.round(inContent - th.getBoundingClientRect().height));
        // teraz nagłówek jest przyklejony — wiersz ma stanąć dokładnie pod jego dolną krawędzią
        // (wartość „top” z CSS zawiera inne przesunięcia, więc mierzymy to, co widać)
        const gap = Math.round(tr.getBoundingClientRect().top - th.getBoundingClientRect().bottom);
        if (Math.abs(gap) > 1) tableWrapEl.scrollTop = Math.max(0, tableWrapEl.scrollTop + gap);
      }
    }
  }
  return [tableWrapEl.scrollLeft, tableWrapEl.scrollTop];
}
// Użytkownik zaczął działać (klik, dotyk, klawisz, kółko) — oczekujący widok startowy odpada,
// inaczej spóźnione przewinięcie zamykałoby właśnie otwarte menu albo przesuwało edycję.
let excelStartViewUserEpoch = 0;
["pointerdown", "keydown", "wheel", "touchstart"].forEach((ev) => document.addEventListener(ev, () => { excelStartViewUserEpoch++; }, { capture: true, passive: true }));
function swbMarkExcelStartViewDone(sheetName) {
  if (sheetName) excelStartViewDone.add(sheetName);
  excelStartViewUserEpoch++;
}
function excelCellVisibleNow(cell) {
  const wrap = tableWrapEl.getBoundingClientRect();
  const col = Math.max(0, cell.c - currentStartCol);
  const row = tableWrapEl.querySelector(`tbody tr[data-row-index="${cell.r}"]`)
    || (cell.r < (currentHeaderRow || 1) ? tableWrapEl.querySelector("tbody tr[data-row-key]") : null);
  const td = row && row.querySelector(`td[data-col-index="${col}"]`);
  if (!td) return false; // wiersz poza oknem rysowania = poza ekranem
  const r = td.getBoundingClientRect();
  return r.top >= wrap.top && r.bottom <= wrap.bottom && r.left >= wrap.left && r.right <= wrap.right + 1;
}
// Powiększenie arkusza z pliku (<sheetView zoomScale>, Wymiary z Excela, ekran ≥ 768 px): arkusz zapisany
// w 150% otwiera się w 150%, jak w Excelu. Zoom użytkownika zapamiętujemy i oddajemy przy arkuszu
// w 100%; ręczna zmiana zoomu wygrywa (od niej nic się samo nie zmienia aż do kolejnego arkusza z zoomem).
/** @type {string | null} */
let excelAutoZoomPrev = null; // zoom użytkownika sprzed automatycznego (null = nic nie nadpisane)
function applyExcelSheetZoom(sheetName) {
  if (!zoomLevelEl || !isExcelLayoutEnabled() || window.innerWidth < 768) return;
  const v = currentSheetViewBySheet.get(sheetName);
  const want = v && v.zoom && Math.abs(v.zoom - 1) > 0.04 ? v.zoom : null;
  /** @type {string | null} */
  let target = null;
  if (want) {
    if (excelAutoZoomPrev == null) excelAutoZoomPrev = zoomLevelEl.value;
    const opts = [...zoomLevelEl.options].map((o) => o.value);
    target = opts.reduce((best, o) => (Math.abs(parseFloat(o) - want) < Math.abs(parseFloat(best) - want) ? o : best), opts[0]);
  } else if (excelAutoZoomPrev != null) {
    target = excelAutoZoomPrev;
    excelAutoZoomPrev = null;
  }
  if (target == null || target === zoomLevelEl.value) return;
  zoomLevelEl.value = target;
  applyZoom();
  const zoomText = document.getElementById("zoomNowText"); // napis „150%” w pasku (frame-compact.js)
  if (zoomText) zoomText.textContent = `${Math.round(parseFloat(target) * 100)}%`;
}
function applyExcelStartView(sheetName, attempt = 0, epoch = excelStartViewUserEpoch) {
  const v = currentSheetViewBySheet.get(sheetName);
  if (!v || !v.topLeft || excelStartViewDone.has(sheetName) || !tableWrapEl || sheetName !== currentSheetName) return;
  if (epoch !== excelStartViewUserEpoch) { excelStartViewDone.add(sheetName); return; }
  let cell;
  try { cell = XLSX.utils.decode_cell(v.topLeft); } catch { return; }
  // Wczytanie arkusza idzie z animacją przejścia — nowa tabela bywa narysowana dopiero po
  // kilku klatkach. Czekamy na nią (do ~1,5 s), zamiast przewijać jeszcze starą.
  const ready = tableWrapEl.querySelector("tbody tr[data-row-key] td[data-col-index]");
  if (!ready || tableWrapEl.dataset.renderedSheet && tableWrapEl.dataset.renderedSheet !== sheetName) {
    if (attempt < 30) setTimeout(() => applyExcelStartView(sheetName, attempt + 1, epoch), 50);
    return;
  }
  excelStartViewDone.add(sheetName);
  // Komórkę widać od razu (np. pierwszy wiersz danych za zablokowanymi kolumnami — przykład apki
  // ma C6) → nic nie ruszamy: każde zbędne przewinięcie gubiło klik/fokus tuż po otwarciu.
  if (excelCellVisibleNow(cell)) return;
  scrollToExcelTopLeft(cell);
  // Tabela dosuwa się jeszcze chwilę po wczytaniu (wysokości wierszy, dorysowanie okna) — póki
  // użytkownik niczego nie ruszył, dociągnij widok jeszcze raz (liczenie jest bezwzględne).
  setTimeout(() => {
    if (epoch === excelStartViewUserEpoch && sheetName === currentSheetName) scrollToExcelTopLeft(cell, true);
  }, 350);
}

// Blokada wierszy nagłówków i pierwszej kolumny — pamiętana OSOBNO dla każdego arkusza
// (plik + arkusz), nie dla całej apki: w „Bazie” chcesz przyklejone nazwiska, w „Raporcie” nie.
// Arkusz bez zapisu: to, co zablokował autor w Excelu (Widok → Zablokuj okienka), inaczej wył.
const FREEZE_MEMORY_KEY = "swb-freeze-by-sheet-v1";
const FREEZE_MEMORY_MAX = 300;
const freezeMemoryKey = (sheetName) => `${currentFileName || ""}|${sheetName || ""}${freezeSecret.mark()}`;
const freezeSecret = swbSecretScopes("|"); // nazwa arkusza z pliku z hasłem zostaje w tej karcie przeglądarki
function readFreezeMemory() {
  let all = {};
  try { all = JSON.parse(localStorage.getItem(FREEZE_MEMORY_KEY) || "{}") || {}; } catch { /* bez pamięci */ }
  return freezeSecret.join(all);
}
// startCol = pierwsza kolumna tabeli w arkuszu (0 = A): xSplit liczy kolumny od A,
// a tabela może zaczynać się dalej.
function restoreSheetFreeze(sheetName, startCol = 0) {
  const saved = readFreezeMemory()[freezeMemoryKey(sheetName)];
  if (freezeHeadersEl) freezeHeadersEl.checked = saved ? !!saved.h : currentFrozenRowsBySheet.has(sheetName);
  // zapis: liczba kolumn (0 = wył.), starszy zapis: true/false
  const cols = saved ? (saved.c === true ? 1 : Number(saved.c) || 0) : Math.max(0, (currentFrozenColsBySheet.get(sheetName) || 0) - startCol);
  if (freezeFirstColEl) freezeFirstColEl.checked = cols > 0;
  if (cols > 0) setFrozenColCount(cols);
  syncFreezeCountField();
  applyFreezeHeaders();
  applyFreezeFirstColumn();
}
// Pole „Ile kolumn” pod przełącznikiem: widoczne tylko przy włączonej blokadzie.
function syncFreezeCountField() {
  const field = document.getElementById("freezeColCountField");
  const input = /** @type {HTMLInputElement | null} */ (document.getElementById("freezeColCount"));
  const on = !!(freezeFirstColEl && freezeFirstColEl.checked);
  if (field) field.hidden = !on;
  if (input && document.activeElement !== input) input.value = String(frozenColCount);
}
// Blokada n kolumn w bieżącym arkuszu (0 = odblokuj) — menu nagłówka kolumny.
function setSheetFrozenCols(n) {
  if (freezeFirstColEl) freezeFirstColEl.checked = n > 0;
  if (n > 0) setFrozenColCount(n);
  syncFreezeCountField();
  applyFreezeFirstColumn();
  if (!rememberSheetFreeze() && typeof saveCellStylePreferences === "function") saveCellStylePreferences();
}
function rememberSheetFreeze() {
  // bez arkusza o tej nazwie: plik już podmieniony, a nazwa jeszcze ze starego (może z hasłem)
  if (!currentSheetName || typeof workbook === "undefined" || !workbook?.Sheets[currentSheetName]) return false;
  let all = readFreezeMemory();
  const k = freezeMemoryKey(currentSheetName);
  delete all[k]; // na koniec = najświeższy (przy limicie wypadają najstarsze)
  all[k] = { h: !!(freezeHeadersEl && freezeHeadersEl.checked), c: freezeFirstColEl && freezeFirstColEl.checked ? frozenColCount : 0 };
  all = freezeSecret.take(all);
  const keys = Object.keys(all);
  keys.slice(0, Math.max(0, keys.length - FREEZE_MEMORY_MAX)).forEach((x) => delete all[x]);
  try { localStorage.setItem(FREEZE_MEMORY_KEY, JSON.stringify(all)); } catch { /* prywatne okno — tylko na tę sesję */ }
  return true;
}

function frozenHeaderRowFor(sheetName, sheet) {
  const n = currentFrozenRowsBySheet.get(sheetName);
  if (!n || !sheet) return 0;
  let filled = 0;
  let text = 0;
  let range;
  try { range = XLSX.utils.decode_range(sheet["!ref"] || "A1"); } catch { return 0; }
  if (n - 1 > range.e.r - 1) return 0; // pod zablokowanymi wierszami nie ma już danych
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = sheet[XLSX.utils.encode_cell({ r: n - 1, c })];
    if (!cell || cell.v == null || cell.v === "") continue;
    filled += 1;
    if (typeof cell.v === "string") text += 1;
  }
  return filled >= 2 && text >= 1 ? n : 0;
}

function columnSummary(set) {
  if (!set.size) return t("allColumns");
  if (set.size === 1) return Array.from(set)[0];
  return t("selectedColumnsCount", { count: set.size });
}

function updateColumnSummary() {
  filter1ColumnsEl.value = columnSummary(columnSelections.filter1);
  filter2ColumnsEl.value = columnSummary(columnSelections.filter2);
  dateColumnsEl.value = columnSummary(columnSelections.date);
  updateQuickSearchColumnButtons();
}

function updateFilterBadge() {
  let count = 0;
  if (searchQueryEl.value.trim()) count += 1;
  if (searchQuery2El.value.trim()) count += 1;
  if (getNormalizedSelectValue(filterEmptyModeEl) !== "all") count += 1;
  if (getNormalizedSelectValue(filterEmptyMode2El) !== "all") count += 1;
  if (filterNegateEl.checked) count += 1;
  if (filterNegate2El.checked) count += 1;
  if (filterOperatorsEl?.checked) count += 1;
  if (filterOperators2El?.checked) count += 1;
  if (onlyNonEmptyEl.checked) count += 1;
  if (getNormalizedSelectValue(dateModeEl) === "last_n_days") count += 1;
  if (dateFromEl.value.trim() || dateToEl.value.trim()) count += 1;
  if (getNormalizedSelectValue(dateEmptyModeEl) !== "all") count += 1;
  if (dateNegateEl.checked) count += 1;
  if (columnSelections.filter1.size) count += 1;
  if (columnSelections.filter2.size) count += 1;
  if (columnSelections.date.size) count += 1;
  count += columnValueFilters.size;
  if (validationState.showOnly) count += 1;
  if (typeof swbNotesOnly !== "undefined" && swbNotesOnly) count += 1;
  if (typeof swbChangedOnly !== "undefined" && swbChangedOnly) count += 1;
  if (typeof smartActiveCount === "function") count += smartActiveCount();

  filterBadgeEl.textContent = String(count);
  filterBadgeEl.classList.toggle("hidden", count === 0);
}

function updateDateChipsActive() {
  const isLastN = getNormalizedSelectValue(dateModeEl) === "last_n_days";
  const days = lastDaysEl.value.trim() ? String(lastDaysEl.value) : "30";
  quickRangeButtons.forEach((/** @type {HTMLElement} */ btn) => {
    const active = isLastN && btn.dataset.range === days;
    btn.classList.toggle("active", !!active);
  });
}

function isSidebarOpen() {
  return rootEl.classList.contains("sidebar-open");
}

function syncQuickSearchInputs() {
  if (quickSearchEl) quickSearchEl.value = searchQueryEl.value;
  if (quickSearchPopupInput) quickSearchPopupInput.value = searchQueryEl.value;
}

// ── Przełączniki dopasowania w polu szybkiego szukania (≠ = a… .*) ──────────
// Jedynym źródłem stanu jest Filtr 1 w panelu (tryb + „Odwróć") — szybkie szukanie
// zawsze było jego lustrem, więc ikonki tylko go czytają i zapisują. Dzięki temu
// panel i oba paski nie mogą się rozjechać (np. Regex ustawiony w panelu świeci się
// teraz także w szybkim szukaniu, zamiast udawać „Zawiera").
const QS_MODE_FLAGS = ["equals", "starts_with", "regex"];

function getQuickSearchFlags() {
  const mode = filterModeEl ? getNormalizedSelectValue(filterModeEl) || "contains" : "contains";
  return { mode, negated: !!filterNegateEl?.checked };
}

function syncQuickSearchModeControls() {
  const { mode, negated } = getQuickSearchFlags();
  document.querySelectorAll(".qs-flag[data-qs-flag]").forEach((/** @type {HTMLElement} */ btn) => {
    const flag = btn.dataset.qsFlag;
    const on = flag === "negate" ? negated : flag === mode;
    btn.setAttribute("aria-pressed", String(on));
  });
  [quickSearchWrap, quickSearchPopupEl].forEach((el) => {
    if (!el) return;
    el.classList.toggle("qs-negated", negated);
    // tryb dopasowania koloruje ramkę pola jak negacja (każdy tryb swój kolor)
    QS_MODE_FLAGS.forEach((m) => el.classList.toggle(`qs-mode-${m}`, mode === m));
  });
}

function toggleQuickSearchFlag(flag) {
  if (flag === "negate") {
    if (filterNegateEl) filterNegateEl.checked = !filterNegateEl.checked;
  } else if (QS_MODE_FLAGS.includes(flag) && filterModeEl) {
    // Tryby wykluczają się; ponowny klik aktywnego wraca do „Zawiera".
    filterModeEl.value = getQuickSearchFlags().mode === flag ? "contains" : flag;
  }
  syncQuickSearchModeControls();
}

// „Operatory wyszukiwania” zapamiętane na urządzeniu (Mateusz 2026-11-20: „zapamiętuj”) — raz włączone
// zostają włączone także po wyczyszczeniu filtrów i w kolejnym pliku. Klucz w kopii ustawień (prefs).
const QS_OPS_KEY = "swb-qs-ops-v1";
function qsOpsRemembered() { try { return localStorage.getItem(QS_OPS_KEY) === "1"; } catch (_) { return false; } }
function qsOpsRemember(on) { try { localStorage.setItem(QS_OPS_KEY, on ? "1" : "0"); } catch (_) { /* tryb prywatny */ } }

function syncQuickSearchOperatorsControls() {
  const enabled = !!filterOperatorsEl?.checked;
  quickSearchOperatorsEnabled = enabled;
  if (quickSearchOperatorsEl) quickSearchOperatorsEl.checked = enabled;
  if (quickSearchPopupOperatorsEl) quickSearchPopupOperatorsEl.checked = enabled;
}

function updateQuickSearchColumnButtons() {
  const summary = columnSummary(columnSelections.filter1);
  const count = columnSelections.filter1.size;
  const label = count ? `${t("quickSearchColumns")} (${count})` : t("quickSearchColumns");
  [quickSearchColumnsBtn, quickSearchPopupColumnsBtn].forEach((btn) => {
    if (!btn) return;
    btn.textContent = label;
    btn.title = `${t("quickSearchColumns")}: ${summary}`;
    btn.setAttribute("aria-label", `${t("quickSearchColumns")} - ${summary}.`);
  });
}

function resetFilterInputs() {
  searchQueryEl.value = "";
  searchQuery2El.value = "";
  filterModeEl.value = "contains";
  filterMode2El.value = "contains";
  filterEmptyModeEl.value = "all";
  filterEmptyMode2El.value = "all";
  filterNegateEl.checked = false;
  filterNegate2El.checked = false;
  if (filterOperatorsEl) filterOperatorsEl.checked = qsOpsRemembered();
  if (filterOperators2El) filterOperators2El.checked = false;
  onlyNonEmptyEl.checked = false;
  if (typeof swbSetNotesOnly === "function") swbSetNotesOnly(false, { rerun: false });
  if (typeof swbSetChangedOnly === "function") swbSetChangedOnly("", { rerun: false });
  if (highlightMatchCellsEl) highlightMatchCellsEl.checked = false;
  if (highlightMatchCellsDateEl) highlightMatchCellsDateEl.checked = false;
  highlightMatchedCells = false;
  matchedCellsByRow = new Map();
  dateModeEl.value = "between";
  dateFromEl.value = "";
  dateToEl.value = "";
  lastDaysEl.value = "";
  dateEmptyModeEl.value = "all";
  dateNegateEl.checked = false;
  columnSelections.filter1.clear();
  columnSelections.filter2.clear();
  columnSelections.date.clear();
  columnValueFilters.clear();
  quickSearchHighlightMode = false;
  quickSearchCellsMode = false;
  quickSearchFilterCellsMode = false;
  filtersCommitted = false;
  matchedRowIndexes = new Set();
  quickSearchOperatorsEnabled = qsOpsRemembered();
  if (typeof resetSmartFilterState === "function") resetSmartFilterState();
  if (quickSearchActionEl) quickSearchActionEl.value = "filter";
  if (quickSearchPopupActionEl) quickSearchPopupActionEl.value = "filter";
  if (quickSearchOperatorsEl) quickSearchOperatorsEl.checked = quickSearchOperatorsEnabled;
  if (quickSearchPopupOperatorsEl) quickSearchPopupOperatorsEl.checked = quickSearchOperatorsEnabled;
  syncQuickSearchInputs();
  syncQuickSearchModeControls();
  syncQuickSearchOperatorsControls();
  updateColumnSummary();
  lastAppliedFilters = null;
  swbFormulaSyncHiddenRows(currentSheetName);
  if (typeof renderActiveFilters === "function") renderActiveFilters();
  if (typeof syncEditFilterScope === "function") syncEditFilterScope();
  updateDateChipsActive();
  updateFilterBadge();
  if (typeof setSecondFilterVisible === "function") setSecondFilterVisible(false);
}

// Re-triggerowalny pop: zdejmij klasę, wymuś reflow, dodaj — odpala animację od nowa.
function replayPop(el, cls) {
  if (!el) return;
  el.classList.remove(cls);
  void el.offsetWidth; // reflow, żeby animacja mogła zagrać ponownie
  el.classList.add(cls);
}

// Tryb „drawer" (nakładka, którą zamyka klik poza nią): telefon ZAWSZE; tablet TYLKO
// w pionie i tylko do ~900px szerokości; desktop, tablet w poziomie ORAZ szerokie tablety
// w pionie (iPad Pro 12.9" = 1024px) = panel STAŁY (klik poza nim NIE zamyka). Próg 900px:
// powyżej mieści się panel (~311px) + użyteczna tabela (~690px) obok siebie, jak na laptopie,
// więc drawer nie ma sensu. Zwykłe iPady w pionie (≤834px) nadal są drawerem.
const sidebarDrawerMQ = typeof matchMedia === "function"
  ? matchMedia("(max-width: 768px), (orientation: portrait) and (max-width: 900px), (max-height: 500px)")
  : null;
function sidebarIsDrawer() { return !sidebarDrawerMQ || sidebarDrawerMQ.matches; }

/** @type {boolean | null} */
let prevSidebarOpenState = null;
function setSidebarOpen(open) {
  const shouldOpen = !!open;
  // „Plumknięcie" handle tylko przy realnej zmianie stanu (nie przy starcie/init).
  const stateChanged = prevSidebarOpenState !== null && prevSidebarOpenState !== shouldOpen;
  prevSidebarOpenState = shouldOpen;
  rootEl.classList.toggle("sidebar-open", shouldOpen);
  // Zwinięty sidebar jest tylko odsunięty (transform + opacity:0) — a to NIE usuwa go
  // z kolejności Tab. Bez inert klawiatura przechodziła przez ~35 niewidocznych
  // kontrolek (17 <summary> + zawartość paneli otwartych domyślnie) zanim w ogóle
  // dotarła do tabeli. inert zdejmuje je z Taba i z czytników ekranu, nie ruszając
  // animacji ani niczego, co widać.
  if (sidebarEl) {
    if (shouldOpen) {
      sidebarEl.removeAttribute("inert");
    } else {
      // Fokus w środku chowanego panelu trzeba wyprowadzić samemu — inaczej inert
      // zostawia go „osierocony" na <body> i kolejny Tab startuje od początku strony.
      if (sidebarEl.contains(document.activeElement)) {
        const fallback = panelToggle || panelHandle;
        if (fallback) fallback.focus();
        else /** @type {HTMLElement} */ (document.activeElement).blur();
      }
      sidebarEl.setAttribute("inert", "");
    }
  }
  if (sidebarScrim) sidebarScrim.classList.toggle("hidden", !shouldOpen);
  if (panelToggle) {
    panelToggle.setAttribute("aria-expanded", shouldOpen ? "true" : "false");
    setPanelToggleLabel(shouldOpen);
  }
  if (stateChanged) replayPop(panelHandle, "handle-pop");
  if (stateChanged && shouldOpen) {
    new Set(Object.values(ANALYSIS_PANELS).map((m) => m.panelId)).forEach(renderShownAnalyses);
    scheduleAnalysisPrewarm(); // zwinięte, tanie panele — na zapas
  }
  requestAnimationFrame(() => syncSidebarHandle());
  window.setTimeout(() => syncSidebarHandle(), 270);
}

function openColumnPicker(key) {
  if (!currentHeaders.length) {
    toast(t("loadSheetToPickColumns"), "info");
    return;
  }
  activePickerKey = key;
  if (columnPickerTitleEl) {
    columnPickerTitleEl.textContent = key === "filter1"
      ? t("quickSearchColumnsTitleShort")
      : key === "filter2"
        ? t("textFilter2ColumnsTitle")
        : t("dateFilterColumnsTitle");
  }
  columnListEl.replaceChildren();
  columnSearchEl.value = "";
  const currentSet = columnSelections[key];
  const isAll = currentSet.size === 0;
  currentHeaders.forEach((h, idx) => {
    const row = document.createElement("div");
    row.className = "field checkbox";
    const input = document.createElement("input");
    input.type = "checkbox";
    input.id = `colpick-${key}-${idx}`;
    input.value = h;
    input.checked = isAll ? true : currentSet.has(h);
    const label = document.createElement("label");
    label.htmlFor = input.id;
    label.textContent = h;
    row.appendChild(input);
    row.appendChild(label);
    columnListEl.appendChild(row);
  });
  ensureKeyboardReachable(columnListEl); // checkboxy kolumn budowane w locie
  columnPickerEl.classList.remove("hidden");
  columnSearchEl.focus();
}

function closeColumnPicker() {
  columnPickerEl.classList.add("hidden");
  if (lastPickerTriggerEl) {
    lastPickerTriggerEl.focus();
    lastPickerTriggerEl = null;
  }
}

function updateGroupByMaxLimit() {
  if (activePickerKey !== "groupby") return;
  const checkboxes = /** @type {HTMLInputElement[]} */ (Array.from(columnListEl.querySelectorAll("input[type=checkbox]")));
  const checkedCount = checkboxes.filter((cb) => cb.checked).length;
  checkboxes.forEach((cb) => {
    cb.disabled = !cb.checked && checkedCount >= 3;
  });
}

function openGroupByPicker() {
  if (!currentAggregationGroupOptions || !currentAggregationGroupOptions.length) {
    toast(t("aggregationNoOptions"), "info");
    return;
  }
  activePickerKey = "groupby";
  if (columnPickerTitleEl) {
    columnPickerTitleEl.textContent = t("groupByPickerTitle");
  }
  columnListEl.replaceChildren();
  columnSearchEl.value = "";
  const currentSelected = [
    aggregationWorkbenchState.groupBy,
    aggregationWorkbenchState.groupBy2,
    aggregationWorkbenchState.groupBy3,
  ].filter(Boolean);
  currentAggregationGroupOptions.forEach((option, idx) => {
    if (!option.value) return;
    const row = document.createElement("div");
    row.className = "field checkbox";
    const input = document.createElement("input");
    input.type = "checkbox";
    input.id = `groupbypick-${idx}`;
    input.value = option.value;
    input.checked = currentSelected.includes(option.value);
    if (currentSelected.length >= 3 && !input.checked) {
      input.disabled = true;
    }
    const label = document.createElement("label");
    label.htmlFor = input.id;
    label.textContent = option.label;
    row.appendChild(input);
    row.appendChild(label);
    columnListEl.appendChild(row);
  });
  ensureKeyboardReachable(columnListEl); // checkboxy kolumn budowane w locie
  columnPickerEl.classList.remove("hidden");
  columnSearchEl.focus();
}

function openMeasurePicker() {
  if (!currentAggregationMeasureCandidates || !currentAggregationMeasureCandidates.length) {
    toast(t("aggregationNoOptions"), "info");
    return;
  }
  activePickerKey = "measures";
  if (columnPickerTitleEl) {
    columnPickerTitleEl.textContent = t("selectMeasuresTitle");
  }
  columnListEl.replaceChildren();
  columnSearchEl.value = "";
  const currentSet = new Set(aggregationWorkbenchState.measures || []);
  currentAggregationMeasureCandidates.forEach((candidate, idx) => {
    const row = document.createElement("div");
    row.className = "field checkbox";
    const input = document.createElement("input");
    input.type = "checkbox";
    input.id = `measurepick-${idx}`;
    input.value = candidate.key;
    input.checked = currentSet.has(candidate.key);
    // count_rows (Liczebność) wzajemnie wyklucza się z miarami kolumnowymi:
    // silnik agregacji i tak nadpisuje pozostałe miary, gdy obecne jest count_rows,
    // więc nie pozwalamy zmieszać ich w jednym wyborze.
    input.addEventListener("change", () => {
      if (!input.checked) return;
      if (candidate.key === "count_rows") {
        columnListEl.querySelectorAll("input[type=checkbox]").forEach((/** @type {HTMLInputElement} */ cb) => {
          if (cb !== input) cb.checked = false;
        });
      } else {
        const countRowsCb = /** @type {HTMLInputElement | null} */ (columnListEl.querySelector('input[value="count_rows"]'));
        if (countRowsCb) countRowsCb.checked = false;
      }
    });
    const label = document.createElement("label");
    label.htmlFor = input.id;
    label.textContent = candidate.label;
    row.appendChild(input);
    row.appendChild(label);
    columnListEl.appendChild(row);
  });
  ensureKeyboardReachable(columnListEl); // checkboxy kolumn budowane w locie
  columnPickerEl.classList.remove("hidden");
  columnSearchEl.focus();
}

function getModalFocusables() {
  const modalContent = columnPickerEl.querySelector(".modal-content");
  if (!modalContent) return [];
  const all = /** @type {HTMLElement[]} */ (Array.from(modalContent.querySelectorAll("button, input:not([type=hidden]), [tabindex]:not([tabindex^='-'])")));
  return all.filter((el) => {
    const row = el.closest(".field.checkbox");
    return !row || !row.classList.contains("hidden");
  });
}

function handlePickerKeydown(e) {
  if (columnPickerEl.classList.contains("hidden")) return;
  if (e.key === "Tab") {
    const focusables = getModalFocusables();
    if (focusables.length === 0) return;
    const idx = focusables.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (idx === -1) return;
    if (e.shiftKey && idx === 0) {
      e.preventDefault();
      focusables[focusables.length - 1].focus();
    } else if (!e.shiftKey && idx === focusables.length - 1) {
      e.preventDefault();
      focusables[0].focus();
    }
  }
}

function filterColumnList() {
  const q = columnSearchEl.value.trim().toLowerCase();
  columnListEl.querySelectorAll(".field.checkbox").forEach((row) => {
    const text = row.textContent.toLowerCase();
    row.classList.toggle("hidden", !!q && !text.includes(q));
  });
}

columnListEl.addEventListener("click", (e) => {
  const row = /** @type {HTMLElement} */ (e.target).closest(".field.checkbox");
  if (!row) return;
  const cb = /** @type {HTMLInputElement | null} */ (row.querySelector("input[type=checkbox]"));
  if (!cb || cb.disabled) return;
  if (e.target === cb || /** @type {HTMLElement} */ (e.target).tagName === "LABEL") return;
  cb.checked = !cb.checked;
  cb.dispatchEvent(new Event("change", { bubbles: true }));
});

columnListEl.addEventListener("change", () => {
  updateGroupByMaxLimit();
});


function attachResizeHandlers() {
  // Pointer Events + setPointerCapture: bez GLOBALNYCH listenerów touchmove (te z passive:false
  // psuły płynne przewijanie na dotyku). W trakcie przeciągania aktualizujemy tylko szerokość
  // <col> / wysokość <tr> NA ŻYWO (bez przebudowy tabeli) — dzięki czemu uchwyt nie znika z DOM,
  // przechwycenie wskaźnika trwa i pointerup zawsze zwalnia resize (koniec „przyklejania się").
  /** @type {{ kind: string, index: number, start: number, startSize: number, handle: HTMLElement, pointerId: number, prevManual: any } | null} */
  let active = null; // { kind, index, start, startSize, handle, pointerId }
  /** @type {number | null} */
  let rafId = null;

  const colGroupCol = (i) => {
    const cg = tableEl.querySelector("colgroup");
    return /** @type {HTMLElement | null} */ (cg ? cg.children[i + 1] : null); // +1: pierwszy <col> to kolumna numerów wierszy
  };

  const liveApply = () => {
    if (!active) return;
    if (active.kind === "col") {
      const col = colGroupCol(active.index);
      if (col) col.style.width = `${manualColumnWidths[active.index] || active.startSize}px`;
    } else {
      const tr = /** @type {HTMLTableRowElement | null} */ (tbodyEl.querySelector(`tr[data-row-index="${active.index}"]`));
      if (tr) { setRowFixedHeight(tr, manualRowHeights[active.index] ? swbScaleRowPx(manualRowHeights[active.index], swbRowScale()) : active.startSize); tr.classList.add("row-fixed-height"); }
    }
  };

  const onDown = (e) => {
    const colHandle = e.target.closest(".col-resizer");
    const rowHandle = !colHandle && e.target.closest(".row-resizer");
    const handle = colHandle || rowHandle;
    if (!handle) return;
    if (colHandle) {
      const th = handle.parentElement;
      active = { kind: "col", index: parseInt(handle.dataset.colIndex, 10), start: e.clientX, startSize: th.getBoundingClientRect().width, handle, pointerId: e.pointerId, prevManual: undefined };
      active.prevManual = manualColumnWidths[active.index]; // do Cofnij (layout-edit.js)
    } else {
      const tr = handle.closest("tr");
      active = { kind: "row", index: parseInt(handle.dataset.rowIndex, 10), start: e.clientY, startSize: tr ? tr.getBoundingClientRect().height : 28, handle, pointerId: e.pointerId, prevManual: undefined };
      active.prevManual = manualRowHeights[active.index];
    }
    document.body.classList.add("resizing");
    try { handle.setPointerCapture(e.pointerId); } catch {}
    e.preventDefault();
  };

  const giveBackSize = ({ kind, index, prevManual }) => {
    const map = kind === "col" ? manualColumnWidths : manualRowHeights;
    if (prevManual) map[index] = prevManual; else delete map[index];
  };

  const onMove = (e) => {
    if (!active || e.pointerId !== active.pointerId) return;
    const moved = active.kind === "col" ? e.clientX - active.start : e.clientY - active.start;
    if (!moved) giveBackSize(active); // bez ruchu (albo z powrotem w tym samym miejscu) rozmiar zostaje, jaki był
    else if (active.kind === "col") {
      manualColumnWidths[active.index] = Math.max(60, Math.min(900, Math.round(active.startSize + moved)));
    } else {
      manualRowHeights[active.index] = Math.max(ROW_MIN_PX, Math.min(600, (active.startSize + moved) / swbRowScale().factor));
    }
    if (rafId) return;
    rafId = requestAnimationFrame(() => { rafId = null; liveApply(); });
  };

  const onUp = (e) => {
    if (!active || (e.pointerId != null && e.pointerId !== active.pointerId)) return;
    const finished = active;
    active = null;
    if (rafId) { cancelAnimationFrame(rafId); rafId = null; }
    document.body.classList.remove("resizing");
    try { finished.handle.releasePointerCapture(finished.pointerId); } catch {}
    // rozmiar naprawdę się zmienił → do pliku (layout-edit.js; w Podglądzie tylko widok)
    // Liczy się to, co widać na ekranie: 1 px ekranu przy powiększeniu to mniej niż pół piksela w pliku.
    const size = finished.kind === "col" ? manualColumnWidths[finished.index] : manualRowHeights[finished.index];
    const shown = finished.kind === "col" ? size : swbScaleRowPx(size, swbRowScale());
    if (!size || size === finished.prevManual || Math.abs(shown - finished.startSize) < 0.5) giveBackSize(finished);
    else if (typeof swbLayoutEdit !== "undefined") swbLayoutEdit.commit(finished.kind === "col" ? "cols" : "rows", finished.index, size, finished.prevManual);
    renderActiveTable(); // finalizacja: colgroup, pasek przewijania, itd.
  };

  tableEl.addEventListener("pointerdown", onDown);
  tableEl.addEventListener("pointermove", onMove);
  tableEl.addEventListener("pointerup", onUp);
  tableEl.addEventListener("pointercancel", onUp);
}

// Motyw w 3 stanach (kontrakt UX 2026-11-07): Systemowy / Jasny / Ciemny.
// Systemowy = USUNIĘTY klucz + nasłuch prefers-color-scheme na żywo (zmiana trybu w systemie
// przełącza apkę od razu). Pierwsze malowanie ustawia już app/theme-early.js w <head>.
const themeSysMq = window.matchMedia ? window.matchMedia("(prefers-color-scheme: dark)") : null;
function getThemePref() {
  /** @type {string | null} */
  let pref = null;
  try { pref = localStorage.getItem(THEME_KEY); } catch { /* tryb prywatny */ }
  return pref === "dark" || pref === "light" ? pref : "system";
}
function initTheme() {
  applyThemePref(getThemePref(), false);
  const onSys = () => { if (getThemePref() === "system") applyThemePref("system", false); };
  if (themeSysMq) {
    if (themeSysMq.addEventListener) themeSysMq.addEventListener("change", onSys);
    else if (themeSysMq.addListener) themeSysMq.addListener(onSys); // stare Safari
  }
}
function applyThemePref(pref, persist = true) {
  const theme = pref === "system" ? (themeSysMq && themeSysMq.matches ? "dark" : "light") : pref;
  rootEl.setAttribute("data-theme", theme);
  if (persist) {
    try {
      if (pref === "system") localStorage.removeItem(THEME_KEY);
      else localStorage.setItem(THEME_KEY, pref);
    } catch { /* bez pamięci — motyw działa do końca sesji */ }
  }
  // Segment pokazuje ZAPISANY wybór, nie bieżący wygląd (Systemowy w ciemnym systemie = Systemowy).
  if (themeSegEl) {
    themeSegEl.querySelectorAll("[data-theme-pref]").forEach((/** @type {HTMLElement} */ b) => {
      const on = b.dataset.themePref === pref;
      b.setAttribute("aria-checked", on ? "true" : "false");
      b.tabIndex = on ? 0 : -1;
    });
  }
}
// Szybki przełącznik (Ctrl/⌘+Alt+/) — jak dawniej zapisuje jasny/ciemny na stałe.
function toggleThemeQuick() {
  applyThemePref(rootEl.getAttribute("data-theme") === "dark" ? "light" : "dark");
}

function releaseIntroVideo(/** @type {HTMLVideoElement | null} */ vid) {
  if (!vid) return;
  try {
    vid.pause();
    vid.removeAttribute("src");
    vid.load();
  } catch { /* ignoruj błąd zwalniania */ }
  vid.remove();
}

function recordIntroTimestamp() {
  try { localStorage.setItem(INTRO_LAST_AT_KEY, String(Date.now())); } catch { /* brak miejsca / tryb prywatny */ }
}

function shouldSkipIntro() {
  if (document.documentElement.getAttribute("data-skip-intro") === "1") return true;
  try { if (sessionStorage.getItem(INTRO_PLAYED_KEY)) return true; } catch { /* pamięć zablokowana */ }
  try {
    if (localStorage.getItem(INTRO_PLAYED_KEY) === "true") return true;
    const raw = localStorage.getItem(INTRO_LAST_AT_KEY);
    const at = raw ? Number(raw) : 0;
    const now = Date.now();
    if (at > 0 && Number.isFinite(at) && now - at < INTRO_COOLDOWN_MS && at <= now + 60000) return true;
  } catch { /* pamięć zablokowana */ }
  return false;
}

function initIntroSplash() {
  const splash = document.getElementById("heroSplash");
  const vid = /** @type {HTMLVideoElement | null} */ (document.getElementById("introVideo"));
  if (!splash) return;

  // Przy zejściu w tło odśwież czas ostatniej aktywności, żeby powrót < 12 h pominął intro.
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") recordIntroTimestamp();
  });
  window.addEventListener("pagehide", recordIntroTimestamp);

  if (shouldSkipIntro()) {
    splash.style.display = "none";
    document.body.classList.remove("splashing");
    releaseIntroVideo(vid);
    return;
  }

  document.body.classList.add("splashing");

  // Intro znika dopiero, gdy OBA warunki są spełnione: film się skończył i aplikacja pod spodem
  // jest gotowa (load + czcionki + 2 klatki). Pomiar 2026-10-01: gotowość ≤ 0,05 s po starcie
  // filmu nawet przy CPU ×6 i wolnym 4G — więc film leci szybciej: tempo liczone tak, żeby
  // trwał INTRO_MS (prośba Mateusza: 2 s, nie krócej; dawniej 1,5× ≈ 3,7 s). Gdyby ładowanie
  // trwało dłużej, zostaje ostatnia klatka aż do gotowości.
  const INTRO_MS = 2000;
  const introRate = () => (vid && vid.duration > 0 && Number.isFinite(vid.duration) ? Math.min(4, Math.max(1, (vid.duration * 1000) / INTRO_MS)) : 2.8);
  // Film, który się zaciął (słabe łącze, zapchany procesor, brak kodeka), nie przytrzymuje gotowej aplikacji.
  // Nie czekamy wtedy też na „load”: przeglądarka wstrzymuje go do wczytania filmu. Wystarczą wykonane skrypty.
  const INTRO_LATE_MS = 4000;
  const INTRO_MAX_MS = 15000; // bezpiecznik: nigdy nie wisi na intro
  let videoDone = !vid;
  let appReady = false;
  let maxTimer = 0;

  const hideSplash = () => {
    if (!splash || splash.classList.contains("hide")) return;
    clearTimeout(maxTimer);
    splash.classList.add("hide");
    try { sessionStorage.setItem(INTRO_PLAYED_KEY, "true"); } catch { /* brak miejsca: intro najwyżej zagra jeszcze raz */ }
    recordIntroTimestamp();
    setTimeout(() => {
      splash.style.display = "none";
      document.body.classList.remove("splashing");
      releaseIntroVideo(vid);
    }, 700);
  };
  const maybeHide = () => { if (videoDone && appReady) hideSplash(); };
  const finishVideo = () => { videoDone = true; maybeHide(); };

  const markReady = () => {
    const fonts = document.fonts?.ready || Promise.resolve();
    fonts.catch(() => {}).then(() => requestAnimationFrame(() => requestAnimationFrame(() => { appReady = true; maybeHide(); })));
  };
  if (document.readyState === "complete") markReady();
  else window.addEventListener("load", markReady, { once: true });
  const scriptsRun = new Promise((r) => document.addEventListener("DOMContentLoaded", r, { once: true })); // ten plik jest „defer”, więc to dopiero nastąpi
  setTimeout(() => scriptsRun.then(hideSplash), INTRO_LATE_MS);
  maxTimer = setTimeout(hideSplash, INTRO_MAX_MS);

  if (vid) {
    vid.addEventListener("ended", finishVideo, { once: true });
    try {
      const src = vid.dataset.src || vid.getAttribute("src") || "";
      if (src && !vid.getAttribute("src")) {
        vid.preload = "auto";
        vid.src = src;
      }
      vid.currentTime = 0;
      vid.muted = true;
      vid.defaultPlaybackRate = introRate();
      vid.playbackRate = introRate();
      // długość filmu znana dopiero z metadanych — wtedy tempo dokładnie na INTRO_MS
      vid.addEventListener("loadedmetadata", () => { vid.playbackRate = introRate(); }, { once: true });
      const playPromise = vid.play();
      // autoodtwarzanie zablokowane (np. tryb oszczędzania energii) — bez filmu, ale dalej
      // zakrywamy ładowanie aż do gotowości aplikacji
      if (playPromise && typeof playPromise.catch === "function") playPromise.catch(finishVideo);
    } catch {
      finishVideo();
    }
  }
}

function updateNetworkBadge() {
  if (!networkBadgeEl) return;
  const isOnline = navigator.onLine;
  networkBadgeEl.textContent = isOnline ? t("online") : t("offline");
  networkBadgeEl.classList.toggle("offline", !isOnline);
  const safetyNote = t("networkSafety");
  // cursor-hint zamiast natywnego title; odświeżane przy zmianie języka i online/offline
  networkBadgeEl.setAttribute(
    "data-hint",
    isOnline ? t("networkOnlineTitle", { note: safetyNote }) : t("networkOfflineTitle", { note: safetyNote })
  );
}

// Przeładowanie (Aktualizuj / Odśwież aplikację) przy niezapisanych zmianach: najpierw pytamy.
// Na iPhonie/iPadzie Safari NIE pokazuje „Opuścić stronę?” — praca przepadała bez słowa
// (to samo znalezione i naprawione w Documents Workbench 2026-10-01). Po wyborze przeglądarka
// nie pyta drugi raz (beforeunload w bootstrap.js patrzy na tę flagę).
// Od 2026-11-07 własne okno „Zapisz / Nie zapisuj / Anuluj” (kontrakt UX). „Nie zapisuj” nie
// straszy utratą pracy: zmiany i tak zostają w szkicu (drafts.js) — zapisujemy go TERAZ, przed
// przeładowaniem, i po starcie wracają z karty „Niezapisana praca”.
let reloadConfirmed = false;
async function confirmReloadWithUnsaved(draftsOn = typeof swbDrafts !== "undefined" && !!originalFileBytes) {
  if (!hasUnsavedChanges || reloadConfirmed) return true;
  const choice = await appDialog({
    title: t("reloadUnsavedTitle"),
    message: t(draftsOn ? "reloadUnsavedDraftMsg" : "reloadUnsavedMsg"),
    className: "app-dialog-unsaved",
    actions: [
      { label: t("dlgSave"), value: "save", kind: "primary" },
      { label: t("dlgDontSave"), value: "discard", kind: draftsOn ? "secondary" : "danger" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  // bez FSA zapis to pobranie, a przeładowanie zaraz po nim mogłoby je przerwać: strona czeka na drugie kliknięcie
  if (choice === "save" && (!(await appSaveBeforeLeaving()) || !canFSA)) return false;
  if (choice === null) return false;
  if (choice === "discard" && draftsOn) {
    swbDrafts.saveImmediately();
    // szkicu nie ma (szyfrowanie, brak miejsca): pytamy jeszcze raz, już bez obietnicy, że zmiany zostaną
    if (!(await swbDrafts._flush().catch(() => false))) return confirmReloadWithUnsaved(false);
  }
  reloadConfirmed = true;
  return true;
}

async function hardRefreshApp() {
  if (!(await confirmReloadWithUnsaved())) {
    if (brandRefreshBtn) { brandRefreshBtn.classList.remove("is-busy"); brandRefreshBtn.removeAttribute("aria-busy"); }
    return;
  }
  // Sygnał NATYCHMIAST po kliknięciu. Wcześniej toast leciał dopiero PO czyszczeniu
  // cache i registration.update() — a to na telefonie potrafi trwać sekundę i dłużej,
  // więc klik wyglądał, jakby przycisk go nie złapał.
  toast(t("cacheRefresh"), "info");
  let safe = false; // sieć odpowiada, więc jest skąd wziąć to, co skasujemy
  try {
    if ("serviceWorker" in navigator) {
      const registrations = await navigator.serviceWorker.getRegistrations();
      const online = await swbWithin(Promise.all(registrations.map((registration) => registration.update())), 5000).then(() => true, () => false);
      // Czekająca nowa wersja NIE włącza się sama przy przeładowaniu (stara dalej trzyma
      // stronę) — bez tego po przeładowaniu znów było „Aktualizuj”. Każemy jej przejąć
      // i chwilę czekamy, aż przejmie.
      const waiting = registrations.map((r) => r.waiting).filter((w) => w !== null);
      // Nowa wersja czeka albo się pobiera: nie kasujemy nic. Zaraz po wdrożeniu strona jest już nowa, a worker jeszcze stary,
      // więc pamięć z numerem tej strony to właśnie pamięć czekającej wersji (starą usunie sw.js).
      safe = online && !waiting.length && !registrations.some((r) => r.installing);
      if (waiting.length) {
        const took = new Promise((resolve) => navigator.serviceWorker.addEventListener("controllerchange", resolve, { once: true }));
        waiting.forEach((w) => w.postMessage({ type: "SKIP_WAITING" }));
        await Promise.race([took, new Promise((r) => setTimeout(r, 3000))]);
      }
    }

    if ("caches" in window) {
      const keys = await caches.keys();
      // Tylko pamięć TEJ wersji: nowsza (włączyła ją inna karta) to jedyne, z czego aplikacja wstanie bez sieci. Starsze sprząta sw.js.
      const appKeys = keys.filter((key) => safe && key.startsWith("excel-wb-") && key.endsWith(`-${APP_BUILD_VERSION}`));
      await Promise.all(appKeys.map((key) => caches.delete(key).catch(() => false)));
    }

  } catch {
    // cache/SW nie dały się posprzątać — i tak przeładuj, toast już poszedł wyżej
  }

  window.location.reload();
}

function formatFileSize(bytes) {
  if (bytes >= 1048576) return `${(bytes / 1048576).toFixed(1)} MB`;
  if (bytes >= 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${bytes} B`;
}

// Zamienia surowy błąd czytnika na komunikat, z którym człowiek wie, co zrobić
// (zamiast jednego ogólnego "nie udało się wczytać" na wszystko).
function describeFileLoadError(err, file) {
  const msg = (err && err.message) || String(err || "");
  const lower = msg.toLowerCase();
  const ext = ((file && file.name) || "").toLowerCase().split(".").pop();

  if (file && file.size === 0) return t("fileLoadFailedEmpty");
  if (err && err.swbLoad === "notExcel") return t("fileLoadFailedNotExcel");
  if (err && (err.swbLoad === "damaged" || err.code === "damaged")) return t("fileLoadFailedCorrupt");
  // powody z klocka haseł (office-password.js)
  if (err && err.code === "load") return t("passwordModuleFailed");
  if (err && err.code === "timeout") return t("passwordTimeout");
  if (err && err.code === "unsupported") return t("passwordUnsupported");
  if (err && err.code === "too-large") return t("passwordTooLarge");
  if (lower.includes("password") || lower.includes("encrypt")) return t("fileLoadFailedPassword");
  if (ext === "xls" || lower.includes("cfb") || lower.includes("ole compound")) return t("fileLoadFailedOldFormat");
  return msg ? t("fileLoadFailedDetail", { detail: msg }) : t("fileLoadFailed");
}

/** @param {"notExcel" | "damaged"} kind @param {string} detail */
function fileLoadError(kind, detail) {
  return Object.assign(new Error(detail), { swbLoad: kind });
}

// Banki i systemy firmowe dają pod nazwą .xls tabelę HTML, XML 2003 albo tekst z tabulatorami. Excel takie pliki
// otwiera, więc my też. Pod nazwą .xlsx tekst nie jest arkuszem.
const TEXT_BOOK_EXT = /\.(xls|xlt|xml|html?|mht|txt|prn|slk|dif|dbf)$/i;

// Czyta skoroszyt z bajtów i niczego w aplikacji nie zmienia: gdy plik jest zły, rzuca błąd,
// a to, co było otwarte, zostaje. Czytniki są pobłażliwe (SheetJS czyta każdy tekst jako arkusz),
// więc rodzaj i całość pliku sprawdzamy sami.
/** @param {Uint8Array} bytes @param {string} name @param {boolean} isCsv */
async function readWorkbookFile(bytes, name, isCsv) {
  if (isCsv) return { wb: swbCsvWorkbook(bytes, name), wasmParsed: null };
  const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b;
  const isCfb = bytes[0] === 0xd0 && bytes[1] === 0xcf; // stary .xls albo plik z hasłem
  const isBiff = bytes[0] === 0x09 && bytes[1] <= 0x08; // Excel 2–4: sam BIFF, bez opakowania
  if (!isZip && !isCfb && !isBiff && !TEXT_BOOK_EXT.test(name)) throw fileLoadError("notExcel", name);
  const wasmApi = /** @type {any} */ (globalThis).SWB_XLSX_WASM;
  if (wasmApi && typeof wasmApi.parseXlsxAsync === "function") {
    try {
      const wasmParsed = await wasmApi.parseXlsxAsync(bytes, XLSX, { localDates: true });
      if (wasmParsed && wasmParsed.workbook) return { wb: wasmParsed.workbook, wasmParsed };
    } catch (e) {
      if (wasmApi.isDamagedError(e)) throw fileLoadError("damaged", e.message);
    }
  }
  /** @type {Record<string, any> | null} */
  let zip = null;
  let wb;
  try {
    if (isZip) zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
    // SheetJS dostaje paczkę złożoną na nowo: na uszkodzonym spisie treści ZIP jego własny czytnik potrafi wisieć bez końca
    const data = zip ? await zip.generateAsync({ type: "uint8array" }) : bytes;
    try {
      wb = XLSX.read(data, { cellDates: true, cellStyles: true });
    } catch {
      wb = XLSX.read(data, { cellDates: true });
    }
  } catch (e) {
    throw isZip ? fileLoadError("damaged", e && e.message) : e;
  }
  const names = wb.SheetNames || [];
  if (!names.length) throw fileLoadError("damaged", name);
  // Arkusz bez własnej części (np. dawny arkusz makr „Module”) jest pusty; wskazana, ale nieobecna część = uszkodzony plik.
  const missing = names.filter((n) => !wb.Sheets[n]);
  const paths = missing.length && zip ? await resolveSheetPaths(zip) : {};
  if (missing.some((n) => paths[n])) throw fileLoadError("damaged", name);
  missing.forEach((n) => { wb.Sheets[n] = {}; });
  // SheetJS trzyma błąd jako numer (7 = #DIV/0!), a w całej aplikacji v to kod; inaczej liczyłby się jako 7
  Object.values(wb.Sheets).forEach((ws) => Object.values(ws).forEach((c) => { if (c && c.t === "e" && typeof c.v === "number") c.v = c.w || "#VALUE!"; }));
  return { wb, wasmParsed: null };
}

/** @param {any} file @param {FileSystemFileHandle | null} [fileHandle] @param {Record<string, any>} [opts] */
async function handleFile(file, fileHandle = null, opts = {}) {
  if (!file) return;
  /** @type {AbortSignal | undefined} */
  const signal = opts.signal; // przerwany = człowiek otwiera już coś innego: nic nie podmieniamy i o nic nie pytamy
  if (!(await ensureXlsxLibs(true, signal)) || signal?.aborted) return false; // dogrywa xlsx/jszip przy pierwszym użyciu
  let busy = 0;
  try {
    const sizeHint = file.size > 0 ? ` (${formatFileSize(file.size)})` : "";
    busy = setLoading(true, t("loadingFile") + sizeHint, { mode: "file" });
    /** @type {Uint8Array} */
    let bytes;
    try {
      bytes = new Uint8Array(await swbWithin(file.arrayBuffer(), SWB_OPEN_LIMITS.read, signal));
    } catch (e) {
      if (!signal?.aborted) swbFileNoAnswer(file.name, e);
      return false;
    }
    /** @type {string | null} */
    let password = null;
    if (swbIsEncryptedOffice(bytes)) {
      // Dalej idą jawne bajty, a `file` zostaje zaszyfrowany: z niego robi kopię „Ostatnio otwierane”.
      const sealed = bytes;
      if (typeof opts.password === "string") { // szkic: hasło podano już przy „Przywróć”
        password = opts.password;
        bytes = await swbUnseal(sealed, opts.password);
        if (signal?.aborted) return false;
      } else {
        endLoading(busy); // zasłona wczytywania przykryłaby okno
        const opened = await swbAskPassword(t("passwordAsk", { name: file.name }), (pw) => swbUnseal(sealed, pw), signal);
        if (!opened || signal?.aborted) return false; // Anuluj: nic się nie zmieniło, więc i bez dymka
        busy = setLoading(true, t("loadingFile") + sizeHint, { mode: "file" });
        password = opened.password;
        bytes = opened.value;
      }
    }
    // CSV/TSV ma własny import (csv-import.js); „PK” = to jednak xlsx pod złą nazwą.
    const isCsv = /\.(csv|tsv)$/i.test(file.name) && !(bytes[0] === 0x50 && bytes[1] === 0x4b);
    const { wb, wasmParsed } = await readWorkbookFile(bytes, file.name, isCsv);
    if (signal?.aborted) return false;
    // Od tego miejsca plik jest dobry (wyżej nic z poprzedniego nie wolno ruszyć). Bajty, skoroszyt i zmiany podmieniamy
    // dopiero po ostatnim `await`, razem: aplikacja zepchnięta w tło w połowie zapisałaby pod szkicem pracy dane nowego pliku.
    // arkusz bez <dimension> (SheetJS, część generatorów) nie ma „!ref” — decode_range w wielu miejscach
    // rzucał wyjątek i przełączenie na taki arkusz po cichu nie działało
    (wb.SheetNames || []).forEach((n) => { const ws = wb.Sheets[n]; if (ws && !ws["!ref"]) ws["!ref"] = "A1"; });
    if (!isCsv && !(wasmParsed && wasmParsed.datesLocalized)) { // daty z CSV są już lokalne
      swbLocalizeFileDates(wb); // daty z pliku: czas „ścienny”, nie północ UTC (przed formatowaniem tekstu)
    }
    if (!(wasmParsed && wasmParsed.missingTextFilled)) {
      swbFillMissingCellText(wb); // „dd.mm.yyyy” itp. — SSF nie umiał ich sformatować
    }
    // Odzyskaj mapę indeksów stylów z surowego pliku (font/kolor/rozmiar jak w Excelu).
    const styleIndexMap = wasmParsed && wasmParsed.styleIndexMap instanceof Map
      ? (wasmParsed.styleIndexMap.size ? wasmParsed.styleIndexMap : null)
      : await buildStyleIndexMap(bytes, wb);
    const wasmCfDvMeta = wasmParsed && wasmParsed.cfDvMeta ? wasmParsed.cfDvMeta : null;
    // Wczytaj reguły formatowania warunkowego + dxf (ewaluowane leniwie przy renderze).
    const applyFormatting = await buildConditionalFormatting(bytes, wb, wasmCfDvMeta);
    // Wczytaj reguły Data Validation (listy/słowniki jak w Excelu) — type="list".
    // Konsumowane przez openCellEditor: dropdown + tryb (blokuj/ostrzegaj/podpowiadaj).
    const applyValidations = await buildDataValidations(bytes, wb, wasmCfDvMeta);
    const activeSheet = (wasmParsed && wasmParsed.activeSheet) || await readActiveSheetName(bytes, wb);
    const sheetViews = wasmParsed || await readFrozenRows(bytes, wb);
    if (signal?.aborted) return false;
    // Podmiana: stąd do setDirtyState(false) bez `await`.
    applyFormatting();
    applyValidations();
    // Bezwarunkowe ubicie poprzedniego Workera formuł WASM (pamięć liniowa WASM na Safari/iPadzie nie maleje bez terminate()).
    if (typeof swbFormulaDispose === "function") swbFormulaDispose();
    originalFileBytes = bytes; // do zapisu metodą ZIP-patch (zachowanie pliku)
    if (!opts.reopen) swbFilePassword = password; // operacja na arkuszu wczytuje jawne bajty tego samego pliku
    if (activeCellEditor) activeCellEditor.close(); // wpis zaczęty w poprzednim pliku nie może trafić do nowego
    swbHeldRedraw = null;
    workbook = wb;
    if (isCsv) fileHandle = null; // „Zapisz” nie może wpisać skoroszytu xlsx do pliku .csv
    pendingEdits = {}; // świeży plik → brak naniesionych edycji
    pendingLayout = {}; // (po operacji na arkuszu układ jest już w pliku — też od zera)
    if (typeof swbNotesOnly !== "undefined") swbNotesOnly = false; // filtr notatek nie przechodzi na inny plik
    if (!opts.reopen && typeof swbChangedReset === "function") swbChangedReset(); // nowy plik: „zmienione od otwarcia” od zera
    if (!opts.reopen) swbViews.clear();
    bumpSheetDataStamp(); // nowy skoroszyt -> cache'e liczone na starych danych do kosza
    currentVolatileDateSheets = wasmParsed && wasmParsed.volatileDateSheets instanceof Set ? wasmParsed.volatileDateSheets : null;
    currentStyleIndexMap = styleIndexMap;
    currentWorkbookActiveSheet = activeSheet;
    currentFrozenRowsBySheet = sheetViews.frozenRows || new Map();
    currentFrozenColsBySheet = sheetViews.frozenCols || new Map();
    currentSheetViewBySheet = sheetViews.sheetViews || new Map();
    excelStartViewDone.clear();
    if (autoHeaderRowEl) autoHeaderRowEl.checked = autoHeaderPreferred(); // nowy plik = preferencja
    releaseSharedZipTextCache(); // rozpakowany XML nie jest już potrzebny
    sheetSelect.replaceChildren();
    wb.SheetNames.forEach((/** @type {string} */ s) => {
      const opt = document.createElement("option");
      opt.value = s;
      opt.textContent = s;
      sheetSelect.appendChild(opt);
    });
    buildSheetTabs();
    // panel-nakładka (iPad pionowo, 769–1023 px) otwarty od startu zasłaniał pół tabeli po wczytaniu
    // pliku bez stuknięcia obok (np. otwarcie z systemu) — testerzy AI 2026-12-11
    if (!opts.reopen && typeof sidebarIsDrawer === "function" && sidebarIsDrawer() && isSidebarOpen()) setSidebarOpen(false);
    currentWorkbookStats = collectWorkbookStats(workbook, file.name);
    if (typeof swbFormulaPrewarm === "function") swbFormulaPrewarm(); // indeks formuł w tle — pierwsza edycja bez czekania
    if (typeof swbFormulaRecalcUncached === "function") swbFormulaRecalcUncached(); // formuły bez wyniku w pliku — jak Excel przy otwarciu
    currentSheetStats = null;
    currentKpiEntries = [];
    currentKpiAnchorRow = 1;
    currentColumnProfiles = [];
    currentSections = [];
    currentRepeatingBlocks = [];
    if (typeof smartInvalidateModel === "function") {
      smartInvalidateModel();
      resetSmartFilterState();
    }
    // nowy plik = bez filtrów i szukania z poprzedniego (dawniej „Nowak” z jednego pliku filtrował
    // następny — widać było część wierszy, a przycisk „＋ Nowy wiersz” był wyłączony bez powodu)
    resetFilterInputs();
    currentDisplayModel = null;
    tableViewMode = "wide";
    multiSortState = [];
    sortState = { col: "", dir: "asc" };
    currentFileName = file.name;
    if (!opts.reopen) {
      swbFileId += 1; sheetOwnRowHeights.clear(); currentFileIsNew = !!opts.isNew;
    }
    if (typeof swbAnon !== "undefined") swbAnon.fileChanged(!!opts.reopen);
    syncDocumentTitle();
    currentFileHandle = fileHandle; // uchwyt FSA (z showOpenFilePicker) lub null dla <input>/drop
    swbPendingFileHandle = !fileHandle && opts && opts.keepHandle ? opts.keepHandle : null;
    swbPendingFileStamp = !fileHandle && opts && opts.keepStamp ? opts.keepStamp : null;
    currentStartCol = 0;
    currentMerges = [];
    currentHeaderStyles = [];
    currentSheetColWidths = [];
    currentSheetRowHeights = {};
    fileNameTextEl.textContent = file.name;
    fileNameEl.classList.remove("hidden");
    if (typeof appFrame !== "undefined") appFrame.syncFile();
    dropZone.classList.add("has-file");
    if (!opts.reopen) swbStructureDirty = swbSavedOver = false;
    setDirtyState(false);
    setStatus(t("statusFileLoaded"));
    scheduleViewRefresh({ analyses: true });
    populateSortColumnSelect();
    populateEditColumnSelect();
    renderSortPresets();
    if (!opts.reopen) { // ponowne wczytanie po operacji na arkuszu (sheet-ops-ui.js) — bez „Wczytano plik”
      if (opts.stale) toast(opts.stale, "warning", { action: t("openFileBtn"), onAction: swbPickFile }); // kopia zamiast pliku (recent-files.js)
      else toast(t("fileLoaded"), "success");
      log(`Wczytano plik: ${file.name}`, "success");
    }
    return true;
  } catch (err) {
    if (signal?.aborted) return false; // otwiera się już inny plik: błąd porzuconego tylko by mylił
    toast(describeFileLoadError(err, file), "error", { details: err?.message });
    log(`Blad przy wczytywaniu pliku "${file.name}": ${(err && err.message) || err}`, "error");
    return false;
  } finally {
    endLoading(busy);
  }
}

// Arkusz, na którym plik zapisano w Excelu (<workbookView activeTab>), jak Excel przy
// otwarciu; ukryty albo brak informacji → pierwszy widoczny. SheetJS tego nie podaje.
let currentWorkbookActiveSheet = "";
async function readActiveSheetName(bytes, wb) {
  const names = (wb && wb.SheetNames) || [];
  const meta = (wb && wb.Workbook && wb.Workbook.Sheets) || [];
  const visible = (i) => !meta[i] || !meta[i].Hidden;
  let idx = -1;
  try {
    const zip = await getSharedWorkbookZip(bytes);
    const xml = zip ? await readSharedZipText(zip, "xl/workbook.xml") : "";
    const m = xml && xml.match(/<(?:[\w-]+:)?workbookView\b[^>]*\bactiveTab="(\d+)"/);
    if (m) idx = Number(m[1]);
  } catch { idx = -1; }
  if (idx >= 0 && names[idx] && visible(idx)) return names[idx];
  return names.find((_, i) => visible(i)) || names[0] || "";
}

// Po wybraniu pliku od razu otwórz arkusz (jak Excel) — bez kroku „wybierz arkusz
// i kliknij Wczytaj”. Arkusz, wiersz nagłówka, limit itd. dalej zmienia się w panelu
// „Plik i arkusz” albo w nagłówku (przełącznik arkuszy).
function openDefaultSheet() {
  if (!workbook || !workbook.SheetNames.length) return;
  const name = currentWorkbookActiveSheet && workbook.Sheets[currentWorkbookActiveSheet] ? currentWorkbookActiveSheet : workbook.SheetNames[0];
  sheetSelect.value = name;
  loadBtn.click();
}

// Przykładowy arkusz procesowy/SLA składany lokalnie w pamięci — wprost jako części
// OOXML w paczce JSZip. SheetJS CE przy zapisie gubi style, listy rozwijane, formatowanie
// warunkowe, zablokowane okienka i formuły z wartością, a przykład ma pokazywać WSZYSTKO,
// co apka czyta z prawdziwego Excela (2026-10-29: przykład dogoniony do funkcji apki).
// Pokazuje: powtarzalne bloki (od/do/Długość ×4) → Wide-to-Long, analizę czasu,
// agregacje, filtry dat, KPI nad nagłówkiem (formuły), Długość jako formułę „do − od”,
// prawdziwe daty z formatem dd.mm.rrrr, notatki komórek, listę rozwijaną w „Status”,
// formatowanie warunkowe (kolor statusu, długie cykle, skala kolorów), zablokowane
// okienka (wiersz nagłówka + Nr./Zakres), autofiltr i drugi arkusz „Podsumowanie”
// z formułami odwołującymi się do pierwszego (LICZ.WARUNKI, SUMA.JEŻELI, DZIŚ…).
// 120 wierszy (?sample=N zmienia) — generacja jest natychmiastowa, nic nie jest wysyłane.
async function buildSampleWorkbookArrayBuffer() {
  // Przykładowy plik celowo naśladuje układ prawdziwych arkuszy obiegowych:
  //   • wiersz tytułu + wiersz KPI (żeby autodetekcja nagłówka miała co pomijać),
  //   • wiersz grupujący ze scalonymi etykietami „1 Cykl", „2 Cykl"… nad blokami,
  //   • powtarzalny blok 4 kolumn: Imię i Nazwisko / od / do / Długość.
  // Dzięki temu na przykładzie widać wykrywanie bloków, Wide-to-Long, analizę czasu
  // trwania i tryby auto (w toku / zakończone / bez startu / ostatni cykl).
  const people = [
    "Anna Kowalska", "Jan Nowak", "Piotr Wiśniewski", "Maria Wójcik", "Tomasz Lewandowski",
    "Katarzyna Zielińska", "Michał Szymański", "Agnieszka Dąbrowska",
  ];
  // Rozmiar próbki można podbić adresem: ?sample=600 (1–5000 wierszy). Po to, żeby
  // dało się odtworzyć zachowanie CIĘŻKIEGO arkusza na dowolnym urządzeniu —
  // w symulatorze iOS czy na cudzym telefonie nie ma jak wgrać własnego pliku,
  // a to właśnie na dużych arkuszach widać różnice w płynności.
  const sampleRowsParam = (() => {
    try {
      const raw = new URLSearchParams(location.search).get("sample");
      const n = parseInt(raw || "", 10);
      return Number.isFinite(n) ? Math.max(1, Math.min(5000, n)) : 0;
    } catch (_) {
      return 0;
    }
  })();
  // Ogólny temat „zadania” (2026-11-13, prośba Mateusza: mniej skojarzeń z terenami) — układ ten sam.
  const SHEET = "Obieg zadań";
  const SUMMARY = "Podsumowanie";
  const NOTE_AUTHOR = "Koordynator";
  const CYCLES = 4;
  const BLOCK = ["Imię i Nazwisko", "od", "do", "Długość"];
  const today = new Date();
  const addDays = (date, n) => new Date(date.getFullYear(), date.getMonth(), date.getDate() + n);
  const daysBetween = (a, b) => Math.round((b - a) / 86400000);
  // Data → numer seryjny Excela z dnia kalendarzowego (bez godziny i strefy).
  const serial = (d) => Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
  const colName = (c) => XLSX.utils.encode_col(c);

  // Nagłówek: prefiks (Nr./Zakres/Status) + CYCLES × blok. Powtórzenia dostają sufiks
  // cyfrowy (od2, do2…), bo tak wyglądają realne pliki i tak je rozpoznaje parser nagłówków.
  // „Zadanie” — przykład ma być ogólny (2026-09-28 „Zakres” zamiast „Teren”, 2026-11-13 „Zadanie”).
  const prefixHeaders = ["Nr.", "Zadanie", "Status"];
  const headerRow = prefixHeaders.slice();
  for (let c = 0; c < CYCLES; c++) {
    BLOCK.forEach((name) => headerRow.push(c === 0 ? name : `${name}${c + 1}`));
  }
  const blockCol = (c, k) => prefixHeaders.length + c * BLOCK.length + k; // k: 0 osoba, 1 od, 2 do, 3 długość
  const lastCol = headerRow.length - 1;

  // Scenariusze stanów — każdy wiersz ma być czytelnym przykładem czegoś innego.
  //   closed: ile cykli domkniętych, open: czy ostatni wisi otwarty,
  //   orphan: „do" bez „od" (dziura w danych), openAgeDays: jak dawno zaczęty.
  const plan = [
    { closed: 3, open: true, openAgeDays: 96 },
    { closed: 2, open: false },
    { closed: 1, open: true, openAgeDays: 12 },
    { closed: 4, open: false },
    { closed: 0, open: false },                  // nic nie zaczęte
    { closed: 2, open: true, openAgeDays: 47 },
    { closed: 1, open: false, orphan: true },    // koniec bez początku
    { closed: 3, open: false },
    { closed: 0, open: true, openAgeDays: 201 }, // wisi najdłużej
    { closed: 2, open: false },
    { closed: 1, open: true, openAgeDays: 33 },
    { closed: 4, open: false },
    { closed: 2, open: true, openAgeDays: 7 },
    { closed: 3, open: false, orphan: true },
    { closed: 1, open: false },
    { closed: 2, open: true, openAgeDays: 128 },
    { closed: 0, open: false },
    { closed: 3, open: true, openAgeDays: 21 },
  ];

  // Wzorce scenariuszy powtarzamy w kółko, żeby zachować proporcje stanów (w toku /
  // zakończone / bez startu / nie zaczęte) niezależnie od rozmiaru. Domyślnie 120 wierszy
  // (decyzja Mateusza 2026-09-24): przy samych 18 nie było czego przewijać, filtrować
  // ani sprawdzić, jak apka zachowuje się na normalnym arkuszu. ?sample=N nadpisuje.
  const SAMPLE_DEFAULT_ROWS = 120;
  const planRows = Array.from({ length: sampleRowsParam || SAMPLE_DEFAULT_ROWS }, (_, i) => plan[i % plan.length]);

  // Komórka: { s: tekst } | { n: liczba } | { f: formuła, n|s: zapisana wartość } + st (styl).
  // Indeksy stylów (st) odpowiadają <cellXfs> w STYLES niżej.
  const ST = { title: 1, kpiLabel: 2, kpiValue: 3, header: 4, cycle: 5, date: 6, int: 7, bold: 8, pct: 9, dec: 10, totInt: 11, totDec: 12, totPct: 13, dateBold: 14, totLabel: 15, search: 16 };
  const HEADER_ROW = 5;           // wiersz nagłówka (Excel, od 1)
  const FIRST = HEADER_ROW + 1;   // pierwszy wiersz danych
  const LAST = FIRST + planRows.length - 1;
  const notes = {};               // A1 → { text, author } (cell-notes.js / xlsx-patch.js)
  const note = (ref, text) => { notes[ref] = { text, author: NOTE_AUTHOR }; };

  const dataRows = [];
  let closedTotal = 0, openTotal = 0, untouchedTotal = 0;
  const perPerson = new Map(people.map((p) => [p, { all: 0, closed: 0, days: 0 }]));
  const personSum = (/** @type {string} */ p) => /** @type {{ all: number, closed: number, days: number }} */ (perPerson.get(p)); // osoby pochodzą z `people`
  let firstOrphanRow = 0, longestOpen = { row: 0, days: -1 };

  planRows.forEach((spec, i) => {
    const r = FIRST + i;
    const zadanie = `Zadanie ${String.fromCharCode(65 + (i % 4))}-${String(i + 1).padStart(2, "0")}`;
    const cells = /** @type {any[]} */ ([{ n: i + 1 }, { s: zadanie }, null]);
    const closedCount = Math.min(spec.closed, spec.open ? CYCLES - 1 : CYCLES);
    // Cykle zamknięte układamy chronologicznie wstecz od dziś, żeby „ostatni cykl"
    // faktycznie był tym najświeższym.
    let cursor = addDays(today, -(220 + (i * 3)));

    for (let c = 0; c < CYCLES; c++) {
      const isClosed = c < closedCount;
      const isOpen = spec.open && c === closedCount;
      const isOrphan = spec.orphan && c === closedCount + (spec.open ? 1 : 0);
      const person = people[(i + c) % people.length];
      const od = colName(blockCol(c, 1)) + r;
      const doo = colName(blockCol(c, 2)) + r;
      // Długość jak w prawdziwych arkuszach: formuła przeciągnięta przez wszystkie wiersze,
      // pusta, dopóki cykl nie ma obu dat. Wartość zapisana obok formuły (jak robi Excel).
      const lenF = `IF(AND(${od}<>"",${doo}<>""),${doo}-${od},"")`;

      if (isClosed) {
        const from = cursor;
        const to = addDays(from, 9 + ((i + c) % 6) * 7);
        cursor = addDays(to, 3 + ((i + c) % 4));
        const days = daysBetween(from, to);
        cells.push({ s: person }, { n: serial(from), st: ST.date }, { n: serial(to), st: ST.date }, { f: lenF, n: days, st: ST.int });
        closedTotal += 1;
        const pp = personSum(person);
        pp.all += 1; pp.closed += 1; pp.days += days;
      } else if (isOpen) {
        const from = addDays(today, -(spec.openAgeDays || 30));
        cells.push({ s: person }, { n: serial(from), st: ST.date }, null, { f: lenF, s: "", st: ST.int });
        openTotal += 1;
        personSum(person).all += 1;
        if ((spec.openAgeDays || 30) > longestOpen.days) longestOpen = { row: r, col: blockCol(c, 1), days: spec.openAgeDays || 30 };
      } else if (isOrphan) {
        // Celowa dziura w danych: jest data zakończenia, nie ma rozpoczęcia.
        cells.push({ s: person }, null, { n: serial(addDays(today, -(15 + i))), st: ST.date }, { f: lenF, s: "", st: ST.int });
        personSum(person).all += 1;
        if (!firstOrphanRow) firstOrphanRow = r;
      } else {
        cells.push(null, null, null, { f: lenF, s: "", st: ST.int });
      }
    }

    const status = spec.open ? "W trakcie" : (closedCount ? "Zamknięte" : "Nie zaczęte");
    if (!closedCount && !spec.open) untouchedTotal += 1;
    cells[2] = { s: status };
    dataRows.push(cells);
  });

  // Notatki (Excel: Recenzja → Notatki) — trójkącik w rogu komórki, dymek, @notatka w szukaniu.
  const lenRange = (c) => `${colName(blockCol(c, 3))}${FIRST}:${colName(blockCol(c, 3))}${LAST}`;
  note(`${colName(blockCol(0, 3))}${HEADER_ROW}`, "Liczone formułą: „do” minus „od” (w dniach). Puste, dopóki cykl nie ma obu dat.");
  note(`C${HEADER_ROW}`, "Wybór z listy: Zamknięte / W trakcie / Nie zaczęte. Kolory nadają reguły: zobaczysz je i zmienisz w „Narzędzia główne” → „Reguły kolorów”.");
  if (longestOpen.row) note(`${colName(longestOpen.col)}${longestOpen.row}`, `Rozpoczęte ${longestOpen.days} dni temu i dalej w toku — przypomnieć.`);
  if (firstOrphanRow) note(`C${firstOrphanRow}`, "Jest data zakończenia, brakuje daty rozpoczęcia — uzupełnić.");

  const kpiRow = [
    { s: "Zadań łącznie", st: ST.kpiLabel }, { f: `COUNTA(A${FIRST}:A${LAST})`, n: dataRows.length, st: ST.kpiValue }, null,
    { s: "Cykli zamkniętych", st: ST.kpiLabel }, { f: `COUNT(${[0, 1, 2, 3].map(lenRange).join(",")})`, n: closedTotal, st: ST.kpiValue }, null,
    { s: "Cykli w toku", st: ST.kpiLabel }, { f: `COUNTIF(C${FIRST}:C${LAST},"W trakcie")`, n: openTotal, st: ST.kpiValue }, null,
    { s: "Nie zaczętych", st: ST.kpiLabel }, { f: `COUNTIF(C${FIRST}:C${LAST},"Nie zaczęte")`, n: untouchedTotal, st: ST.kpiValue }, null,
    { s: "Stan na", st: ST.kpiLabel }, { f: "TODAY()", n: serial(today), st: ST.dateBold },
  ];
  // Wiersz z etykietami cykli — scalony nad każdym blokiem (jak w prawdziwych arkuszach).
  const cycleRow = prefixHeaders.map(() => /** @type {{ s?: string, st: number } | null} */ (null));
  for (let c = 0; c < CYCLES; c++) cycleRow.push({ s: `${c + 1} Cykl`, st: ST.cycle }, { st: ST.cycle }, { st: ST.cycle }, { st: ST.cycle });
  const mainRows = [
    [{ s: "Raport: Obieg zadań 2026", st: ST.title }],
    kpiRow,
    [],
    cycleRow,
    headerRow.map((h) => ({ s: h, st: ST.header })),
    ...dataRows,
  ];

  // Arkusz „Podsumowanie”: formuły z odwołaniami do pierwszego arkusza (jak w zestawieniach).
  const ref = (c) => `'${SHEET}'!$${colName(c)}$${FIRST}:$${colName(c)}$${LAST}`;
  const sumOver = (fn) => [0, 1, 2, 3].map(fn).join("+");
  const TOTAL = 2 + people.length; // wiersz „Razem”
  const summaryRows = /** @type {any[]} */ ([
    ["Osoba", "Cykle (wszystkie)", "Zamknięte", "Dni łącznie", "Śr. długość (dni)", "Udział w zamkniętych"].map((s) => ({ s, st: ST.header })),
    ...people.map((p, k) => {
      const r = k + 2;
      const v = personSum(p);
      return [
        { s: p },
        { f: sumOver((c) => `COUNTIF(${ref(blockCol(c, 0))},A${r})`), n: v.all, st: ST.int },
        { f: sumOver((c) => `COUNTIFS(${ref(blockCol(c, 0))},A${r},${ref(blockCol(c, 3))},">0")`), n: v.closed, st: ST.int },
        { f: sumOver((c) => `SUMIF(${ref(blockCol(c, 0))},A${r},${ref(blockCol(c, 3))})`), n: v.days, st: ST.int },
        v.closed ? { f: `IFERROR(D${r}/C${r},"")`, n: v.days / v.closed, st: ST.dec } : { f: `IFERROR(D${r}/C${r},"")`, s: "", st: ST.dec },
        { f: `IFERROR(C${r}/C$${TOTAL},0)`, n: closedTotal ? v.closed / closedTotal : 0, st: ST.pct },
      ];
    }),
  ]);
  const tot = people.reduce((a, p) => { const v = personSum(p); a.all += v.all; a.closed += v.closed; a.days += v.days; return a; }, { all: 0, closed: 0, days: 0 });
  summaryRows.push([
    { s: "Razem", st: ST.totLabel },
    { f: `SUM(B2:B${TOTAL - 1})`, n: tot.all, st: ST.totInt },
    { f: `SUM(C2:C${TOTAL - 1})`, n: tot.closed, st: ST.totInt },
    { f: `SUM(D2:D${TOTAL - 1})`, n: tot.days, st: ST.totInt },
    tot.closed ? { f: `IFERROR(D${TOTAL}/C${TOTAL},"")`, n: tot.days / tot.closed, st: ST.totDec } : { f: `IFERROR(D${TOTAL}/C${TOTAL},"")`, s: "", st: ST.totDec },
    { f: `SUM(F2:F${TOTAL - 1})`, n: tot.closed ? 1 : 0, st: ST.totPct },
  ]);
  summaryRows.push([]);
  summaryRows.push([{ s: "Stan na", st: ST.bold }, { f: "TODAY()", n: serial(today), st: ST.dateBold }]);
  summaryRows.push([{ s: "Zadań w toku", st: ST.bold }, { f: `COUNTIF('${SHEET}'!$C$${FIRST}:$C$${LAST},"W trakcie")`, n: openTotal, st: ST.int }]);
  const summaryNotes = {
    F1: { text: "Ile zamkniętych cykli z całego obiegu przypada na tę osobę.", author: NOTE_AUTHOR },
    C1: { text: "Te liczby pokazuje wykres obok. Karta „Wstaw” → „Wykres” otwiera panel „Wykresy”, gdzie ołówek zmienia zakres danych, rodzaj i tytuł, a Raport potrafi dołączyć wykres do PDF.", author: NOTE_AUTHOR },
  };

  // Arkusz „Zespół” (2026-11-13): to, co aplikacja liczy jak Excel 365 — tabela Excela z kolumnami
  // obliczeniowymi (TEKST po polsku, DZIŚ, LICZ.JEŻELI do „Obiegu zadań”), komórka „Szukaj” z
  // formatowaniem warunkowym z formułą i dwie listy rozlewane (SORTUJ(UNIKATOWE), FILTRUJ).
  // Wartości zapisane obok formuł liczymy tu, jak zrobiłby Excel (i tak przelicza przy otwarciu).
  const TEAM = "Zespół";
  const TEAM_TABLE = "Zespol";
  const team = /** @type {any[][]} */ ([
    ...people.map((p, k) => [p, ["Sprzedaż", "Logistyka", "Sprzedaż", "Biuro", "Logistyka", "Biuro", "Sprzedaż", "Serwis"][k], 30 + k * 97]),
    ["Ewa Krawczyk", "Serwis", 12], ["Paweł Mazur", "Biuro", 5], // nowi — jeszcze bez przydziałów (lista FILTRUJ)
  ]);
  const PL_DAYS = ["niedziela", "poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota"];
  const T_HDR = 4, T_FIRST = 5, T_LAST = T_FIRST + team.length - 1;
  const teamCols = ["Osoba", "Dział", "Od kiedy", "Dzień tygodnia", "Staż (dni)", "Przydziały"];
  const thisRow = (col) => `${TEAM_TABLE}[[#This Row],[${col}]]`;
  const calc = {
    day: `TEXT(${thisRow("Od kiedy")},"dddd")`,
    stay: `TODAY()-${thisRow("Od kiedy")}`,
    tasks: [0, 1, 2, 3].map((c) => `COUNTIF(${ref(blockCol(c, 0))},${thisRow("Osoba")})`).join("+"),
  };
  const teamRows = /** @type {any[]} */ ([
    [{ s: "Zespół", st: ST.title }],
    [{ s: "Szukaj osoby:", st: ST.kpiLabel }, { st: ST.search }, null, { s: "Jej przydziałów:", st: ST.kpiLabel },
      { f: `IF($B$2="","",IFERROR(INDEX(${TEAM_TABLE}[Przydziały],MATCH($B$2,${TEAM_TABLE}[Osoba],0)),"brak w zespole"))`, s: "", st: ST.kpiValue }],
    [],
    [...teamCols.map((s) => ({ s })), null, { s: "Działy", st: ST.bold }, null, { s: "Bez przydziałów", st: ST.bold }],
    ...team.map(([p, dept, ago]) => {
      const joined = addDays(today, -ago);
      return [{ s: p }, { s: dept }, { n: serial(joined), st: ST.date },
        { f: calc.day, s: PL_DAYS[joined.getDay()] }, { f: calc.stay, n: serial(today) - serial(joined), st: ST.int },
        { f: calc.tasks, n: (perPerson.get(p) || { all: 0 }).all, st: ST.int }];
    }),
  ]);
  // listy rozlewane: kotwica z formułą tablicową + wartości w kolejnych wierszach (jak zapis Excela 365)
  const depts = [...new Set(team.map((x) => x[1]))].sort((a, b) => a.localeCompare(b, "pl"));
  const idle = team.filter(([p]) => !(perPerson.get(p) || { all: 0 }).all).map(([p]) => p);
  const idleList = idle.length ? idle : ["—"];
  const spill = (col, f, list) => list.forEach((v, k) => {
    const row = teamRows[T_HDR + k] || (teamRows[T_HDR + k] = []);
    while (row.length < col) row.push(null);
    row[col] = k === 0 ? { f, s: v, arr: `${colName(col)}${T_FIRST}:${colName(col)}${T_FIRST + list.length - 1}` } : { s: v };
  });
  spill(7, `_xlfn.SORT(_xlfn.UNIQUE(${TEAM_TABLE}[Dział]))`, depts);
  spill(9, `_xlfn.FILTER(${TEAM_TABLE}[Osoba],${TEAM_TABLE}[Przydziały]=0,"—")`, idleList);
  const teamNotes = {
    B2: { text: "Wpisz imię i nazwisko, np. Maria Wójcik — wiersz tej osoby w tabeli się podświetli (formatowanie warunkowe z formułą), a obok pojawi się liczba jej przydziałów.", author: NOTE_AUTHOR },
    D4: { text: "Kolumna obliczeniowa: TEKST(data;\"dddd\") — dzień tygodnia po polsku. Nowy wiersz tabeli dostaje tę formułę sam.", author: NOTE_AUTHOR },
    F4: { text: "Kolumna obliczeniowa: ile razy osoba występuje w arkuszu „Obieg zadań”. Zmień tam osobę, a liczba się przeliczy.", author: NOTE_AUTHOR },
    H4: { text: "Lista rozlewana: SORTUJ(UNIKATOWE(Zespol[Dział])). Dopisz osobę z nowym działem — lista sama się wydłuży.", author: NOTE_AUTHOR },
    J4: { text: "Lista rozlewana: FILTRUJ — osoby bez żadnego przydziału. Wpisz którąś do „Obiegu zadań”, a zniknie z listy.", author: NOTE_AUTHOR },
  };

  // ── Zapis komórek do XML (shared strings jak w Excelu) ──
  const strings = [];
  const stringIndex = new Map();
  const sst = (s) => {
    if (!stringIndex.has(s)) { stringIndex.set(s, strings.length); strings.push(s); }
    return stringIndex.get(s);
  };
  const cellXml = (r, c, cell) => {
    if (!cell) return "";
    const a = `r="${colName(c)}${r}"${cell.st ? ` s="${cell.st}"` : ""}`;
    if (cell.f != null) {
      // formuła rozlewana: <c cm="1"><f t="array" ref="H5:H8"> — cm = wpis XLDAPR w xl/metadata.xml
      const fx = cell.arr ? `<f t="array" ref="${cell.arr}">${escapeXmlText(cell.f)}</f>` : `<f>${escapeXmlText(cell.f)}</f>`;
      const cm = cell.arr ? ' cm="1"' : "";
      return cell.n != null ? `<c ${a}${cm}>${fx}<v>${cell.n}</v></c>` : `<c ${a} t="str"${cm}>${fx}<v>${escapeXmlText(cell.s || "")}</v></c>`;
    }
    if (cell.n != null) return `<c ${a}><v>${cell.n}</v></c>`;
    if (cell.s != null) return `<c ${a} t="s"><v>${sst(cell.s)}</v></c>`;
    return `<c ${a}/>`;
  };
  const sheetDataXml = (rows) => `<sheetData>${rows.map((cells, i) => {
    const body = cells.map((cell, c) => cellXml(i + 1, c, cell)).join("");
    return body ? `<row r="${i + 1}">${body}</row>` : "";
  }).join("")}</sheetData>`;
  const colsXml = (widths) => `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>`;

  // Formatowanie warunkowe: kolor statusu (dxf 0–2), długi cykl > 35 dni (dxf 3).
  const statusRange = `C${FIRST}:C${LAST}`;
  const cfStatus = [["Zamknięte", 0], ["W trakcie", 1], ["Nie zaczęte", 2]].map(([v, dxf], k) =>
    `<cfRule type="cellIs" dxfId="${dxf}" priority="${k + 1}" operator="equal"><formula>"${v}"</formula></cfRule>`).join("");
  const longSqref = [0, 1, 2, 3].map(lenRange).join(" ");
  const mainXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${SPREADSHEETML_NS}" xmlns:r="${OOXML_REL_NS}"><sheetPr><tabColor rgb="FF2F6F5C"/></sheetPr><dimension ref="A1:${colName(lastCol)}${LAST}"/>`
    + `<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="2" ySplit="${HEADER_ROW}" topLeftCell="C${FIRST}" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="C${FIRST}" sqref="C${FIRST}"/></sheetView></sheetViews>`
    + `<sheetFormatPr defaultRowHeight="15"/>${colsXml([6, 13, 12, ...Array.from({ length: CYCLES }, () => [20, 11, 11, 9]).flat()])}`
    + sheetDataXml(mainRows)
    + `<autoFilter ref="A${HEADER_ROW}:${colName(lastCol)}${LAST}"/>`
    + `<mergeCells count="${CYCLES}">${Array.from({ length: CYCLES }, (_, c) => `<mergeCell ref="${colName(blockCol(c, 0))}4:${colName(blockCol(c, 3))}4"/>`).join("")}</mergeCells>`
    + `<conditionalFormatting sqref="${statusRange}">${cfStatus}</conditionalFormatting>`
    + `<conditionalFormatting sqref="${longSqref}"><cfRule type="cellIs" dxfId="3" priority="4" operator="greaterThan"><formula>35</formula></cfRule></conditionalFormatting>`
    + `<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${statusRange}"><formula1>"Zamknięte,W trakcie,Nie zaczęte"</formula1></dataValidation></dataValidations>`
    + `<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/><legacyDrawing r:id="rId2"/></worksheet>`;
  const summaryXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${SPREADSHEETML_NS}" xmlns:r="${OOXML_REL_NS}"><dimension ref="A1:F${summaryRows.length}"/>`
    + `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>`
    + `<sheetFormatPr defaultRowHeight="15"/>${colsXml([22, 16, 12, 12, 16, 20])}`
    + sheetDataXml(summaryRows)
    + `<conditionalFormatting sqref="E2:E${TOTAL - 1}"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FF63BE7B"/><color rgb="FFFFEB84"/><color rgb="FFF8696B"/></colorScale></cfRule></conditionalFormatting>`
    + `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><legacyDrawing r:id="rId2"/></worksheet>`;

  const teamXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${SPREADSHEETML_NS}" xmlns:r="${OOXML_REL_NS}"><sheetPr><tabColor rgb="FF1F3B63"/></sheetPr><dimension ref="A1:J${Math.max(T_LAST, T_HDR + idleList.length)}"/>`
    + `<sheetViews><sheetView workbookViewId="0"><selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>`
    + `<sheetFormatPr defaultRowHeight="15"/>${colsXml([22, 13, 12, 16, 11, 12, 3, 14, 3, 20])}`
    + sheetDataXml(teamRows)
    + `<conditionalFormatting sqref="A${T_FIRST}:F${T_LAST}"><cfRule type="expression" dxfId="4" priority="1"><formula>AND($B$2&lt;&gt;"",$A${T_FIRST}=$B$2)</formula></cfRule></conditionalFormatting>`
    + `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><legacyDrawing r:id="rId2"/>`
    + `<tableParts count="1"><tablePart r:id="rId3"/></tableParts></worksheet>`;
  const calcCol = (name) => ({ "Dzień tygodnia": calc.day, "Staż (dni)": calc.stay, Przydziały: calc.tasks })[name];
  const TABLE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="${SPREADSHEETML_NS}" id="1" name="${TEAM_TABLE}" displayName="${TEAM_TABLE}" ref="A${T_HDR}:F${T_LAST}" totalsRowShown="0"><autoFilter ref="A${T_HDR}:F${T_LAST}"/>`
    + `<tableColumns count="${teamCols.length}">${teamCols.map((n, i) => (calcCol(n)
      ? `<tableColumn id="${i + 1}" name="${escapeXmlText(n)}"><calculatedColumnFormula>${escapeXmlText(calcCol(n))}</calculatedColumnFormula></tableColumn>`
      : `<tableColumn id="${i + 1}" name="${escapeXmlText(n)}"/>`)).join("")}</tableColumns>`
    + `<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
  const METADATA = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="${SPREADSHEETML_NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>`
    + `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;

  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${SPREADSHEETML_NS}">`
    + `<numFmts count="3"><numFmt numFmtId="164" formatCode="dd\\.mm\\.yyyy"/><numFmt numFmtId="165" formatCode="0.0%"/><numFmt numFmtId="166" formatCode="0.0"/></numFmts>`
    + `<fonts count="6"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>`
    + `<font><b/><sz val="14"/><color rgb="FF1F3B63"/><name val="Calibri"/><family val="2"/></font><font><sz val="11"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/></font>`
    + `<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><color rgb="FF2F6F5C"/><name val="Calibri"/><family val="2"/></font></fonts>`
    + `<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>`
    + `<fill><patternFill patternType="solid"><fgColor rgb="FF2F6F5C"/><bgColor indexed="64"/></patternFill></fill>`
    + `<fill><patternFill patternType="solid"><fgColor rgb="FFE7F1EC"/><bgColor indexed="64"/></patternFill></fill>`
    + `<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>`
    + `<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills>`
    + `<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top style="thin"><color rgb="FFBFBFBF"/></top><bottom/><diagonal/></border>`
    + `<border><left style="thin"><color rgb="FFBF9000"/></left><right style="thin"><color rgb="FFBF9000"/></right><top style="thin"><color rgb="FFBF9000"/></top><bottom style="thin"><color rgb="FFBF9000"/></bottom><diagonal/></border></borders>`
    + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
    + `<cellXfs count="17">`
    + `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`                                                         // 0
    + `<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>`                                          // 1 tytuł
    + `<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>`                                          // 2 etykieta KPI
    + `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>`                                          // 3 wartość KPI
    + `<xf numFmtId="0" fontId="4" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>` // 4 nagłówek
    + `<xf numFmtId="0" fontId="5" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>` // 5 etykieta cyklu
    + `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`                                // 6 data
    + `<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`                                  // 7 liczba całkowita
    + `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>`                                          // 8 pogrubienie
    + `<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`                                // 9 procent
    + `<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`                                // 10 jedno miejsce po przecinku
    + `<xf numFmtId="1" fontId="1" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>`   // 11 suma
    + `<xf numFmtId="166" fontId="1" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>` // 12
    + `<xf numFmtId="165" fontId="1" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>` // 13
    + `<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>`                  // 14 data pogrubiona
    + `<xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>`            // 15 etykieta sumy
    + `<xf numFmtId="0" fontId="0" fillId="5" borderId="2" xfId="0" applyFill="1" applyBorder="1"/>`                          // 16 pole „Szukaj”
    + `</cellXfs><cellStyles count="1"><cellStyle name="Normalny" xfId="0" builtinId="0"/></cellStyles>`
    + `<dxfs count="5"><dxf><font><b/><color rgb="FF1E7B45"/></font></dxf><dxf><font><b/><color rgb="FFB7791F"/></font></dxf><dxf><font><b/><color rgb="FFC00000"/></font></dxf>`
    + `<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFE4E1"/></patternFill></fill></dxf>`
    + `<dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFFE699"/></patternFill></fill></dxf></dxfs></styleSheet>`;

  const WORKBOOK = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${SPREADSHEETML_NS}" xmlns:r="${OOXML_REL_NS}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews>`
    + `<sheets><sheet name="${escapeXmlText(SHEET)}" sheetId="1" r:id="rId1"/><sheet name="${escapeXmlText(SUMMARY)}" sheetId="2" r:id="rId2"/><sheet name="${escapeXmlText(TEAM)}" sheetId="3" r:id="rId5"/></sheets>`
    + `<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${escapeXmlText(SHEET)}'!$A$${HEADER_ROW}:$${colName(lastCol)}$${LAST}</definedName></definedNames>`
    + `<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const rels = (list) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`).join("")}</Relationships>`;
  const CT = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>`
    + `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${CT}.worksheet+xml"/>`
    + `<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.sharedStrings+xml"/>`
    + `<Override PartName="/xl/worksheets/sheet3.xml" ContentType="${CT}.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="${CT}.table+xml"/>`
    + `<Override PartName="/xl/metadata.xml" ContentType="${CT}.sheetMetadata+xml"/>`
    + `<Override PartName="/xl/comments1.xml" ContentType="${CT}.comments+xml"/><Override PartName="/xl/comments2.xml" ContentType="${CT}.comments+xml"/><Override PartName="/xl/comments3.xml" ContentType="${CT}.comments+xml"/></Types>`;
  const sheetRels = (n) => rels([["rId1", `${REL}/comments`, `../comments${n}.xml`], ["rId2", `${REL}/vmlDrawing`, `../drawings/vmlDrawing${n}.vml`]]);

  const zip = new JSZip();
  zip.file("[Content_Types].xml", CONTENT_TYPES);
  zip.file("_rels/.rels", rels([["rId1", `${REL}/officeDocument`, "xl/workbook.xml"]]));
  zip.file("xl/workbook.xml", WORKBOOK);
  zip.file("xl/_rels/workbook.xml.rels", rels([
    ["rId1", `${REL}/worksheet`, "worksheets/sheet1.xml"], ["rId2", `${REL}/worksheet`, "worksheets/sheet2.xml"],
    ["rId3", `${REL}/styles`, "styles.xml"], ["rId4", `${REL}/sharedStrings`, "sharedStrings.xml"],
    ["rId5", `${REL}/worksheet`, "worksheets/sheet3.xml"], ["rId6", `${REL}/sheetMetadata`, "metadata.xml"],
  ]));
  zip.file("xl/worksheets/sheet1.xml", mainXml);
  zip.file("xl/worksheets/sheet2.xml", summaryXml);
  zip.file("xl/worksheets/sheet3.xml", teamXml);
  zip.file("xl/tables/table1.xml", TABLE_XML);
  zip.file("xl/metadata.xml", METADATA);
  zip.file("xl/styles.xml", STYLES);
  // sharedStrings dopiero po sheetDataXml obu arkuszy (to on zbiera teksty)
  zip.file("xl/sharedStrings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="${SPREADSHEETML_NS}" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t xml:space="preserve">${escapeXmlText(s)}</t></si>`).join("")}</sst>`);
  // Notatki tym samym kodem, którym apka zapisuje je do pliku (xlsx-patch.js): tekst + kształt VML.
  [[notes, 1], [summaryNotes, 2], [teamNotes, 3]].forEach(([list, n]) => {
    zip.file(`xl/worksheets/_rels/sheet${n}.xml.rels`, n === 3
      ? rels([["rId1", `${REL}/comments`, "../comments3.xml"], ["rId2", `${REL}/vmlDrawing`, "../drawings/vmlDrawing3.vml"], ["rId3", `${REL}/table`, "../tables/table1.xml"]])
      : sheetRels(n));
    zip.file(`xl/comments${n}.xml`, patchCommentsXml(null, list).xml);
    zip.file(`xl/drawings/vmlDrawing${n}.vml`, patchVmlXml(null, list, null, n).xml);
  });
  // Wykres w „Podsumowaniu” tym samym kodem, którym aplikacja wstawia wykresy (charts-file.js).
  const chartCol = (/** @type {string} */ col, /** @type {(string | number)[]} */ pts) => ({ f: `${SUMMARY}!$${col}$2:$${col}$${TOTAL - 1}`, pts });
  await swbChartsFile.apply(zip, { sheet: SUMMARY, add: {
    kind: "col", stack: "", title: { text: "Zamknięte cykle według osoby" }, legend: false, lang: "pl", fromCol: 7, fromRow: 0,
    series: [{ name: { f: `${SUMMARY}!$C$1`, pts: ["Zamknięte"] }, cat: chartCol("A", people), val: chartCol("C", people.map((p) => personSum(p).closed)), line: false }],
  } });
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

async function loadSampleFile() {
  if (!(await ensureXlsxLibs(true))) return; // dogrywa xlsx/jszip przy pierwszym użyciu
  let buffer;
  try {
    buffer = await buildSampleWorkbookArrayBuffer();
  } catch (err) {
    toast(t("sampleLoadFailed"), "error", { details: err?.message });
    log("Blad przy generowaniu przykladowego pliku.", "error");
    return;
  }
  const file = new File([buffer], t("sampleFileName"), {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  if (typeof swbRecent !== "undefined") swbRecent.skipNextOpen(); // przykład nie trafia do „Ostatnio otwierane”
  const opened = await handleFile(file);
  // Auto-wykryj wiersz nagłówka (pomija wiersze KPI) i od razu wczytaj arkusz do tabeli.
  if (opened && workbook) {
    if (autoHeaderRowEl) autoHeaderRowEl.checked = true;
    applyAutoHeaderRowIfEnabled();
    loadBtn.click();
  }
}

// ── Eksport: CSV / Excel (.xlsx) / PDF-druk ──
// Działa na BIEŻĄCYM (przefiltrowanym, posortowanym) modelu widoku — eksportujesz to,
// co widzisz; okno mówi to wprost (zakres + liczba wierszy). Wybór kolumn po INDEKSIE
// (nagłówki bywają puste/zduplikowane).
//  • CSV pod polskiego Excela: separator „;” (Excel w PL dzieli po średniku — z przecinkiem
//    wszystko lądowało w jednej kolumnie) i BOM UTF-8 (bez niego „ą/ę/ś” to krzaki).
//    Wartości = to, co widać w tabeli (także polski przecinek dziesiętny).
//  • Excel: liczby i daty jako prawdziwe liczby/daty, autofiltr, szerokości kolumn,
//    arkusz „Info” z opisem zakresu.
//  • PDF / druk: ten sam podgląd stron co Raport (marginesy, orientacja, „Pobierz PDF”).
const exportModalEl = /** @type {HTMLElement} */ (document.getElementById("exportModal"));
const exportColumnListEl = /** @type {HTMLElement} */ (document.getElementById("exportColumnList"));
const EXPORT_PREFS_KEY = "swb-export-prefs";
const EXPORT_FORMATS = ["csv", "xlsx", "pdf"];
const EXPORT_SEPARATORS = { semicolon: ";", comma: ",", tab: "\t" };

function loadExportPrefs() {
  try {
    const p = JSON.parse(localStorage.getItem(EXPORT_PREFS_KEY) || "{}");
    return {
      format: EXPORT_FORMATS.includes(p.format) ? p.format : "csv",
      sep: p.sep === "auto" || EXPORT_SEPARATORS[p.sep] ? p.sep : "auto",
      bom: p.bom !== false,
    };
  } catch {
    return { format: "csv", sep: "auto", bom: true };
  }
}

function saveExportPrefs(prefs) {
  try { localStorage.setItem(EXPORT_PREFS_KEY, JSON.stringify(prefs)); } catch { /* bez pamięci */ }
}

let exportPrefs = loadExportPrefs();

function exportModelOrNull() {
  dcRefreshNow(); // kolumny wyliczane także z tego, co przed chwilą zmieniło się w innym arkuszu
  const model = currentDisplayModel || getDisplayModel();
  if (!model.headers.length || !model.rows.length) {
    toast(t("noDataForExport"), "warning");
    return null;
  }
  return model;
}

function exportColLabel(header, idx) {
  const h = String(header ?? "").trim();
  return h || t("exportColumnFallback", { n: idx + 1 });
}

function getSelectedExportCols() {
  if (!exportColumnListEl) return [];
  return /** @type {HTMLInputElement[]} */ (Array.from(exportColumnListEl.querySelectorAll("input[type=checkbox]")))
    .filter((cb) => cb.checked)
    .map((cb) => Number(cb.value));
}

function exportSeparator() {
  if (exportPrefs.sep === "auto") return currentLang === "pl" ? ";" : ",";
  return EXPORT_SEPARATORS[exportPrefs.sep] || ";";
}

// Cudzysłów, gdy wartość zawiera separator, cudzysłów, nową linię albo spacje na brzegach
// (Excel inaczej by je zjadł).
function escapeCsvField(value, sep) {
  let raw = String(value ?? "");
  // tekst z pliku zaczynający się od = + - @ Excel/Numbers wczytałby z CSV jako formułę
  // (np. =HYPERLINK z danymi sąsiednich komórek) — apostrof jak w Excelu; liczby („-12,5”) bez zmian
  if (/^[=+\-@\t\r]/.test(raw) && !/^[+-]?(€\s?)?([\d\s.,]+(%|\s?(zł|€|PLN|EUR))?)?$/.test(raw)) raw = `'${raw}`;
  if (raw.includes(sep) || /["\r\n]/.test(raw) || raw !== raw.trim()) {
    return `"${raw.replace(/"/g, '""')}"`;
  }
  return raw;
}

function exportBaseName(model) {
  const base = currentFileName ? currentFileName.replace(/\.[^.]+$/, "") : "excel-workbench";
  const sheet = sheetSelect.value ? sheetSelect.value.replace(/\s+/g, "_") : "arkusz";
  return `${base}_${sheet}${model.mode === "long" ? "_long" : ""}`;
}

async function deliverExportFile(blob, name) {
  if (!(await swbConfirmPlainCopy())) return "aborted";
  if (typeof rpDeliverFile === "function") return rpDeliverFile(blob, name);
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
  return "downloaded";
}

function runCsvExport(cols) {
  const model = exportModelOrNull();
  if (!model) return;
  const useCols = cols && cols.length ? cols : model.headers.map((_, i) => i);
  const sep = exportSeparator();
  const lines = [
    useCols.map((ci) => escapeCsvField(exportColLabel(model.headers[ci], ci), sep)).join(sep),
    ...model.rows.map((row) => useCols.map((ci) => escapeCsvField(getDisplayValue(row, ci), sep)).join(sep)),
  ];
  // \r\n — Excel na Windows; BOM — Excel rozpoznaje UTF-8 (polskie znaki).
  const csv = (exportPrefs.bom ? "﻿" : "") + lines.join("\r\n") + "\r\n";
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
  deliverExportFile(blob, `${exportBaseName(model)}.csv`).then((how) => {
    if (how === "shared" || how === "downloaded") toast(t("exportCsvDone", { rows: model.rows.length, cols: useCols.length }), "success");
  });
}

const EXPORT_DATE_TEXT_RE = /^\d{1,4}[-./]\d{1,2}[-./]\d{1,4}/;

// Wartość do komórki Excela: liczba zostaje liczbą, data datą (numer seryjny + format),
// reszta = tekst taki, jak w tabeli. Liczba wyświetlana jako data (np. seryjny z Excela)
// wraca jako data, nie jako „46023”.
function exportXlsxCell(row, ci) {
  const raw = row.values ? row.values[ci] : undefined;
  const shown = String(getDisplayValue(row, ci) ?? "");
  // format komórki źródłowej (kwoty, procenty, kody „0000”, daty); widok „long” i kolumny wyliczane go nie mają
  const own = row && !row.isLongViewRow && Number.isFinite(row.rowIndex0) && cfmtIsRealCol(ci) ? cfmtNumFmtAt(row.rowIndex0, ci) : "General";
  const z = own === "General" || (own === "@" && raw instanceof Date) ? null : own; // data w formacie Tekst byłaby gołą liczbą
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) return { t: "n", v: swbSerialFromDate(raw) - fcDurationShift(z), z: z || "m/d/yy", w: shown };
  if (typeof raw === "number" && Number.isFinite(raw)) {
    if (z) return { t: "n", v: raw, z, w: shown };
    if (EXPORT_DATE_TEXT_RE.test(shown.trim())) {
      const d = parseDateFlexible(raw);
      if (d instanceof Date) return { t: "n", v: swbSerialFromDate(d), z: "yyyy-mm-dd" };
    }
    return { t: "n", v: raw };
  }
  if (!shown) return null;
  return z === "@" ? { t: "s", v: shown, z } : { t: "s", v: shown };
}

async function runXlsxExport(cols) {
  if (!exportModelOrNull()) return;
  const ok = await ensureXlsxLibs(true).then(() => true, () => false);
  if (!ok || typeof XLSX === "undefined") {
    toast(t("exportXlsxFailed"), "error");
    return;
  }
  const model = exportModelOrNull(); // po czekaniu: stąd do pytania „kopia bez hasła” plik nie może się już zmienić
  if (!model) return;
  const useCols = cols && cols.length ? cols : model.headers.map((_, i) => i);
  const ws = {};
  const widths = useCols.map(() => 8);
  const put = (r, c, cell) => {
    if (!cell) return;
    ws[XLSX.utils.encode_cell({ r, c })] = cell;
    const len = cell.t === "s" ? String(cell.v).length : (cell.w || String(cell.v)).length;
    widths[c] = Math.min(60, Math.max(widths[c], len + 2));
  };
  useCols.forEach((ci, c) => put(0, c, { t: "s", v: exportColLabel(model.headers[ci], ci) }));
  model.rows.forEach((row, r) => useCols.forEach((ci, c) => put(r + 1, c, exportXlsxCell(row, ci))));
  const range = { s: { r: 0, c: 0 }, e: { r: model.rows.length, c: Math.max(0, useCols.length - 1) } };
  ws["!ref"] = XLSX.utils.encode_range(range);
  ws["!autofilter"] = { ref: ws["!ref"] };
  ws["!cols"] = widths.map((wch) => ({ wch }));

  // Arkusz „Info” — po tygodniu z pliku nie wynika, że to był tylko wycinek.
  const view = typeof captureViewState === "function" ? captureViewState() : null;
  const info = XLSX.utils.aoa_to_sheet([
    [t("exportInfoFile"), currentFileName || ""],
    [t("exportInfoSheet"), sheetSelect.value || ""],
    [t("exportInfoScope"), view && typeof describeViewState === "function" ? describeViewState(view) : ""],
    [t("exportInfoRows"), model.rows.length],
    [t("exportInfoDate"), new Date().toLocaleString(I18N[currentLang]?.locale || "pl-PL")],
  ]);
  info["!cols"] = [{ wch: 18 }, { wch: 70 }];

  const wb = XLSX.utils.book_new();
  const sheetName = String(sheetSelect.value || "Dane").replace(/[[\]:*?/\\]/g, " ").slice(0, 31) || "Dane";
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.utils.book_append_sheet(wb, info, sheetName === "Info" ? "Info (eksport)" : "Info");
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const how = await deliverExportFile(blob, `${exportBaseName(model)}.xlsx`);
  if (how === "shared" || how === "downloaded") toast(t("exportXlsxDone", { rows: model.rows.length, cols: useCols.length }), "success");
}

function runPdfExport(cols) {
  if (typeof openReportTable === "function") openReportTable({ cols });
}

// ── Okno ──

function renderExportScope(model) {
  const el = document.getElementById("exportScope");
  if (!el) return;
  const view = typeof captureViewState === "function" ? captureViewState() : null;
  const filtering = !!(lastAppliedFilters && lastAppliedFilters.filtering);
  const loc = I18N[currentLang]?.locale || "pl-PL";
  const n = (x) => Number(x).toLocaleString(loc);
  el.textContent = filtering
    ? t("exportScopeFiltered", { view: view ? describeViewState(view) : "", rows: n(model.rows.length), total: n(baseRows.length) })
    : t("exportScopeAll", { rows: n(model.rows.length) });
  el.classList.toggle("is-filtered", filtering);
}

function syncExportFormatUi() {
  document.querySelectorAll("#exportFormats [data-format]").forEach((/** @type {HTMLElement} */ btn) => {
    btn.setAttribute("aria-checked", btn.dataset.format === exportPrefs.format ? "true" : "false");
    btn.tabIndex = btn.dataset.format === exportPrefs.format ? 0 : -1;
  });
  const csvOpts = document.getElementById("exportCsvOptions");
  if (csvOpts) csvOpts.classList.toggle("hidden", exportPrefs.format !== "csv");
  const sepEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("exportCsvSep"));
  if (sepEl) {
    sepEl.value = exportPrefs.sep;
    const autoOpt = sepEl.querySelector('option[value="auto"]');
    if (autoOpt) autoOpt.textContent = t("exportSepAuto", { sep: exportSeparator() === ";" ? ";" : "," });
  }
  const bomEl = /** @type {HTMLInputElement | null} */ (document.getElementById("exportCsvBom"));
  if (bomEl) bomEl.checked = exportPrefs.bom;
  const run = /** @type {HTMLButtonElement | null} */ (document.getElementById("exportRunAction"));
  if (run) run.textContent = t(exportPrefs.format === "csv" ? "exportRunCsv" : exportPrefs.format === "xlsx" ? "exportRunXlsx" : "exportRunPdf");
}

function updateExportColCount() {
  const el = document.getElementById("exportColCount");
  if (!el || !exportColumnListEl) return;
  const all = exportColumnListEl.querySelectorAll("input[type=checkbox]").length;
  const on = getSelectedExportCols().length;
  el.textContent = t("exportColCount", { on, all });
  el.classList.toggle("is-empty", on === 0);
  const run = /** @type {HTMLButtonElement | null} */ (document.getElementById("exportRunAction"));
  if (run) run.disabled = on === 0;
}

function filterExportColumns() {
  const q = String(/** @type {HTMLInputElement | null} */ (document.getElementById("exportColSearch"))?.value || "").trim().toLowerCase();
  exportColumnListEl.querySelectorAll(".field").forEach((row) => {
    row.classList.toggle("hidden", !!q && !row.textContent.toLowerCase().includes(q));
  });
}

// Po zamknięciu okna fokus wraca na przycisk, który je otworzył; gdy ten już zniknął
// (ekran Plik albo menu zamknęły się same), na pierwszy widoczny z zapasowych.
function swbFocusBack(el, ...fallbacks) {
  const target = [el, ...fallbacks.map((id) => document.getElementById(id))]
    .find((x) => x && x !== document.body && x.isConnected && x.getClientRects().length && !x.closest("[inert]"));
  target?.focus({ preventScroll: true });
}
/** @type {Element | null} */
let exportOpenerEl = null;

function openExportModal() {
  const model = exportModelOrNull();
  if (!model || !exportModalEl || !exportColumnListEl) return;
  exportPrefs = loadExportPrefs();
  exportColumnListEl.replaceChildren();
  model.headers.forEach((h, idx) => {
    const row = document.createElement("div");
    row.className = "field checkbox";
    const input = document.createElement("input");
    input.type = "checkbox";
    input.id = `exportcol-${idx}`;
    input.value = String(idx);
    input.checked = true;
    const label = document.createElement("label");
    label.htmlFor = input.id;
    label.textContent = exportColLabel(h, idx);
    row.appendChild(input);
    row.appendChild(label);
    exportColumnListEl.appendChild(row);
  });
  const search = /** @type {HTMLInputElement | null} */ (document.getElementById("exportColSearch"));
  if (search) {
    search.value = "";
    // Szukajka tylko przy wielu kolumnach — przy kilku zajmowałaby miejsce bez pożytku.
    search.classList.toggle("hidden", model.headers.length <= 10);
  }
  exportOpenerEl = document.activeElement;
  renderExportScope(model);
  syncExportFormatUi();
  updateExportColCount();
  ensureKeyboardReachable(exportColumnListEl);
  exportModalEl.classList.remove("hidden");
  const current = /** @type {HTMLElement | null} */ (exportModalEl.querySelector('#exportFormats [aria-checked="true"]'));
  (current || getExportModalFocusables()[0])?.focus();
}

function runExportAction() {
  const cols = getSelectedExportCols();
  if (!cols.length) { toast(t("exportNoColumns"), "warning"); return; }
  saveExportPrefs(exportPrefs);
  closeExportModal();
  if (exportPrefs.format === "xlsx") runXlsxExport(cols);
  else if (exportPrefs.format === "pdf") runPdfExport(cols);
  else runCsvExport(cols);
}

function closeExportModal() {
  if (!exportModalEl || exportModalEl.classList.contains("hidden")) return;
  exportModalEl.classList.add("hidden");
  swbFocusBack(exportOpenerEl, "exportCsvBtn", "rbFileBtn", "appMenuBtn");
}

function getExportModalFocusables() {
  const modalContent = exportModalEl.querySelector(".modal-content");
  if (!modalContent) return [];
  return /** @type {HTMLElement[]} */ (Array.from(modalContent.querySelectorAll("button:not([tabindex^='-']):not([disabled]), input:not([type=hidden]), select, [tabindex]:not([tabindex^='-'])"))
    .filter((el) => !el.closest(".hidden")));
}

function handleExportModalKeydown(e) {
  if (exportModalEl.classList.contains("hidden")) return;
  if (e.key === "Tab") {
    const focusables = getExportModalFocusables();
    if (focusables.length === 0) return;
    const idx = focusables.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (idx === -1) return;
    if (e.shiftKey && idx === 0) {
      e.preventDefault();
      focusables[focusables.length - 1].focus();
    } else if (!e.shiftKey && idx === focusables.length - 1) {
      e.preventDefault();
      focusables[0].focus();
    }
  }
}

// ── Walidacja listą referencyjną (data validation) ──
// Wskaż kolumnę + zbiór dozwolonych wartości (wpisanych albo z innej kolumny-słownika),
// a aplikacja policzy i pokaże wiersze z wartościami SPOZA listy. „Pokaż tylko niezgodne"
// komponuje się z filtrami tekstu/dat przez rdzenny applyFilters (rowIsValidationViolation).
const validationColumnEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("validationColumn"));
const validationDictColumnEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("validationDictColumn"));
const validationSourceEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("validationSource"));
const validationListWrapEl = document.getElementById("validationListWrap");
const validationColumnWrapEl = document.getElementById("validationColumnWrap");
const validationAllowedEl = /** @type {HTMLTextAreaElement | null} */ (document.getElementById("validationAllowed"));
const validationIgnoreEmptyEl = /** @type {HTMLInputElement | null} */ (document.getElementById("validationIgnoreEmpty"));
const validationCaseEl = /** @type {HTMLInputElement | null} */ (document.getElementById("validationCaseInsensitive"));
const validationCheckBtn = document.getElementById("validationCheckBtn");
const validationClearBtn = document.getElementById("validationClearBtn");
const validationSummaryEl = document.getElementById("validationSummary");
const validationResultsEl = document.getElementById("validationResults");
const validationShowOnlyWrapEl = document.getElementById("validationShowOnlyWrap");
const validationShowOnlyEl = /** @type {HTMLInputElement | null} */ (document.getElementById("validationShowOnly"));
const dvManualModeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("dvManualMode"));
const dvManualSetBtn = document.getElementById("dvManualSetBtn");
const dvManualClearBtn = document.getElementById("dvManualClearBtn");
const dvManualStatusEl = document.getElementById("dvManualStatus");
const dvManualActiveListEl = document.getElementById("dvManualActiveList");

function populateValidationColumns() {
  if (!validationColumnEl) return;
  const prev = validationColumnEl.value;
  const prevDict = validationDictColumnEl ? validationDictColumnEl.value : "";
  const fill = (sel) => {
    if (!sel) return;
    sel.replaceChildren();
    currentHeaders.forEach((h, idx) => {
      const opt = document.createElement("option");
      opt.value = String(idx);
      opt.textContent = exportColLabel(h, idx);
      sel.appendChild(opt);
    });
  };
  fill(validationColumnEl);
  fill(validationDictColumnEl);
  if (prev && validationColumnEl.querySelector(`option[value="${prev}"]`)) validationColumnEl.value = prev;
  if (prevDict && validationDictColumnEl && validationDictColumnEl.querySelector(`option[value="${prevDict}"]`)) validationDictColumnEl.value = prevDict;
}

// ── Zakładki arkuszy ─────────────────────────────────────────────────────────
function buildSheetTabs() {
  const names = workbook ? workbook.SheetNames : [];
  const multi = names.length >= 2;

  // Desktop: pasek zakładek
  if (sheetTabsEl) {
    sheetTabsEl.replaceChildren();
    if (multi) {
      names.forEach((name) => {
        const tab = document.createElement("button");
        tab.type = "button";
        tab.role = "tab";
        tab.className = "sheet-tab";
        tab.textContent = name;
        tab.dataset.sheet = name;
        tab.setAttribute("aria-selected", name === currentSheetName ? "true" : "false");
        tab.addEventListener("click", () => {
          if (sheetSelect.value === name && currentSheetName === name) return;
          sheetSelect.value = name;
          loadBtn.click();
        });
        sheetTabsEl.appendChild(tab);
      });
    }
    ensureKeyboardReachable(sheetTabsEl);
    sheetTabsEl.classList.toggle("hidden", !multi);
  }

  // Mobile: FAB pill
  if (sheetPickerFabEl) {
    sheetPickerFabEl.classList.toggle("hidden", !multi);
    if (sheetPickerFabNameEl) sheetPickerFabNameEl.textContent = currentSheetName || "";
  }

  // Mobile: lista w bottom-sheet
  buildSheetPickerList(names);
}

function buildSheetPickerList(names) {
  if (!sheetPickerListEl) return;
  sheetPickerListEl.replaceChildren();
  (names || []).forEach((name) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "sheet-picker-item";
    btn.setAttribute("aria-selected", name === currentSheetName ? "true" : "false");
    btn.setAttribute("role", "option");
    const dot = document.createElement("span");
    dot.className = "sheet-picker-item-dot";
    dot.setAttribute("aria-hidden", "true");
    btn.appendChild(dot);
    btn.appendChild(document.createTextNode(name));
    btn.addEventListener("click", () => {
      closeSheetPicker();
      if (sheetSelect.value === name && currentSheetName === name) return;
      sheetSelect.value = name;
      loadBtn.click();
    });
    sheetPickerListEl.appendChild(btn);
  });
  if (typeof swbSheetOpsUi !== "undefined" && names && names.length) sheetPickerListEl.append(...swbSheetOpsUi.menuActions(closeSheetPicker, "sheet-picker-item"));
  ensureKeyboardReachable(sheetPickerListEl);
}

function openSheetPicker() {
  if (!sheetPickerOverlayEl) return;
  sheetPickerOverlayEl.classList.remove("hidden");
  requestAnimationFrame(() => sheetPickerOverlayEl.classList.add("open"));
  setSheetPickerExpanded(true);
}

function setSheetPickerExpanded(open) {
  sheetPickerFabEl?.setAttribute("aria-expanded", String(open));
  const hero = document.getElementById("heroSheetBtn");
  if (hero?.hasAttribute("aria-expanded")) hero.setAttribute("aria-expanded", String(open));
}

function closeSheetPicker() {
  if (!sheetPickerOverlayEl) return;
  setSheetPickerExpanded(false);
  sheetPickerOverlayEl.classList.remove("open");
  sheetPickerOverlayEl.addEventListener("transitionend", () => {
    sheetPickerOverlayEl.classList.add("hidden");
  }, { once: true });
}

function updateSheetTabActive(name) {
  // Desktop tabs
  if (sheetTabsEl) {
    sheetTabsEl.querySelectorAll(".sheet-tab").forEach((/** @type {HTMLElement} */ tab) => {
      const active = tab.dataset.sheet === name;
      tab.setAttribute("aria-selected", active ? "true" : "false");
      if (active) tab.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "nearest" });
    });
  }
  // Mobile FAB label
  if (sheetPickerFabNameEl) sheetPickerFabNameEl.textContent = name;
  // Mobile picker items
  if (sheetPickerListEl) {
    sheetPickerListEl.querySelectorAll(".sheet-picker-item").forEach((item) => {
      item.setAttribute("aria-selected", item.textContent.trim() === name ? "true" : "false");
    });
  }
}

// Listenery sheet picker
if (sheetPickerFabEl) sheetPickerFabEl.addEventListener("click", openSheetPicker);
if (sheetPickerOverlayEl) {
  sheetPickerOverlayEl.addEventListener("click", (e) => {
    if (e.target === sheetPickerOverlayEl) closeSheetPicker();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || !sheetPickerOverlayEl.classList.contains("open")) return;
    e.preventDefault();
    e.stopPropagation();
    closeSheetPicker();
    swbFocusBack(null, "heroSheetBtn", "sheetPickerFab");
  }, true);
}

function resetValidationUi() {
  validationState = { colIdx: -1, allowed: null, ignoreEmpty: true, caseInsensitive: true, showOnly: false };
  if (validationSummaryEl) { validationSummaryEl.textContent = ""; validationSummaryEl.className = "validation-summary"; }
  if (validationResultsEl) validationResultsEl.replaceChildren();
  if (validationShowOnlyEl) validationShowOnlyEl.checked = false;
  if (validationShowOnlyWrapEl) validationShowOnlyWrapEl.classList.add("hidden");
}

// ── Faza 2 — ręczna reguła DV dla edytora komórki ───────────────────────────
function renderDvManualActiveList() {
  if (!dvManualActiveListEl) return;
  dvManualActiveListEl.replaceChildren();
  if (typeof addManualDvRule !== "function" || !currentSheetName) { dvManualActiveListEl.classList.add("hidden"); return; }
  // Odczytaj ręczne reguły z dvRulesBySheet (ekspozycja przez window.getDvManualRules).
  const rules = typeof getDvManualRules === "function" ? getDvManualRules(currentSheetName) : [];
  if (!rules.length) { dvManualActiveListEl.classList.add("hidden"); return; }
  dvManualActiveListEl.classList.remove("hidden");
  const modeLabel = { stop: "Blokuj", warning: "Ostrzeżenie", info: "Podpowiedź" };
  rules.forEach(({ colIdx, colName, mode }) => {
    const chip = document.createElement("div");
    chip.className = "dv-manual-rule-chip";
    // [EN] Safe DOM creation — colName comes from user XLSX headers, innerHTML would be XSS
    const nameSpan = document.createElement("span");
    nameSpan.textContent = colName;
    const modeSpan = document.createElement("span");
    modeSpan.className = "chip-mode";
    modeSpan.textContent = modeLabel[mode] || mode;
    chip.append(nameSpan, modeSpan);
    const rm = document.createElement("button");
    rm.type = "button";
    rm.textContent = "✕";
    rm.title = "Usuń regułę";
    rm.addEventListener("click", () => {
      if (typeof removeManualDvRule === "function") removeManualDvRule(currentSheetName, colIdx);
      renderDvManualActiveList();
    });
    chip.appendChild(rm);
    dvManualActiveListEl.appendChild(chip);
  });
}

function applyDvManualRule() {
  if (typeof addManualDvRule !== "function") { toast("Brak modułu data-validation.js", "error"); return; }
  if (!currentSheetName) { toast(t("chooseFileFirst"), "warning"); return; }
  if (!currentHeaders.length) { toast(t("loadSheetToPickColumns"), "info"); return; }
  const colIdx = Number(validationColumnEl ? validationColumnEl.value : -1);
  if (!Number.isInteger(colIdx) || colIdx < 0) { toast("Wybierz kolumnę docelową", "warning"); return; }
  const caseInsensitive = validationCaseEl ? validationCaseEl.checked : true;
  const allowed = buildValidationAllowedSet(caseInsensitive);
  if (!allowed.size) { toast("Lista dozwolonych wartości jest pusta", "warning"); return; }
  const values = Array.from(allowed);
  const mode = dvManualModeEl ? dvManualModeEl.value : "warning";
  const colName = exportColLabel(currentHeaders[colIdx], colIdx);
  const ok = addManualDvRule(currentSheetName, values, colIdx, currentStartCol, mode, colName);
  if (ok) {
    if (dvManualStatusEl) dvManualStatusEl.textContent = `✓ Reguła ustawiona dla „${colName}" (${values.length} wartości, tryb: ${mode})`;
    renderDvManualActiveList();
    toast(`Reguła edytora ustawiona dla „${colName}"`, "success");
  }
}

function clearDvManualRules() {
  if (typeof removeManualDvRule !== "function") return;
  removeManualDvRule(currentSheetName, -1);
  if (dvManualStatusEl) dvManualStatusEl.textContent = "Ręczne reguły usunięte.";
  renderDvManualActiveList();
}

// Kolumna-słownik wybrana w panelu; -1 = wpisana lista.
function validationDictIdx() {
  const idx = validationSourceEl?.value === "column" && validationDictColumnEl?.value ? Number(validationDictColumnEl.value) : -1;
  return Number.isInteger(idx) ? idx : -1;
}

function buildValidationAllowedSet(caseInsensitive, dictIdx = validationDictIdx()) {
  const set = new Set();
  if (dictIdx >= 0 || validationSourceEl?.value === "column") {
    if (dictIdx >= 0) {
      baseRows.forEach((row) => {
        const raw = getDisplayValue(row, dictIdx);
        if (String(raw == null ? "" : raw).trim() === "") return;
        set.add(normalizeValidationValue(raw, caseInsensitive));
      });
    }
  } else {
    const text = validationAllowedEl ? validationAllowedEl.value : "";
    text.split(/[\n,;]+/).forEach((tok) => {
      const v = tok.trim();
      if (v) set.add(normalizeValidationValue(v, caseInsensitive));
    });
  }
  return set;
}

// Dozwolone wartości ze słownika według bieżących danych. true = zmieniły się od poprzedniego razu.
function refreshValidationDict() {
  const st = validationState;
  if (!st.allowed || !((st.dictIdx ?? -1) >= 0)) return false;
  const was = st.allowed;
  st.allowed = buildValidationAllowedSet(st.caseInsensitive, st.dictIdx);
  return was.size !== st.allowed.size || [...was].some((v) => !st.allowed?.has(v));
}
let validationRowsTimer = 0;
function redrawValidationRows() {
  window.clearTimeout(validationRowsTimer);
  validationRowsTimer = window.setTimeout(() => {
    if (activeCellEditor || swbGridPressed) redrawValidationRows(); // nie zabieraj komórki, w której ktoś pisze
    else if (validationState.showOnly) refreshValidationView();
  }, 250);
}

function refreshValidationView() {
  applyFilters();
  sortRows();
  renderActiveTable();
  updateFilterBadge();
}

function renderValidationSummary(violations, total, distinctCount) {
  if (!validationSummaryEl) return;
  if (violations === 0) {
    validationSummaryEl.textContent = t("validationAllValid", { total });
    validationSummaryEl.className = "validation-summary ok";
  } else {
    validationSummaryEl.textContent = t("validationSummaryText", { bad: violations, total, values: distinctCount });
    validationSummaryEl.className = "validation-summary bad";
  }
}

function renderValidationResults(badValues) {
  if (!validationResultsEl) return;
  validationResultsEl.replaceChildren();
  if (!badValues.size) return;
  const title = document.createElement("div");
  title.className = "validation-results-title";
  title.textContent = t("validationBadValuesTitle");
  validationResultsEl.appendChild(title);
  Array.from(badValues.values())
    .sort((a, b) => b.count - a.count)
    .slice(0, 50)
    .forEach((v) => {
      const rowEl = document.createElement("div");
      rowEl.className = "validation-bad-row";
      const lab = document.createElement("span");
      lab.className = "validation-bad-label";
      lab.textContent = v.label;
      const cnt = document.createElement("span");
      cnt.className = "validation-bad-count";
      cnt.textContent = String(v.count);
      rowEl.append(lab, cnt);
      validationResultsEl.appendChild(rowEl);
    });
}

function runValidation() {
  if (!currentHeaders.length) { toast(t("loadSheetToPickColumns"), "info"); return; }
  const colIdx = validationColumnEl ? Number(validationColumnEl.value) : -1;
  if (!Number.isInteger(colIdx) || colIdx < 0) return;
  const caseInsensitive = !!(validationCaseEl && validationCaseEl.checked);
  const ignoreEmpty = !!(validationIgnoreEmptyEl && validationIgnoreEmptyEl.checked);
  const allowed = buildValidationAllowedSet(caseInsensitive);
  if (!allowed.size) { toast(t("validationNeedValues"), "warning"); return; }

  validationState = {
    colIdx,
    allowed,
    ignoreEmpty,
    caseInsensitive,
    dictIdx: validationDictIdx(),
    showOnly: !!(validationShowOnlyEl && validationShowOnlyEl.checked),
  };
  runAnalysis("validation");
  refreshValidationView();
}

// Wynik ostatniego „Sprawdź” policzony z bieżących danych; po ich zmianie woła to kolejka paneli (analysis.js).
function renderValidation() {
  if (deferAnalysis("validation")) return;
  const st = validationState;
  if (!st.allowed) return;
  const { colIdx, ignoreEmpty, caseInsensitive } = st;
  // słownik się zmienił: „pokaż tylko” ma też inne wiersze, nie tylko inny wynik w panelu
  if (refreshValidationDict() && st.showOnly) redrawValidationRows();
  const { allowed } = st;

  // Liczymy po CAŁYM arkuszu (baseRows) — to samo, co rowIsValidationViolation.
  let total = 0;
  let violations = 0;
  const badValues = new Map(); // norm -> { label, count }
  baseRows.forEach((row) => {
    total += 1;
    const raw = getDisplayValue(row, colIdx);
    const str = String(raw == null ? "" : raw);
    if (str.trim() === "") { if (!ignoreEmpty) violations += 1; return; }
    const norm = normalizeValidationValue(raw, caseInsensitive);
    if (!allowed.has(norm)) {
      violations += 1;
      const ex = badValues.get(norm);
      if (ex) ex.count += 1;
      else badValues.set(norm, { label: str.trim(), count: 1 });
    }
  });

  renderValidationSummary(violations, total, badValues.size);
  renderValidationResults(badValues);
  if (validationShowOnlyWrapEl) validationShowOnlyWrapEl.classList.toggle("hidden", violations === 0 && !st.showOnly);
}

function clearValidation() {
  resetValidationUi();
  if (validationAllowedEl) validationAllowedEl.value = "";
  refreshValidationView();
}

if (validationSourceEl) {
  validationSourceEl.addEventListener("change", () => {
    const useColumn = validationSourceEl.value === "column";
    if (validationListWrapEl) validationListWrapEl.classList.toggle("hidden", useColumn);
    if (validationColumnWrapEl) validationColumnWrapEl.classList.toggle("hidden", !useColumn);
  });
}
if (validationCheckBtn) validationCheckBtn.addEventListener("click", runValidation);
if (validationClearBtn) validationClearBtn.addEventListener("click", clearValidation);
if (dvManualSetBtn) dvManualSetBtn.addEventListener("click", applyDvManualRule);
if (dvManualClearBtn) dvManualClearBtn.addEventListener("click", clearDvManualRules);
if (validationShowOnlyEl) {
  validationShowOnlyEl.addEventListener("change", () => {
    validationState.showOnly = validationShowOnlyEl.checked;
    refreshValidationView();
  });
}

// Typy plików dla OTWIERANIA (showOpenFilePicker) — akceptuj oba formaty.
const FSA_FILE_TYPES = [
  {
    description: "Excel, CSV",
    accept: {
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
      "application/vnd.ms-excel.sheet.macroEnabled.12": [".xlsm"],
      "text/csv": [".csv"],
      "text/tab-separated-values": [".tsv"],
    },
  },
];

// Typy dla ZAPISU (showSaveFilePicker) — TYLKO format zgodny z plikiem bazowym.
// Podanie obu (xlsx+xlsm) sprawiało, że mobilny picker (np. Samsung Internet)
// dolepiał .xlsm do pliku z treścią xlsx → plik nie do otwarcia. Jeden typ to wyklucza.
function fsaSaveTypes(ext) {
  if (ext === "xlsm") {
    return [{
      description: "Skoroszyt Excel z makrami",
      accept: { "application/vnd.ms-excel.sheet.macroEnabled.12": [".xlsm"] },
    }];
  }
  return [{
    description: "Skoroszyt Excel",
    accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] },
  }];
}

// Upewnij się, że mamy zgodę na zapis do uchwytu (FSA wymaga aktywacji użytkownika).
async function ensureWritePermission(handle) {
  const opts = { mode: "readwrite" };
  if ((await handle.queryPermission(opts)) === "granted") return true;
  if ((await handle.requestPermission(opts)) === "granted") return true;
  return false;
}

// Buduje bajty pliku wyjściowego. Preferuje ZIP-patch (zachowuje tabele, wykresy,
// style i formuły oryginału); gdy brak oryginału lub patch zawiedzie — fallback do
// XLSX.write (xlsx-js-style), który gubi część elementów, ale zawsze działa.
// Mapa rozwiniętych formuł z workbooka SheetJS: { sheetName: { ref: "A3*10+B2", … } }.
// Potrzebna do „od-dzielania" formuł dzielonych przy zapisie (unshareTouchedGroups) —
// SheetJS przy odczycie poprawnie tłumaczy formuły zależne z grupy shared, więc bierzemy
// gotowe `.f` zamiast samodzielnie przeliczać przesunięcia referencji.
function buildSheetFormulaMaps() {
  const maps = {};
  if (!workbook || !workbook.Sheets || !Array.isArray(workbook.SheetNames)) return maps;
  for (const name of workbook.SheetNames) {
    const sh = workbook.Sheets[name];
    if (!sh) continue;
    const m = {};
    for (const ref in sh) {
      if (ref.charCodeAt(0) === 33) continue; // pomiń metadane "!ref", "!cols" itp.
      const cell = sh[ref];
      if (cell && cell.f) m[ref] = cell.f;
    }
    if (Object.keys(m).length) maps[name] = m;
  }
  return maps;
}

// Złożone pliki, które przeszły zapisem awaryjnym (XLSX.write), choć oryginał miał co stracić: wykresy, obrazy, listy wyboru.
// Zanim trafią do pliku, użytkownik musi o tym wiedzieć (resolveLossySave, downloadWorkbook).
const lossyBytes = new WeakSet();
const hasPartsToLose = (b) => (b[0] === 0x50 && b[1] === 0x4b) || (b[0] === 0xd0 && b[1] === 0xcf); // xlsx albo stary .xls; CSV nie ma czego stracić

/** Plik, którego dotyczy zapis, zapamiętany razem z hasłem przed pierwszym czekaniem. Zapis czeka na odpowiedzi, liczenie, składanie,
 * szyfrowanie i dysk, a w tym czasie może się wczytać inny plik: po każdym czekaniu check() przerywa wtedy zapis i mówi o tym
 * (AbortError, jak przy anulowaniu). */
function saveTarget() {
  const id = swbFileId;
  const name = currentFileName;
  const same = () => id === swbFileId;
  return {
    id, name, same, handle: currentFileHandle, base: workbookBaseName(), password: swbFilePassword,
    check() {
      if (same()) return;
      toast(t("saveFileChanged"), "warning");
      throw new DOMException("Zapis zatrzymany: otwarto inny plik", "AbortError");
    },
  };
}

// Zapisy idą po kolei. Dwa naraz kończyły się w dowolnej kolejności: starsza wersja potrafiła nadpisać nowszą, a aplikacja
// uznawała nowszą za zapisaną; dysk odrzucał też drugi równoległy zapis i pobierała się zbędna kopia ratunkowa.
// Każdy zapis składa plik dopiero, gdy przyjdzie jego kolej, więc ostatni ma zawsze najnowszy stan.
/** @typedef {{ kind: "save" | "as", file: number, epoch: number | null, done: Promise<void> }} SaveRun epoch = która zmiana jest w złożonym pliku */
/** @type {SaveRun | null} */
let saveLast = null; // ostatni w kolejce
/** @type {SaveRun | null} */
let saveActive = null; // ten, który właśnie trwa
/** @param {"save" | "as"} kind @param {() => Promise<void>} work @returns {Promise<void>} */
function queueSave(kind, work) {
  const last = saveLast;
  if (!canFSA && !currentFileHandle) kind = "as"; // Safari: „Zapisz” to też pytanie o nazwę, więc drugie okno byłoby powtórką
  // podwójne ⌘S bez zmiany pomiędzy: poprzedni zapis ma już wszystko (albo dopiero to zbierze), drugi nic by nie dodał
  if (last && last.kind === kind && last.file === swbFileId && (last.epoch === null || last.epoch === dirtyEpoch)) return last.done;
  /** @type {SaveRun} */
  const run = { kind, file: swbFileId, epoch: null, done: Promise.resolve() };
  const target = saveTarget();
  const start = async () => {
    saveActive = run;
    try {
      target.check(); // zapis czekał w kolejce, a „Zapisz” dotyczyło pliku otwartego wtedy, nie teraz
      await work();
    } catch (err) {
      if (err?.name !== "AbortError") throw err;
    } finally {
      saveActive = null;
      if (saveLast === run) saveLast = null;
    }
  };
  saveLast = run;
  run.done = last ? last.done.then(start, start) : start();
  return run.done;
}

// AbortError, bo każdy inny błąd uruchomiłby zapis awaryjny, a ten pobrałby kopię bez pytania.
/** @param {Uint8Array | ArrayBuffer} bytes @param {string | null} password @returns {Promise<Uint8Array | ArrayBuffer>} */
async function sealForSave(bytes, password) {
  if (password === null) return bytes;
  try {
    return await swbSeal(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), password);
  } catch (err) {
    toast(t("passwordSaveFailed"), "error", { details: err?.message });
    log(`Szyfrowanie nie powiodło się, nic nie zapisano: ${err?.message}`, "error");
    throw new DOMException("Nie udało się zaszyfrować pliku", "AbortError");
  }
}

/** @returns {Promise<Uint8Array | ArrayBuffer>} */
async function buildOutputBytes(ext, target = saveTarget()) {
  // Poczekaj na zakończenie aktywnego przeliczenia w Workerze (wyniki + zakresy tablic dynamicznych cell.F).
  if (typeof swbFormulaWhenIdle === "function" && !(await swbFormulaWhenIdle(30000))) toast(t("formulaSaveStillCalc"), "warning");
  target.check();
  // stan, który trafia do pliku (markSavedAfterBuild)
  const build = { epoch: dirtyEpoch, changed: typeof swbChangedBuilt === "function" ? swbChangedBuilt() : undefined };
  if (saveActive) saveActive.epoch = dirtyEpoch;
  const cleanup = typeof swbAnonPendingCleanup !== "undefined" ? swbAnonPendingCleanup : null;
  /** @type {Uint8Array | ArrayBuffer | null} */
  let bytes = null;
  const wasmPatchReady = !!(typeof globalThis !== "undefined" && /** @type {any} */ (globalThis).SWB_XLSX_WASM && /** @type {any} */ (globalThis).SWB_XLSX_WASM.patchXlsxAsync);
  if (originalFileBytes && typeof buildPatchedXlsx === "function" && (typeof JSZip !== "undefined" || wasmPatchReady)) {
    try {
      // grow: dane urosły w dół (nowe wiersze) → tabele, filtry, CF i listy wyboru rosną razem z nimi
      const grow = typeof swbRowGrow !== "undefined" ? swbRowGrow.growInfo() : null;
      const edits = typeof swbFormulaSaveEdits === "function" ? swbFormulaSaveEdits(pendingEdits) : pendingEdits; // + wyniki formuł z ekranu
      bytes = await buildPatchedXlsx(originalFileBytes, edits, buildSheetFormulaMaps(), { grow, layout: pendingLayout });
    } catch (err) {
      log(`ZIP-patch nie powiódł się — zapis przez xlsx-js-style (możliwa utrata tabel/wykresów): ${err?.message}`, "warning");
    }
    target.check();
  }
  const lossy = !bytes && !!originalFileBytes && hasPartsToLose(originalFileBytes);
  if (!bytes) bytes = /** @type {ArrayBuffer} */ (swbFormulaForFile(() => XLSX.write(swbCellsForWrite(workbook), { bookType: ext, type: "array", cellStyles: true })));
  // po anonimizacji „w otwartym pliku” każdy zapis czyści też ślady poza komórkami (anonymize-ui.js)
  if (cleanup) bytes = await swbAnon.cleanOnSave(bytes, cleanup);
  target.check();
  // hasło na samym końcu
  bytes = await sealForSave(bytes, target.password);
  target.check();
  savedBuilds.set(bytes, build);
  if (lossy) lossyBytes.add(bytes);
  return bytes;
}

// Składanie pliku do zapisu ze znakiem pracy. Duży plik blokuje stronę na czas składania (13 MB: ok. 1 s, na wolnym komputerze 3 s),
// więc znak musi zdążyć się narysować przed startem; mały jest gotowy w kilka–kilkadziesiąt ms i nie miga.
const SAVE_SHOW_BYTES = 2e6;
/** @returns {Promise<Uint8Array | ArrayBuffer>} */
async function buildForSave(ext, target) {
  if (document.body.getAttribute("aria-busy") === "true") return buildOutputBytes(ext, target); // znak pracy należy do trwającego wczytywania
  const big = (originalFileBytes?.length || 0) > SAVE_SHOW_BYTES;
  // formuły liczą się w tle, więc strona dalej przyjmuje kliknięcia: zasłona od razu, bez zwłoki
  const calc = typeof swbFormulaBusy === "function" && swbFormulaBusy();
  setLoading(true, t("savingFile"), { mode: "file", ...(big || calc ? { delay: 0 } : {}) });
  const token = _loadingToken;
  try {
    // zegar obok klatek: karta w tle klatek nie dostaje
    if (big) await Promise.race([new Promise((r) => setTimeout(() => requestAnimationFrame(() => setTimeout(r, 0)), 0)), new Promise((r) => setTimeout(r, 300))]);
    return await buildOutputBytes(ext, target);
  } finally {
    if (token === _loadingToken) setLoading(false);
  }
}

const lossyCopyName = (name) => `${name.replace(/\.[^.]+$/, "").replace(/_(edited|kopia)$/, "")}_kopia.xlsx`;
/** @type {{ file: number, handle: FileSystemFileHandle } | null} */
let lossyOriginal = null; // { file, handle } — oryginał po zapisaniu kopii: dalej nie wolno go nadpisać kopią
/** @type {FileSystemFileHandle | null} */
let lossyAcceptedHandle = null; // plik już zapisany awaryjnie za zgodą: kolejny zapis nic więcej nie zabierze

// Pytanie przed zapisem awaryjnym. „copy” | „force” (tylko przy nadpisywaniu) | null = nic nie zapisuj.
/** @param {"overwrite" | "as" | "download"} kind @param {string} name @param {ReturnType<typeof saveTarget>} target */
async function askLossySave(kind, name, target) {
  if (document.querySelector(".app-dialog-lossy")) return null; // drugie „Zapisz” w trakcie składania
  const choice = await appDialog({
    title: t("lossySaveTitle"),
    message: `${t("lossySaveMsg")}\n\n${t(kind === "overwrite" ? "lossySaveOverwrite" : "lossySaveOther", { name: kind === "overwrite" ? name : target.name, copy: lossyCopyName(name) })}`,
    className: "app-dialog-lossy",
    actions: [
      { label: t(kind === "download" ? "lossySaveDownload" : "lossySaveCopy"), value: "copy", kind: "primary" },
      ...(kind === "overwrite" ? [{ label: t("lossySaveForce"), value: "force", kind: "danger" }] : []),
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (choice) target.check();
  return choice;
}

// Zapis awaryjny kopii w wybranym miejscu. false = wskazano oryginał, trzeba zapytać jeszcze raz.
async function saveLossyCopy(data, ext, name, target) {
  if (ext !== "xlsx") data = await buildForSave("xlsx", target); // kopia jest .xlsx, a Excel nie otworzy w niej treści .xlsm
  if (!canFSA) {
    await downloadWorkbook(name, "xlsx", { data, target });
    return true;
  }
  const own = [];
  const original = originalFileBytes; // z tej samej chwili co hasło
  for (const h of new Set([target.handle, lossyOriginal && lossyOriginal.file === target.id ? lossyOriginal.handle : null])) {
    // treść z dysku, bo Chrome opróżnia plik już przy wskazaniu go w oknie zapisu
    if (h) own.push({ h, bytes: await h.getFile().then((f) => f.arrayBuffer()).catch(() => original && sealForSave(original, target.password)) });
  }
  target.check();
  let handle;
  try {
    handle = await window.showSaveFilePicker({ suggestedName: name, types: fsaSaveTypes("xlsx") });
  } catch (err) {
    if (err && err.name === "AbortError") throw err;
    await tryDownloadFallback(name, "xlsx", data, target); // np. za długo od kliknięcia
    return true;
  }
  for (const { h, bytes } of own) {
    if (!(await handle.isSameEntry(h))) continue;
    try {
      await writeBytesToHandle(handle, bytes); // nie `h`: uchwyt z okna otwierania może mieć sam odczyt
      toast(t("lossySaveSameFile"), "warning");
    } catch (err) {
      triggerDownload(h.name, bytes);
      toast(t("lossySaveRestoreFailed"), "error", { details: err?.message });
    }
    return false;
  }
  try {
    await writeBytesToHandle(handle, data);
  } catch {
    await tryDownloadFallback(name, "xlsx", data, target);
    return true;
  }
  toast(t("lossySaveCopied", { name: handle.name || name }), "success");
  if (typeof swbRecent !== "undefined") swbRecent.noteSaved(handle.name, data, handle, target.id);
  if (!target.same()) return true;
  if (currentFileHandle && lossyOriginal?.file !== target.id) lossyOriginal = { file: target.id, handle: currentFileHandle };
  currentFileHandle = handle;
  saveInPlaceConfirmedHandle = handle;
  lossyAcceptedHandle = handle;
  markSavedAfterBuild(data);
  return true;
}

// true = zapisz dalej zwykłą drogą; false = sprawa załatwiona (kopia zapisana albo anulowano).
async function resolveLossySave(kind, data, ext, name, target) {
  for (;;) {
    target.check(); // przy wyborze miejsca mógł się otworzyć inny plik
    const choice = await askLossySave(kind, name, target);
    if (choice === "force") return true;
    if (choice !== "copy" || await saveLossyCopy(data, ext, lossyCopyName(name), target)) return false;
  }
}

// Zapis wprost do uchwytu pliku (nadpisanie w miejscu) bez pobierania.
// Dane owijamy w Blob — write(Blob) jest szerzej wspierane niż write(Uint8Array)
// (niektóre implementacje FSA, np. Samsung Internet, zapisywały 0 B z surowego bufora).
// Bez sprawdzania, czy otwarty jest jeszcze ten sam plik: `data` jest już złożone, a uchwyt należy do tego samego pliku.
async function writeBytesToHandle(handle, data) {
  const writable = await handle.createWritable();
  try {
    await writable.write(new Blob([data]));
  } catch (err) {
    try { await writable.abort(); } catch { /* strumień i tak już zamknięty */ }
    throw err;
  }
  await writable.close();
}
// Zapisany plik `target` leży na dysku pod `handle`. Gdy otwarty jest już inny, jego stanu, uchwytu ani wpisu na liście nie ruszamy;
// zapisaną wersję dostaje wpis tego pliku, który się zapisał (target.id).
function noteSavedToHandle(target, handle, data) {
  const name = handle.name || target.name;
  if (typeof swbRecent !== "undefined") swbRecent.noteSaved(handle.name, data, handle, target.id); // „Ostatnio otwierane” = zapisana wersja
  if (target.same()) {
    markSavedAfterBuild(data);
    toast(t("fileSaved"), "success");
  } else toast(t("savedOtherFile", { name }), "success");
  log(`Zapisano plik: ${name}`, "success");
}

// Pobranie pliku (fallback dla przeglądarek bez FSA, np. iOS Safari / Firefox).
// opts.toastKey / opts.toastType pozwalają dać inny komunikat, gdy pobranie jest
// ratunkiem po nieudanym zapisie w miejscu (a nie zwykłym "Zapisz jako…"); opts.data = plik już złożony.
async function downloadWorkbook(name, ext, opts = {}) {
  const target = opts.target || saveTarget();
  let data = opts.data || await buildForSave(ext, target);
  if (!opts.data && lossyBytes.has(data)) {
    if (!(await askLossySave("download", name, target))) return;
    name = lossyCopyName(name);
    if (ext !== "xlsx") data = await buildForSave("xlsx", target);
  }
  triggerDownload(name, data);
  if (typeof swbRecent !== "undefined") swbRecent.noteSaved(name, data, null, target.id);
  if (target.same()) markSavedAfterBuild(data); // ratunkowa kopia mogła powstać już po otwarciu innego pliku
  toast(t(opts.toastKey || "fileSaved"), opts.toastType || "success");
  log(`Zapisano plik: ${name}`, "success");
}

function triggerDownload(name, data) {
  const blob = new Blob([data], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  document.body.appendChild(link);
  link.click();
  link.remove();
  // Nie od razu: Safari (iPhone/iPad — zapis bez File System Access) potrafi przerwać
  // pobieranie, gdy adres zniknie w tym samym zadaniu co kliknięcie (jak w Documents Workbench).
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function workbookBaseName() {
  return currentFileName ? currentFileName.replace(/\.[^.]+$/, "") : "excel-workbench";
}

// Ratunkowe pobranie kopii, gdy zapis przez FSA zawiódł (np. wadliwa implementacja
// na Samsung Internet dająca plik 0 B). Pobranie działa na każdej przeglądarce Chromium,
// więc użytkownik dostaje działający plik zamiast błędu. Bez regresji na Chrome/iPad
// (uruchamia się tylko w gałęzi błędu zapisu w miejscu).
// data: plik złożony przed błędem — bez drugiego składania i drugiego pytania o ślady po anonimizacji.
// name i target: z chwili kliknięcia „Zapisz”, bo w międzyczasie mógł się otworzyć inny plik. Złożony plik wtedy i tak pobieramy.
async function tryDownloadFallback(name, ext, data, target) {
  try {
    if (!data) target.check();
    log("Zapis w miejscu nie powiódł się — pobieram kopię pliku.", "warning");
    await downloadWorkbook(name, ext, {
      toastKey: "saveFellBackToDownload",
      toastType: "warning",
      data,
      target,
    });
  } catch (err) {
    if (err && err.name === "AbortError") return;
    toast(t("saveFailed"), "error", { details: err?.message });
    log("Blad przy zapisie pliku.", "error");
  }
}

// "Zapisz": nadpisz oryginał w miejscu (FSA). Przy braku uchwytu — picker zapisu;
// bez FSA — fallback do "Zapisz jako…" (pobranie).
// Ostrzeżenie o nadpisaniu w miejscu pokazujemy raz na uchwyt pliku w tej sesji
// (nie przy każdym Ctrl/⌘+S) — śledzimy to przez saveInPlaceConfirmedHandle.
/** @type {FileSystemFileHandle | null} */
let saveInPlaceConfirmedHandle = null;
/** Zachowany uchwyt z cichego wznowienia (gdy zgoda po restarcie Chrome była „prompt”): przy pierwszym
 * kliknięciu „Zapisz” prosimy o zgodę i sprawdzamy odcisk oryginału przed nadpisaniem.
 * @type {FileSystemFileHandle | null} */
let swbPendingFileHandle = null;
/** @type {{ size: number, lastModified: number } | null} */
let swbPendingFileStamp = null;
function saveWorkbook() { return queueSave("save", saveWorkbookNow); }
async function saveWorkbookNow() {
  if (!isXlsxAvailable(true)) return;
  if (!workbook) {
    toast(t("noFileToSave"), "warning");
    return;
  }
  // Ciche wznowienie zachowało uchwyt bez aktywnej zgody — teraz mamy gest użytkownika („Zapisz”).
  if (!currentFileHandle && swbPendingFileHandle) {
    const pendingHandle = /** @type {any} */ (swbPendingFileHandle);
    const pendingStamp = swbPendingFileStamp;
    const target = saveTarget();
    try {
      if (typeof pendingHandle.requestPermission === "function" && (await pendingHandle.requestPermission({ mode: "readwrite" })) === "granted") {
        target.check();
        const f = await pendingHandle.getFile();
        target.check();
        if (pendingStamp && (f.size !== pendingStamp.size || f.lastModified !== pendingStamp.lastModified)) {
          toast(t("draftOriginalChanged", { name: target.name }), "warning");
          swbPendingFileHandle = null;
          swbPendingFileStamp = null;
        } else {
          currentFileHandle = pendingHandle;
          swbPendingFileHandle = null;
          swbPendingFileStamp = null;
        }
      } else {
        swbPendingFileHandle = null;
        swbPendingFileStamp = null;
      }
    } catch (err) {
      if (err && err.name === "AbortError") return;
      swbPendingFileHandle = null;
      swbPendingFileStamp = null;
    }
  }
  // Nadpisanie istniejącego uchwytu (oryginalny plik otwarty przez FSA lub wybrany wcześniej).
  if (currentFileHandle) {
    const handle = currentFileHandle;
    const target = saveTarget();
    const handleName = handle.name || target.name || "";
    const ext = handleName.toLowerCase().endsWith(".xlsm") ? "xlsm" : "xlsx";
    /** @type {Uint8Array | ArrayBuffer | null} */
    let data = null;
    try {
      if (handle !== saveInPlaceConfirmedHandle) {
        if (!(await appConfirm(t("saveInPlaceWarn"), { title: t("saveInPlaceTitle"), okLabel: t("saveInPlaceOk") }))) return;
        target.check();
        saveInPlaceConfirmedHandle = handle;
      }
      if (ext === "xlsm") {
        if (!(await confirmXlsmSave())) return;
        target.check();
      }
      const allowed = await ensureWritePermission(handle);
      target.check();
      if (!allowed) {
        toast(t("savePermissionDenied"), "warning");
        return;
      }
      data = await buildForSave(ext, target);
      if (lossyBytes.has(data) && handle !== lossyAcceptedHandle) {
        if (!(await resolveLossySave("overwrite", data, ext, handleName, target))) return;
        lossyAcceptedHandle = handle;
      }
      await writeBytesToHandle(handle, data);
      noteSavedToHandle(target, handle, data);
    } catch (err) {
      if (err && err.name === "AbortError") return;
      await tryDownloadFallback(`${target.base}.${ext}`, ext, data, target); // np. Samsung Internet: ratuj pobraniem kopii
    }
    return;
  }
  // Brak uchwytu: picker zapisu, a bez FSA pobranie kopii. Bez kolejki, bo to dalszy ciąg tego samego zapisu.
  await saveWorkbookAsNow();
}

// Modal nazwy pliku dla fallbacku "Zapisz jako…" bez FSA (zamiast window.prompt,
// który łamie dark mode i wygląda obco na iPadzie, gdzie reszta appki ma dedykowany UX).
const saveAsModalEl = /** @type {HTMLElement} */ (document.getElementById("saveAsModal"));
const saveAsFormEl = document.getElementById("saveAsForm");
const saveAsNameInputEl = /** @type {HTMLInputElement} */ (document.getElementById("saveAsNameInput"));
/** @type {((name: string | null) => void) | null} */
let saveAsResolve = null;
/** @type {Element | null} */
let saveAsOpenerEl = null;

function closeSaveAsModal(result) {
  if (!saveAsModalEl) return;
  saveAsModalEl.classList.add("hidden");
  swbFocusBack(saveAsOpenerEl, "heroSaveBtn", "rbFileBtn");
  if (saveAsResolve) {
    const resolve = saveAsResolve;
    saveAsResolve = null;
    resolve(result);
  }
}

function getSaveAsModalFocusables() {
  const modalContent = saveAsModalEl.querySelector(".modal-content");
  if (!modalContent) return [];
  return /** @type {HTMLElement[]} */ (Array.from(modalContent.querySelectorAll("button:not([tabindex^='-']):not([disabled]), input:not([type=hidden]), select, [tabindex]:not([tabindex^='-'])"))
    .filter((el) => !el.closest(".hidden")));
}

function handleSaveAsModalKeydown(e) {
  if (saveAsModalEl.classList.contains("hidden")) return;
  if (e.key === "Escape") {
    e.preventDefault();
    closeSaveAsModal(null);
    return;
  }
  if (e.key === "Tab") {
    const focusables = getSaveAsModalFocusables();
    if (focusables.length === 0) return;
    const idx = focusables.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (idx === -1) return;
    if (e.shiftKey && idx === 0) {
      e.preventDefault();
      focusables[focusables.length - 1].focus();
    } else if (!e.shiftKey && idx === focusables.length - 1) {
      e.preventDefault();
      focusables[0].focus();
    }
  }
}

function promptSaveAsName(defaultName) {
  if (!saveAsModalEl || !saveAsNameInputEl) return Promise.resolve(null);
  return new Promise((resolve) => {
    saveAsResolve = resolve;
    saveAsOpenerEl = document.activeElement;
    saveAsNameInputEl.value = defaultName || "";
    saveAsModalEl.classList.remove("hidden");
    requestAnimationFrame(() => {
      saveAsNameInputEl.focus();
      saveAsNameInputEl.select();
    });
  });
}

if (saveAsModalEl) {
  saveAsModalEl.addEventListener("click", (e) => { if (e.target === saveAsModalEl) closeSaveAsModal(null); });
  saveAsModalEl.addEventListener("keydown", handleSaveAsModalKeydown);
  const closeSaveAsModalBtn = document.getElementById("closeSaveAsModal");
  const cancelSaveAsModalBtn = document.getElementById("cancelSaveAsModal");
  if (closeSaveAsModalBtn) closeSaveAsModalBtn.addEventListener("click", () => closeSaveAsModal(null));
  if (cancelSaveAsModalBtn) cancelSaveAsModalBtn.addEventListener("click", () => closeSaveAsModal(null));
  if (saveAsFormEl) {
    saveAsFormEl.addEventListener("submit", (e) => {
      e.preventDefault();
      closeSaveAsModal(saveAsNameInputEl.value);
    });
  }
}

// "Zapisz jako…": z FSA otwiera picker (i zapamiętuje uchwyt); bez FSA — pobranie kopii.
function saveWorkbookAs() { return queueSave("as", saveWorkbookAsNow); }
async function saveWorkbookAsNow() {
  if (!isXlsxAvailable(true)) return;
  if (!workbook) {
    toast(t("noFileToSave"), "warning");
    return;
  }
  const target = saveTarget();
  const base = target.base;
  const defaultExt = currentFileName && currentFileName.toLowerCase().endsWith(".xlsm") ? "xlsm" : "xlsx";

  if (canFSA) {
    // pytanie o makra przed wyborem miejsca: Chrome opróżnia wskazany plik już przy wyborze, więc „Anuluj” po nim zostawiało pusty plik
    if (defaultExt === "xlsm" && !(await confirmXlsmSave())) return;
    /** @type {Uint8Array | ArrayBuffer | null} */
    let data = null;
    try {
      target.check();
      // Plik składamy przed wyborem miejsca (z tego samego powodu): błąd składania nie zostawia pustego pliku. Okno wyboru wymaga
      // świeżego kliknięcia (Chrome: do 5 s), więc tylko po dłuższym składaniu prosimy o nie jeszcze raz.
      // Format = ten, który podaliśmy pickerowi (zgodny z plikiem bazowym).
      // Nie czytamy handle.name, bo mobilne pickery potrafią dolepić zły sufiks.
      data = await buildForSave(defaultExt, target);
      if (lossyBytes.has(data)) {
        await resolveLossySave("as", data, defaultExt, `${base}.${defaultExt}`, target);
        return;
      }
      if (navigator.userActivation && !navigator.userActivation.isActive && !(await appConfirm(t("saveReadyMsg"), { title: t("saveReadyTitle"), okLabel: t("saveReadyOk") }))) return;
      target.check();
      const handle = await window.showSaveFilePicker({
        suggestedName: `${base}.${defaultExt}`,
        types: fsaSaveTypes(defaultExt),
      });
      // Bez check(): Chrome opróżnił wskazany plik już przy wyborze, a `data` to na pewno ten plik, dla którego wybrano miejsce.
      await writeBytesToHandle(handle, data);
      if (target.same()) {
        currentFileHandle = handle;
        saveInPlaceConfirmedHandle = handle; // user świadomie wybrał tę lokalizację — kolejny Ctrl/⌘+S nie pyta ponownie
      }
      noteSavedToHandle(target, handle, data);
    } catch (err) {
      if (err && err.name === "AbortError") return;
      // np. Samsung Internet: ratuj pobraniem
      await tryDownloadFallback(`${base}.${defaultExt}`, defaultExt, data, target);
    }
    return;
  }

  // Fallback bez FSA: zapytaj o nazwę (własny modal, nie window.prompt) i pobierz kopię.
  const nameRaw = await promptSaveAsName(`${base}${currentFileIsNew ? "" : "_edited"}.xlsx`);
  if (!nameRaw) return;
  let name = nameRaw.trim();
  if (!name) return;
  if (!/\.(xlsx|xlsm)$/i.test(name)) {
    name = `${name}.xlsx`;
  }
  const ext = name.toLowerCase().endsWith(".xlsm") ? "xlsm" : "xlsx";
  try {
    target.check();
    if (ext === "xlsm" && !(await confirmXlsmSave())) return;
    await downloadWorkbook(name, ext, { target });
  } catch (err) {
    if (!err || err.name !== "AbortError") throw err;
  }
}

// Zapis .xlsm: makra mogą przepaść — pytanie z wyraźnym skutkiem (własne okno, nie confirm()).
function confirmXlsmSave() {
  return appConfirm(t("xlsmConfirm"), { title: t("xlsmConfirmTitle"), okLabel: t("dlgSave") });
}

// „Otwórz plik…”: okno z uchwytem, a gdzie go nie ma, zwykłe pole pliku.
function swbPickFile() {
  if (canOpenFSA) openWorkbookViaFsa();
  else fileInput.click();
}

// Plik nie oddał treści: zniknął, zmienił się albo czeka na pobranie z chmury.
/** @param {string} name @param {any} e */
function swbFileNoAnswer(name, e) {
  log(`Odczyt pliku: ${e?.message || e}`, "error");
  toast(t("fileNoAnswer", { name }), "error", { action: t("openFileBtn"), onAction: swbPickFile });
}

// Otwarcie pliku przez File System Access API — daje uchwyt do zapisu w miejscu.
// Arkusz otwiera się od razu (openDefaultSheet) — dawny „przewodnik” do wyboru arkusza
// i przycisku „Wczytaj” (guideToSheetConfig) nie jest już potrzebny.
async function openWorkbookViaFsa() {
  if (!canOpenFSA) return;
  /** @type {FileSystemFileHandle | null} */
  let handle = null;
  /** @type {File | null} */
  let file = null;
  /** @type {AbortSignal | undefined} */
  let signal;
  try {
    [handle] = await window.showOpenFilePicker({
      types: FSA_FILE_TYPES,
      multiple: false,
    });
    if (!handle) return;
    signal = swbOpenStart();
    const busy = setLoading(true, t("loadingFile"), { mode: "file" });
    try { file = await swbReadHandle(handle, SWB_OPEN_LIMITS.read, signal); } finally { endLoading(busy); }
  } catch (err) {
    if (err && err.name === "AbortError") return;
    if (handle && (err?.name === "TimeoutError" || err?.name === "NotReadableError")) { swbFileNoAnswer(handle.name, err); return; }
    // Picker FSA mimo wszystko zawiódł (np. podgląd w aplikacji / webview: okno wyboru
    // otwiera się, ale po wyborze zwraca błąd) — cofnij się do natywnego <input>.
    log(`FSA picker niedostępny (${(err && err.name) || "błąd"}) — fallback do natywnego wyboru pliku.`, "warning");
    fileInput.click();
    return;
  }
  // Wczytanie POZA try wyboru: błąd przy otwieraniu pliku nie może wyglądać jak awaria
  // okna wyboru (dawniej taki błąd otwierał drugi wybór pliku — w kółko).
  if (await handleFile(file, handle, { signal })) openDefaultSheet();
}

// Pole pliku NIE może mieszkać w panelu bocznym: schowany panel jest `inert`, a wtedy
// przeglądarka gubi wybór pliku z okna (zapasowa ścieżka po nieudanym FSA nic nie
// wczytywała — 2026-10-10, panel domyślnie schowany przy pasku ikon). Strefa
// upuszczania zostaje etykietą tego pola przez `for`.
if (fileInput && dropZone && dropZone.contains(fileInput)) {
  /** @type {HTMLLabelElement} */ (dropZone).htmlFor = "fileInput";
  fileInput.classList.add("file-input-global");
  document.body.appendChild(fileInput);
}

fileInput.addEventListener("change", async (e) => {
  const input = /** @type {HTMLInputElement} */ (e.target);
  if (await handleFile(input.files?.[0])) openDefaultSheet();
  else input.value = ""; // ten sam plik pobrany jeszcze raz musi dać się wybrać ponownie
});

if (loadSampleBtn) {
  loadSampleBtn.addEventListener("click", loadSampleFile);
}

// Drugi filtr tekstowy: domyślnie ukryty, odsłaniany przyciskiem "+ Dodaj drugi filtr".
const addFilter2Btn = document.getElementById("addFilter2Btn");
const removeFilter2Btn = document.getElementById("removeFilter2Btn");
const filter2Block = document.getElementById("filter2Block");
function setSecondFilterVisible(show) {
  if (filter2Block) filter2Block.classList.toggle("hidden", !show);
  if (addFilter2Btn) addFilter2Btn.classList.toggle("hidden", show);
}
if (addFilter2Btn) {
  addFilter2Btn.addEventListener("click", () => {
    setSecondFilterVisible(true);
    if (searchQuery2El) searchQuery2El.focus();
  });
}
if (removeFilter2Btn) {
  removeFilter2Btn.addEventListener("click", () => {
    if (searchQuery2El) searchQuery2El.value = "";
    if (filterMode2El) filterMode2El.value = "contains";
    if (filterEmptyMode2El) filterEmptyMode2El.value = "all";
    if (filterNegate2El) filterNegate2El.checked = false;
    if (filterOperators2El) filterOperators2El.checked = false;
    columnSelections.filter2.clear();
    updateColumnSummary();
    updateFilterBadge();
    setSecondFilterVisible(false);
  });
}

let sheetLoadSeq = 0;
let sheetViewSeq = 0; // ostatnie wczytanie, po którym arkusz ma już swój widok (drafts.js)
/** @type {string | null} */
let sheetLoadedName = null; // arkusz, którego wczytanie DOBIEGŁO końca (qsApplyOnSheet)
loadBtn.addEventListener("click", () => {
  if (!isXlsxAvailable(true)) return;
  if (!workbook) {
    toast(t("chooseFileFirst"), "warning");
    log("Najpierw wybierz plik.", "warn");
    return;
  }
  setLoading(true, t("loadingSheet"), { mode: "skeleton" });
  // Ostatnie kliknięcie wygrywa: automatyczne otwarcie arkusza i ręczne „Wczytaj” tuż po
  // nim nie mogą się przeplatać (starsze, wolniejsze wczytanie nadpisałoby nowsze).
  const loadSeq = ++sheetLoadSeq;
  setTimeout(async () => {
    try {
      if (loadSeq !== sheetLoadSeq) return;
      const sheetName = sheetSelect.value;
      const sheet = workbook?.Sheets[sheetName];
      if (!sheet) {
        toast(t("noSheet"), "error");
        log("Brak arkusza.", "error");
        return;
      }
      swbViews.save(); // zanim zmieni się bieżący arkusz
      applyAutoHeaderRowIfEnabled();
      const headerRow = Math.max(1, parseInt(headerRowEl.value || "1", 10));
      flushCellEditor(); // otwarty wpis należy do poprzedniego arkusza
      swbHeldRedraw = null;
      swbMergeLane = null;
      currentHeaderRow = headerRow;
      if (!Number.isFinite(aggregationWorkbenchState.customHeaderRow) || aggregationWorkbenchState.customHeaderRow < 1 || aggregationWorkbenchState.headerRowChoice === "auto") {
        aggregationWorkbenchState.customHeaderRow = headerRow;
      }
      currentSheetName = sheetName;
      updateSheetTabActive(sheetName);
      if (typeof appFrame !== "undefined") appFrame.syncFile();
      const data = await buildRowsAsync(sheet, headerRow, workbook);
      if (loadSeq !== sheetLoadSeq) return; // w międzyczasie kliknięto inny arkusz
      currentHeaders = data.headers;
      // Limit wierszy dobrany do zmierzonej szybkości urządzenia (chyba że wpisany ręcznie).
      if (typeof renderBudget !== "undefined") renderBudget.applyToSheet(currentHeaders.length);
      currentStartCol = data.startCol || 0;
      restoreSheetFreeze(sheetName, currentStartCol); // blokada per arkusz, zanim tabela się narysuje
      currentMerges = Array.isArray(data.merges) ? data.merges : [];
      currentHeaderStyles = Array.isArray(data.headerStyles) ? data.headerStyles : [];
      currentSheetColWidths = Array.isArray(data.colWidths) ? data.colWidths : [];
      currentSheetRowHeights = data.rowHeights || {};
      // Domyślna wysokość z pliku tylko w arkuszu, który MA własne wysokości wierszy (część wierszy
      // 15 pt, reszta bez „ht” — „bazy”): wtedy całość jak w Excelu. Arkusz bez nich zostaje
      // w gęstości apki (inaczej każdy plik robił się nagle gęsty, a „Gęstość” przestawała działać).
      // Liczy się pierwsze wczytanie arkusza z pliku: wiersz przeciągnięty w aplikacji ani ukryty nie robi z niego arkusza z wysokościami.
      if (!sheetOwnRowHeights.has(sheetName)) {
        const dragged = pendingLayout[sheetName]?.rows || {};
        sheetOwnRowHeights.set(sheetName, Object.entries(currentSheetRowHeights).some(([r, m]) => !m.hidden && !(r in dragged) && toPixelHeight(m)));
      }
      currentSheetHasRowHeights = !!sheetOwnRowHeights.get(sheetName);
      currentSheetDefaultRowPt = currentSheetHasRowHeights
        ? (currentSheetViewBySheet.get(sheetName) || {}).defaultRowPt || 0 : 0;
      currentSheetStats = data.stats || null;
      if (typeof cfmtOverlayRows === "function") cfmtOverlayRows(data.rows);
      baseRows = markSubheaderRows(data.rows, data.merges);
      const kpiData = collectKpiEntries(sheet, headerRow);
      currentKpiEntries = Array.isArray(kpiData?.entries) ? kpiData.entries : [];
      currentKpiAnchorRow = Number(kpiData?.anchorRow) || headerRow;
      currentColumnProfiles = []; // liczone leniwie z viewRows (ensureColumnProfilesFresh) — reaguje na filtr
      currentSections = detectSections(sheet, headerRow, data);
      currentRepeatingBlocks = detectRepeatingBlocks(sheet, headerRow, data);
      // Nowy arkusz = nowy model bloków: zapomnij stare tryby auto i przelicz role kolumn.
      if (typeof smartInvalidateModel === "function") {
        smartInvalidateModel();
        resetSmartFilterState();
      }
      currentFormulaEntries = collectFormulaEntries(sheet, data, headerRow);
      if (!canUseLongView()) tableViewMode = "wide";
      viewRows = baseRows.slice();
      // Kolumny wyliczane (#6/#7): świeży arkusz → wyzeruj licznik i przelicz wirtualne
      // kolumny PRZED populacją selectów, żeby od razu były widoczne w sort/filtr/picker.
      if (typeof dcResetForNewSheet === "function") {
        dcResetForNewSheet();
        applyDerivedColumns({ silent: true });
      }
      filtersCommitted = false;
      multiSortState = [];
      sortState = { col: "", dir: "asc" };
      manualColumnWidths = {};
      manualRowHeights = {};
      columnSelections.filter1.clear();
      columnSelections.filter2.clear();
      columnSelections.date.clear();
      updateColumnSummary();
      updateFilterBadge();
      populateSortColumnSelect();
      populateEditColumnSelect();
      resetValidationUi(); // nowy arkusz → zacznij walidację od zera (nie filtruj po starej regule)
      populateValidationColumns();
      sheetViewSeq = loadSeq;
      swbViews.load(sheetName); // szukanie, filtry i sortowanie TEGO arkusza (filter-bar.js), zanim cokolwiek się narysuje
      withSceneTransition(() => {
        // Zwiń wysoki panel „Plik i arkusz" W TYM SAMYM przebiegu co render tabeli.
        // Wcześniej robił to setTimeout(…,100) PO paint → otwarty sidebar skakał o ~400px
        // (panel jest wysoki), dając duży layout shift (CLS ~0.5 na mobile), zwłaszcza gdy
        // analiza trwała >0,5s i skok wypadał poza oknem wykluczenia po inpucie. Teraz collapse
        // jest częścią tej samej mutacji DOM: fallback = jeden layout (brak skoku), View
        // Transitions = płynny morf transformem (nie liczy się do CLS).
        const panelFileSheet = document.getElementById("panel-file-sheet");
        if (panelFileSheet) panelFileSheet.removeAttribute("open");
        applyExcelSheetZoom(sheetName); // przed rysowaniem — bez drugiego renderu
        scheduleViewRefresh({ table: true, analyses: true, formula: true, sync: true });
      });
      // „Niezapisane” zostaje, jakie było: arkusz to tylko widok pliku. Liczone tu od nowa z poprawek gasło po zapisie i Cofnij
      // (a szkic znikał), a po samym zapisie wracało.
      if ((currentSheetStats?.trimmedColumns || 0) > 0) {
        log(`Przycięto puste kolumny poza realnym zakresem danych: ${data.stats.trimmedColumns}`, "info");
      }
      if (currentSheetStats?.duplicateHeaderCount) {
        toast(t("duplicatedHeaders", { count: currentSheetStats.duplicateHeaderCount }), "warning");
      }
      // Ponowne wczytanie układu po dodaniu kolumny (row-grow.js): bez dymka i bez skoku do widoku
      // startowego z Excela — użytkownik zostaje tam, gdzie był.
      const quietReload = typeof swbRowGrow !== "undefined" && swbRowGrow.isQuietReload();
      // Jedno zbiorcze powiadomienie (toast() scala je z „Plik wczytany” sprzed chwili).
      if (!quietReload) toast(t("sheetLoadedRows", { sheet: sheetName, rows: formatRowCount(baseRows.length) }), "success");
      log(`Wczytano arkusz: ${sheetName}`, "success");
      if (!quietReload) requestAnimationFrame(() => applyExcelStartView(sheetName));
      sheetLoadedName = sheetName;
    } finally {
      // wczytanie wyprzedzone przez nowsze nie gasi JEGO wskaźnika ładowania
      if (loadSeq === sheetLoadSeq) setLoading(false);
    }
  }, 50);
});

applyFilterBtn.addEventListener("click", () => {
  if (!currentHeaders.length) return;
  // Świadomy „Filtruj" z sidebara = deterministyczne filtrowanie wierszy: zdejmij
  // tryby szybkiego szukania (zaznacz/cells), żeby się nie „lepiły" i nie blokowały ukrywania.
  quickSearchHighlightMode = false;
  quickSearchCellsMode = false;
  quickSearchFilterCellsMode = false;
  filtersCommitted = true;
  swbPinnedRows = null; // świadome filtrowanie: wstawione puste wiersze już nie wiszą
  applyFilters();
  sortRows();
  scheduleViewRefresh({ table: true, analyses: true, filterBadge: true });
  toast(t("filtersApplied"), "info");
});

function applyQuickSearch() {
  if (!currentHeaders.length) return;
  let value = "";
  if (quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden") && quickSearchPopupInput) value = quickSearchPopupInput.value;
  else if (quickSearchEl) value = quickSearchEl.value;
  else value = searchQueryEl.value || "";
  const popupActive = quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden");

  // Odczytaj tryb akcji: filtruj (ukryj niepasujące) / zaznacz (wyróżnij wiersze) /
  // cells (pokaż wszystkie, podświetl KOMÓRKI) / filter-cells (filtruj wiersze ORAZ
  // podświetl pasujące komórki w pozostałych).
  const actionEl = (popupActive && quickSearchPopupActionEl) ? quickSearchPopupActionEl : quickSearchActionEl;
  const action = actionEl ? actionEl.value : "filter";
  quickSearchHighlightMode = action === "highlight";
  quickSearchCellsMode = action === "cells";
  quickSearchFilterCellsMode = action === "filter-cells";
  if (action === "filter" || action === "filter-cells") filtersCommitted = true;

  // Odczytaj i synchronizuj checkbox operatorów
  const operatorsEl = (popupActive && quickSearchPopupOperatorsEl) ? quickSearchPopupOperatorsEl : quickSearchOperatorsEl;
  quickSearchOperatorsEnabled = operatorsEl ? operatorsEl.checked : false;
  if (filterOperatorsEl) filterOperatorsEl.checked = quickSearchOperatorsEnabled;
  if (quickSearchOperatorsEl) quickSearchOperatorsEl.checked = quickSearchOperatorsEnabled;
  if (quickSearchPopupOperatorsEl) quickSearchPopupOperatorsEl.checked = quickSearchOperatorsEnabled;

  // Synchronizuj oba selecty akcji
  if (quickSearchActionEl && actionEl) quickSearchActionEl.value = actionEl.value;
  if (quickSearchPopupActionEl && actionEl) quickSearchPopupActionEl.value = actionEl.value;

  if (quickSearchPopupInput) quickSearchPopupInput.value = value;
  if (quickSearchEl) quickSearchEl.value = value;
  searchQueryEl.value = value;
  if (typeof rememberQsQuery === "function") rememberQsQuery(value);
  swbPinnedRows = null;
  applyFilters();
  sortRows();
  // Delikatny feedback przeliczenia: filtrowanie przestawia/odsłania wiersze → FLIP;
  // „zaznacz" zostawia wiersze w miejscu → łagodny puls trafień; „cells" pokazuje
  // wszystkie wiersze (bez przestawiania) → bez FLIP-a.
  if (quickSearchHighlightMode) animateMatchPulseNextRender = true;
  else if (!quickSearchCellsMode) flipNextRender = true;
  scheduleViewRefresh({ table: true, analyses: true, filterBadge: true });
  closeQuickSearchPopup();
}

// ── Segmenty zamiast <select> na dotyku (iPad) ──────────────────────────────
// Problem: na iPadzie sam fokus klawiatury na <select> otwiera systemowy picker
// i nie da się tego przechwycić — to zachowanie iPadOS, nie zdarzenie DOM.
// Rozwiązanie: na urządzeniach dotykowych pokazujemy grupę segmentów (role=radiogroup),
// a <select> zostaje w DOM jako JEDYNE źródło stanu — dzięki temu commitQuickSearch,
// getNormalizedSelectValue, tłumaczenia opcji i cała reszta działają bez zmian.
// Zachowanie klawiatury: cała grupa to JEDEN przystanek Tab (roving tabindex),
// wybór strzałkami — czyli tyle samo Tabów co <select>, tylko bez pickera.
function buildSegmentedFor(select) {
  if (!select || !select.parentElement) return null;
  let group = select.nextElementSibling;
  if (!group || !group.classList.contains("seg-group")) {
    group = document.createElement("div");
    group.className = "seg-group";
    group.setAttribute("role", "radiogroup");
    select.insertAdjacentElement("afterend", group);
    group.addEventListener("keydown", (e) => {
      const opts = Array.from(group.querySelectorAll('[role="radio"]'));
      const i = opts.indexOf(document.activeElement);
      if (i < 0) return;
      /** @type {number | null} */ let next = null;
      if (e.key === "ArrowRight" || e.key === "ArrowDown") next = (i + 1) % opts.length;
      if (e.key === "ArrowLeft" || e.key === "ArrowUp") next = (i - 1 + opts.length) % opts.length;
      if (next === null) return;
      e.preventDefault();
      e.stopPropagation(); // nie oddawaj strzałek liście wyników ani tabeli
      selectSegment(select, group, next, { focus: true });
    });
    group.addEventListener("click", (e) => {
      const btn = e.target.closest('[role="radio"]');
      if (!btn) return;
      const opts = Array.from(group.querySelectorAll('[role="radio"]'));
      selectSegment(select, group, opts.indexOf(btn), { focus: true });
    });
    // Zmiana wartości z zewnątrz (np. synchronizacja obu pasków) → odśwież segmenty.
    select.addEventListener("change", () => syncSegmentedFrom(select));
  }
  group.setAttribute("aria-label", select.getAttribute("aria-label") || "");
  const cap = select.getAttribute("aria-labelledby");
  if (cap) group.setAttribute("aria-labelledby", cap);
  const frag = document.createDocumentFragment();
  Array.from(select.options).forEach((opt) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.setAttribute("role", "radio");
    btn.dataset.value = opt.value;
    btn.textContent = opt.textContent;
    btn.tabIndex = -1; // roving: jedynka trafi na zaznaczony w syncSegmentedFrom
    frag.appendChild(btn);
  });
  group.replaceChildren(frag);
  select.classList.add("has-seg-replacement");
  syncSegmentedFrom(select);
  return group;
}

function selectSegment(select, group, index, options = {}) {
  const opts = Array.from(group.querySelectorAll('[role="radio"]'));
  if (index < 0 || index >= opts.length) return;
  select.value = opts[index].dataset.value;
  syncSegmentedFrom(select);
  if (options.focus) opts[index].focus();
  select.dispatchEvent(new Event("change", { bubbles: true }));
}

function syncSegmentedFrom(select) {
  const group = select?.nextElementSibling;
  if (!group || !group.classList.contains("seg-group")) return;
  const opts = Array.from(group.querySelectorAll('[role="radio"]'));
  let activeIdx = opts.findIndex((o) => o.dataset.value === select.value);
  if (activeIdx < 0) activeIdx = 0;
  opts.forEach((o, i) => {
    o.setAttribute("aria-checked", i === activeIdx ? "true" : "false");
    o.tabIndex = i === activeIdx ? 0 : -1;
  });
}

// Odbudowa po zmianie języka: etykiety segmentów pochodzą z <option>.
function refreshQuickSearchSegments() {
  [quickSearchPopupActionEl].forEach((sel) => {
    if (sel) buildSegmentedFor(sel);
  });
}

// ── Okno szybkiego szukania: otwieranie/zamykanie z obsługą fokusu ──────────
// Jedno miejsce zamiast pięciu rozsypanych `classList.add/remove("hidden")` —
// dzięki temu okno zawsze pamięta, skąd je otwarto, i tam oddaje fokus po zamknięciu.
/** @type {HTMLElement | null} */
let lastQsPopupTriggerEl = null;

function qsPopupFocusables() {
  if (!quickSearchPopupEl) return [];
  return /** @type {HTMLElement[]} */ (Array.from(quickSearchPopupEl.querySelectorAll(
    "button:not([disabled]), input:not([type=hidden]):not([disabled]), select:not([disabled]), textarea:not([disabled])"
  // tabIndex < 0 odsiewa pozycje listy wyników — te obsługujemy strzałkami, nie Tabem.
  ))).filter((el) => el.tabIndex >= 0 && (el.offsetParent !== null || getComputedStyle(el).position === "fixed"));
}

function openQuickSearchPopup() {
  if (!quickSearchPopupEl || !quickSearchPopupInput) return false;
  const active = /** @type {HTMLElement | null} */ (document.activeElement);
  lastQsPopupTriggerEl = (active && active !== document.body && !quickSearchPopupEl.contains(active))
    ? active
    : null;
  quickSearchPopupInput.value = searchQueryEl.value || "";
  quickSearchPopupEl.classList.remove("hidden");
  quickSearchPopupInput.focus();
  quickSearchPopupInput.select();
  return true;
}

function closeQuickSearchPopup() {
  if (!quickSearchPopupEl || quickSearchPopupEl.classList.contains("hidden")) return false;
  quickSearchPopupEl.classList.add("hidden");
  const back = lastQsPopupTriggerEl;
  lastQsPopupTriggerEl = null;
  // Element mógł zniknąć przy przerenderowaniu tabeli albo trafić pod inert —
  // wtedy nie ma dokąd wracać i fokus po prostu zostaje tam, gdzie jest.
  if (back && document.contains(back) && !back.closest("[inert]")) back.focus();
  return true;
}

// Pułapka fokusu: Tab krąży wewnątrz okna zamiast po 15 przystankach uciekać na <body>.
if (quickSearchPopupEl) {
  quickSearchPopupEl.addEventListener("keydown", (e) => {
    if (e.key !== "Tab") return;
    const focusables = qsPopupFocusables();
    if (!focusables.length) return;
    const idx = focusables.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (idx === -1) {
      // Fokus siedzi na pozycji listy wyników (poza kolejnością Tab) — wróć do pola.
      e.preventDefault();
      focusables[0].focus();
    } else if (e.shiftKey && idx === 0) {
      e.preventDefault();
      focusables[focusables.length - 1].focus();
    } else if (!e.shiftKey && idx === focusables.length - 1) {
      e.preventDefault();
      focusables[0].focus();
    }
  });
}

// ── Szybkie szukanie: zakres „wszystkie arkusze" + live-podgląd wyników ──
// JEDNA logika dla OBU wariantów paska (inline #quickSearchWrap oraz wyskakujące
// okno #quickSearchPopup ze skrótu Cmd/Ctrl+Shift+F). Live-podgląd używa tej samej
// semantyki co filtr: wybrane kolumny (filter1), parseQueryTerms + dopasowanie wiersza
// przy operatorach, cellMatchesTerm bez operatorów. Zakres arkuszy wspólny (qsAllSheetsScope).
let qsAllSheetsScope = false;
const qsContexts = [];
/** @type {Map<string, any> | null} */
let qsSheetCtxCache = null; // [EN] per-render cache — buildRows on foreign sheets is costly

function qsBeginSheetCtxCache() { qsSheetCtxCache = new Map(); }
function qsEndSheetCtxCache() { qsSheetCtxCache = null; }

// [EN] Reuse baseRows on current sheet; one buildRows per foreign sheet per live render
function qsSheetContext(sheetName) {
  const cache = (qsSheetCtxCache ??= new Map());
  if (cache.has(sheetName)) return cache.get(sheetName);
  /** @type {{ headers: any[], rows: any[], startCol: number } | null} */
  let ctx = null;
  if (sheetName === currentSheetName && currentHeaders.length) {
    ctx = { headers: currentHeaders, rows: baseRows, startCol: currentStartCol };
  } else {
    const sheet = workbook && workbook.Sheets ? workbook.Sheets[sheetName] : null;
    if (sheet) {
      const data = buildRows(sheet, currentHeaderRow, workbook);
      ctx = { headers: data.headers, rows: data.rows, startCol: data.startCol || 0 };
    }
  }
  cache.set(sheetName, ctx);
  return ctx;
}

function qsFirstNonEmptyCol(row, indexes) {
  return indexes.find((i) => i < row.values.length && String(getDisplayValue(row, i)).trim() !== "") ?? -1;
}

// Skan wierszy arkusza (nie surowych komórek): ten sam parser, kryterium i semantyka
// co applyFilters — z przełącznikami (tryb, odwrócenie), operatorami i „Kolumna:…".
// `q` jest już znormalizowane (normalizeTermForMode); `count` = liczba pasujących WIERSZY.
function qsScanSheet(sheetName, q, flags, perSheet) {
  const res = { count: 0, hits: /** @type {any[]} */ ([]) };
  // Bieżący arkusz: DOKŁADNIE to, co zostanie po Enterze (swbBuildRowFilter — tokeny @notatka /
  // @wtoku / @dni>>30, filtr 2, daty, „Tylko z notatkami”, tryby auto z panelu).
  if (sheetName === currentSheetName && typeof swbBuildRowFilter === "function" && currentHeaders.length) {
    return qsScanCurrentSheet(q, flags, perSheet);
  }
  // Tokeny opisują bieżący arkusz (jego notatki, jego cykle) — w innych arkuszach nie szukamy
  // ich jako zwykłego tekstu („@notatka” nie występuje w komórkach).
  if ((typeof swbExtractNoteTokens === "function" && swbExtractNoteTokens(q).rules)
    || (typeof extractSmartTokens === "function" && extractSmartTokens(q).found)) return res;
  const ctx = qsSheetContext(sheetName);
  if (!ctx || !ctx.headers.length) return res;
  const indexes = resolveIndexes(ctx.headers, columnSelections.filter1);
  if (!indexes.length) return res;
  const criterion = {
    query: q, mode: flags.mode, indexes, headers: ctx.headers,
    operatorsEnabled: flags.operators, negated: flags.negated, emptyMode: "all",
  };
  const parsed = parseQueryTerms(q, flags.operators);
  if (!parsed.groups.length) return res;

  for (const row of ctx.rows) {
    const hit = parsed.groups.some((group) => group.every((term) => rowMatchesParsedTerm(row, term, criterion)));
    if (hit === flags.negated) continue;
    res.count += 1;
    if (res.hits.length >= perSheet) continue;
    // Dowód trafienia: pierwsza pasująca komórka; przy odwróceniu nic nie „pasuje",
    // więc pokazujemy pierwszą niepustą komórkę wiersza.
    let colIdx = -1;
    if (!flags.negated) {
      const cols = collectMatchingCellsForRow(row, [criterion], null);
      if (cols.size) colIdx = Math.min(...cols);
    }
    if (colIdx < 0) colIdx = qsFirstNonEmptyCol(row, indexes);
    if (colIdx < 0 || colIdx >= row.values.length) continue;
    const display = getDisplayValue(row, colIdx);
    if (String(display).trim() === "") continue;
    res.hits.push({
      addr: XLSX.utils.encode_cell({ r: row.rowIndex0, c: ctx.startCol + colIdx }),
      text: String(display),
    });
  }
  return res;
}

function qsScanCurrentSheet(q, flags, perSheet) {
  const res = { count: 0, hits: /** @type {any[]} */ ([]) };
  const f = swbBuildRowFilter({ query1: q, operators1: flags.operators, preview: true });
  const indexes = f.criteria[0].indexes;
  for (const row of baseRows) {
    if (!f.rowPasses(row)) continue;
    res.count += 1;
    if (res.hits.length >= perSheet) continue;
    const hit = qsEvidenceForRow(row, f, indexes, flags);
    if (hit) res.hits.push(hit);
  }
  return res;
}

// Dowód trafienia w podglądzie: przy tokenie notatki — treść notatki (to jej szukasz),
// inaczej pierwsza pasująca komórka (w trybie auto: z trafionego cyklu), na końcu pierwsza
// niepusta komórka wiersza.
function qsEvidenceForRow(row, f, indexes, flags) {
  const at = (col, text, note = false) => ({ addr: XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + col }), text: String(text), note });
  if (f.noteRules.length && typeof swbRowNoteCols === "function") {
    const cols = swbRowNoteCols(row) || [];
    const want = f.noteRules.find((r) => !r.negated && r.text);
    for (const col of cols) {
      const n = swbNoteOf(currentSheetName, XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + col }));
      if (n && (!want || swbSearchFold(n.text).includes(swbSearchFold(want.text)))) return at(col, n.text.replace(/\s+/g, " "), true);
    }
  }
  let cols = flags.negated ? new Set() : collectMatchingCellsForRow(row, f.criteria, f.dateFilter);
  const recs = f.hitRecords && f.hitRecords.get(row);
  if (recs && recs.length && f.smartModel) {
    const allowed = new Set();
    for (let i = 0; i < f.smartModel.prefixCount; i++) allowed.add(i);
    recs.forEach((rec) => { const b = f.smartModel.blocks[rec.blockIndex]; for (let c = b.startIndex; c <= b.endIndex; c++) allowed.add(c); });
    const inRec = [...cols].filter((c) => allowed.has(c) && c >= f.smartModel.prefixCount);
    if (inRec.length) cols = new Set(inRec);
    else {
      // sam tryb auto (bez tekstu): pierwsza wypełniona komórka trafionego cyklu
      const b = f.smartModel.blocks[recs[0].blockIndex];
      for (let c = b.startIndex; c <= b.endIndex; c++) if (String(getDisplayValue(row, c) ?? "").trim()) return at(c, getDisplayValue(row, c));
    }
  }
  let colIdx = cols.size ? Math.min(...cols) : -1;
  if (colIdx < 0) colIdx = qsFirstNonEmptyCol(row, indexes);
  if (colIdx < 0 || colIdx >= row.values.length) return null;
  const display = getDisplayValue(row, colIdx);
  if (String(display).trim() === "") return null;
  return at(colIdx, display);
}

function refreshQsLivePreview() {
  qsContexts.forEach((c) => {
    if (!c.inputEl || (c.inputEl.value || "").trim().length < 2) return;
    renderQsLive(c);
  });
}

// Kolejność arkuszy do skanu: bieżący zawsze pierwszy; reszta tylko gdy zakres=wszystkie.
function qsSheetOrder() {
  if (!workbook || !Array.isArray(workbook.SheetNames)) return [];
  if (!qsAllSheetsScope) return currentSheetName ? [currentSheetName] : [];
  const rest = workbook.SheetNames.filter((n) => n !== currentSheetName);
  return currentSheetName ? [currentSheetName, ...rest] : workbook.SheetNames.slice();
}

function qsFirstMatchingSheet(q, flags) {
  for (const name of qsSheetOrder()) {
    if (qsScanSheet(name, q, flags, 1).count > 0) return name;
  }
  return currentSheetName;
}

function qsFlagsFor(operatorsEl) {
  return { ...getQuickSearchFlags(), operators: !!(operatorsEl && operatorsEl.checked) };
}
function hideQsLive(ctx) {
  if (ctx && ctx.liveTimer) { window.clearTimeout(ctx.liveTimer); ctx.liveTimer = 0; }
  if (ctx && ctx.liveEl) { ctx.liveEl.classList.add("hidden"); ctx.liveEl.replaceChildren(); }
}
function hideAllQsLive() {
  qsContexts.forEach(hideQsLive);
}
function qsSyncToggles() {
  qsContexts.forEach((c) => { if (c.toggleEl) c.toggleEl.setAttribute("aria-pressed", String(qsAllSheetsScope)); });
}

// [EN] Typed/rest label greying — shared by DV cell-suggest + qs-live (DOM spans, no innerHTML).
// Prefiks jak w DV; gdy brak prefiksu → pierwsze wystąpienie (contains / live search).
function appendTypedRestLabel(parent, text, query) {
  if (!parent) return;
  const sv = String(text ?? "");
  const q = String(query ?? "").trim();
  if (q) {
    const span = swbSearchSpan(sv, q);
    if (span) {
      const [idx, end] = span;
      if (idx > 0) {
        const before = document.createElement("span");
        before.className = "cell-suggest-rest";
        before.textContent = sv.slice(0, idx);
        parent.appendChild(before);
      }
      const typed = document.createElement("span");
      typed.className = "cell-suggest-typed";
      typed.textContent = sv.slice(idx, end);
      parent.appendChild(typed);
      if (end < sv.length) {
        const rest = document.createElement("span");
        rest.className = "cell-suggest-rest";
        rest.textContent = sv.slice(end);
        parent.appendChild(rest);
      }
      return;
    }
  }
  const rest = document.createElement("span");
  rest.className = "cell-suggest-rest";
  rest.textContent = sv;
  parent.appendChild(rest);
}

// [EN] For operator queries highlight first meaningful term (&& / || / ! / {})
function qsStripTokens(query) {
  let q = String(query || "");
  if (typeof swbExtractNoteTokens === "function") q = swbExtractNoteTokens(q).query;
  if (typeof extractSmartTokens === "function") q = extractSmartTokens(q).query;
  return q;
}

function qsLiveHighlightNeedle(query, operatorsEnabled) {
  const q = String(query || "").trim();
  if (!q || !operatorsEnabled) return q;
  const parts = q.split(/\s*(?:&&|\|\|)\s*/);
  for (const part of parts) {
    let term = String(part || "").trim();
    if (!term) continue;
    if (term.startsWith("{") && term.endsWith("}")) term = term.slice(1, -1).trim();
    if (term.startsWith("!")) term = term.slice(1).trim();
    if (!term) continue;
    // „Status:anul" → podświetlamy samą wartość „anul"; „Status:!x" niczego nie wskazuje.
    const scoped = resolveScopedTerm(term.toLowerCase(), { operatorsEnabled: true, headers: currentHeaders, indexes: [] });
    if (scoped.negated || !scoped.term) continue;
    term = scoped.term;
    if (/^(?:>>|<<|>>=|=<<|>=|<=|>|<|=)/.test(term)) continue;
    return term;
  }
  return q;
}

// Stosuje szukanie przez applyQuickSearch (respektuje tryb/akcję/kolumny/operatory
// AKTYWNEGO paska), skacząc najpierw do wskazanego arkusza, jeśli różni się od bieżącego.
// Ustawiamy wartość w OBU polach, bo applyQuickSearch czyta z aktywnego paska.
function qsApplyOnSheet(sheetName, value) {
  hideAllQsLive();
  if (quickSearchEl) quickSearchEl.value = value;
  if (quickSearchPopupInput) quickSearchPopupInput.value = value;
  if (sheetName && sheetName !== currentSheetName) {
    // wczytany arkusz przychodzi z własnym widokiem — to szukanie (z trybem i akcją) zastępuje jego pierwszy filtr
    const opsEl = quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden") ? quickSearchPopupOperatorsEl : quickSearchOperatorsEl;
    const flags = { mode: filterModeEl.value, neg: filterNegateEl.checked, ops: !!opsEl?.checked, action: quickSearchActionEl?.value || "filter" };
    sheetSelect.value = sheetName;
    sheetLoadedName = null;
    loadBtn.click(); // odbudowa arkusza jest asynchroniczna (setLoading + setTimeout)
    // currentSheetName zmienia się PRZED zbudowaniem wierszy (duży arkusz: worker) — czekamy
    // na koniec wczytania, inaczej szukanie szło po wierszach poprzedniego arkusza i znikało.
    const deadline = Date.now() + 15000;
    (function waitLoaded() {
      if (sheetLoadedName === sheetName || Date.now() > deadline) {
        if (quickSearchEl) quickSearchEl.value = value;
        if (quickSearchPopupInput) quickSearchPopupInput.value = value;
        filterModeEl.value = flags.mode;
        filterNegateEl.checked = flags.neg;
        columnSelections.filter1.clear();
        updateColumnSummary();
        [quickSearchOperatorsEl, quickSearchPopupOperatorsEl].forEach((el) => { if (el) el.checked = flags.ops; });
        [quickSearchActionEl, quickSearchPopupActionEl].forEach((el) => { if (el) el.value = flags.action; });
        syncQuickSearchModeControls();
        applyQuickSearch();
      } else setTimeout(waitLoaded, 50);
    })();
  } else {
    applyQuickSearch();
  }
}

// Wspólny commit dla Enter / przycisku „Szukaj" (oba paski): przy zakresie „wszystkie
// arkusze" skacze do pierwszego arkusza z trafieniem (bieżący ma priorytet).
function commitQuickSearch() {
  const popupActive = quickSearchPopupEl && !quickSearchPopupEl.classList.contains("hidden");
  const inputEl = popupActive ? quickSearchPopupInput : quickSearchEl;
  const operatorsEl = popupActive ? quickSearchPopupOperatorsEl : quickSearchOperatorsEl;
  const value = inputEl ? inputEl.value : (searchQueryEl ? searchQueryEl.value : "");
  if (qsAllSheetsScope && value.trim().length >= 1) {
    const flags = qsFlagsFor(operatorsEl);
    qsApplyOnSheet(qsFirstMatchingSheet(normalizeTermForMode(value, flags.mode), flags), value);
  } else {
    hideAllQsLive();
    applyQuickSearch();
  }
}

// ── Podpowiadanie tokenów po „@” ──────────────────────────────────────────────
// Tokeny (@notatka, @wtoku, @dni>>30…) trzeba było znać na pamięć albo ze ściągi. Słowo pod
// kursorem zaczynające się od „@” (albo „!@”), które nie jest jeszcze pełnym tokenem, pokazuje
// listę pasujących — z opisem i liczbą wierszy, które zostaną (ta sama logika co Enter).
// Tylko to, co ma sens w TYM arkuszu: notatki, gdy są; tryby auto, gdy arkusz ma cykle.
// en = nazwa podpowiadana w angielskim interfejsie (obie wersje działają zawsze).
const QS_TOKENS = [
  { tok: "@notatka", en: "@note", kind: "note", label: "qsTokNote" },
  { tok: "!@notatka", en: "!@note", kind: "note", label: "qsTokNoNote" },
  { tok: "@notatka:", en: "@note:", kind: "note", label: "qsTokNoteWord", open: true },
  { tok: "@wtoku", en: "@open", kind: "smart", label: "smartChipOpen", needsState: true },
  { tok: "@zakonczone", en: "@closed", kind: "smart", label: "smartChipClosed", needsState: true },
  { tok: "@bezstartu", en: "@nostart", kind: "smart", label: "smartChipOrphan", needsState: true },
  { tok: "@wszystkozamkniete", en: "@allclosed", kind: "smart", label: "smartChipAllClosed", needsState: true },
  { tok: "@niezaczete", en: "@none", kind: "smart", label: "smartChipNone" },
  { tok: "@ostatni", en: "@last", kind: "smart", label: "smartChipLast" },
  { tok: "@pierwszy", en: "@first", kind: "smart", label: "smartChipFirst" },
  { tok: "@dni>>30", en: "@days>>30", kind: "smart", label: "qsTokDays", needsState: true },
];
const qsTokName = (x) => (typeof currentLang === "string" && currentLang === "en" ? x.en : x.tok);
const QS_TOKEN_COUNT_MAX_ROWS = 20000; // większy arkusz: bez liczników (11 przebiegów filtra na literę)

// Słowo pod kursorem + pasujące tokeny; null = zwykłe szukanie (pełny token, brak „@”, brak kandydatów).
function qsTokenContext(inputEl) {
  if (!inputEl || !workbook || !currentHeaders.length) return null;
  const value = inputEl.value || "";
  const caret = Number.isFinite(inputEl.selectionStart) ? inputEl.selectionStart : value.length;
  const m = value.slice(0, caret).match(/(^|\s)(!?@[^\s]*)$/);
  if (!m) return null;
  const word = m[2];
  const after = (value.slice(caret).match(/^\S*/) || [""])[0];
  const full = word + after;
  if (/:/.test(full)) return null; // @notatka:… — już szukasz w treści
  if ((typeof swbExtractNoteTokens === "function" && swbExtractNoteTokens(full).rules)
    || (typeof extractSmartTokens === "function" && extractSmartTokens(full).found)) return null;
  const hasNotes = typeof swbSheetNoteCount === "function" && swbSheetNoteCount() > 0;
  const model = typeof getSmartModel === "function" ? getSmartModel() : null;
  const low = word.toLowerCase();
  const list = QS_TOKENS.map((x) => ({ ...x, tok: qsTokName(x) })).filter((x) => (x.kind === "note" ? hasNotes : !!model && (!x.needsState || model.hasStateColumns))
    && (x.tok.startsWith(low) || (low[0] === "@" && x.tok[0] === "!" && x.tok.slice(1).startsWith(low))) && x.tok !== low);
  if (!list.length) return null;
  return { start: caret - word.length, end: caret + after.length, word, list };
}

function qsInsertToken(ctx, tc, entry) {
  const el = ctx.inputEl;
  const v = el.value || "";
  const tail = v.slice(tc.end);
  const sep = entry.open || /^\s/.test(tail) ? "" : " ";
  el.value = v.slice(0, tc.start) + entry.tok + sep + tail;
  const pos = tc.start + entry.tok.length + sep.length;
  el.focus({ preventScroll: true });
  try { el.setSelectionRange(pos, pos); } catch { /* bez zaznaczenia */ }
  el.dispatchEvent(new Event("input", { bubbles: true })); // podgląd z nowym tokenem
}

function qsRenderTokenSuggest(ctx) {
  const tc = qsTokenContext(ctx.inputEl);
  if (!tc) return false;
  const flags = qsFlagsFor(ctx.operatorsEl);
  const canCount = baseRows.length <= QS_TOKEN_COUNT_MAX_ROWS && typeof swbBuildRowFilter === "function";
  ctx.liveEl.replaceChildren();
  ctx.liveEl.classList.remove("is-history");
  const title = document.createElement("div");
  title.className = "qs-live-group";
  title.textContent = t("qsTokTitle");
  ctx.liveEl.appendChild(title);
  tc.list.forEach((entry) => {
    const item = document.createElement("button");
    item.type = "button";
    item.className = "qs-live-item qs-token-item";
    item.setAttribute("role", "option");
    item.tabIndex = -1;
    const tok = document.createElement("span");
    tok.className = "qs-live-addr qs-token-name";
    appendTypedRestLabel(tok, entry.tok, tc.word);
    const text = document.createElement("span");
    text.className = "qs-live-text";
    text.textContent = t(entry.label);
    item.append(tok, text);
    if (canCount && !entry.open) {
      const f = swbBuildRowFilter({ query1: entry.tok, operators1: flags.operators, preview: true });
      let n = 0;
      for (const row of baseRows) if (f.rowPasses(row)) n++;
      const cnt = document.createElement("span");
      cnt.className = "qs-token-count";
      cnt.textContent = typeof formatRowCount === "function" ? formatRowCount(n) : String(n);
      item.appendChild(cnt);
    }
    // palec/mysz na pozycji nie zabiera fokusu polu (iOS schowałby klawiaturę); mousedown, bo
    // preventDefault na pointerdown kasuje w WebKit click po dotyku (scripts/touch-tap-options-playwright.js)
    item.addEventListener("mousedown", (e) => e.preventDefault());
    item.addEventListener("click", () => qsInsertToken(ctx, qsTokenContext(ctx.inputEl) || tc, entry));
    ctx.liveEl.appendChild(item);
  });
  ctx.liveEl.classList.remove("hidden");
  return true;
}

function renderQsLive(ctx) {
  if (!ctx || !ctx.liveEl || !ctx.inputEl) return;
  if (qsRenderTokenSuggest(ctx)) return;
  const value = ctx.inputEl.value || "";
  const flags = qsFlagsFor(ctx.operatorsEl);
  const operators = flags.operators;
  const q = normalizeTermForMode(value, flags.mode);
  // Puste pole → historia zapytań (qs-history.js) zamiast pustego podglądu.
  if (!q && typeof renderQsHistory === "function" && renderQsHistory(ctx)) return;
  if (q.length < 2 || !currentHeaders.length) { hideQsLive(ctx); return; }
  ctx.liveEl.classList.remove("is-history");
  const PER_SHEET = 8;
  const groups = [];
  let total = 0;
  qsBeginSheetCtxCache();
  try {
  for (const name of qsSheetOrder()) {
    const r = qsScanSheet(name, q, flags, PER_SHEET);
    if (r.count > 0) { groups.push({ sheet: name, count: r.count, hits: r.hits }); total += r.count; }
    if (groups.length >= 8) break; // ochrona długości listy
  }
  } finally {
    qsEndSheetCtxCache();
  }
  ctx.liveEl.replaceChildren();
  if (!total) {
    const empty = document.createElement("div");
    empty.className = "qs-live-empty";
    empty.textContent = t("globalSearchEmpty");
    ctx.liveEl.appendChild(empty);
    ctx.liveEl.classList.remove("hidden");
    return;
  }
  const frag = document.createDocumentFragment();
  groups.forEach((g) => {
    // Nagłówek arkusza tylko w trybie „wszystkie arkusze" (w jednym arkuszu zbędny).
    if (qsAllSheetsScope) {
      const title = document.createElement("div");
      title.className = "qs-live-group";
      title.textContent = `${g.sheet} · ${g.count}`;
      frag.appendChild(title);
    }
    g.hits.forEach((h) => {
      const item = document.createElement("button");
      item.type = "button";
      item.className = "qs-live-item";
      item.setAttribute("role", "option");
      // Poza kolejnością Tab: do wyników wchodzi się strzałką ↓ z pola szukania.
      // Wcześniej 8 trafień = 8 przystanków Tab wciśniętych między kontrolki okna,
      // więc przejście z „Operatorów" do „Szukaj" wymagało przeklikania całej listy.
      item.tabIndex = -1;
      const addr = document.createElement("span");
      addr.className = "qs-live-addr";
      addr.textContent = h.addr;
      const text = document.createElement("span");
      text.className = "qs-live-text";
      // [EN] Same typed/rest greying as DV cell-suggest — needle = query (or 1st operator term)
      // tokeny (@notatka, @wtoku…) nie są tekstem komórki — wyróżniamy resztę zapytania,
      // a przy trafieniu w notatce słowo z „@notatka:słowo”
      const noteWord = h.note && typeof swbExtractNoteTokens === "function" ? ((swbExtractNoteTokens(value).rules || []).find((r) => !r.negated && r.text) || {}).text || "" : "";
      const needle = h.note ? noteWord : (flags.negated || flags.mode === "regex") ? "" : qsLiveHighlightNeedle(qsStripTokens(value), operators);
      const raw = String(h.text ?? "");
      const truncated = raw.length > 80;
      // nic do wyróżnienia (sam token, np. @notatka / @wtoku) → zwykły, pełny kontrast
      if (needle) appendTypedRestLabel(text, truncated ? raw.slice(0, 80) : raw, needle);
      else text.textContent = truncated ? raw.slice(0, 80) : raw;
      if (truncated) text.appendChild(document.createTextNode("…"));
      if (h.note) item.classList.add("is-note");
      item.append(addr, text);
      item.addEventListener("click", () => qsApplyOnSheet(g.sheet, value));
      frag.appendChild(item);
    });
    if (g.count > g.hits.length) {
      const more = document.createElement("div");
      more.className = "qs-live-more";
      more.textContent = t("globalSearchMore", { count: g.count - g.hits.length });
      frag.appendChild(more);
    }
  });
  ctx.liveEl.appendChild(frag);
  ctx.liveEl.classList.remove("hidden");
}

// [EN] Arrow ↑/↓ through live hits; returns true when focus moved (caller prevents default)
function navigateQsLiveResults(dir, preferredCtx) {
  const openCtx = preferredCtx
    || qsContexts.find((c) => c.liveEl && !c.liveEl.classList.contains("hidden"))
    || null;
  if (!openCtx || !openCtx.liveEl) return false;
  const items = Array.from(openCtx.liveEl.querySelectorAll(".qs-live-item"));
  if (!items.length) return false;
  const active = document.activeElement;
  let idx = items.indexOf(active);
  if (idx < 0) {
    // Z inputa: ↓ = pierwszy, ↑ = ostatni.
    idx = dir > 0 ? -1 : items.length;
  } else if (dir < 0 && idx === 0 && openCtx.inputEl) {
    openCtx.inputEl.focus();
    return true;
  }
  const nextIdx = idx + dir;
  if (nextIdx < 0 || nextIdx >= items.length) return true; // zjedz event, zostań na krańcu
  items[nextIdx].focus();
  return true;
}

// Podpina identyczne zachowanie (przełącznik zakresu + live-podgląd) do jednego paska.
function wireQuickSearchScope(ctx) {
  if (!ctx.inputEl && !ctx.toggleEl) return;
  qsContexts.push(ctx);
  if (ctx.toggleEl) {
    ctx.toggleEl.addEventListener("click", () => {
      qsAllSheetsScope = !qsAllSheetsScope;
      qsSyncToggles(); // wspólny stan → druga belka też pokazuje aktualny zakres
      if (ctx.inputEl) ctx.inputEl.focus();
      renderQsLive(ctx);
    });
  }
  if (ctx.inputEl) {
    ctx.inputEl.addEventListener("input", () => {
      window.clearTimeout(ctx.liveTimer);
      ctx.liveTimer = window.setTimeout(() => { ctx.liveTimer = 0; renderQsLive(ctx); }, 180); // hideQsLive kasuje — Enter tuż po pisaniu nie otwiera listy ponownie
    });
    ctx.inputEl.addEventListener("focus", () => {
      const len = (ctx.inputEl.value || "").trim().length;
      if (len >= 2 || len === 0 || qsTokenContext(ctx.inputEl)) renderQsLive(ctx); // 0 znaków = historia zapytań
    });
    ctx.inputEl.addEventListener("keydown", (e) => {
      // Niedokończony token („@wt”): Enter / Tab wstawia pierwszą podpowiedź zamiast szukać
      // dosłownego „@wt”. Liczone od razu z pola (lista rysuje się z opóźnieniem 180 ms).
      if ((e.key === "Enter" || (e.key === "Tab" && !e.shiftKey)) && !e.isComposing && !e.altKey && !e.ctrlKey && !e.metaKey) {
        const tc = qsTokenContext(ctx.inputEl);
        if (tc) {
          e.preventDefault();
          e.stopPropagation();
          qsInsertToken(ctx, tc, tc.list[0]);
          return;
        }
      }
      if (e.key === "Escape") hideQsLive(ctx);
    });
  }
  // Strzałki ↓/↑ z pola i z listy → chodzenie po live-podglądzie (Enter na pozycji = wybór). JEDYNE miejsce tej
  // obsługi, dla paska i okienka; inne strzałki w okienku (np. na <select> „Tryb”) działają po swojemu.
  [ctx.inputEl, ctx.liveEl].forEach((el) => el && el.addEventListener("keydown", (/** @type {KeyboardEvent} */ e) => {
    if ((e.key !== "ArrowDown" && e.key !== "ArrowUp") || e.isComposing || e.altKey || e.ctrlKey || e.metaKey) return;
    // Tuż po pisaniu lista jest jeszcze stara, a odświeżenie za chwilę podmieniłoby pozycję z fokusem
    if (ctx.liveTimer) { window.clearTimeout(ctx.liveTimer); ctx.liveTimer = 0; renderQsLive(ctx); }
    if (navigateQsLiveResults(e.key === "ArrowDown" ? 1 : -1, ctx)) e.preventDefault();
  }));
  // Przełączenie „Operatory wyszukiwania" → przelicz live-podgląd tym samym trybem.
  if (ctx.operatorsEl) ctx.operatorsEl.addEventListener("change", () => renderQsLive(ctx));
  document.addEventListener("click", (e) => {
    if (!ctx.liveEl || ctx.liveEl.classList.contains("hidden")) return;
    if (ctx.wrapEl && ctx.wrapEl.contains(e.target)) return;
    hideQsLive(ctx);
  });
}

wireQuickSearchScope({
  inputEl: quickSearchEl,
  operatorsEl: quickSearchOperatorsEl,
  toggleEl: document.getElementById("qsAllSheets"),
  liveEl: document.getElementById("qsLiveResults"),
  wrapEl: quickSearchWrap,
});
wireQuickSearchScope({
  inputEl: quickSearchPopupInput,
  operatorsEl: quickSearchPopupOperatorsEl,
  toggleEl: document.getElementById("qsAllSheetsPopup"),
  liveEl: document.getElementById("qsLiveResultsPopup"),
  wrapEl: quickSearchPopupEl,
});

if (tableWrapEl && tableScrollbarEl) {
  // Touch axis-lock USUNIĘTY — psuł natywne przewijanie/momentum na tabletach i telefonach
  // (pionowe gesty bywały ignorowane, tabela „dryfowała" po puszczeniu, przeszkadzał resize).
  // Zostawiamy w pełni natywne przewijanie 2D z momentum przeglądarki.

  let tableScrollFxRaf = 0;
  let tableTouchActive = false;
  let tableMomentumUntil = 0;
  const markTableTouchStart = () => { tableTouchActive = true; };
  const markTableTouchEnd = () => {
    tableTouchActive = false;
    tableMomentumUntil = performance.now() + 900; // okno natywnego flingu po puszczeniu
  };
  const inTableMomentumPhase = () =>
    tableTouchActive || performance.now() < tableMomentumUntil;

  tableWrapEl.addEventListener("touchstart", markTableTouchStart, { passive: true });
  tableWrapEl.addEventListener("touchend", markTableTouchEnd, { passive: true });
  tableWrapEl.addEventListener("touchcancel", markTableTouchEnd, { passive: true });

  tableWrapEl.addEventListener("scroll", () => {
    if (tableScrollFxRaf) return;
    tableScrollFxRaf = requestAnimationFrame(() => {
      tableScrollFxRaf = 0;
      hideCellTooltip();
      updateScrollTopFab();
      handleHeroScroll(tableWrapEl.scrollTop); // auto-chowanie nagłówka (mobile)
      if (syncingHorizontalScroll) return;
      // Na iPadzie zapis scrollLeft na sąsiednim pasku w trakcie flingu zabija rozpęd.
      if (typeof IS_IPAD !== "undefined" && IS_IPAD && inTableMomentumPhase()) return;
      syncingHorizontalScroll = true;
      tableScrollbarEl.scrollLeft = tableWrapEl.scrollLeft;
      requestAnimationFrame(() => {
        syncingHorizontalScroll = false;
      });
    });
  }, { passive: true });

  tableScrollbarEl.addEventListener("scroll", () => {
    if (syncingHorizontalScroll) return;
    syncingHorizontalScroll = true;
    tableWrapEl.scrollLeft = tableScrollbarEl.scrollLeft;
    requestAnimationFrame(() => {
      syncingHorizontalScroll = false;
    });
  }, { passive: true });
}

// FAB „do góry" — handle przy dolnej krawędzi tabeli, który (jak handle sidebara)
// rozwija się w pigułkę z etykietą na hover/focus. Widoczny dopiero po przewinięciu.
function updateScrollTopFab() {
  if (!scrollTopFabEl || !tableWrapEl) return;
  const show = tableWrapEl.scrollTop > 120;
  scrollTopFabEl.classList.toggle("is-visible", show);
}

// „Do góry” i „Odznacz” stoją nad dolną krawędzią TABELI, nie panelu — pod tabelą są paski o zmiennej
// wysokości (karty arkuszy, Σ, polecenia na telefonie) i przyciski zasłaniały ich prawy koniec.
if (tableWrapEl && typeof ResizeObserver === "function") {
  new ResizeObserver(() => {
    const host = tableWrapEl.parentElement;
    if (!host || !tableWrapEl.clientHeight) return;
    host.style.setProperty("--below-table", `${Math.max(0, Math.round(host.getBoundingClientRect().bottom - tableWrapEl.getBoundingClientRect().bottom))}px`);
  }).observe(tableWrapEl);
}

if (scrollTopFabEl && tableWrapEl) {
  scrollTopFabEl.addEventListener("click", () => {
    tableWrapEl.scrollTo({ top: 0, behavior: prefersReducedMotion ? "auto" : "smooth" });
  });
}

// Dotykowy zamiennik Esc — odznacza zaznaczenie i fokus jednym tapnięciem.
if (clearSelectionFabEl) {
  clearSelectionFabEl.addEventListener("click", () => {
    setSelectedCell("", -1);
    setFocusedCell("", -1);
    clearPreActiveCell();
  });
}

// Lekkie „plumknięcie" przełączników trybu przy kliknięciu (ten sam feel co handle).
[wideLongToggleEl, excelLayoutToggleEl, readingToggle].forEach((btn) => {
  if (btn) btn.addEventListener("click", () => replayPop(btn, "btn-pop"));
});

// Zwijanie paska narzędzi nad tabelą — zsuwa rząd przycisków (i quick-search),
// zostawiając tylko status. Daje tabeli więcej miejsca, zwłaszcza na telefonach.
function updateToolbarToggleLabel() {
  if (!toolbarToggleEl) return;
  const collapsed = !!tablePanelEl && tablePanelEl.classList.contains("toolbar-collapsed");
  const label = collapsed ? t("toolbarExpand") : t("toolbarCollapse");
  toolbarToggleEl.setAttribute("aria-label", label);
  toolbarToggleEl.setAttribute("data-hint", label); // cursor-hint zamiast natywnego title
  toolbarToggleEl.setAttribute("aria-expanded", String(!collapsed));
}

function setToolbarCollapsed(collapsed, { persist = true } = {}) {
  if (!tablePanelEl) return;
  tablePanelEl.classList.toggle("toolbar-collapsed", !!collapsed);
  updateToolbarToggleLabel();
  if (persist) {
    try {
      localStorage.setItem(TOOLBAR_COLLAPSED_KEY, collapsed ? "1" : "0");
    } catch (e) {}
  }
  syncTableViewportHeight();
}

if (toolbarToggleEl) {
  toolbarToggleEl.addEventListener("click", () => {
    const next = !tablePanelEl.classList.contains("toolbar-collapsed");
    setToolbarCollapsed(next);
    replayPop(toolbarToggleEl, "btn-pop");
  });
  // Na telefonie rozwinięty pasek zjada ~150px z ~800px ekranu — tabela dostaje
  // wtedy mniej miejsca niż same przyciski. Przy PIERWSZYM wejściu z wąskiego
  // dotyku startujemy więc zwinięci (bez zapisu — to tylko domyślna wartość,
  // pierwszy świadomy klik użytkownika i tak ją nadpisze i zapamięta).
  const storedToolbarCollapsed = (() => {
    try { return localStorage.getItem(TOOLBAR_COLLAPSED_KEY); } catch (e) { return null; }
  })();
  const phoneFirstVisit = storedToolbarCollapsed === null
    && typeof matchMedia === "function"
    && matchMedia("(max-width: 768px) and (pointer: coarse)").matches;
  setToolbarCollapsed(storedToolbarCollapsed === "1" || phoneFirstVisit, { persist: storedToolbarCollapsed !== null });
}

// ── Zwijany nagłówek (mobile): uchwyt tap/drag + auto-chowanie przy scrollu tabeli ──
// Odzyskane miejsce trafia do tabeli (syncTableViewportHeight liczy z offsetu panelu).
// Na desktopie (>768px) cały mechanizm jest bezczynny (CSS chowa uchwyt, JS wymusza off).
//
// REGUŁA ROZWIJANIA (świadoma, bez „migotania"): hero rozwija się TYLKO gdy:
//   1) przy samej GÓRZE tabeli pociągniesz palcem DALEJ w dół („na siłę", jak
//      pull-to-refresh) — samo dojechanie do góry już NIE rozwija (decyzja Mateusza
//      2026-09-24: rozwijało się niechcący przy każdym dojechaniu do góry),
//   2) klikniesz w uchwyt, albo
//   3) pociągniesz uchwyt palcem w dół.
// Zwija się przy scrollu w dół poza próg. Rozwijanie „przy każdym ruchu w górę"
// powodowało pętlę: zwinięcie rosło panel → przycinało scrollTop → fałszywy scroll-up
// → rozwinięcie → reflow → … . Histereza (dół-zwija / sama-góra-rozwija) + strażnik
// animacji rozrywają tę pętlę.
const heroEl = /** @type {HTMLElement | null} */ (document.querySelector(".hero"));
const heroGripEl = document.getElementById("heroGrip");
const heroNarrowMQ = typeof matchMedia === "function" ? matchMedia("(max-width: 768px)") : null;
let heroScrollLast = 0;
let heroAnimating = false;       // true w trakcie animacji zwijania — nie reaguj wtedy na scroll
/** @type {number | undefined} */
let heroAnimTimer;
/** @type {number | null} */
let heroSyncRaf = null;          // pętla rAF goniąca wysokość panelu tabeli w trakcie animacji
let heroUserCollapsed = false;   // user JAWNIE zwinął uchwytem → nie rozwijaj auto przy górze
const HERO_COLLAPSE_AFTER = 48;  // zwijaj dopiero po zejściu poniżej tylu px
const HERO_EXPAND_AT_TOP = 6;    // „przy samej górze" dla gestu pociągnięcia
const HERO_PULL_TO_EXPAND = 72;  // o tyle px trzeba pociągnąć palcem w dół PONAD górę tabeli
const HERO_WHEEL_TO_EXPAND = 160; // to samo kółkiem/gładzikiem (wąskie okno na komputerze)

function heroIsNarrow() { return !heroNarrowMQ || heroNarrowMQ.matches; }

// Zmierz wysokość ROZWINIĘTEGO hero do CSS var (nie da się animować z „auto").
// Limit max-height działa TYLKO w trakcie animacji (body.hero-animating) i po zwinięciu —
// rozwinięty nagłówek nie ma limitu, więc treść, która urosła po pomiarze (wczytany plik,
// pigułka arkusza, zmiana języka), nie zostaje ucięta. Przy rozwijaniu mierzymy na chwilę
// stan rozwinięty (bez przejść, w jednej klatce — nic nie mignie), bo podczas zwinięcia treść
// mogła się zmienić (np. inny arkusz).
function measureHeroHeight() {
  if (!heroEl) return;
  const body = document.body;
  const wasCollapsed = body.classList.contains("hero-collapsed");
  const prevTransition = heroEl.style.transition;
  const prevMax = heroEl.style.maxHeight;
  if (wasCollapsed) {
    heroEl.style.transition = "none";
    body.classList.remove("hero-collapsed");
  }
  heroEl.style.maxHeight = "none";
  const h = Math.max(heroEl.getBoundingClientRect().height, heroEl.scrollHeight);
  heroEl.style.maxHeight = prevMax;
  if (wasCollapsed) {
    body.classList.add("hero-collapsed");
    void heroEl.offsetHeight; // zatwierdź stan zwinięty, zanim wrócą przejścia
    heroEl.style.transition = prevTransition;
  }
  // Na SAMYM hero (nie na <html>): zmienna jest niedziedziczona (@property w app.css),
  // a zapis na korzeniu kazał przeliczać style całego dokumentu.
  if (h) heroEl.style.setProperty("--hero-h", `${Math.ceil(h)}px`);
}

// Płynność na telefonie: panel tabeli ma wysokość z CSS var liczonego po `rect.top`
// hero. Bez tego var aktualizuje się dopiero na `transitionend` → tabela „skacze"
// na końcu animacji. Tu gonimy ją co klatkę, żeby rosła RAZEM ze zwijaniem hero.
function heroSyncLoop() {
  if (typeof readTableViewportHeight === "function") readTableViewportHeight();
  heroSyncRaf = requestAnimationFrame(heroSyncLoop);
}
function startHeroSyncLoop() { if (heroSyncRaf == null) heroSyncRaf = requestAnimationFrame(heroSyncLoop); }
function stopHeroSyncLoop() { if (heroSyncRaf != null) { cancelAnimationFrame(heroSyncRaf); heroSyncRaf = null; } }

function setHeroCollapsed(on) {
  if (!heroEl) return;
  if (!heroIsNarrow()) on = false; // desktop zawsze rozwinięty
  const was = document.body.classList.contains("hero-collapsed");
  if (was === !!on) return;
  measureHeroHeight(); // wysokość rozwiniętego TERAZ (start zwijania albo cel rozwijania)
  // najpierw limit = pełna wysokość (bez zmiany wyglądu), dopiero potem zmiana stanu → płynne przejście
  document.body.classList.add("hero-animating"); // limit max-height + will-change (zdjęte po animacji)
  void heroEl.offsetHeight;
  document.body.classList.toggle("hero-collapsed", !!on);
  // Strażnik anty-oscylacji: w trakcie animacji ignoruj scroll wywołany reflowem.
  // Na końcu (lub po fallbacku, gdy brak transition) przelicz wysokość panelu tabeli.
  heroAnimating = true;
  startHeroSyncLoop();
  clearTimeout(heroAnimTimer);
  heroAnimTimer = setTimeout(() => {
    heroAnimating = false;
    stopHeroSyncLoop();
    document.body.classList.remove("hero-animating");
    if (typeof readTableViewportHeight === "function") readTableViewportHeight();
    heroScrollLast = tableWrapEl ? tableWrapEl.scrollTop : heroScrollLast; // świeży punkt odniesienia
  }, 340);
}

function handleHeroScroll(scrollTop) {
  if (!heroEl || !heroIsNarrow() || heroAnimating) { heroScrollLast = scrollTop; return; }
  const y = scrollTop;
  const collapsed = document.body.classList.contains("hero-collapsed");
  if (!collapsed && y > heroScrollLast + 4 && y > HERO_COLLAPSE_AFTER) {
    setHeroCollapsed(true);                 // scroll w dół poza próg → zwiń
  }
  // Rozwijanie NIE jest tutaj — tylko świadomym gestem (heroPullToExpand niżej).
  heroScrollLast = y;
}

// „Pociągnij, żeby rozwinąć": zwinięty nagłówek wraca, gdy przy samej górze tabeli
// palec jedzie DALEJ w dół o HERO_PULL_TO_EXPAND px. Punkt odniesienia to miejsce, w którym
// palec był, gdy tabela dotarła do góry — więc jeden ciągły ruch „z dołu do góry i jeszcze
// trochę" też działa, ale samo dojechanie do góry (ani rozpęd po puszczeniu palca) nie.
// Nasłuchy pasywne i bez preventDefault — nie wolno dotykać przewijania (patrz
// hero-scroll-guard: każda ingerencja w scroller w trakcie gestu zrywa go na iOS).
// Uchwyt rośnie razem z pociągnięciem, żeby było widać, że gest „łapie".
function setHeroPullProgress(p) {
  if (!heroGripEl) return;
  heroGripEl.classList.toggle("pulling", p > 0);
  heroGripEl.style.setProperty("--pull", p > 0 ? p.toFixed(3) : "0");
}
(function heroPullToExpand() {
  if (!heroEl || !tableWrapEl) return;
  /** @type {number | null} */
  let topAnchorY = null; // clientY palca w chwili, gdy tabela była na samej górze
  let fired = false;
  const isCollapsed = () => document.body.classList.contains("hero-collapsed");
  const reset = () => { topAnchorY = null; fired = false; setHeroPullProgress(0); };
  tableWrapEl.addEventListener("touchstart", (e) => {
    reset();
    if (e.touches.length !== 1) return;
    if (tableWrapEl.scrollTop <= HERO_EXPAND_AT_TOP) topAnchorY = e.touches[0].clientY;
  }, { passive: true });
  tableWrapEl.addEventListener("touchmove", (e) => {
    if (fired || e.touches.length !== 1 || !isCollapsed() || !heroIsNarrow() || heroAnimating) return;
    const y = e.touches[0].clientY;
    if (tableWrapEl.scrollTop > HERO_EXPAND_AT_TOP) { topAnchorY = null; setHeroPullProgress(0); return; }
    if (topAnchorY == null || y < topAnchorY) topAnchorY = y; // palec w górę = nowy punkt odniesienia
    const pull = y - topAnchorY;
    setHeroPullProgress(Math.min(1, pull / HERO_PULL_TO_EXPAND));
    if (pull >= HERO_PULL_TO_EXPAND) {
      fired = true;
      setHeroPullProgress(0);
      heroUserCollapsed = false;
      setHeroCollapsed(false);
    }
  }, { passive: true });
  tableWrapEl.addEventListener("touchend", reset, { passive: true });
  tableWrapEl.addEventListener("touchcancel", reset, { passive: true });
  // Kółko/gładzik (wąskie okno na komputerze): suma przewinięć w górę NA samej górze.
  let wheelPull = 0;
  /** @type {number | undefined} */
  let wheelTimer;
  tableWrapEl.addEventListener("wheel", (e) => {
    if (!isCollapsed() || !heroIsNarrow() || heroAnimating) return;
    if (tableWrapEl.scrollTop > HERO_EXPAND_AT_TOP || e.deltaY >= 0) { wheelPull = 0; return; }
    wheelPull += -e.deltaY * (e.deltaMode === 1 ? 16 : 1);
    clearTimeout(wheelTimer);
    wheelTimer = setTimeout(() => { wheelPull = 0; }, 300);
    if (wheelPull >= HERO_WHEEL_TO_EXPAND) {
      wheelPull = 0;
      heroUserCollapsed = false;
      setHeroCollapsed(false);
    }
  }, { passive: true });
})();

if (heroEl) {
  // (bez przemiarów po fontach/load/resize: rozwinięty nagłówek nie ma limitu wysokości,
  // a setHeroCollapsed mierzy tuż przed każdą animacją)
  // …ale gdy rozwinięty nagłówek urośnie/zmaleje sam (wczytany plik, język), tabela pod nim
  // musi dostać nową wysokość — inaczej strona wystaje o różnicę albo zostaje pusty pas.
  if (typeof ResizeObserver === "function") {
    let lastH = 0;
    new ResizeObserver((entries) => {
      const h = Math.round(entries[0].contentRect.height);
      if (h === lastH) return;
      lastH = h;
      if (heroAnimating || document.body.classList.contains("hero-collapsed")) return; // animację goni heroSyncLoop
      if (typeof readTableViewportHeight === "function") readTableViewportHeight();
    }).observe(heroEl);
  }
  if (heroGripEl) {
    // Gest: pociągnięcie uchwytu palcem (w dół rozwija, w górę zwija). Tap = toggle.
    /** @type {number | null} */
    let dragStartY = null;
    let dragMoved = false;
    heroGripEl.addEventListener("pointerdown", (e) => {
      dragStartY = e.clientY; dragMoved = false;
      try { heroGripEl.setPointerCapture(e.pointerId); } catch (_) {}
    });
    heroGripEl.addEventListener("pointermove", (e) => {
      if (dragStartY == null) return;
      const dy = e.clientY - dragStartY;
      if (Math.abs(dy) > 6) dragMoved = true;
      if (dy > 18) { heroUserCollapsed = false; setHeroCollapsed(false); dragStartY = e.clientY; }       // w dół → rozwiń (auto wraca)
      else if (dy < -18) { heroUserCollapsed = true; setHeroCollapsed(true); dragStartY = e.clientY; }   // w górę → zwiń (jawne, przykleja)
    });
    const endDrag = () => { dragStartY = null; };
    heroGripEl.addEventListener("pointerup", endDrag);
    heroGripEl.addEventListener("pointercancel", endDrag);
    heroGripEl.addEventListener("click", () => {
      if (dragMoved) { dragMoved = false; return; } // to było przeciągnięcie, nie tap
      const willCollapse = !document.body.classList.contains("hero-collapsed");
      // Jawny tap usera: zwinięcie „przykleja się" (nie rozwijaj auto przy górze);
      // jawne rozwinięcie przywraca tryb automatyczny.
      heroUserCollapsed = willCollapse;
      setHeroCollapsed(willCollapse);
      replayPop(heroGripEl, "btn-pop");
    });
  }
  // Snappy sync na końcu animacji (poza fallbackiem w setHeroCollapsed).
  heroEl.addEventListener("transitionend", (e) => {
    if (/** @type {TransitionEvent} */ (e).propertyName === "max-height" && typeof syncTableViewportHeight === "function") {
      syncTableViewportHeight();
    }
  });
  window.addEventListener("resize", () => {
    if (!heroIsNarrow()) { heroUserCollapsed = false; setHeroCollapsed(false); } // desktop → rozwiń + reset intencji
  });
}

// Komórki z podpowiedzią pełnej wartości: td + th (nagłówki kolumn i wiersza przewodniego).
function getTooltipCell(target) {
  if (!target || target.closest(".col-resizer")) return null;
  const cell = target.closest("td, th");
  if (!cell || cell.classList.contains("corner-cell")) return null;
  // numery wierszy i litery kolumn to przyciski zaznaczania (cały wiersz/kolumna) — dymek „C”
  // po stuknięciu litery tylko zasłaniał pasek formuły
  if (cell.classList.contains("row-head") || cell.classList.contains("guide-cell")) return null;
  return cell;
}

// pointerenter/leave tylko przy myszy — iPad syntetyzuje hover podczas scrolla,
// showCellTooltip robi reflow i zabija momentum (H3).
if (!window.matchMedia || window.matchMedia("(pointer: fine)").matches) {
  tableEl.addEventListener("pointerenter", (e) => {
    // Wciśnięty przycisk = zaznaczanie/przeciąganie uchwytu. Dymek („Przeliczone na dziś…”)
    // wyskakiwał wtedy nad zaznaczeniem i je zasłaniał (film 2026-10-31).
    if (e.buttons) { hideCellTooltip(); return; }
    const cell = getTooltipCell(e.target);
    if (cell) showCellTooltip(cell);
  }, true);
  tableEl.addEventListener("pointerdown", (e) => { if (e.pointerType === "mouse") hideCellTooltip(); }, true);

  tableEl.addEventListener("pointerleave", (e) => {
    const cell = getTooltipCell(e.target);
    if (cell) hideCellTooltip();
  }, true);
}

// Podpowiedź wartości komórki pokazujemy DOPIERO na tapnięcie (touchend bez ruchu),
// a NIE na touchstart. Wcześniej każdy start gestu przewijania odpalał showCellTooltip,
// który robi wymuszony reflow (scrollWidth/clientWidth + getBoundingClientRect ×2) i pokazuje
// tooltip z backdrop-filter blur(8px) — synchronicznie w handlerze touchstart, na starcie
// KAŻDEGO machnięcia i na każdej komórce z przyciętym tekstem (daty/nazwy). Na iOS to
// „hamowało" scroll pod palcem. Teraz: touchmove > próg = to przewijanie, nie tap → cisza.
// Wszystkie listenery passive → nigdy nie blokują natywnego przewijania.
let cellTapCell = null, cellTapX = 0, cellTapY = 0, cellTapMoved = false;
tableEl.addEventListener("touchstart", (e) => {
  const cell = getTooltipCell(e.target);
  if (!cell) { cellTapCell = null; return; }
  cellTapCell = cell;
  cellTapMoved = false;
  const t = e.touches[0];
  cellTapX = t ? t.clientX : 0;
  cellTapY = t ? t.clientY : 0;
}, { passive: true });
tableEl.addEventListener("touchmove", (e) => {
  if (!cellTapCell || cellTapMoved) return;
  const t = e.touches[0];
  if (!t) return;
  if (Math.abs(t.clientX - cellTapX) > 8 || Math.abs(t.clientY - cellTapY) > 8) {
    cellTapMoved = true; // ruch = przewijanie, nie tapnięcie → nie pokazuj podpowiedzi
  }
}, { passive: true });
tableEl.addEventListener("touchend", () => {
  const cell = cellTapCell;
  cellTapCell = null;
  if (!cell || cellTapMoved) return;
  if (activeCellEditor) return; // podczas edycji nie pokazuj tooltipa (kolidowałby z dropdownem)
  showCellTooltip(cell, true);
}, { passive: true });

window.addEventListener("resize", () => {
  syncHorizontalScrollbar();
  hideCellTooltip();
  syncSidebarHandle();
});

// Powrót PWA z tła (tablet) / przywrócenie z bfcache: innerHeight mógł się zmienić
// (pasek przeglądarki na iOS, obrót), a panel tabeli trzymał STARĄ wysokość →
// „skurczona" przestrzeń robocza. Przelicz layout na wznowieniu (idempotentne, rAF).
function resyncViewportOnResume() {
  if (typeof syncTableViewportHeight === "function") syncTableViewportHeight();
  syncHorizontalScrollbar();
  syncSidebarHandle();
}
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible") resyncViewportOnResume();
});
window.addEventListener("pageshow", resyncViewportOnResume);

if (quickSearchBtn) {
  quickSearchBtn.addEventListener("click", commitQuickSearch);
}

if (quickSearchColumnsBtn) {
  quickSearchColumnsBtn.addEventListener("click", () => {
    lastPickerTriggerEl = quickSearchColumnsBtn;
    openColumnPicker("filter1");
  });
}

// „Więcej" w pasku szukania — tylko telefon (CSS chowa przycisk >768px). Pasek ma być
// jednym wierszem, bo zawinięty w 4 rzędy zjadał okno tabeli (lag przewijania na iPhonie).
// Kropka na przycisku: schowana opcja odbiega od domyślnej (akcja ≠ Filtruj, operatory,
// wszystkie arkusze) — inaczej zmieniony tryb byłby niewidoczny po zwinięciu.
(function wireQsMore() {
  const btn = document.getElementById("qsMoreBtn");
  if (!btn || !quickSearchWrap) return;
  const scopeBtn = document.getElementById("qsAllSheets");
  const syncBadge = () => {
    const custom = (quickSearchActionEl && quickSearchActionEl.value !== "filter")
      || (quickSearchOperatorsEl && quickSearchOperatorsEl.checked)
      || (scopeBtn && scopeBtn.getAttribute("aria-pressed") === "true");
    btn.classList.toggle("has-custom", !!custom);
  };
  btn.addEventListener("click", () => {
    const open = !quickSearchWrap.classList.contains("qs-expanded");
    quickSearchWrap.classList.toggle("qs-expanded", open);
    btn.setAttribute("aria-expanded", String(open));
    syncTableViewportHeight();
  });
  if (quickSearchActionEl) quickSearchActionEl.addEventListener("change", syncBadge);
  if (quickSearchOperatorsEl) quickSearchOperatorsEl.addEventListener("change", syncBadge);
  if (scopeBtn) new MutationObserver(syncBadge).observe(scopeBtn, { attributes: true, attributeFilter: ["aria-pressed"] });
  syncBadge();
})();

// Pisanie w szukaniu → pole bierze cały swój rząd (pomysł Mateusza 2026-10-25, podpatrzony
// w innym programie): sąsiednie przyciski z TEGO rzędu (Aa, 🔧, ▾ na telefonie; tryb, powiększenie,
// Widok/Więcej szerzej) i tak nie są wtedy potrzebne, a dłuższe zapytanie i podgląd wyników
// dostają miejsce. Wraca po dotknięciu/kliknięciu poza polem albo po Tab dalej.
// Sygnałem NIE może być sam blur pola: iOS nie daje fokusu przyciskom, więc tapnięcie w ≠ / lupę
// / ⚙ w polu wyglądałoby jak wyjście — dlatego liczy się, GDZIE padło dotknięcie.
(function wireQsFocusWide() {
  const toolbar = quickSearchWrap && quickSearchWrap.parentElement;
  if (!toolbar || !quickSearchEl || !toolbar.classList.contains("table-toolbar")) return;
  const reduce = window.matchMedia ? window.matchMedia("(prefers-reduced-motion: reduce)") : { matches: false };
  const MS = 240;
  // Dotknięcie w polu trwa od naciśnięcia do chwilę po puszczeniu (iOS gubi fokus pola przy
  // tapnięciu w przycisk dopiero przy „click”, czyli PO puszczeniu palca).
  let insideUntil = 0;
  // tylko to, co stoi w jednym rzędzie z polem — przy innym zawijaniu (⚙ otwarte, wąski tablet)
  // przyciski z drugiego rzędu zostają na miejscu
  const rowmates = () => {
    const q = quickSearchWrap.getBoundingClientRect();
    return /** @type {HTMLElement[]} */ (Array.from(toolbar.children)).filter((el) => {
      if (el === quickSearchWrap || el.hidden) return false;
      const r = el.getBoundingClientRect();
      return r.width > 0 && r.top < q.bottom - 4 && r.bottom > q.top + 4;
    });
  };
  const set = (on) => {
    if (on === toolbar.classList.contains("qs-wide")) return;
    if (on) {
      const mates = rowmates();
      if (!mates.length) return;
      // max-width z bieżącej szerokości → CSS zsuwa do 0 płynnie (z „none” przejścia nie ma)
      mates.forEach((el) => { el.classList.remove("qs-yield-back"); el.style.maxWidth = `${el.offsetWidth}px`; });
      void toolbar.offsetWidth;
      mates.forEach((el) => el.classList.add("qs-yield"));
      toolbar.classList.add("qs-wide");
      return;
    }
    toolbar.classList.remove("qs-wide");
    toolbar.querySelectorAll(":scope > .qs-yield").forEach((/** @type {HTMLElement} */ el) => {
      el.classList.remove("qs-yield");
      el.classList.add("qs-yield-back");
      setTimeout(() => {
        if (el.classList.contains("qs-yield")) return;
        el.classList.remove("qs-yield-back");
        el.style.maxWidth = "";
      }, reduce.matches ? 0 : MS + 40);
    });
  };
  quickSearchEl.addEventListener("focus", () => set(true));
  document.addEventListener("pointerdown", (e) => {
    if (quickSearchWrap.contains(/** @type {Node} */ (e.target))) { insideUntil = Infinity; return; }
    insideUntil = 0;
    set(false);
  }, true);
  const endInside = () => { if (insideUntil === Infinity) insideUntil = performance.now() + 400; };
  document.addEventListener("pointerup", endInside, true);
  document.addEventListener("pointercancel", endInside, true);
  quickSearchWrap.addEventListener("focusout", (e) => {
    const to = /** @type {Node | null} */ (e.relatedTarget);
    if (to && quickSearchWrap.contains(to)) return;
    if (!to && performance.now() < insideUntil) return; // tapnięcie w przycisk w polu (iOS)
    // fokus poszedł dalej (Tab, skrót do tabeli, Esc, „✓”/„Gotowe” nad klawiaturą iPhone'a) —
    // chyba że zaraz wraca do pola. Panel podpowiedzi znika razem z poszerzeniem: po „✓”
    // wisiałby nad tabelą i trzeba by go zamykać osobnym tapnięciem (Mateusz 2026-10-25).
    // Chowanie klawiatury nie jest potrzebne, żeby zobaczyć listę — mieści się nad nią (qsFitLive).
    setTimeout(() => {
      if (quickSearchWrap.contains(document.activeElement)) return;
      set(false);
      const ctx = qsContexts.find((c) => c.inputEl === quickSearchEl);
      if (ctx) hideQsLive(ctx);
    }, 0);
  });
  // Drugie zabezpieczenie (nagranie Mateusza z iPhone'a 2026-11-20, klawiatura SwiftKey): po „✓” klawiatura
  // znikała, a lista „Przypięte / Ostatnie” dalej wisiała nad tabelą — fokus nie zawsze odchodzi z pola.
  // Klawiatura schowana (widoczna wysokość wraca) przy pracy w Szukaj = koniec szukania: pole puszcza fokus,
  // lista i poszerzenie się zwijają. Bez klawiatury ekranowej (iPad z klawiaturą, komputer) to się nie odpala.
  const vv = window.visualViewport;
  if (vv) {
    let kbOpen = false;
    vv.addEventListener("resize", () => {
      const open = swbKeyboardOpen();
      const closed = kbOpen && !open;
      kbOpen = open;
      if (!closed) return;
      const ctx = qsContexts.find((c) => c.inputEl === quickSearchEl);
      const inField = quickSearchWrap.contains(document.activeElement);
      const listOpen = !!(ctx && ctx.liveEl && !ctx.liveEl.classList.contains("hidden"));
      if (!inField && !listOpen) return;
      if (inField) /** @type {HTMLElement} */ (document.activeElement).blur();
      set(false);
      if (ctx) hideQsLive(ctx);
    });
  }
})();

// Panel podpowiedzi/wyników zawsze w WIDOCZNYM obszarze: na iPhonie klawiatura zasłaniała
// dół listy (max-height 50dvh nie maleje przy klawiaturze). Liczone w układzie rectów
// (visual viewport: 0 … vv.height) — patrz GOTCHA iOS o visual/layout viewport.
function qsFitLive(liveEl) {
  if (!liveEl || liveEl.classList.contains("hidden")) return;
  const vv = window.visualViewport;
  const visibleH = vv ? vv.height : window.innerHeight;
  const top = liveEl.getBoundingClientRect().top;
  const avail = Math.floor(visibleH - top - 10);
  const cap = Math.floor(window.innerHeight * 0.5);
  liveEl.style.maxHeight = `${Math.max(120, Math.min(cap, avail))}px`;
}
(function wireQsFitLive() {
  const els = ["qsLiveResults", "qsLiveResultsPopup"].map((id) => document.getElementById(id)).filter((el) => el !== null);
  if (!els.length) return;
  let raf = 0;
  const fitAll = () => { raf = 0; els.forEach(qsFitLive); };
  const schedule = () => { if (!raf) raf = requestAnimationFrame(fitAll); };
  els.forEach((el) => new MutationObserver(schedule).observe(el, { childList: true, attributes: true, attributeFilter: ["class"] }));
  if (window.visualViewport) {
    window.visualViewport.addEventListener("resize", schedule);
    window.visualViewport.addEventListener("scroll", schedule);
  }
  window.addEventListener("resize", schedule);
})();

// Klawiatura: cały zestaw ikonek to JEDEN przystanek Tab (roving tabindex, ←/→),
// jak segmenty — cztery osobne przystanki rozciągałyby obieg Tab w oknie szukania.
document.querySelectorAll(".qs-flags").forEach((group) => {
  const btns = /** @type {HTMLElement[]} */ (Array.from(group.querySelectorAll(".qs-flag")));
  btns.forEach((b, i) => { b.tabIndex = i === 0 ? 0 : -1; });
  group.addEventListener("keydown", (/** @type {KeyboardEvent} */ e) => {
    const i = btns.indexOf(/** @type {HTMLElement} */ (document.activeElement));
    if (i < 0) return;
    /** @type {number | null} */ let next = null;
    if (e.key === "ArrowRight") next = (i + 1) % btns.length;
    if (e.key === "ArrowLeft") next = (i - 1 + btns.length) % btns.length;
    if (e.key === "Home") next = 0;
    if (e.key === "End") next = btns.length - 1;
    if (next === null) return;
    e.preventDefault();
    e.stopPropagation(); // strzałki nie idą do tabeli ani listy wyników
    btns[i].tabIndex = -1;
    btns[next].tabIndex = 0;
    btns[next].focus();
  });
});

// Klik w ikonkę w polu: zmienia Filtr 1, przelicza podgląd, a jeśli to zapytanie
// JUŻ jest zastosowane z paska — od razu przefiltrowuje (inaczej „≠" przy aktywnym
// filtrze wyglądałoby na martwe). W oknie (popup) czekamy na Enter jak dotąd.
document.querySelectorAll(".qs-flag[data-qs-flag]").forEach((/** @type {HTMLElement} */ btn) => {
  btn.addEventListener("click", (/** @type {MouseEvent} */ e) => {
    toggleQuickSearchFlag(btn.dataset.qsFlag);
    const inPopup = !!(quickSearchPopupEl && quickSearchPopupEl.contains(btn));
    const inputEl = inPopup ? quickSearchPopupInput : quickSearchEl;
    // Myszą/palcem → fokus wraca do pola (pisze się dalej); z klawiatury zostaje na ikonce.
    if (inputEl && e.detail > 0) inputEl.focus({ preventScroll: true });
    refreshQsLivePreview();
    const typed = inputEl ? inputEl.value.trim() : "";
    if (!inPopup && typed && typed === (searchQueryEl.value || "").trim()) {
      applyFilters();
      sortRows();
      scheduleViewRefresh({ table: true, analyses: true, filterBadge: true });
    }
  });
});

// Enter uruchamia szukanie z DOWOLNEGO elementu szybkiego szukania (pole, selecty
// trybu/akcji) — nie tylko z pola tekstowego. Wyjątek: fokus na kontroli, którą
// Enter/aktywacja ma obsłużyć natywnie (przycisk, checkbox, radio, live-hit) —
// ważne na tablecie z klawiaturą bez touchpada (Tab → Enter).
function qsEnterShouldActivateControl(target) {
  if (!target || typeof target.closest !== "function") return false;
  if (target.closest(".qs-live-item")) return true;
  if (target.closest("button")) return true;
  if (target.closest('input[type="checkbox"], input[type="radio"]')) return true;
  const label = target.closest("label");
  if (label && label.querySelector('input[type="checkbox"], input[type="radio"]')) return true;
  return false;
}

// [EN] Checkbox/radio: Enter nie przełącza natywnie (robi to Space) — klikamy sami.
// Przyciski: false → zostaw natywny Enter.
function qsActivateFocusedControl(target) {
  if (!target || typeof target.closest !== "function") return false;
  const input = target.closest('input[type="checkbox"], input[type="radio"]')
    || target.closest("label")?.querySelector('input[type="checkbox"], input[type="radio"]');
  if (!input || input.disabled) return false;
  input.click();
  return true;
}

function attachQuickSearchEnter(container, handler) {
  if (!container) return;
  container.addEventListener("keydown", (e) => {
    if (e.key !== "Enter") return;
    if (qsEnterShouldActivateControl(e.target)) {
      if (qsActivateFocusedControl(e.target)) e.preventDefault();
      e.stopPropagation(); // nie dubluj z document keydown (bootstrap)
      return;
    }
    e.preventDefault();
    e.stopPropagation();
    handler();
  });
}
attachQuickSearchEnter(quickSearchWrap, commitQuickSearch);   // pasek pod przyciskiem (z zakresem)
attachQuickSearchEnter(quickSearchPopupEl, commitQuickSearch); // okno ze skrótu Cmd+Shift+F
if (quickSearchPopupBtn) {
  quickSearchPopupBtn.addEventListener("click", commitQuickSearch); // Enter / Szukaj = ten sam commit (zakres arkuszy)
}
if (quickSearchPopupColumnsBtn) {
  quickSearchPopupColumnsBtn.addEventListener("click", () => {
    lastPickerTriggerEl = quickSearchPopupColumnsBtn;
    openColumnPicker("filter1");
  });
}
if (quickSearchPopupEl) {
  quickSearchPopupEl.addEventListener("click", (e) => {
    if (e.target === quickSearchPopupEl) closeQuickSearchPopup();
  });
}


resetFiltersBtn.addEventListener("click", () => {
  resetFilterInputs();
  swbPinnedRows = null;
  viewRows = baseRows.slice();
  sortRows();
  scheduleViewRefresh({ table: true, analyses: true });
  toast(t("filtersReset"), "info");
});

filter1PickBtn.addEventListener("click", () => {
  lastPickerTriggerEl = filter1PickBtn;
  openColumnPicker("filter1");
});
filter2PickBtn.addEventListener("click", () => {
  lastPickerTriggerEl = filter2PickBtn;
  openColumnPicker("filter2");
});
datePickBtn.addEventListener("click", () => {
  lastPickerTriggerEl = datePickBtn;
  openColumnPicker("date");
});

quickRangeButtons.forEach((/** @type {HTMLElement} */ btn) => {
  btn.addEventListener("click", () => {
    const days = parseInt(btn.dataset.range || "30", 10);
    dateModeEl.value = "last_n_days";
    lastDaysEl.value = String(days);
    updateDateChipsActive();
    filtersCommitted = true;
    applyFilters();
    sortRows();
    renderActiveTable();
    updateFilterBadge();
  });
});

selectAllBtn.addEventListener("click", () => {
  if (activePickerKey === "groupby") {
    toast(t("groupByLimitReached"), "info");
    return;
  }
  columnListEl.querySelectorAll("input[type=checkbox]").forEach((/** @type {HTMLInputElement} */ cb) => {
    cb.checked = activePickerKey === "measures" && cb.value === "count_rows" ? false : true;
  });
});

clearAllBtn.addEventListener("click", () => {
  columnListEl.querySelectorAll("input[type=checkbox]").forEach((/** @type {HTMLInputElement} */ cb) => {
    cb.checked = false;
  });
});

applyPickBtn.addEventListener("click", () => {
  if (!activePickerKey) return;
  const checked = /** @type {HTMLInputElement[]} */ (Array.from(columnListEl.querySelectorAll("input[type=checkbox]")))
    .filter((cb) => cb.checked)
    .map((cb) => cb.value);
  if (activePickerKey === "groupby") {
    const selected = checked.slice(0, 3);
    aggregationWorkbenchState.groupBy = selected[0] || "";
    aggregationWorkbenchState.groupBy2 = selected[1] || "";
    aggregationWorkbenchState.groupBy3 = selected[2] || "";
    renderAggregationWorkbench();
    closeColumnPicker();
    return;
  }
  if (activePickerKey === "measures") {
    aggregationWorkbenchState.measures = checked.length ? checked : ["count_rows"];
    renderAggregationWorkbench();
    closeColumnPicker();
    return;
  }
  if (checked.length === currentHeaders.length) {
    columnSelections[activePickerKey].clear();
  } else {
    columnSelections[activePickerKey] = new Set(checked);
  }
  const pickerKey = activePickerKey;
  updateColumnSummary();
  updateFilterBadge();
  closeColumnPicker();
  if (pickerKey === "filter1") refreshQsLivePreview();
});

if (addSortRuleBtn) {
  addSortRuleBtn.addEventListener("click", () => {
    if (!currentHeaders.length) {
      toast(t("firstLoadSheet"), "info");
      return;
    }
    const col = sortColumnSelectEl?.value;
    const dir = sortDirectionSelectEl?.value === "desc" ? "desc" : "asc";
    if (!col) return;
    multiSortState = multiSortState.filter((rule) => rule.col !== col);
    multiSortState.push({ col, dir });
    normalizeSortState();
    applyCurrentSort();
    toast(t("addedSortRule"), "info");
  });
}

if (sortRulesListEl) {
  sortRulesListEl.addEventListener("click", (e) => {
    const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("button[data-sort-action]"));
    if (!btn) return;
    const action = btn.dataset.sortAction;
    const index = parseInt(btn.dataset.sortIndex || "", 10);
    if (!Number.isFinite(index) || index < 0 || index >= multiSortState.length) return;

    if (action === "remove") {
      multiSortState.splice(index, 1);
    } else if (action === "toggle") {
      multiSortState[index].dir = multiSortState[index].dir === "asc" ? "desc" : "asc";
    } else if (action === "up" && index > 0) {
      [multiSortState[index - 1], multiSortState[index]] = [multiSortState[index], multiSortState[index - 1]];
    } else if (action === "down" && index < multiSortState.length - 1) {
      [multiSortState[index + 1], multiSortState[index]] = [multiSortState[index], multiSortState[index + 1]];
    }

    normalizeSortState();
    applyCurrentSort();
  });
}

if (saveSortPresetBtn) {
  saveSortPresetBtn.addEventListener("click", async () => {
    normalizeSortState();
    if (!multiSortState.length) {
      toast(t("noSortsToSave"), "warning");
      return;
    }
    if (swbBlockedByPassword()) return;
    const rules = multiSortState.map((rule) => ({ ...rule })); // przed pytaniem o nazwę: w tym czasie może się otworzyć plik z hasłem
    const name = await appPrompt(t("presetNamePrompt"), "", { title: t("presetSaveTitle"), maxLength: 60, validate: (v) => (v ? "" : t("dlgNameEmpty")) });
    if (!name || !name.trim()) return;
    const trimmed = name.trim();
    const presets = loadSortPresets().filter((preset) => preset.name !== trimmed);
    presets.push({ name: trimmed, rules });
    presets.sort((a, b) => a.name.localeCompare(b.name, "pl"));
    saveSortPresets(presets);
    renderSortPresets();
    if (sortPresetSelectEl) sortPresetSelectEl.value = trimmed;
    toast(t("sortPresetSaved"), "success");
  });
}

if (applySortPresetBtn) {
  applySortPresetBtn.addEventListener("click", () => {
    const name = sortPresetSelectEl?.value;
    if (!name) {
      toast(t("choosePresetToast"), "info");
      return;
    }
    const preset = loadSortPresets().find((item) => item.name === name);
    if (!preset) {
      toast(t("presetNotFound"), "warning");
      renderSortPresets();
      return;
    }
    multiSortState = Array.isArray(preset.rules) ? preset.rules.map((rule) => ({ col: rule.col, dir: rule.dir })) : [];
    normalizeSortState();
    applyCurrentSort();
    toast(t("sortPresetLoaded"), "success");
  });
}

if (deleteSortPresetBtn) {
  deleteSortPresetBtn.addEventListener("click", () => {
    const name = sortPresetSelectEl?.value;
    if (!name) {
      toast(t("choosePresetToDelete"), "info");
      return;
    }
    const presets = loadSortPresets().filter((preset) => preset.name !== name);
    saveSortPresets(presets);
    renderSortPresets();
    toast(t("sortPresetDeleted"), "info");
  });
}

columnPickerEl.addEventListener("click", (e) => {
  if (e.target === columnPickerEl) closeColumnPicker();
});

columnPickerEl.addEventListener("keydown", handlePickerKeydown);

closePickerBtn.addEventListener("click", () => {
  closeColumnPicker();
});
columnSearchEl.addEventListener("input", filterColumnList);

exportCsvBtn.addEventListener("click", openExportModal);
if (exportModalEl) {
  const exportSelectAllEl = document.getElementById("exportSelectAll");
  const exportClearAllEl = document.getElementById("exportClearAll");
  const closeExportEl = document.getElementById("closeExport");
  // Przy aktywnej szukajce „zaznacz/wyczyść” działa na WIDOCZNE kolumny.
  const setAllExportCols = (checked) => {
    exportColumnListEl.querySelectorAll(".field:not(.hidden) input[type=checkbox]").forEach((/** @type {HTMLInputElement} */ cb) => { cb.checked = checked; });
    updateExportColCount();
  };
  if (exportSelectAllEl) exportSelectAllEl.addEventListener("click", () => setAllExportCols(true));
  if (exportClearAllEl) exportClearAllEl.addEventListener("click", () => setAllExportCols(false));
  if (closeExportEl) closeExportEl.addEventListener("click", closeExportModal);
  document.getElementById("exportCancel")?.addEventListener("click", closeExportModal);
  document.getElementById("exportRunAction")?.addEventListener("click", runExportAction);
  exportColumnListEl.addEventListener("change", updateExportColCount);
  document.getElementById("exportColSearch")?.addEventListener("input", filterExportColumns);
  const formatsEl = document.getElementById("exportFormats");
  if (formatsEl) {
    formatsEl.addEventListener("click", (e) => {
      const btn = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-format]"));
      if (!btn || !EXPORT_FORMATS.includes(btn.dataset.format ?? "")) return;
      exportPrefs.format = btn.dataset.format;
      syncExportFormatUi();
    });
    // Strzałki jak w zwykłej grupie radio.
    formatsEl.addEventListener("keydown", (e) => {
      if (!["ArrowRight", "ArrowLeft", "ArrowDown", "ArrowUp"].includes(e.key)) return;
      e.preventDefault();
      const i = EXPORT_FORMATS.indexOf(exportPrefs.format);
      const step = e.key === "ArrowRight" || e.key === "ArrowDown" ? 1 : -1;
      exportPrefs.format = EXPORT_FORMATS[(i + step + EXPORT_FORMATS.length) % EXPORT_FORMATS.length];
      syncExportFormatUi();
      /** @type {HTMLElement | null} */ (formatsEl.querySelector(`[data-format="${exportPrefs.format}"]`))?.focus();
    });
  }
  document.getElementById("exportCsvSep")?.addEventListener("change", (/** @type {Event & { target: HTMLSelectElement }} */ e) => {
    exportPrefs.sep = e.target.value === "auto" || EXPORT_SEPARATORS[e.target.value] ? e.target.value : "auto";
    syncExportFormatUi();
  });
  document.getElementById("exportCsvBom")?.addEventListener("change", (/** @type {Event & { target: HTMLInputElement }} */ e) => { exportPrefs.bom = !!e.target.checked; });
  exportModalEl.addEventListener("click", (e) => { if (e.target === exportModalEl) closeExportModal(); });
  exportModalEl.addEventListener("keydown", handleExportModalKeydown);
}
// Reset sortowania = kolejność wierszy z pliku. Jedno miejsce dla przycisku w panelu,
// chipa „sortowanie: … ×” w pasku filtrów i skrótu Ctrl/⌘+Alt+R.
function swbResetSort() {
  if (!Array.isArray(multiSortState) || !multiSortState.length) {
    toast(t("sortNothingToReset"), "info");
    return false;
  }
  multiSortState = [];
  normalizeSortState();
  applyCurrentSort();
  toast(t("defaultSortRestored"), "info");
  return true;
}
if (resetSortBtn) resetSortBtn.addEventListener("click", () => swbResetSort());
saveBtn.addEventListener("click", () => {
  if (!canFSA) {
    toast(t("webSaveInfo"), "info");
    return;
  }
  saveWorkbook();
});
saveAsBtn.addEventListener("click", saveWorkbookAs);
resetWidthsBtn.addEventListener("click", () => {
  manualColumnWidths = {};
  manualRowHeights = {};
  renderActiveTable();
  toast(t("widthsRestored"), "info");
});

// Shift+klik buduje zakres komórek — wtedy zablokuj natywne (OS-owe) zaznaczanie
// tekstu, by nie „łapało" treści komórek. Przeciągnięcie po kilku komórkach zaznacza
// ZAKRES (dragSel wyżej); w obrębie jednej komórki dalej zaznacza tekst.
tableEl.addEventListener("mousedown", (e) => {
  if (e.shiftKey && gridCellFromEvent(e)) e.preventDefault();
});

// DOTYK: „tap-to-edit" — powtórny tap w już zaznaczoną komórkę wchodzi w edycję.
// Cache media-query (pointer: coarse), bo sprawdzamy je przy każdym tapnięciu.
const cellTapCoarseMQ = typeof matchMedia === "function" ? matchMedia("(pointer: coarse)") : null;

// BŁĄD ZGŁOSZONY Z IPHONE'A (2026-09-22): tapnięcie W EDYTOWANĄ komórkę zamykało edycję.
// Przyczyna: pole edycji nie wypełnia całej komórki — wokół niego zostaje kilka pikseli
// paddingu `td`. Tap w ten margines to dla przeglądarki kliknięcie w KOMÓRKĘ, nie w pole:
// input traci focus → blur → commit → edytor się zamyka. A że systemowe menu („Kopiuj/
// Wklej") wywołuje się właśnie tapnięciem w zaznaczony tekst, to raz się udawało, raz nie.
// Umowa jest prosta i taka, jakiej użytkownik się spodziewa: zamyka DOPIERO tap POZA
// edytowaną komórką. Stąd znacznik czasu ostatniego tapnięcia w jej obrębie — czytają go
// i handler kliknięcia siatki, i blur (blur nie niesie informacji o tym, co go wywołało).
let lastPointerInEditedCell = 0;
// Rodzaj wskaźnika ostatniego wciśnięcia w siatce: zdarzenie click nie wszędzie niesie
// pointerType (starsze WebKity), a media query (pointer: coarse) mówi o urządzeniu, nie
// o geście — iPad z myszką/rysikiem to też „coarse”.
let lastTbodyPointerType = "";
let lastCellTap = { key: "", at: 0 }; // podwójne stuknięcie palcem = edycja (onGridCellClick)
tableEl.addEventListener("pointerdown", (e) => { lastTbodyPointerType = e.pointerType || ""; }, true);
document.addEventListener("pointerdown", (e) => {
  if (!activeCellEditor || !activeCellEditor.td) return;
  if (e.target === activeCellEditor.input) return;      // normalne wejście w pole
  if (activeCellEditor.td.contains(swbTouchEl(e))) lastPointerInEditedCell = Date.now();
}, true);

// Komórka siatki pod zdarzeniem: dane (tbody) albo wiersz nad nagłówkiem (thead tr.pre-row).
function gridCellFromEvent(e) {
  const td = e.target.closest?.("td");
  if (!td || td.classList.contains("row-head")) return null;
  if (tbodyEl.contains(td)) return td;
  return td.classList.contains("pre-cell") && td.parentElement?.dataset.rowKey ? td : null;
}

function onGridCellClick(e) {
  // koniec przeciągania myszą po komórkach (zaznaczony zakres) — to nie jest kliknięcie
  if (Date.now() - dragSelEndedAt < 350) return;
  const td = gridCellFromEvent(e);
  if (!td) return;
  // Tap w edytowaną komórkę (także w jej margines) — zostajemy w edycji i oddajemy
  // pole palcowi, zamiast traktować to jak kliknięcie w siatkę.
  if (activeCellEditor && activeCellEditor.td === td) {
    activeCellEditor.input.focus();
    return;
  }
  const tr = td.parentElement;
  const rowKey = tr?.dataset.rowKey || "";
  const colIndex0 = parseInt(td.dataset.colIndex || "", 10);
  if (!rowKey || !Number.isFinite(colIndex0)) return;
  // Shift+klik:
  //  - jest już kotwica → rozszerz zaznaczenie do prostokąta (zakres myszą/dotykiem);
  //  - brak kotwicy → od razu zaznacz pojedynczą komórkę (zakres 1×1), bez kroku
  //    „najpierw cały wiersz, dopiero potem komórka".
  if (e.shiftKey) {
    // Shift+klik = poziom komórki: bez kotwicy zaznacza jedną komórkę, z kotwicą
    // rozciąga prostokąt. Od teraz ustala też, czym ruszają zwykłe strzałki.
    setSelectionKind("cell", { repaint: false });
    if (!focusedCellState) {
      setFocusedCell(rowKey, colIndex0, { scroll: false });
    }
    setSelectedCell(rowKey, colIndex0, { scroll: false });
    clearTextSelection(); // sprzątnij ewentualną resztkę zaznaczenia tekstu
    giveGridDomFocus();
    return;
  }
  // PALEC — jak w Excelu na telefonie (przewodnik Microsoftu, 2026-10-31):
  //   • stuknięcie W ZAZNACZONĄ komórkę albo w zaznaczony zakres = menu działań
  //     (Wytnij, Kopiuj, Wklej, Wypełnij…), zaznaczenie zostaje;
  //   • podwójne stuknięcie = edycja (u nas także pozycja „Edytuj” w tym menu);
  //   • przytrzymanie dalej otwiera to samo menu (filter-bar.js) — nasz dodatek.
  // Dawniej drugie stuknięcie od razu edytowało, a menu było tylko pod przytrzymaniem.
  if (lastTbodyPointerType === "touch" && !activeCellEditor) {
    const now = Date.now();
    const tapKey = `${rowKey}:${colIndex0}`;
    const dbl = lastCellTap.key === tapKey && now - lastCellTap.at < 420;
    lastCellTap = { key: tapKey, at: now };
    const rect = getSelectionRectangle();
    const inRange = !!(rect && (rect.rowCount > 1 || rect.colCount > 1) && rect.rowKeys.has(rowKey)
      && colIndex0 >= rect.colMin && colIndex0 <= rect.colMax);
    const sameCell = !inRange && focusedCellState && focusedCellState.rowKey === rowKey && focusedCellState.colIndex0 === colIndex0;
    if (dbl && (sameCell || inRange)) {
      if (typeof closeCellMenu === "function") closeCellMenu({ restoreFocus: false });
      if (inRange) { setSelectionKind("cell", { repaint: false }); setFocusedCell(rowKey, colIndex0, { scroll: false }); }
      openCellEditor(td);
      return;
    }
    if ((sameCell || inRange) && typeof openCellMenu === "function") {
      // menu POD komórką (albo nad nią), nie pod palcem — inaczej drugie stuknięcie
      // dwutapu trafiało w menu zamiast w komórkę (tak też robi Excel)
      openCellMenu(td, null);
      return;
    }
  }
  // Zwykły klik w PODGLĄDZIE wraca na poziom wiersza — patrz model gestów w core.js
  // (przeglądanie rekordów). W trybie EDYCJA klik/stuknięcie zaznacza KOMÓRKĘ: pole nazwy,
  // pasek formuły, formatowanie i uchwyt w rogu dotyczą jednej komórki, a podświetlony wiersz
  // nie mówił, której (zrzut z iPhone'a i film z desktopu 2026-10-31: „C6”/„D9” w polu nazwy,
  // uchwyt w rogu, ramki brak). Wiersz nad nagłówkiem nie jest rekordem — tam zawsze komórka.
  // Palec zawsze zaznacza komórkę (Excel na telefonie nie ma „trybu wiersza”; cały wiersz =
  // stuknięcie jego numeru). „Klik = wiersz” zostaje dla myszy w Podglądzie.
  const cellTap = (typeof swbIsEditMode === "function" && swbIsEditMode()) || rowKey.startsWith("pre:")
    || lastTbodyPointerType === "touch";
  setSelectionKind(cellTap ? "cell" : "row", { repaint: false });
  setFocusedCell(rowKey, colIndex0, { scroll: false });
  giveGridDomFocus();
  // Mysz: edycja dwuklikiem (tbody dblclick). Palec: podwójne stuknięcie — wyżej.
}
tbodyEl.addEventListener("click", onGridCellClick);
if (theadEl) theadEl.addEventListener("click", onGridCellClick);

// ── Zaznaczanie z nagłówków (jak w Excelu, mysz i palec) ─────────────────────────
// Numer wiersza = cały wiersz, litera kolumny = cała kolumna (od pierwszego do ostatniego
// wiersza widoku, razem z wierszami nad nagłówkiem), narożnik = wszystko. Shift rozciąga
// od bieżącej kotwicy. Wiersz/kolumna to zwykły zakres komórek — działa na nim menu,
// kopiowanie, formatowanie, statystyki.
function swbSelectWholeRows(key1, key2) {
  const view = swbSelView();
  const last = (view?.headers?.length || 1) - 1;
  setSelectionKind("cell", { repaint: false });
  setFocusedCell(key1, 0, { scroll: false });
  setSelectedCell(key2, last, { scroll: false });
}
function swbSelectWholeCols(c1, c2) {
  const view = swbSelView();
  if (!view || !view.rows.length) return;
  setSelectionKind("cell", { repaint: false });
  setFocusedCell(getRowSelectionKey(view.rows[0]), c1, { scroll: false });
  setSelectedCell(getRowSelectionKey(view.rows[view.rows.length - 1]), c2, { scroll: false });
}
tableEl.addEventListener("click", (/** @type {MouseEvent & { target: HTMLElement }} */ e) => {
  if (!workbook || !currentDisplayModel || currentDisplayModel.mode !== "wide") return;
  if (e.target.closest(".col-resizer, .row-resizer, input")) return;
  if (Date.now() < (typeof suppressCellClickUntil === "number" ? suppressCellClickUntil : 0)) return;
  const rowHead = e.target.closest("tr[data-row-key] > td.row-head");
  const guide = !rowHead && e.target.closest("thead tr.guide-row th.guide-cell");
  const corner = !rowHead && !guide && e.target.closest("thead tr.guide-row th.corner-cell");
  if (!rowHead && !guide && !corner) return;
  if (activeCellEditor && typeof flushCellEditor === "function") flushCellEditor();
  if (rowHead) {
    const key = rowHead.parentElement?.dataset.rowKey;
    swbSelectWholeRows(e.shiftKey && focusedCellState ? focusedCellState.rowKey : key, key);
  } else if (guide) {
    const col = /** @type {HTMLTableCellElement} */ (guide).cellIndex - 1; // [0] = narożnik
    swbSelectWholeCols(e.shiftKey && focusedCellState ? focusedCellState.colIndex0 : col, col);
  } else {
    swbSelectWholeCols(0, currentDisplayModel.headers.length - 1);
  }
  giveGridDomFocus();
});

// ── Zaznaczanie zakresu PRZECIĄGNIĘCIEM MYSZĄ (jak w Excelu) ─────────────────────
// Dawniej zakres dawał tylko Shift+klik / Shift+strzałki, więc jedynym „ciągnięciem” po
// siatce był kwadracik wypełniania — film 2026-10-31: użytkownik chciał zaznaczyć D9:D11,
// złapał uchwyt i pusta D9 wyczyściła datę w D10, a potem formuły w kolumnie E.
// Wciśnięcie w komórce i przejazd do INNEJ komórki = zakres od komórki startu do kursora
// (w obrębie jednej komórki dalej działa zwykłe zaznaczanie tekstu). Krawędzie okna tabeli
// przewijają ją, jak przy uchwycie. Palec ma własny gest (kółko w rogu, autofill.js).
/** @type {{ rowKey: any, col: number, active: boolean, last: { x: number, y: number }, raf: number } | null} */
let dragSel = null;          // { rowKey, col, active, last: {x,y}, raf }
let dragSelEndedAt = 0;
function gridCellAtPoint(x, y) {
  const el = document.elementFromPoint(x, y);
  const td = el && el.closest ? /** @type {HTMLElement | null} */ (el.closest("#dataTable tr[data-row-key] > td[data-col-index]")) : null;
  if (!td || td.classList.contains("row-head")) return null;
  const col = parseInt(td.dataset.colIndex ?? "", 10);
  return Number.isFinite(col) ? { rowKey: td.parentElement?.dataset.rowKey, col } : null;
}
function dragSelAutoScroll() {
  if (!dragSel || !dragSel.active || !tableWrapEl) return;
  const box = tableWrapEl.getBoundingClientRect();
  const { x, y } = dragSel.last;
  let dx = 0;
  let dy = 0;
  if (y > box.bottom - 24) dy = 16;
  else if (y < box.top + 24) dy = -16;
  if (x > box.right - 24) dx = 16;
  else if (x < box.left + 24) dx = -16;
  if (dx || dy) {
    tableWrapEl.scrollBy(dx, dy);
    const hit = gridCellAtPoint(Math.min(Math.max(x, box.left + 4), box.right - 4), Math.min(Math.max(y, box.top + 4), box.bottom - 4));
    if (hit) setSelectedCell(hit.rowKey, hit.col, { scroll: false });
  }
  dragSel.raf = requestAnimationFrame(dragSelAutoScroll);
}
function endDragSel() {
  if (!dragSel) return;
  const d = dragSel;
  dragSel = null;
  cancelAnimationFrame(d.raf);
  if (!d.active) return;
  dragSelEndedAt = Date.now();
  document.documentElement.classList.remove("swb-selecting");
  giveGridDomFocus();
}
tableEl.addEventListener("pointerdown", (/** @type {PointerEvent & { target: HTMLElement }} */ e) => {
  if (e.pointerType !== "mouse" || e.button !== 0 || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
  if (e.target.closest("input, .col-resizer, .row-resizer, .fill-handle")) return;
  const td = gridCellFromEvent(e);
  if (!td || (activeCellEditor && activeCellEditor.td === td)) return;
  dragSel = { rowKey: td.parentElement.dataset.rowKey, col: parseInt(td.dataset.colIndex, 10), active: false, last: { x: e.clientX, y: e.clientY }, raf: 0 };
});
window.addEventListener("pointermove", (e) => {
  if (!dragSel || e.pointerType !== "mouse") return;
  if (!(e.buttons & 1)) { endDragSel(); return; }
  dragSel.last = { x: e.clientX, y: e.clientY };
  const hit = gridCellAtPoint(e.clientX, e.clientY);
  if (!dragSel.active) {
    if (!hit || (hit.rowKey === dragSel.rowKey && hit.col === dragSel.col)) return;
    if (typeof flushCellEditor === "function") flushCellEditor();
    dragSel.active = true;
    setSelectionKind("cell", { repaint: false });
    setFocusedCell(dragSel.rowKey, dragSel.col, { scroll: false });
    document.documentElement.classList.add("swb-selecting");
    clearTextSelection();
    dragSel.raf = requestAnimationFrame(dragSelAutoScroll);
  }
  e.preventDefault();
  if (hit) setSelectedCell(hit.rowKey, hit.col, { scroll: false });
});
window.addEventListener("pointerup", endDragSel);
window.addEventListener("pointercancel", endDragSel);

// --- Edycja komórki (inline input) ---------------------------------------
// Edycja działa tylko w trybie "wide": wiersze long-view są syntetyczne i nie
// mapują się 1:1 na komórki arkusza. Zapis idzie przez updateSheetCell()
// (workbook.js), który zachowuje styl/format i blokuje formuły.
/** @type {{ td: HTMLElement, input: HTMLInputElement, base: string | null, typing: boolean, book: any, sheet: string, commit: () => void, close: () => void, write: () => boolean } | null} */
let activeCellEditor = null;

function getRowByKey(rowKey) {
  if (!rowKey || !currentDisplayModel || !Array.isArray(currentDisplayModel.rows)) return null;
  // „pre:N” = wiersz nad nagłówkiem (widok zaznaczenia, table.js swbSelView)
  if (rowKey.startsWith("pre:")) {
    const view = typeof swbSelView === "function" ? swbSelView() : null;
    const i = view ? swbSelIndexOfKey(view, rowKey) : -1;
    return view && i >= 0 ? view.rows[i] : null;
  }
  return currentDisplayModel.rows.find((r) => getRowSelectionKey(r) === rowKey) || null;
}

// Wysokość dropdownu podpowiedzi: sufit jak w CSS, podłoga na wypadek, gdyby nad
// klawiaturą nie zostało praktycznie nic (wtedy lepiej mała przewijalna lista niż brak).
const SUGGEST_MAX_HEIGHT = 240;
const SUGGEST_MIN_HEIGHT = 96;

// Własny dropdown podpowiedzi pod edytorem komórki (Data Validation list).
// Powód istnienia: natywny <datalist> na dotyku kradnie focus z inputa → nasz
// blur zatwierdzał po jednej literze i zamykał edytor. Tu wybór pozycji NIE
// odbiera focusu (pointerdown/touch z flagą „interacting"), więc swobodne
// wpisywanie w trybie podpowiadaj/ostrzegaj jest płynne; tap autouzupełnia.
// Rozróżnia tap od przewijania (jak siatka), żeby scroll listy nie wybierał.
// `options.variant`:
//   "list" (domyślnie) — słownik Data Validation z pliku: lista jest OBOWIĄZKIEM, więc
//        pokazuje się od razu po otwarciu edytora, pokazuje całość i potwierdza dokładne
//        trafienie zielonym ✓ („wpisane zgodnie ze słownikiem").
//   "soft" — podpowiedzi z samej kolumny: to tylko pomoc, nie reguła. Dlatego pojawia się
//        DOPIERO po wpisaniu znaku, pokazuje wyłącznie trafienia (żadnego „cała lista, gdy
//        nic nie pasuje"), nie ma zielonego ✓ (nie ma czego potwierdzać — każda wartość jest
//        dozwolona) i jest wizualnie cichsza. Chodzi o to, żeby ani przez chwilę nie wyglądała
//        jak walidacja, bo walidacja niesie zupełnie inną informację.
function createCellSuggestions(input, values, onPick, options = {}) {
  const soft = options.variant === "soft";
  const minChars = soft ? Math.max(1, options.minChars || 1) : 0;
  const maxItems = soft ? 6 : 50;
  const maxHeight = soft ? 168 : SUGGEST_MAX_HEIGHT;
  const box = document.createElement("div");
  box.className = soft ? "cell-suggest cell-suggest-soft hidden" : "cell-suggest hidden";
  box.setAttribute("role", "listbox");
  document.body.appendChild(box);

  let interacting = false;
  /** @type {number | null} */
  let interactTimer = null;
  const startInteract = () => { interacting = true; if (interactTimer) { clearTimeout(interactTimer); interactTimer = null; } };
  const endInteract = () => { if (interactTimer) clearTimeout(interactTimer); interactTimer = setTimeout(() => { interacting = false; }, 250); };

  // UKŁAD WSPÓŁRZĘDNYCH (to był główny winowajca „podpowiedzi w dziwnym miejscu"):
  // getBoundingClientRect() zwraca pozycję względem WIDOCZNEGO obszaru (visual
  // viewport), ale `position: fixed` iOS kotwiczy do LAYOUT viewportu. Przy otwartej
  // klawiaturze ekranowej te dwa układy rozjeżdżają się dokładnie o
  // visualViewport.offsetTop — zmierzone na iPhonie w symulatorze: lista lądowała
  // 100 px WYŻEJ, niż wyliczył kod, czyli nad komórką zamiast pod nią. Dlatego:
  //   • liczymy wszystko w układzie rect-ów (widoczny obszar = 0 … vv.height),
  //   • a przy zapisie do stylu dodajemy offset visual→layout.
  // Przy okazji ten sam offset naprawia pozycję po pinch-zoomie (offsetLeft/Top).
  //
  // Dalej jak wcześniej: flip nad komórkę, gdy pod nią nie ma miejsca, clamp w osi X,
  // a gdy komórka wyjedzie poza okno tabeli albo pod klawiaturę — lista NIE parkuje
  // się przy krawędzi ekranu, tylko chowa się do czasu powrotu komórki w widok.
  const position = () => {
    const r = input.getBoundingClientRect();
    const vv = window.visualViewport;
    const offX = vv ? vv.offsetLeft : 0;   // korekta visual → layout (fixed)
    const offY = vv ? vv.offsetTop : 0;
    const viewTop = 0;
    const viewBottom = vv ? vv.height : window.innerHeight;
    const viewRight = vv ? vv.width : window.innerWidth;
    const margin = 6;
    // Widoczny kawałek komórki = przecięcie okna tabeli z obszarem nad klawiaturą.
    const clip = tableWrapEl ? tableWrapEl.getBoundingClientRect() : null;
    const visTop = Math.max(viewTop, clip ? clip.top : viewTop);
    const visBottom = Math.min(viewBottom, clip ? clip.bottom : viewBottom);
    const cellVisible = Math.min(r.bottom, visBottom) - Math.max(r.top, visTop) > 6;
    box.classList.toggle("cell-suggest-offscreen", !cellVisible);
    if (!cellVisible) return;
    box.style.minWidth = `${Math.round(r.width)}px`;
    box.style.maxWidth = `${Math.round(Math.max(120, viewRight - margin * 2))}px`;
    // WYSOKOŚĆ DOPASOWANA DO MIEJSCA: klawiatura ekranowa potrafi zostawić nad sobą
    // ~150 px, a lista miała sztywne 240 px — wtedy „nie mieściła się" i była dosuwana
    // do krawędzi widoku, czyli NA komórkę, którą się właśnie edytuje (stąd wrażenie
    // „podpowiedzi pojawiają się w dziwnym miejscu, nie przy komórce"). Teraz zamiast
    // zasłaniać, lista jest po prostu niższa i przewijana w środku.
    const spaceBelow = viewBottom - r.bottom - margin;
    const spaceAbove = r.top - viewTop - margin;
    const room = Math.max(spaceBelow, spaceAbove);
    box.style.maxHeight = `${Math.round(Math.max(SUGGEST_MIN_HEIGHT, Math.min(maxHeight, room)))}px`;
    const boxHeight = box.offsetHeight || 0;
    let top;
    if (spaceBelow >= boxHeight) {
      top = r.bottom + 2;                          // normalnie: pod komórką
    } else if (spaceAbove >= boxHeight) {
      top = r.top - boxHeight - 2;                 // flip: nad komórką
    } else {
      // Skrajna ciasnota (mniej niż SUGGEST_MIN_HEIGHT z obu stron) — wciśnij w widok.
      top = Math.max(viewTop + margin, Math.min(r.bottom + 2, viewBottom - margin - boxHeight));
    }
    const boxWidth = box.offsetWidth || r.width;
    let left = r.left;
    if (left + boxWidth > viewRight - margin) left = viewRight - margin - boxWidth;
    if (left < margin) left = margin;
    box.style.left = `${Math.round(left + offX)}px`;
    box.style.top = `${Math.round(top + offY)}px`;
  };

  const choose = (v) => {
    interacting = false;
    if (typeof onPick === "function") onPick(v);
  };

  let touchStartY = 0, touchMoved = false;
  let itemSeq = 0;
  const makeItem = (v, opts = {}) => {
    const el = document.createElement("div");
    el.className = opts.exact ? "cell-suggest-item cell-suggest-item-exact" : "cell-suggest-item";
    el.id = `cell-suggest-item-${++itemSeq}`;
    el.setAttribute("role", "option");
    if (opts.exact) {
      el.setAttribute("aria-selected", "true");
      const check = document.createElement("span");
      // Wielkość liter zgadza się dokładnie → pełny ✓; dopasowanie tylko bez
      // rozróżniania wielkości liter (np. wpisano "k.nowak", na liście "K.Nowak")
      // → przygaszony ✓ (ta sama konwencja opacity co .cell-suggest-rest niżej) —
      // wciąż poprawne i zaakceptowane przy zapisie (walidacja DV jest case-insensitive),
      // ale subtelny sygnał że wielkość liter różni się od tego co jest w słowniku.
      check.className = opts.caseExact ? "cell-suggest-check" : "cell-suggest-check cell-suggest-check-ci";
      check.textContent = "✓";
      check.setAttribute("aria-hidden", "true");
      el.appendChild(check);
    }
    // Część już wpisana = mocny tekst; reszta „jeszcze nie" = przygaszona zieleń (appendTypedRestLabel).
    appendTypedRestLabel(el, String(v), input.value.trim());
    // mysz/pen: pointerdown preventDefault => input nie traci focusu; wybór na click
    el.addEventListener("pointerdown", (e) => { startInteract(); if (e.pointerType !== "touch") e.preventDefault(); });
    el.addEventListener("pointerup", endInteract);
    el.addEventListener("click", () => choose(v));
    // dotyk: odróżnij tap od scrolla; tap (bez ruchu) wybiera bez gubienia focusu
    el.addEventListener("touchstart", (e) => { startInteract(); touchMoved = false; touchStartY = e.touches[0] ? e.touches[0].clientY : 0; }, { passive: true });
    el.addEventListener("touchmove", (e) => { const y = e.touches[0] ? e.touches[0].clientY : 0; if (Math.abs(y - touchStartY) > 8) touchMoved = true; }, { passive: true });
    el.addEventListener("touchend", (e) => { if (!touchMoved) { e.preventDefault(); choose(v); } else { endInteract(); } }, { passive: false });
    return el;
  };

  // Wartości aktualnie pokazane w liście, W TEJ SAMEJ KOLEJNOŚCI co dzieci .box
  // (dokładne trafienie, jeśli jest, zawsze pierwsze) — używane przez nawigację
  // strzałkami do zmapowania podświetlonego indeksu na wartość do wyboru.
  let currentValues = [];
  let highlightedIndex = -1;

  const applyHighlight = () => {
    const els = Array.from(box.children);
    els.forEach((el, i) => el.classList.toggle("cell-suggest-item-active", i === highlightedIndex));
    input.removeAttribute("aria-activedescendant");
    if (highlightedIndex >= 0 && els[highlightedIndex]) {
      els[highlightedIndex].scrollIntoView({ block: "nearest" });
      input.setAttribute("aria-activedescendant", els[highlightedIndex].id);
    }
  };

  const render = () => {
    const typed = input.value.trim();
    const q = typed.toLowerCase();
    // Tryb „soft": póki nic nie wpisano, nie ma czego podpowiadać — pusty edytor ma
    // zostać pustym edytorem, a nie listą zasłaniającą pół ekranu telefonu.
    if (soft && q.length < minChars) {
      box.replaceChildren();
      currentValues = [];
      highlightedIndex = -1;
      input.removeAttribute("aria-activedescendant");
      box.classList.add("hidden");
      return;
    }
    const starts = [], has = [];
    let exactValue = null;
    let exactCaseMatch = false;
    for (const v of values) {
      const raw = String(v);
      const lv = raw.toLowerCase();
      if (lv === q && q) {
        if (exactValue == null) { exactValue = v; exactCaseMatch = raw.trim() === typed; }
        continue;
      }
      if (!q || lv.startsWith(q)) starts.push(v);
      else if (lv.includes(q)) has.push(v);
    }
    let rest = starts.concat(has);
    // Brak JAKIEGOKOLWIEK dopasowania (np. wartość SPOZA listy lub literówka),
    // a nie jest to dokładne trafienie → pokaż CAŁĄ listę (wtedy podpowiedź jest
    // najpotrzebniejsza: user widzi z czego wybierać). W trybie „soft" odwrotnie:
    // nie ma trafień = nie ma podpowiedzi. Wyrzucanie całej kolumny pod palec, gdy
    // ktoś wpisuje nową wartość, to dokładnie ten szum, którego ma nie być.
    if (!rest.length && exactValue == null && !soft) rest = values.slice();
    if (soft) {
      // Dokładnie wpisana wartość nie jest tu niczym do potwierdzenia (to nie słownik),
      // więc zamiast zielonego kafelka po prostu nie ma jej na liście.
      exactValue = null;
      rest = rest.slice(0, maxItems);
    } else {
      rest = rest.slice(0, exactValue != null ? 49 : 50);
    }

    box.replaceChildren();
    currentValues = [];
    highlightedIndex = -1; // lista się zmieniła (nowy znak wpisany) → zdejmij starą podpowiedź klawiaturową
    input.removeAttribute("aria-activedescendant");
    // Dokładnie wpisana wartość z listy → osobna pozycja z ✓ na górze zamiast
    // całkiem chowanego dropdownu: potwierdza „to jest poprawne i kompletne",
    // przydatne przy szybkim wpisywaniu żeby nie gubić ostatniej litery.
    // Inne dopasowania (np. dłuższa wartość zaczynająca się tak samo) zostają
    // widoczne pod spodem — nic nie znika, tylko dochodzi potwierdzenie.
    if (exactValue != null) {
      box.appendChild(makeItem(exactValue, { exact: true, caseExact: exactCaseMatch }));
      currentValues.push(exactValue);
    }
    rest.forEach((v) => { box.appendChild(makeItem(v)); currentValues.push(v); });
    if (exactValue == null && !rest.length) { box.classList.add("hidden"); return; }
    box.classList.remove("hidden");
    position();
  };

  // Nawigacja ↑↓ po podpowiedziach — TYLKO gołe strzałki, bez modyfikatorów.
  // Shift+strzałki są już zajęte (przejście edycji do sąsiedniej komórki, patrz
  // openCellEditor), a same ↑↓ w jednowierszowym <input> i tak nic sensownego
  // domyślnie nie robią, więc to bezpieczne miejsce do przejęcia. Enter wybiera
  // podświetloną pozycję TYLKO gdy faktycznie coś jest podświetlone (strzałką) —
  // bez nawigacji Enter zatwierdza wpisany tekst jak dotychczas (bez zmian).
  const onKeydown = (e) => {
    if (e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    if (options.idle?.()) return; // nowy wpis: strzałka go kończy, jak w Excelu; z listy wybiera się po F2
    if (box.classList.contains("hidden") || !currentValues.length) return;
    if (e.key === "ArrowDown") {
      e.preventDefault();
      highlightedIndex = highlightedIndex < 0 ? 0 : (highlightedIndex + 1) % currentValues.length;
      applyHighlight();
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      highlightedIndex = highlightedIndex < 0 ? currentValues.length - 1 : (highlightedIndex - 1 + currentValues.length) % currentValues.length;
      applyHighlight();
    } else if (e.key === "Enter" && highlightedIndex >= 0) {
      e.preventDefault();
      e.stopImmediatePropagation(); // nie pozwól zewnętrznemu handlerowi commit() też zadziałać na Enter
      choose(currentValues[highlightedIndex]);
    }
  };

  const onInput = () => render();
  const onScroll = () => { if (!box.classList.contains("hidden")) position(); };
  input.addEventListener("keydown", onKeydown);
  input.addEventListener("input", onInput);
  // Capture na dokumencie zamiast listenera na samej tabeli: komórkę rusza NIE TYLKO
  // scroll #tableWrap, ale też scroll CAŁEJ STRONY (na iOS klawiatura ekranowa sama
  // dosuwa pole edycji — to scroll dokumentu, nie tabeli) i scroll paneli bocznych.
  // Scroll nie bąbelkuje, więc jedyny sposób na „każdy scroller" to faza capture.
  document.addEventListener("scroll", onScroll, { capture: true, passive: true });
  window.addEventListener("resize", onScroll, { passive: true });
  // visualViewport (klawiatura ekranowa wjeżdża/wyjeżdża) NIE odpala zawsze
  // window.resize na iOS — bez tego lista po otwarciu klawiatury zostawała
  // pozycjonowana względem starej (wyższej) wysokości widoku i „uciekała" pod nią.
  const vv = window.visualViewport;
  if (vv) {
    vv.addEventListener("resize", onScroll);
    vv.addEventListener("scroll", onScroll);
  }

  // STRAŻNIK POZYCJI (rAF): komórkę na telefonie ruszają też rzeczy, które nie dają
  // ŻADNEGO zdarzenia scroll/resize — zwijany nagłówek hero, dojeżdżająca animacja
  // klawiatury, przeliczenie layoutu po obrocie, smooth scrollIntoView z „trzymaj
  // pole nad klawiaturą". Bez tego lista zostawała w starym miejscu i wracała pod
  // komórkę dopiero, gdy palec ruszył tabelą (zdarzenie scroll). Koszt: jedno
  // getBoundingClientRect na klatkę i TYLKO gdy otwarty jest edytor z listą;
  // position() woła się dopiero, gdy prostokąt faktycznie się zmienił.
  let watchRaf = 0;
  let watchKey = "";
  const watch = () => {
    watchRaf = 0;
    if (!box.isConnected) return;
    if (!box.classList.contains("hidden")) {
      const r = input.getBoundingClientRect();
      const vv = window.visualViewport;
      // W kluczu WSZYSTKO, od czego zależy position() — także okno tabeli (potrafi
      // urosnąć/zmaleć bez ruchu komórki, np. gdy zwija się nagłówek hero).
      const c = tableWrapEl ? tableWrapEl.getBoundingClientRect() : null;
      const key = `${Math.round(r.top)}|${Math.round(r.left)}|${Math.round(r.width)}|`
        + `${vv ? Math.round(vv.offsetTop) : 0}|${vv ? Math.round(vv.offsetLeft) : 0}|`
        + `${Math.round(vv ? vv.height : window.innerHeight)}|${Math.round(vv ? vv.width : window.innerWidth)}|`
        + `${c ? Math.round(c.top) : 0}|${c ? Math.round(c.bottom) : 0}`;
      if (key !== watchKey) { watchKey = key; position(); }
    }
    watchRaf = requestAnimationFrame(watch);
  };
  watchRaf = requestAnimationFrame(watch);

  render();

  return {
    isInteracting: () => interacting,
    destroy() {
      if (interactTimer) clearTimeout(interactTimer);
      if (watchRaf) cancelAnimationFrame(watchRaf);
      input.removeEventListener("keydown", onKeydown);
      input.removeEventListener("input", onInput);
      document.removeEventListener("scroll", onScroll, { capture: true });
      window.removeEventListener("resize", onScroll);
      if (vv) {
        vv.removeEventListener("resize", onScroll);
        vv.removeEventListener("scroll", onScroll);
      }
      box.remove();
    },
  };
}

function formatDateForEdit(d) {
  const pad = (n) => String(n).padStart(2, "0");
  const base = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  if (d.getHours() || d.getMinutes() || d.getSeconds()) {
    return `${base} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  }
  return base;
}

// ── „Wklej" w PUSTEJ komórce (tylko dotyk) ──────────────────────────────────
//
// Po co dokładnie tu i nigdzie indziej. W komórce Z TREŚCIĄ tekst zaznacza się sam przy
// otwarciu edytora, więc systemowe menu („Wytnij | Kopiuj | Wklej") wychodzi po zwykłym
// tapnięciu w tekst — i niczego własnego tam nie trzeba. W PUSTEJ nie ma czego zaznaczyć,
// więc ten sam tap nie robi nic; menu wychodzi dopiero po PRZYTRZYMANIU, a tego gestu
// nie widać. Wywołać menu z kodu się NIE DA (to gest systemowy), więc pusta komórka
// dostaje jeden własny przycisk. Obie drogi działają równolegle: przytrzymanie → menu
// systemowe, tap → ten przycisk.
//
// Znika, gdy tylko w polu pojawi się cokolwiek — bo od tego momentu działa już ścieżka
// systemowa i drugi przycisk byłby dokładnie tym dublowaniem, którego nie chcemy.
function createEmptyCellPaste(input) {
  if (!CELL_ACTIONS_ENABLED) return null;   // patrz przełącznik w core.js
  if (!cellTapCoarseMQ || !cellTapCoarseMQ.matches) return null;

  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "empty-cell-paste hidden";
  btn.textContent = t("cellActionPaste");

  let interacting = false;
  /** @type {number | null} */
  let interactTimer = null;
  const startInteract = () => {
    interacting = true;
    if (interactTimer) { clearTimeout(interactTimer); interactTimer = null; }
  };
  const endInteract = () => {
    if (interactTimer) clearTimeout(interactTimer);
    interactTimer = setTimeout(() => { interacting = false; }, 250);
  };

  let running = false;
  const doPaste = async () => {
    if (running) return;
    running = true;
    setTimeout(() => { running = false; }, 300);
    try {
      const got = await readClipboardTsv();
      if (!got) { toast(t("clipboardUnavailable"), "warning"); return; }
      if (!input.value && swbPasteIsCells(got.text) && activeCellEditor && activeCellEditor.input === input) {
        activeCellEditor.close();
        await pasteClipboardToSelection({ got });
        return;
      }
      // Do POLA wkleja się jedna wartość, nie siatka — z wielokomórkowego schowka
      // bierzemy pierwszą komórkę, zamiast wsypywać do jednej komórki tabulatory.
      const text = swbPasteFieldText(String(got.text).split(/\r?\n/)[0].split("\t")[0]);
      if (!text) return;
      input.value = text;
      input.setSelectionRange(text.length, text.length);
      input.dispatchEvent(new Event("input", { bubbles: true }));
    } finally {
      if (input.isConnected) input.focus();
      endInteract();
    }
  };

  // Tapnięcie NIE MOŻE odebrać focusu polu — blur edytora zatwierdza i zamyka edycję,
  // więc bez tej ochrony „Wklej" zamykałby to, do czego wkleja (ta sama sztuczka,
  // co w createCellSuggestions).
  btn.addEventListener("pointerdown", (e) => { startInteract(); if (e.pointerType !== "touch") e.preventDefault(); });
  btn.addEventListener("pointerup", endInteract);
  btn.addEventListener("touchstart", () => startInteract(), { passive: true });
  btn.addEventListener("touchend", (e) => { e.preventDefault(); doPaste(); }, { passive: false });
  btn.addEventListener("click", () => doPaste());
  document.body.appendChild(btn);

  // Kotwica przy komórce (nie przy klawiaturze): iOS dokłada nad klawiaturą własny pasek
  // formularza, którego wysokości nie widać w żadnym API — zmierzone na symulatorze,
  // element kotwiczony „nad klawiaturą" lądował pod nią.
  const position = () => {
    if (btn.classList.contains("hidden")) return;
    const r = input.getBoundingClientRect();
    const vv = window.visualViewport;
    const offX = vv ? vv.offsetLeft : 0;
    const offY = vv ? vv.offsetTop : 0;
    const viewRight = vv ? vv.width : window.innerWidth;
    const viewBottom = vv ? vv.height : window.innerHeight;
    const clip = tableWrapEl ? tableWrapEl.getBoundingClientRect() : null;
    const visTop = Math.max(0, clip ? clip.top : 0);
    const visBottom = Math.min(viewBottom, clip ? clip.bottom : viewBottom);
    const cellVisible = Math.min(r.bottom, visBottom) - Math.max(r.top, visTop) > 6;
    btn.classList.toggle("is-offscreen", !cellVisible);
    if (!cellVisible) return;
    const h = btn.offsetHeight || 32;
    const w = btn.offsetWidth || 70;
    let top = r.top + (r.height - h) / 2;
    top = Math.max(visTop + 4, Math.min(top, visBottom - h - 4));
    // Domyślnie tuż za prawą krawędzią komórki; gdy tam nie ma miejsca — przy krawędzi widoku.
    const left = Math.min(r.right + 6, viewRight - w - 8);
    btn.style.top = `${Math.round(top + offY)}px`;
    btn.style.left = `${Math.round(Math.max(8, left) + offX)}px`;
  };

  const sync = () => {
    const empty = !input.value;
    btn.classList.toggle("hidden", !empty);
    if (empty) position();
  };
  sync();
  input.addEventListener("input", sync);

  let raf = 0;
  let key = "";
  const watch = () => {
    raf = 0;
    if (!btn.isConnected) return;
    if (!btn.classList.contains("hidden")) {
      const r = input.getBoundingClientRect();
      const vv = window.visualViewport;
      const now = `${Math.round(r.top)}|${Math.round(r.right)}|${vv ? Math.round(vv.offsetTop) : 0}|`
        + `${vv ? Math.round(vv.height) : window.innerHeight}`;
      if (now !== key) { key = now; position(); }
    }
    raf = requestAnimationFrame(watch);
  };
  raf = requestAnimationFrame(watch);

  return {
    isInteracting: () => interacting,
    destroy() {
      if (interactTimer) clearTimeout(interactTimer);
      if (raf) cancelAnimationFrame(raf);
      input.removeEventListener("input", sync);
      btn.remove();
    },
  };
}

// ── Podpowiedzi wartości z KOLUMNY (nie tylko z walidacji listowej) ─────────
//
// Realny problem z telefonu: „szybciej wpiszę tę samą datę piąty raz, niż ją skopiuję".
// Dotąd edytor podpowiadał wyłącznie tam, gdzie plik .xlsx miał regułę Data Validation
// type="list". W zwykłej kolumnie („Data", „Status", „Rejon") nie było nic.
//
// Zasada doboru — dwa różne źródła, bo odpowiadają na dwie różne potrzeby:
//   • OSTATNIO WPISANE w tej kolumnie (pamięć sesji) — to jest lek na powtarzanie
//     tej samej wartości w kolejnych wierszach; działa NAWET gdy kolumna ma same
//     unikaty (np. data dzienna, która dziś powtarza się dwadzieścia razy);
//   • CZĘSTE WARTOŚCI z kolumny — sensowne tylko, gdy kolumna jest „słownikowa"
//     (mało różnych wartości). W kolumnie z nazwiskami lista 50 unikatów to szum,
//     więc jej tam nie pokazujemy.
//
// Nie zgadujemy i nie autouzupełniamy sami — to tylko lista do tapnięcia.
const COL_SUGGEST_MAX = 30;        // dłuższa lista i tak nie mieści się nad klawiaturą
const COL_SUGGEST_RECENT = 8;      // ile „ostatnio wpisanych" trzymamy na kolumnę
const COL_SUGGEST_MAX_DISTINCT = 200;  // powyżej tego kolumna nie jest słownikowa
const COL_SUGGEST_MAX_RATIO = 0.6;     // unikaty/wypełnione — jw.

// Klucz: `arkusz::kolumna`. Pamięć sesji, świadomie nietrwała: „ostatnio wpisane"
// ma znaczyć „przed chwilą", a nie „kiedyś w zeszłym tygodniu".
const colRecentValues = new Map();

function colSuggestKey(colIndex0) {
  return `${currentSheetName || "?"}::${colIndex0}`;
}

function rememberColumnValue(colIndex0, value) {
  const v = String(value ?? "").trim();
  if (!v) return;
  const key = colSuggestKey(colIndex0);
  const list = colRecentValues.get(key) || [];
  const next = [v, ...list.filter((x) => x !== v)].slice(0, COL_SUGGEST_RECENT);
  colRecentValues.set(key, next);
}

// Zwraca listę podpowiedzi albo [] (wtedy edytor nie pokazuje dropdownu).
function buildColumnSuggestions(colIndex0) {
  const recent = colRecentValues.get(colSuggestKey(colIndex0)) || [];
  const src = Array.isArray(baseRows) && baseRows.length ? baseRows : [];
  const counts = new Map();
  let filled = 0;
  // Próbkujemy: przy 50 000 wierszy pełny przelot na każde otwarcie edytora byłby
  // widoczny jako zacięcie, a do wykrycia „kolumna słownikowa" próbka wystarcza.
  const step = Math.max(1, Math.floor(src.length / 3000) || 1);
  for (let i = 0; i < src.length; i += step) {
    const raw = cellEditString(src[i], colIndex0);
    const v = String(raw ?? "").trim();
    if (!v) continue;
    filled += 1;
    counts.set(v, (counts.get(v) || 0) + 1);
    if (counts.size > COL_SUGGEST_MAX_DISTINCT * 2) break; // ewidentnie nie słownikowa
  }
  const distinct = counts.size;
  const dictionaryLike = filled > 0
    && distinct <= COL_SUGGEST_MAX_DISTINCT
    && distinct / filled <= COL_SUGGEST_MAX_RATIO;

  const out = [];
  const seen = new Set();
  const push = (v) => { if (v && !seen.has(v)) { seen.add(v); out.push(v); } };
  recent.forEach(push);
  if (dictionaryLike) {
    Array.from(counts.entries())
      .sort((a, b) => b[1] - a[1])
      .forEach(([v]) => { if (out.length < COL_SUGGEST_MAX) push(v); });
  }
  return out.slice(0, COL_SUGGEST_MAX);
}

function cellEditString(row, i) {
  const raw = Array.isArray(row.values) ? row.values[i] : null;
  if (raw == null || raw === "") return "";
  if (raw instanceof Date) return formatDateForEdit(raw);
  // Błąd: SheetJS trzyma w v kod liczbowy (7 = #DIV/0!), wpis z aplikacji — angielski kod.
  // W edytorze nazwa jak w widoku („#DZIEL/0!”) — zatwierdzona bez zmian zostaje błędem.
  if ((typeof raw === "number" || (typeof raw === "string" && raw[0] === "#"))
      && typeof workbook !== "undefined" && workbook && currentSheetName && Number.isFinite(row.rowIndex0)) {
    const cell = workbook.Sheets[currentSheetName]?.[XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + i })];
    if (cell && cell.t === "e") return swbLocalizeCellText(String(cell.w || cell.v), cell, currentLang);
  }
  return String(raw);
}

// Krótki wizualny pulse na komórce po zapisaniu edycji (zob. .cell-saved-pulse w CSS).
// Reflow między usunięciem a dodaniem klasy pozwala animacji odpalić się ponownie,
// gdy ta sama komórka jest edytowana kilka razy z rzędu.
// BEZ `void td.offsetWidth` (2026-10-15): ten trik restartu animacji wymuszał ułożenie
// tabeli w środku zatwierdzania, a WebKit układa CAŁĄ tabelę po zmianie jednej komórki —
// na iPhonie wpis pojawiał się w komórce z wyczuwalnym opóźnieniem (po „OK”, wyborze
// z listy, przy wklejaniu — tu raz na każdą wklejoną komórkę). Trwającą animację cofamy
// do początku przez Web Animations, nową uruchamia sama klasa.
function flashCellSaved(td) {
  if (!td) return;
  const running = typeof td.getAnimations === "function"
    ? td.getAnimations().find((a) => a.animationName === "cellSavedPulse")
    : null;
  if (running) { running.currentTime = 0; running.play(); return; }
  if (td.classList.contains("cell-saved-pulse")) return; // klasa jest, animacja jeszcze nie wystartowała
  td.classList.add("cell-saved-pulse");
  td.addEventListener("animationend", () => td.classList.remove("cell-saved-pulse"), { once: true });
}

// Krótkie "shake" na inpucie edytora, gdy commit zostaje odrzucony (walidacja/formuła).
function shakeCellEditor(input) {
  input.classList.remove("input-shake");
  void input.offsetWidth;
  input.classList.add("input-shake");
  input.addEventListener("animationend", () => input.classList.remove("input-shake"), { once: true });
}

// Tabela zaraz przebuduje wiersze — edytor (pole w komórce) zniknąłby BEZ zatwierdzenia.
// Chrome przy usunięciu aktywnego pola wysyła blur (zatwierdza), ale WebKit (Safari, iPad,
// iPhone) nie: wpis przepadał, a activeCellEditor wskazywał na odłączoną komórkę → żadnej
// komórki nie dało się już edytować aż do przeładowania (znalezione 2026-10-01).
// To zostaje dla poleceń użytkownika. Przerysowanie z tła w trakcie pisania czeka (swbHoldRedraw niżej).
function flushCellEditor() {
  const ed = activeCellEditor;
  if (!ed) return;
  if (ed.input.isConnected) ed.commit();
  if (activeCellEditor === ed) ed.close(); // zatwierdzenie odrzucone (np. walidacja) — bez martwego stanu
}

// PISANIE MA PIERWSZEŃSTWO: rysowanie tabeli usuwa pole z komórki, więc wynik formuły z tła zapisywał „10” w połowie
// wpisu 1037, a dopisane „37” otwierało komórkę od nowa i nadpisywało początek (do v1.16.33). Dopóki ktoś pisze, każde
// rysowanie czeka na koniec wpisu; pytają o to renderActiveTable (table.js) i rebuildCurrentSheetData (workbook.js).
// Czeka też, gdy przycisk albo palec jest wciśnięty nad tabelą: wciśnięcie zapisuje wpis, a rysunek przed puszczeniem
// zabierał klikniętą komórkę, kliknięcie przepadało i następna liczba nadpisywała poprzednią.
let swbHeldRedraw = null; // null | "table" | "rows" (dane arkusza od nowa)
let swbGridPressed = ""; // rodzaj wskaźnika ("mouse", "touch", "pen"); "" = puszczony
function swbHoldRedraw(kind) {
  const ed = activeCellEditor;
  const wait = !!swbGridPressed || swbFillHandle.dragging // uchwyt trzyma wiersze, które zaraz wypełni
    || (!!ed && ed.typing && document.activeElement === ed.input && ed.book === workbook && ed.sheet === currentSheetName);
  if (wait) { if (swbHeldRedraw !== "rows") swbHeldRedraw = kind; return true; }
  // to rysowanie załatwia zaległe; panele mogły się w tym czasie policzyć ze starych wierszy
  if (kind === "rows" && swbHeldRedraw === "rows") scheduleViewRefresh({ analyses: true });
  if (kind === "rows" || swbHeldRedraw === "table") swbHeldRedraw = null;
  return false;
}
function swbDrawHeld() {
  if (!swbHeldRedraw || activeCellEditor || swbGridPressed || swbFillHandle.dragging) return;
  if (swbHeldRedraw === "rows") rebuildCurrentSheetData(); else renderActiveTable();
}
// Chwila przerwy po puszczeniu: zdąży przyjść kliknięcie (po dotyku trochę później) i drugie z dwukliku.
const swbDrawHeldSoon = () => { if (swbHeldRedraw) setTimeout(swbDrawHeld, 250); };
// Po stuknięciu palcem przeglądarka wysyła pointerup, a dopiero potem mousedown (on zapisuje wpis), mouseup i click,
// więc mousedown wstrzymuje rysowanie jeszcze raz.
const swbGridPress = (/** @type {MouseEvent} */ e) => {
  const main = e.button === 0 && !e.ctrlKey; // Control + klik na Macu = menu, puszczenia nie widać
  swbGridPressed = main ? /** @type {PointerEvent} */ (e).pointerType || "mouse" : "";
};
["pointerdown", "mousedown"].forEach((type) => tableEl.addEventListener(type, swbGridPress, true));
const swbGridRelease = (/** @type {Event} */ e) => {
  if (!swbGridPressed || (e.type === "blur" && e.target !== window)) return; // blur pola w komórce też tędy przechodzi
  if (e.type === "pointermove" && /** @type {PointerEvent} */ (e).buttons) return; // ruch bez przycisku = puszczony poza oknem
  // klawisz: po dotyku, którego puszczenia system nie przysłał; mysz zgłosi się sama, a w trakcie jej przeciągania
  // klawisz (np. Shift, Esc) niczego tu nie zmienia
  if (e.type === "keydown" && swbGridPressed === "mouse") return;
  swbGridPressed = "";
  swbDrawHeldSoon();
};
["pointerup", "mouseup", "pointercancel", "pointermove", "keydown", "blur"].forEach((type) => window.addEventListener(type, swbGridRelease, { capture: true, passive: true }));
// Polecenie z przycisku, który nie zabiera polu fokusu (wstążka przy klawiaturze telefonu), rysuje od razu, jak dotąd.
document.addEventListener("pointerdown", (e) => {
  const ed = activeCellEditor;
  if (ed && !ed.td.contains(/** @type {Node} */ (e.target)) && /** @type {Element} */ (e.target).closest?.("button, select, input, label, a, summary, [role=button]")) ed.typing = false;
}, true);
document.addEventListener("input", (e) => { if (activeCellEditor && e.target === activeCellEditor.input) activeCellEditor.typing = true; }, true);
// Aplikacja schodzi w tło, a system może ją tam zamknąć: do szkicu (drafts.js) idą edycje razem z niedokończonym wpisem.
// Wpis jest w arkuszu tylko na czas odczytu, więc po powrocie pole jest nietknięte: Esc przywraca starą wartość, a cały
// wpis to jeden krok Cofnij. null = nie ma czego dopisać (brak pola, bez zmian, niedokończona formuła).
function swbOpenEntryEdits() {
  const ed = activeCellEditor;
  if (!ed || !ed.input.isConnected || ed.book !== workbook || ed.sheet !== currentSheetName) return null;
  return undoTrial(ed.write, () => structuredClone(pendingEdits));
}
// Wpis zapisany, bo przewinięto tabelę daleko od niego (virt-rows.js): następny znak dopisuje się do niego, jak w Excelu,
// ale tylko dopóki tej komórki nie widać. Gdy człowiek ją zobaczył, to już zwykła komórka i nowa liczba ją zastępuje.
/** @type {{ at: any, book: any, sheet: string, text: string, content: any } | null} */
let swbLeftEntry = null;
const swbFocusedContent = () => { // formuła, nie jej wynik: ten może dojść z Workera już po przewinięciu
  const cell = workbook?.Sheets[currentSheetName]?.[cfmtActiveCell()?.ref];
  return cell && (cell.f || cell.v);
};
function swbLeaveEntryByScroll() {
  const ed = activeCellEditor;
  if (!ed) return;
  const text = ed.input.value;
  ed.input.blur();
  swbLeftEntry = activeCellEditor || text === ed.base ? null
    : { at: focusedCellState, book: workbook, sheet: currentSheetName, text, content: swbFocusedContent() };
}
function swbForgetSeenEntry() {
  const td = swbLeftEntry && findCellElement(swbLeftEntry.at);
  if (!td) return;
  const cell = td.getBoundingClientRect();
  if (cell.bottom > theadEl.getBoundingClientRect().bottom && cell.top < tableWrapEl.getBoundingClientRect().bottom) swbLeftEntry = null;
}
tableWrapEl.addEventListener("scroll", swbForgetSeenEntry, { passive: true });
// Początek wpisu, do którego dopisuje się znak z klawiatury (bootstrap.js, przed przewinięciem z powrotem); "" = nowy wpis.
function swbTakeLeftEntry() {
  swbForgetSeenEntry();
  const left = swbLeftEntry;
  swbLeftEntry = null;
  return left && left.at === focusedCellState && left.book === workbook && left.sheet === currentSheetName && left.content === swbFocusedContent() ? left.text : "";
}

function openCellEditor(td, options = {}) {
  // edytor odłączony od strony (przebudowa bez zatwierdzenia) = martwy stan — sprzątnij
  if (activeCellEditor && !activeCellEditor.input.isConnected) activeCellEditor.close();
  if (activeCellEditor || !td || td.classList.contains("row-head")) return;
  if (!workbook || !currentDisplayModel) return;
  if (currentDisplayModel.mode !== "wide") {
    toast(t("editWideOnly"), "info");
    return;
  }
  const tr = td.parentElement;
  const rowKey = tr?.dataset.rowKey || "";
  const colIndex0 = parseInt(td.dataset.colIndex || "", 10);
  if (!rowKey || !Number.isFinite(colIndex0)) return;
  const row = getRowByKey(rowKey);
  if (!row) return;
  // podnagłówek to tylko domysł (szare tło, pomijany w analizach) — edycji nie blokuje, jak w Excelu
  if (row.isLongViewRow) {
    toast(t("editBlockedRow"), "info");
    return;
  }
  if (typeof cfmtIsRealCol === "function" && !cfmtIsRealCol(colIndex0)) {
    toast(t("editDerivedCol"), "info");
    return;
  }
  if (typeof swbEditGuard === "function" && !swbEditGuard()) return;
  if (swbUnderMergeRefuse(row.rowIndex0, colIndex0)) return;

  swbLeftEntry = null;
  setFocusedCell(rowKey, colIndex0, { scroll: false, keepLane: true });

  const prevText = td.dataset.fullText != null ? td.dataset.fullText : td.textContent;
  const input = document.createElement("input");
  input.type = "text";
  input.className = "cell-editor";
  input.setAttribute("aria-label", t("editCellAria"));
  const initialChar = options.initialChar;
  // Komórka z formułą: w edytorze formuła (jak w Excelu), nie jej wynik.
  const formulaText = typeof swbFormulaText === "function"
    ? swbFormulaText(currentSheetName, XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + colIndex0 }))
    : null;
  input.value = initialChar != null ? initialChar : (formulaText != null ? formulaText : cellEditString(row, colIndex0));
  // PUSTA KOMÓRKA NA DOTYKU: w komórce z treścią tekst zaznacza się sam, więc systemowe
  // menu („Wklej") wychodzi po zwykłym tapnięciu w tekst. W pustej nie ma czego zaznaczyć
  // i to samo tapnięcie nie robi nic — trzeba PRZYTRZYMAĆ. Sprawdzone na symulatorze
  // iPhone'a: menu jest, tylko pod innym gestem. Zamiast dokładać własny przycisk
  // (dublowałby menu systemowe i zasłaniał komórki) mówimy to wprost w polu —
  // placeholder nie zajmuje ani piksela i znika przy pierwszym znaku.
  // PUSTE POLE = jedyny przypadek, w którym systemowe menu nie wychodzi po zwykłym
  // tapnięciu (nie ma zaznaczonego tekstu, więc iOS nie ma czego pokazać — i NIE DA SIĘ
  // tego wywołać z kodu). Tam, i tylko tam, dokładamy jeden własny przycisk „Wklej".
  // Efekt: pusta komórka ma obie drogi — przytrzymanie daje menu systemowe, tap nasz
  // przycisk. Komórka z treścią nie dostaje nic, bo tam menu jest o jedno tapnięcie
  // i drugi przycisk tylko zasłaniałby dane.
  const emptyPaste = createEmptyCellPaste(input);
  // Wartość wyjściowa — do wykrycia, czy user faktycznie coś zmienił.
  // Start pisaniem (initialChar) traktujemy od razu jako zmianę.
  const baseValue = initialChar != null ? null : input.value;

  // Data Validation (lista jak w Excelu): jeśli komórka ma regułę type="list",
  // pokaż WŁASNY dropdown podpowiedzi (nie natywny <datalist> — ten na dotyku
  // kradnie focus z inputa, przez co blur zatwierdzał już po jednej literze).
  // Tryb rygoru egzekwujemy w commit (stop=blokuj, warning=ostrzeż, info=cicho).
  /** @type {{ values: any[], mode: any, allowBlank: any } | null} */
  let dvRule = null;
  try {
    if (typeof getCellDataValidation === "function") {
      dvRule = getCellDataValidation(currentSheetName, row.rowIndex0, currentStartCol + colIndex0);
    }
  } catch { dvRule = null; }

  td.classList.add("cell-editing");
  td.appendChild(input);
  // commit/close uzupełniane niżej (flushCellEditor potrzebuje ich przy przebudowie tabeli)
  activeCellEditor = { td, input, base: baseValue, typing: true, book: workbook, sheet: currentSheetName, commit: () => {}, close: () => {}, write: () => false };
  // Pasek działań chowa się na czas edycji — i nic go nie zastępuje. W OTWARTYM POLU
  // TEKSTOWYM działa systemowe menu (iOS: tap w zaznaczony tekst → „Wytnij | Kopiuj |
  // Wklej"; Android tak samo), więc własne przyciski byłyby dokładnie tym samym, tylko
  // zasłaniającym komórki. Wyłączone jest wyłącznie zaznaczanie w SIATCE — tam menu
  // systemowego nie ma i tam pracuje pasek „Akcje" pod tabelą.
  updateCellActionBar();

  // Własny popup podpowiedzi (poniżej). Tapnięcie pozycji NIE odbiera focusu
  // inputowi → blur nie zamyka edytora; tap autouzupełnia i zatwierdza.
  // Reguła z pliku ma pierwszeństwo (to słownik narzucony przez autora arkusza).
  // Dopiero gdy jej nie ma, podpowiadamy wartości z samej kolumny — ostatnio wpisane
  // i, jeśli kolumna jest słownikowa, te najczęstsze.
  const suggestValues = (dvRule && dvRule.values.length)
    ? dvRule.values
    : buildColumnSuggestions(colIndex0);
  const dvSuggest = suggestValues.length
    ? createCellSuggestions(
      input,
      suggestValues,
      (v) => { input.value = v; commit(null); },
      dvRule && dvRule.values.length ? {} : { variant: "soft", minChars: 1, idle: () => entering },
    )
    : null;
  if (dvSuggest) input.classList.add("cell-editor-has-list");

  // Tryby Excela: wpis zaczęty pisaniem kończy zwykła strzałka, a po F2, dwukliku albo kliknięciu w pole rusza ona kursorem.
  // options.entry: puste pole otwarte przez aplikację do nowego wpisu (nowy wiersz, nowa kolumna), nie do poprawiania.
  let entering = initialChar != null || (!!options.entry && input.value === "");
  input.addEventListener("mousedown", () => { entering = false; });
  let finished = false;
  let blurred = false;
  const close = () => {
    if (finished) return;
    finished = true;
    if (blurred) swbDrawHeldSoon(); else if (swbHeldRedraw) queueMicrotask(swbDrawHeld);
    if (dvSuggest) dvSuggest.destroy();
    if (emptyPaste) emptyPaste.destroy();
    input.remove();
    td.classList.remove("cell-editing");
    activeCellEditor = null;
    queueMicrotask(cfRepaintAfterEdit); // kolory reguł, które czekały na zamknięcie pola (Shift+strzałka, potem Escape)
    queueMicrotask(swbDrafts.entryClosed);
    sheetEditUi.entryClosed();
    updateCellActionBar();
  };
  // Czy wartość spełnia regułę z listą (bez wielkości liter, jak w Excelu).
  const dvAllows = (parsed) => {
    const str = !parsed || parsed.value == null ? "" : String(parsed.value).trim();
    if (!dvRule) return true;
    return str === "" ? dvRule.allowBlank : dvRule.values.some((v) => String(v).trim().toLowerCase() === str.toLowerCase());
  };
  // Sam zapis do arkusza, bez zamykania pola i bez komunikatów (dla szkicu, swbOpenEntryEdits). false = nie ma czego zapisać.
  const write = () => {
    if (baseValue != null && input.value === baseValue) return false;
    const parsed = parseCellInput(input.value, row.rowIndex0, colIndex0);
    if (parsed && parsed.type === "formula") return swbFormulaCommit(row, colIndex0, input.value, { silent: true }) === "ok";
    if (dvRule && dvRule.mode === "stop" && !dvAllows(parsed)) return false;
    updateSheetCell(row.rowIndex0, colIndex0, parsed);
    return true;
  };
  const commit = (move) => {
    if (finished) return;
    // Brak zmian (np. samo przejechanie Shift+strzałką przez komórkę) = nie
    // przepisuj komórki: zachowaj jej formatowanie i nie ustawiaj "dirty".
    // Po prostu zamknij i ewentualnie przejdź dalej.
    if (baseValue != null && input.value === baseValue) {
      close();
      if (move) {
        withDeferredCellScroll(() => swbMoveAfterEntry(rowKey, colIndex0, move));
      }
      updateCellStats();
      return;
    }
    const parsed = parseCellInput(input.value, row.rowIndex0, colIndex0);
    if (parsed && parsed.type === "formula") {
      // Formuła (formula-calc.js): błąd składni zostawia edytor otwarty z komunikatem.
      const prevF = (() => { const x = workbook?.Sheets[currentSheetName][XLSX.utils.encode_cell({ r: row.rowIndex0, c: currentStartCol + colIndex0 })]; return x && x.f ? x.f : null; })();
      const res = typeof swbFormulaCommit === "function" ? swbFormulaCommit(row, colIndex0, input.value) : "error";
      // formuła w kolumnie tabeli Excela → kolumna obliczeniowa (row-grow.js), część automatyczna Cofnij
      if (res === "ok" && typeof swbRowGrow !== "undefined" && swbRowGrow.calcColumn) swbRowGrow.calcColumn(row.rowIndex0, colIndex0, prevF);
      if (res !== "ok") {
        if (res === "skip") toast(t("formulaEditBlocked"), "warning");
        shakeCellEditor(input);
        input.focus();
        return;
      }
      close();
      // Wynik czytamy z AKTUALNEGO obiektu wiersza: zapis formuły unieważnia pamięć wierszy
      // nad nagłówkiem (collectPreHeaderRows), więc przeliczenie odświeża już nowy obiekt.
      const freshRow = getRowByKey(rowKey) || row;
      td.textContent = Array.isArray(freshRow.display) ? freshRow.display[colIndex0] : "";
      if (typeof swbSpill !== "undefined") swbSpill.refreshRow(td.parentElement);
      setDirtyState(true);
      flashCellSaved(td);
      if (move) {
        withDeferredCellScroll(() => swbMoveAfterEntry(rowKey, colIndex0, move));
      }
      updateCellStats();
      return;
    }
    // Egzekwuj regułę Data Validation (lista). stop=blokuj commit, warning=ostrzeż
    // ale przepuść, info=cicho.
    if (dvRule && !dvAllows(parsed)) {
      if (dvRule.mode === "stop") { toast(t("dvRejected"), "warning"); shakeCellEditor(input); input.focus(); return; }
      if (dvRule.mode === "warning") toast(t("dvWarning"), "warning");
    }
    updateSheetCell(row.rowIndex0, colIndex0, parsed);
    const newVal = parsed ? parsed.value : null;
    // „Ostatnio wpisane" zapisujemy w TEJ SAMEJ postaci, w jakiej czyta je
    // buildColumnSuggestions (cellEditString) — inaczej ta sama data raz byłaby
    // „2026-09-21", a raz „Mon Sep 21 2026" i lista dublowałaby pozycje.
    rememberColumnValue(colIndex0, newVal instanceof Date ? formatDateForEdit(newVal) : newVal);
    if (Array.isArray(row.values)) row.values[colIndex0] = newVal;
    if (Array.isArray(row.rawValues)) row.rawValues[colIndex0] = newVal;
    if (Array.isArray(row.display)) row.display[colIndex0] = newVal == null ? "" : toDisplay(newVal);
    if (typeof cfmtRefreshDisplay === "function") cfmtRefreshDisplay(row, colIndex0);
    const display = Array.isArray(row.display) ? row.display[colIndex0] : (newVal == null ? "" : toDisplay(newVal));
    close();
    td.textContent = display;
    if (typeof swbSpill !== "undefined") swbSpill.refreshRow(td.parentElement);
    setDirtyState(true);
    flashCellSaved(td);
    if (move) {
      withDeferredCellScroll(() => swbMoveAfterEntry(rowKey, colIndex0, move));
    }
    updateCellStats();
  };

  if (activeCellEditor && activeCellEditor.input === input) {
    activeCellEditor.commit = () => commit(null);
    activeCellEditor.close = close;
    activeCellEditor.write = write;
  }
  // Klik w pustą komórkę od razu otwiera pole. Dopóki nic w nim nie wpisano, tabela ze schowka idzie do
  // siatki (jak w Excelu), nie jednym napisem do tej komórki.
  input.addEventListener("paste", (e) => {
    const text = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
    if (baseValue !== "" || input.value) return;
    if (!swbPasteIsCells(text)) {
      const own = swbPasteFieldText(text);
      if (own === text) return;
      e.preventDefault();
      input.value = own;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    e.preventDefault();
    close();
    pasteClipboardToSelection({ text });
  });
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.keyCode === 229) return; // klawisz dla składania znaków (IME): Enter wybiera znak, nie kończy wpisu
    const arrow = { ArrowUp: { row: -1 }, ArrowDown: { row: 1 }, ArrowLeft: { col: -1 }, ArrowRight: { col: 1 } }[e.key];
    if (e.key === "Enter") {
      // Enter = zatwierdź i w dół; Shift+Enter = zatwierdź i w górę (jak w Excelu).
      e.preventDefault();
      commit({ row: e.shiftKey ? -1 : 1 });
    } else if (e.key === "Tab") {
      e.preventDefault();
      commit({ col: e.shiftKey ? -1 : 1, tab: true });
    } else if (e.key === "F2") {
      e.preventDefault();
      entering = false;
    } else if (arrow && entering && !e.defaultPrevented && !e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey
      && input.selectionStart === input.value.length && !swbFormulaKeepsArrow(input)) {
      // kursor cofnięty w głąb wpisu (Home, ⌘+←) = poprawianie; defaultPrevented = strzałkę wzięła lista z pliku
      e.preventDefault();
      commit({ ...arrow, arrow: true });
    } else if (e.shiftKey && arrow) {
      // Shift+strzałki = zatwierdź i przenieś EDYCJĘ do sąsiedniej komórki.
      e.preventDefault();
      commit(arrow);
      // Zostań w trybie edycji: otwórz edytor na komórce, do której przeszliśmy.
      // Dzięki temu kolejne Shift+strzałki dalej przesuwają edycję (zamiast wpadać
      // w zaznaczanie zakresu w siatce) i zawsze widać, która komórka jest aktywna.
      if (!activeCellEditor && focusedCellState) {
        const nextTd = findCellElement(focusedCellState);
        if (nextTd) openCellEditor(nextTd, { entry: true });
      }
    } else if (e.key === "Escape") {
      e.preventDefault();
      close();
      td.textContent = prevText;
      if (typeof swbSpill !== "undefined") swbSpill.refreshRow(td.parentElement);
    }
  });
  input.addEventListener("blur", () => {
    // Fokus straciło całe okno (inna aplikacja), nie pole: po powrocie pisze się dalej w tym samym miejscu.
    if (document.activeElement === input) return;
    // Tapnięcie/przewijanie listy podpowiedzi nie może zamykać edytora (na dotyku
    // input chwilowo traci focus) — w trakcie interakcji z popupem pomijamy commit.
    if (dvSuggest && dvSuggest.isInteracting()) return;
    if (emptyPaste && emptyPaste.isInteracting()) return;
    // Pisanie formuły: tap w inną komórkę wstawia jej adres (formula-ui.js), a nie kończy edycji.
    if (typeof swbFormulaPointingUntil === "number" && Date.now() < swbFormulaPointingUntil) {
      setTimeout(() => { if (activeCellEditor && activeCellEditor.input === input) input.focus(); }, 0);
      return;
    }
    // Tap w obrębie TEJ SAMEJ komórki (margines wokół pola) — to nie jest wyjście
    // z edycji. Oddajemy focus polu; zapis nastąpi dopiero przy tapnięciu POZA nią.
    if (Date.now() - lastPointerInEditedCell < 400) {
      // Znacznik ZUŻYWAMY: chroni dokładnie jedno wyjście z pola, to wywołane tym tapnięciem.
      // Bez tego kolejny blur w ciągu tych samych 400 ms (np. natychmiastowe tapnięcie
      // POZA komórką) też zostałby uznany za „tap w komórkę" i zapis by nie nastąpił.
      lastPointerInEditedCell = 0;
      setTimeout(() => { if (activeCellEditor && activeCellEditor.input === input) input.focus(); }, 0);
      return;
    }
    blurred = true;
    commit(null);
  });

  input.focus();
  if (initialChar != null) {
    const end = input.value.length;
    input.setSelectionRange(end, end);
  } else {
    input.select();
  }
}

function onGridCellDblClick(e) {
  const td = gridCellFromEvent(e);
  if (td) openCellEditor(td);
}
tbodyEl.addEventListener("dblclick", onGridCellDblClick);
if (theadEl) theadEl.addEventListener("dblclick", onGridCellDblClick);

[searchQueryEl, searchQuery2El, filterOperatorsEl, filterOperators2El, onlyNonEmptyEl, dateModeEl, dateFromEl, dateToEl, lastDaysEl].forEach((el) => {
  if (!el) return;
  el.addEventListener("input", updateFilterBadge);
  el.addEventListener("change", updateFilterBadge);
});
[dateModeEl, lastDaysEl].forEach((el) => {
  el.addEventListener("change", updateDateChipsActive);
  el.addEventListener("input", updateDateChipsActive);
});

searchQueryEl.addEventListener("input", syncQuickSearchInputs);
// Enter w polu tekstowym panelu Filtry = „Filtruj” (klawiatura iPhone'a pokazuje „Szukaj”, enterkeyhint;
// testerzy AI 2026-12-11: tekst w panelu nie filtrował, a „Filtruj” było daleko w dole)
[searchQueryEl, searchQuery2El].forEach((el) => el && el.addEventListener("keydown", (e) => {
  if (e.key !== "Enter" || e.isComposing || e.shiftKey || swbMod(e)) return;
  e.preventDefault();
  applyFilterBtn.click();
}));
filterModeEl.addEventListener("change", syncQuickSearchModeControls);
filterNegateEl.addEventListener("change", syncQuickSearchModeControls);
if (filterOperatorsEl) {
  filterOperatorsEl.addEventListener("change", syncQuickSearchOperatorsControls);
  // zapamiętaj wybór (pole szybkiego szukania, okienko szukania, panel Filtry) i ustaw go na starcie
  [quickSearchOperatorsEl, quickSearchPopupOperatorsEl, filterOperatorsEl].forEach((el) => el && el.addEventListener("change", () => qsOpsRemember(el.checked)));
  if (qsOpsRemembered()) {
    [quickSearchOperatorsEl, quickSearchPopupOperatorsEl, filterOperatorsEl].forEach((el) => { if (el) el.checked = true; });
    quickSearchOperatorsEnabled = true;
  }
}

maxRowsEl.addEventListener("change", () => {
  saveMaxRowsPreference();
  renderActiveTable();
});

zoomLevelEl.addEventListener("change", () => {
  excelAutoZoomPrev = null; // ręczny wybór zostaje (applyExcelSheetZoom go nie cofnie)
  setTimeout(() => {
    applyZoom();
    if (currentHeaders.length) {
      renderActiveTable();
    } else {
      syncHorizontalScrollbar();
    }
  }, 50);
});

// Widok → „Wiersze nad nagłówkiem” (table.js, punkt A1)
const rowsAboveHeaderToggleEl = document.getElementById("rowsAboveHeaderToggle");
if (rowsAboveHeaderToggleEl) {
  syncRowsAboveHeaderToggle();
  rowsAboveHeaderToggleEl.addEventListener("click", () => {
    setRowsAboveHeaderEnabled(!rowsAboveHeaderEnabled());
    replayPop(rowsAboveHeaderToggleEl, "btn-pop");
    renderActiveTable();
  });
}

if (excelLayoutToggleEl) {
  excelLayoutToggleEl.addEventListener("click", () => {
    setExcelLayoutEnabled(!isExcelLayoutEnabled());
    saveExcelLayoutPreference();
    renderActiveTable();
  });
}

if (langButtons.length) {
  langButtons.forEach((/** @type {HTMLElement} */ button) => {
    button.addEventListener("click", () => {
      const nextLang = button.dataset.lang;
      if (nextLang && nextLang !== currentLang) {
        applyLanguage(nextLang);
      }
    });
  });
}

window.addEventListener("resize", () => {
  updateLangSwitchIndicator();
});

applyLanguage(currentLang);
initIntroSplash();
initTheme();
ensureKeyboardReachable(document); // Safari: przyciski/checkboxy poza Tabem bez jawnego tabindex
refreshQuickSearchSegments();   // iPad: segmenty zamiast <select> (CSS decyduje, czy widoczne)
observeKeyboardReachability();   // …plus kontrolki dosypywane później przez panele analiz
loadMaxRowsPreference();
loadExcelLayoutPreference();
loadCellStylePreferences();
loadRowHeightPreference();
loadColWidthPreference();
attachResizeHandlers();
applyZoom();
updateNetworkBadge();
window.addEventListener("online", updateNetworkBadge);
window.addEventListener("offline", updateNetworkBadge);

if (themeSegEl) {
  themeSegEl.addEventListener("click", (e) => {
    const b = /** @type {HTMLElement | null} */ (/** @type {HTMLElement} */ (e.target).closest("[data-theme-pref]"));
    if (b) applyThemePref(b.dataset.themePref);
  });
  // strzałki w grupie radiowej (jak w każdym segmencie systemowym)
  themeSegEl.addEventListener("keydown", (e) => {
    if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
    const btns = /** @type {HTMLElement[]} */ (Array.from(themeSegEl.querySelectorAll("[data-theme-pref]")));
    const i = btns.findIndex((b) => b.getAttribute("aria-checked") === "true");
    const next = btns[(i + (e.key === "ArrowRight" ? 1 : -1) + btns.length) % btns.length];
    e.preventDefault();
    e.stopPropagation();
    applyThemePref(next.dataset.themePref);
    next.focus();
  });
}

if (brandRefreshBtn) {
  brandRefreshBtn.addEventListener("click", () => {
    if (brandRefreshBtn.classList.contains("is-busy")) return; // drugi klik w trakcie = nic
    // Stan „pracuję" zakładamy SYNCHRONICZNIE w handlerze, żeby zmiana była widoczna
    // w tej samej klatce co tap — reszta (SW, cache, reload) trwa i dotąd nie dawała
    // żadnego znaku życia.
    brandRefreshBtn.classList.add("is-busy");
    brandRefreshBtn.setAttribute("aria-busy", "true");
    hardRefreshApp();
  });

  // (Dawny efekt „rozwijania logo” przy najechaniu zdjęty razem z przeniesieniem
  // przycisku do menu ⋯ — tam to zwykła pozycja menu z podpisem.)
}

// Napis przycisku „Narzędzia” siedzi we własnym <span> — obok jest licznik filtrów,
// więc nie wolno nadpisywać textContent całego przycisku.
function setPanelToggleLabel(open) {
  if (!panelToggle) return;
  const label = panelToggle.querySelector(".panel-toggle-label");
  if (label) label.textContent = open ? t("panelOpen") : t("panelClosed");
  else panelToggle.textContent = open ? t("panelOpen") : t("panelClosed");
}

function toggleSidebar() {
  setSidebarOpen(!isSidebarOpen());
  syncSidebarHandle();
}

function syncSidebarHandle() {
  if (panelToggle) {
    panelToggle.setAttribute("aria-expanded", isSidebarOpen() ? "true" : "false");
    setPanelToggleLabel(isSidebarOpen());
  }
  if (panelHandle) {
    panelHandle.textContent = "";
    panelHandle.setAttribute("aria-expanded", isSidebarOpen() ? "true" : "false");
    panelHandle.setAttribute("aria-label", isSidebarOpen() ? t("sidebarCloseAria") : t("sidebarOpenAria"));
    // cursor-hint zamiast natywnego title — tekst zależny od stanu (schowaj/pokaż)
    panelHandle.setAttribute("data-hint-pl", isSidebarOpen() ? "Schowaj sidebar" : "Wysuń sidebar");
    panelHandle.setAttribute("data-hint-en", isSidebarOpen() ? "Hide the sidebar" : "Open the sidebar");
    panelHandle.style.setProperty("--handle-open-label", `"${t("sidebarHandleLabel")}"`);

    if (isSidebarOpen() && sidebarEl) {
      const rect = sidebarEl.getBoundingClientRect();
      const overlap = 8;
      const nextLeft = Math.max(8, Math.round(rect.right - overlap)); // [EN] Allow tighter edge on narrow viewports; CSS handles closed state
      panelHandle.style.left = `${nextLeft}px`;
    } else {
      panelHandle.style.removeProperty("left"); // [EN] Let .sidebar-handle use fluid clamp() when closed
    }
  }
}

function setReadingMode(enabled) {
  rootEl.classList.toggle("reading", enabled);
  if (readingToggle) readingToggle.setAttribute("aria-pressed", String(enabled));
  if (enabled) {
    if (quickSearchWrap) quickSearchWrap.classList.remove("hidden");
    // Napis stały — stan (wł./wył.) pokazuje sam przełącznik. Wcześniej włączony
    // przycisk zmieniał się na „Tryb standardowy”, czyli pokazywał tryb, w którym NIE jesteś.
    if (readingToggle) readingToggle.textContent = t("readingQuick");
  } else {
    if (quickSearchWrap) quickSearchWrap.classList.add("hidden");
    if (readingToggle) readingToggle.textContent = t("readingQuick");
  }
  syncSidebarHandle();
}

/* ============================================================================
   KLAWIATURA EKRANOWA — trzymaj aktywne pole w widoku (dotyk).
   ----------------------------------------------------------------------------
   PO CO: na telefonie/tablecie klawiatura ekranowa wjeżdża od dołu i potrafi
   zasłonić pole, w którym właśnie piszemy (np. filtr daty nisko w panelu).
   `visualViewport` mówi, jaki fragment strony jest realnie widoczny nad
   klawiaturą — jeśli aktywne pole wpada pod nią (albo nad górną krawędź),
   dosuwamy je do środka widoku.

   ZAKRES: WYŁĄCZNIE dotyk (pointer: coarse). Na desktopie `visualViewport`
   też istnieje, ale klawiatury ekranowej nie ma — bramka na coarse gwarantuje,
   że fokus myszą NIGDY nie wywoła nieoczekiwanego przewijania. No-op tam, gdzie
   API nie ma (starsze WebKile). Nie koliduje z scrollIntoView nawigacji po
   komórkach — tamto reaguje na ruch po siatce, to na otwarcie klawiatury.
   ============================================================================ */
(function () {
  if (!window.visualViewport) return;
  const vv = window.visualViewport;
  var coarse = window.matchMedia && window.matchMedia("(pointer: coarse)");
  function isTouch() { return coarse ? coarse.matches : ("ontouchstart" in window); }

  function isTypeable(el) {
    if (!el) return false;
    var tag = el.tagName;
    return tag === "INPUT" || tag === "TEXTAREA" || el.isContentEditable;
  }

  function keepFocusedVisible() {
    if (!isTouch()) return;
    var el = document.activeElement;
    if (!el || !isTypeable(el)) return;
    var r = el.getBoundingClientRect();
    var top = vv.offsetTop;
    var bottom = vv.offsetTop + vv.height; // dolna krawędź obszaru NAD klawiaturą
    var margin = 16;
    if (r.bottom > bottom - margin || r.top < top + margin) {
      try { el.scrollIntoView({ block: "center", behavior: "smooth" }); } catch (_) {
        el.scrollIntoView(); // fallback bez opcji
      }
    }
  }

  // resize visualViewport = klawiatura wjechała/wyjechała → skoryguj po ułożeniu.
  vv.addEventListener("resize", function () { setTimeout(keepFocusedVisible, 60); });
  // focus w polu: layout klawiatury dojeżdża z opóźnieniem, więc korekta po chwili.
  document.addEventListener("focusin", function (e) {
    if (isTypeable(e.target)) setTimeout(keepFocusedVisible, 300);
  });
})();

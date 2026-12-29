// @ts-check
// report-layout.js — czysta logika układów szerokich tabel w Raporcie i PDF (bez DOM, test: scripts/report-layout-test.js).
//
// Siatka (grid) = to, co ma trafić na papier, już jako tekst:
//   names   nazwy kolumn siatki,
//   rows    [{ cells: string[], no: "12", look? }] — `no` to numer wiersza w arkuszu, look = wygląd komórek z reguł kolorów,
//   fixed   kolumny opisujące wiersz (powtarzane przy podziale wszerz),
//   groups  powtarzające się bloki [{ label, cols }]; cols[i] = kolumna i-tego pola albo -1,
//   fields  nazwy pól bloku („od”, „do”…), rest = kolumny spoza bloków i spoza `fixed`.
// Nic tu nie zakłada nazw kolumn ani tego, że blok to „cykl” — etykiety przychodzą z arkusza.
const SwbReportLayout = (() => {
  const REPEAT_SHARE = 0.38; // powtarzane kolumny nie mogą zająć więcej niż tyle szerokości kartki
  const ROW_NO = -1;         // kolumna z numerem wiersza, gdy nie ma czego powtarzać
  const filled = (s) => String(s ?? "").trim() !== "";
  const sum = (list, f) => list.reduce((acc, x) => acc + f(x), 0);

  // „Q1 Plan” / „Kw1_Kwota” → etykieta „Q1”, pole „Plan” (gdy cały blok ma ten sam przedrostek).
  function prefixLabels(blocks, headers) {
    const out = blocks.map((cols) => {
      const parts = cols.map((c) => /^(.*\D?\d+)[_\-. ]+(\D.*)$/.exec(String(headers[c] ?? "").trim()));
      if (!parts.length || parts.some((p) => !p || p[1] !== parts[0][1])) return null;
      return { label: parts[0][1], fields: parts.map((p) => p[2]) };
    });
    return out.every(Boolean) && new Set(out.map((o) => o.label)).size === out.length ? out : null;
  }

  const blockCols = (b) => (Array.isArray(b.valueIndexes) && b.valueIndexes.length
    ? b.valueIndexes.slice()
    : Array.from({ length: b.endIndex - b.startIndex + 1 }, (_, i) => b.startIndex + i));

  // Numery bloków, które nie wchodzą na siebie. Scalenia w dwóch wierszach nad nagłówkiem dają po dwa
  // bloki na te same kolumny, a każda kolumna ma być na kartce raz.
  function separateBlocks(blocks) {
    const taken = new Set();
    return blocks.map((_, i) => i).filter((i) => {
      const cols = blockCols(blocks[i]).filter((c) => c >= 0);
      if (cols.some((c) => taken.has(c))) return false;
      cols.forEach((c) => taken.add(c));
      return true;
    });
  }

  // Bloki wykryte w arkuszu (detectRepeatingBlocks) → grupy na kartce.
  //   cols      kolumny do pokazania, po kolei; complete = dopełnij blok także kolumnami spoza `cols`
  //             (Raport pomija puste kolumny, ale blok ma zostać cały);
  //   labels    etykiety z arkusza ("" = brak), fallback(n) = nazwa zastępcza, base(h) = nagłówek bez numeru.
  // null = arkusz nie ma co najmniej dwóch grup w wybranych kolumnach.
  function planGroups({ cols, blocks, headers, labels = [], fallback, base, complete = false }) {
    if (!Array.isArray(blocks) || blocks.length < 2) return null;
    const shown = new Set(cols);
    const kept = separateBlocks(blocks);
    const all = kept.map((i) => blockCols(blocks[i]));
    const width = Math.max(...all.map((list) => list.length));
    const usedField = Array.from({ length: width }, (_, i) => all.some((list) => shown.has(list[i])));
    const taken = new Set(all.flat());
    const picked = all
      .map((list, n) => ({
        block: kept[n], // numer z arkusza: po nim idą etykiety i filtry
        no: n + 1,
        cols: Array.from({ length: width }, (_, i) => i).filter((i) => usedField[i])
          .map((i) => (list[i] >= 0 && (complete || shown.has(list[i])) ? list[i] : -1)),
        any: list.some((c) => shown.has(c)),
      }))
      .filter((g) => g.any);
    if (picked.length < 2) return null;
    const real = picked.map((g) => g.cols.filter((c) => c >= 0));
    const prefixed = prefixLabels(real, headers);
    const nameOf = (c) => base(headers[c]) || String(headers[c] ?? "");
    const lead = picked.findIndex((g) => g.cols.every((c) => c >= 0));
    const model = picked[Math.max(0, lead)];
    const fields = model.cols.map((c, i) => {
      if (c < 0) c = picked.map((g) => g.cols[i]).find((x) => x >= 0) ?? -1;
      if (c < 0) return "";
      return prefixed && lead >= 0 ? prefixed[lead].fields[i] : nameOf(c);
    });
    // Scalone etykiety nad RÓŻNYMI kolumnami („Dane osobowe” / „Adres”) to grupy, których nie wolno
    // przecinać, ale nie powtarzający się blok — układ „jako wiersz” nie miałby sensu.
    const repeating = picked.every((g) => g.cols.every((c, i) => c < 0 || nameOf(c) === nameOf(model.cols[i] >= 0 ? model.cols[i] : c)));
    const firstCol = Math.min(...real.flat());
    const loose = cols.filter((c) => !taken.has(c));
    return {
      fixed: loose.filter((c) => c < firstCol),
      rest: loose.filter((c) => c > firstCol),
      groups: picked.map((g, i) => ({
        block: g.block,
        label: labels[g.block] || (prefixed && prefixed[i].label) || fallback(blocks[g.block].order || g.no),
        cols: g.cols,
      })),
      fields,
      repeating,
      labelled: picked.some((g) => !!labels[g.block]),
    };
  }

  // Wspólne słowo z etykiet: „1 Cykl, 2 Cykl” → „Cykl”; „Q1, Q2” i „2024, 2025” → "" (nazwa ogólna).
  function groupWord(labels) {
    const words = labels.map((l) => String(l).replace(/[\d.,:;#()/–-]+/g, " ").replace(/\s+/g, " ").trim());
    const w = words[0] || "";
    if (w.length < 3 || w.length > 18 || words.some((x) => x.toLowerCase() !== w.toLowerCase())) return "";
    return w[0].toUpperCase() + w.slice(1);
  }

  const groupHasData = (row, group) => group.cols.some((c) => c >= 0 && filled(row.cells[c]));

  // „Grupa jako wiersz”: każda wypełniona grupa pozycji = osobny wiersz wąskiej tabeli.
  // Pozycja bez żadnej grupy zostaje jednym wierszem (nic nie znika po cichu). Wiersz podsumowania
  // (row.total) nie rozpada się na grupy — wraca osobno w `totals`.
  /** @param {any} grid @param {{ word: string, skipEmpty?: boolean, accept?: ((row: any, block: any) => boolean) | null }} opts */
  function toLong(grid, { word, skipEmpty = true, accept = null }) {
    const { fixed, rest, groups, fields } = grid;
    const names = [...fixed.map((c) => grid.names[c]), word, ...fields, ...rest.map((c) => grid.names[c])];
    const rows = [];
    const totals = [];
    grid.rows.forEach((row) => {
      if (row.total) { totals.push(row); return; }
      let shown = groups.filter((g) => (!skipEmpty || groupHasData(row, g)) && (!accept || accept(row, g.block)));
      if (!shown.length) shown = [null];
      const look = row.look;
      shown.forEach((g, i) => {
        rows.push({
          look: look && [
            ...fixed.map((c) => look[c]),
            null,
            ...fields.map((_, f) => (g && g.cols[f] >= 0 ? look[g.cols[f]] : null)),
            ...rest.map((c) => (i > 0 ? null : look[c])),
          ],
          no: row.no,
          cont: i > 0,
          more: i < shown.length - 1,
          cells: [
            // Kolejny wiersz tej samej pozycji: krótką wartość powtarzamy (wyszarzoną), długi opis zastępuje strzałka.
            ...fixed.map((c) => (i > 0 && String(row.cells[c]).length > 24 ? "↳" : row.cells[c])),
            g ? g.label : "",
            ...fields.map((_, f) => (g && g.cols[f] >= 0 ? row.cells[g.cols[f]] : "")),
            ...rest.map((c) => (i > 0 ? "" : row.cells[c])),
          ],
        });
      });
    });
    return { names, rows, totals, fixed: names.slice(0, fixed.length + 1).map((_, i) => i), groupCol: fixed.length, groups: null, rest: [], fields: [] };
  }

  // Podsumowanie jako jedno zdanie: „Razem · 1 Cykl: Długość 12 · 2 Cykl: Długość 7”.
  function totalLine(grid, row) {
    const own = [...grid.fixed, ...grid.rest].map((c) => String(row.cells[c]).trim()).filter(Boolean).join(" ");
    const parts = grid.groups.filter((g) => groupHasData(row, g)).map((g) => {
      const vals = grid.fields.map((f, i) => (g.cols[i] >= 0 && filled(row.cells[g.cols[i]]) ? `${f} ${row.cells[g.cols[i]]}` : "")).filter(Boolean);
      return `${g.label}: ${vals.join(", ")}`;
    });
    return [own, ...parts].filter(Boolean).join(" · ");
  }

  // Podział kolumn na pasma wszerz. width(c) = { min, comfy, pref } w px (c może być ROW_NO).
  // Tnie między grupami, a w tabeli bez grup między kolumnami. Zwraca [{ cols, repeat, parts, widths, tight }],
  // parts = [{ label, cols }] w kolejności na kartce (label "" = kolumny spoza grup).
  function planBands(grid, widthOf, avail) {
    const width = grid.groups && grid.repeating ? sameFieldWidth(grid, widthOf) : widthOf;
    const compact = grid.groups
      ? grid.groups.map((g) => ({ label: g.label, cols: g.cols.filter((c) => c >= 0) })).filter((g) => g.cols.length)
      : null;
    const candidates = compact ? grid.fixed : grid.fixed.length ? grid.fixed : [0];
    let used = 0;
    let repeat = candidates.filter((c) => {
      if (used + width(c).comfy > avail * REPEAT_SHARE) return false;
      used += width(c).comfy;
      return true;
    });
    const single = (c) => ({ label: "", cols: [c] });
    const chunks = [
      ...candidates.filter((c) => !repeat.includes(c)).map(single),
      ...(compact || grid.names.map((_, c) => c).filter((c) => !candidates.includes(c)).map(single)),
      ...(compact ? grid.rest.map(single) : []),
    ];
    const pack = () => {
      const room = avail - sum(repeat, (c) => width(c).comfy);
      const bands = [];
      /** @type {any[] | null} */
      let cur = null;
      let left = 0;
      const put = (chunk, w) => {
        if (!cur || w > left) { cur = []; bands.push(cur); left = room; }
        cur.push(chunk);
        left -= w;
      };
      chunks.forEach((chunk) => {
        const comfy = sum(chunk.cols, (c) => width(c).comfy);
        const min = sum(chunk.cols, (c) => width(c).min);
        if (comfy <= room || min <= room || chunk.cols.length === 1) { put(chunk, comfy); return; }
        // Jedna grupa szersza niż cała kartka: cięcie w środku to ostateczność, zawsze z numerem części.
        /** @type {any[][]} */
        const pieces = [[]];
        let w = 0;
        chunk.cols.forEach((c) => {
          if (w && w + width(c).comfy > room) { pieces.push([]); w = 0; }
          pieces[pieces.length - 1].push(c);
          w += width(c).comfy;
        });
        pieces.forEach((cols, i) => put({ label: `${chunk.label} (${i + 1}/${pieces.length})`, cols }, sum(cols, (c) => width(c).comfy)));
      });
      return bands;
    };
    let packed = pack();
    if (packed.length > 1 && !repeat.length) { repeat = [ROW_NO]; packed = pack(); }
    return sizeBands(packed.map((parts) => ({ repeat, parts, cols: [...repeat, ...parts.flatMap((p) => p.cols)] })), width, avail);
  }

  // To samo pole („od”) jest równie szerokie w każdej grupie, więc kolejne pasma wyglądają jednakowo.
  function sameFieldWidth(grid, widthOf) {
    const by = new Map();
    grid.fields.forEach((_, i) => {
      const cols = grid.groups.map((g) => g.cols[i]).filter((c) => c >= 0);
      const all = cols.map(widthOf);
      const max = (k) => Math.max(...all.map((w) => w[k]));
      cols.forEach((c) => by.set(c, { min: max("min"), comfy: max("comfy"), pref: max("pref") }));
    });
    return (c) => by.get(c) || widthOf(c);
  }

  // Szerokości kolumn: od minimalnych w stronę wygodnych, wspólną miarą dla wszystkich pasm —
  // „od” ma tę samą szerokość w pierwszym i w ostatnim paśmie, a ostatnie, krótsze, nie rozciąga się.
  function sizeBands(bands, width, avail) {
    const total = (b, f) => sum(b.cols, f);
    const minOf = (c) => width(c).min;
    const normal = bands.filter((b) => total(b, minOf) <= avail);
    const step = normal.reduce((acc, b) => {
      const extra = total(b, (c) => width(c).pref - width(c).min);
      return extra > 0 ? Math.min(acc, (avail - total(b, minOf)) / extra) : acc;
    }, 1);
    const at = (c) => width(c).min + (width(c).pref - width(c).min) * step;
    const stretch = normal.length ? Math.min(...normal.map((b) => avail / total(b, at))) : 1;
    return bands.map((b) => {
      const over = total(b, minOf) - avail;
      if (over <= 0) return { ...b, widths: b.cols.map((c) => at(c) * stretch), tight: [] };
      // Kolumna szersza niż kartka: tylko ona oddaje szerokość i tylko w niej wolno łamać słowa.
      const widths = b.cols.map(minOf);
      const big = widths.indexOf(Math.max(...widths));
      widths[big] = Math.max(avail * 0.25, widths[big] - over);
      return { ...b, widths, tight: [b.cols[big]] };
    });
  }

  const bandHasData = (row, band) => band.parts.some((p) => p.cols.some((c) => filled(row.cells[c])));

  // „Bloki pod spodem”: które wiersze pokazać w każdym bloku (pierwszy zawsze cały).
  function blockRows(grid, bands, skipEmpty) {
    const all = grid.rows.map((_, i) => i);
    return bands.map((band, b) => (b === 0 || !skipEmpty ? all : all.filter((i) => bandHasData(grid.rows[i], band))));
  }

  // „Podziel na strony”: wiersze tnie się raz, wspólnie dla wszystkich pasm (kartki leżą obok siebie jak
  // w Excelu). heights = wysokość wiersza, first/rest = miejsce na wiersze na 1. i na kolejnych kartkach.
  // Zwraca zakresy [od, do); pusty pierwszy zakres = na 1. kartce nie mieści się ani jeden wiersz.
  function pageChunks(heights, first, rest) {
    const chunks = [];
    let from = 0;
    let left = first;
    heights.forEach((h, i) => {
      if (h > left && (i > from || !chunks.length)) { chunks.push([from, i]); from = i; left = rest; }
      left -= h;
    });
    chunks.push([from, heights.length]);
    return chunks;
  }

  // Kolejność kartek jak w Excelu: najpierw w dół, potem w prawo. Bez pustych kartek dalszych pasm.
  function splitPages(grid, bands, chunks, skipEmpty) {
    const pages = [];
    let skipped = 0;
    bands.forEach((band, b) => chunks.forEach(([from, to]) => {
      if (from === to) return;
      if (b > 0 && skipEmpty && !grid.rows.slice(from, to).some((row) => bandHasData(row, band))) skipped++;
      else pages.push({ band: b, from, to });
    }));
    return { pages, skipped };
  }

  // Nazwa pasma: prawdziwe etykiety grup („1 Cykl – 2 Cykl”), a bez grup zakres kolumn.
  function bandLabel(grid, band, colRange) {
    const labels = band.parts.map((p) => p.label).filter(Boolean);
    if (labels.length) return labels.length === 1 ? labels[0] : `${labels[0]} – ${labels[labels.length - 1]}`;
    const cols = band.parts.flatMap((p) => p.cols);
    if (grid.groups && cols.length <= 3) return cols.map((c) => grid.names[c]).join(", ");
    return colRange(Math.min(...cols) + 1, Math.max(...cols) + 1);
  }

  return { ROW_NO, separateBlocks, planGroups, groupWord, toLong, totalLine, planBands, blockRows, pageChunks, splitPages, bandLabel };
})();
if (typeof module !== "undefined") module.exports = SwbReportLayout;

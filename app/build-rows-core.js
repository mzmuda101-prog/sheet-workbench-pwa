// @ts-check
// [EN] Pure buildRows logic for Web Worker — mirrors table.js buildRows; main thread keeps sync fallback.
(function (global) {
  "use strict";

  const INDEXED_COLORS = [
    "#000000","#FFFFFF","#FF0000","#00FF00","#0000FF","#FFFF00","#FF00FF","#00FFFF",
    "#000000","#FFFFFF","#FF0000","#00FF00","#0000FF","#FFFF00","#FF00FF","#00FFFF",
    "#800000","#008000","#000080","#808000","#800080","#008080","#C0C0C0","#808080",
    "#9999FF","#993366","#FFFFCC","#CCFFFF","#660066","#FF8080","#0066CC","#CCCCFF",
    "#000080","#FF00FF","#FFFF00","#00FFFF","#800080","#800000","#008080","#0000FF",
    "#00CCFF","#CCFFFF","#CCFFCC","#FFFF99","#99CCFF","#FF99CC","#CC99FF","#FFCC99",
    "#3366FF","#33CCCC","#99CC00","#FFCC00","#FF9900","#FF6600","#666699","#969696",
    "#003366","#339966","#003300","#333300","#993300","#993366","#333399","#333333",
    null, null,
  ];

  const THEME_COLORS = [
    "#FFFFFF", "#000000", "#E7E6E6", "#44546A",
    "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000",
    "#5B9BD5", "#70AD47", "#0563C1", "#954F72",
  ];

  // paleta motywu z pliku (jak swbThemeColors w table.js) — ustawiana na starcie buildRowsCore
  let themePalette = THEME_COLORS;
  function paletteFromWorkbook(wb) {
    const scheme = wb && wb.Themes && wb.Themes.themeElements && wb.Themes.themeElements.clrScheme;
    if (!Array.isArray(scheme) || scheme.length < 10) return THEME_COLORS;
    const byName = {};
    scheme.forEach((c) => { if (c && c.name) byName[c.name] = normalizeHexColor(c.rgb); });
    return ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
      .map((n, i) => byName[n] || THEME_COLORS[i]);
  }

  function normalizeHexColor(input) {
    if (!input) return null;
    const raw = String(input).replace(/^#/, "").trim();
    if (/^[A-Fa-f0-9]{8}$/.test(raw)) return `#${raw.slice(2)}`;
    if (/^[A-Fa-f0-9]{6}$/.test(raw)) return `#${raw}`;
    if (/^[A-Fa-f0-9]{3}$/.test(raw)) return `#${raw[0]}${raw[0]}${raw[1]}${raw[1]}${raw[2]}${raw[2]}`;
    return null;
  }

  function applyColorTint(hex, tint) {
    const m = /^#?([0-9a-fA-F]{6})$/.exec(hex || "");
    if (!m || !tint) return hex;
    const num = parseInt(m[1], 16);
    let r = ((num >> 16) & 255) / 255;
    let g = ((num >> 8) & 255) / 255;
    let b = (num & 255) / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    let h = 0, s = 0, l = (max + min) / 2;
    const d = max - min;
    if (d !== 0) {
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    l = Math.min(1, Math.max(0, l));
    let R, G, B;
    if (s === 0) { R = G = B = l; }
    else {
      const hue2rgb = (p, q, t) => {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1 / 6) return p + (q - p) * 6 * t;
        if (t < 1 / 2) return q;
        if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
        return p;
      };
      const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
      const p = 2 * l - q;
      R = hue2rgb(p, q, h + 1 / 3); G = hue2rgb(p, q, h); B = hue2rgb(p, q, h - 1 / 3);
    }
    const toHex = (v) => Math.round(v * 255).toString(16).padStart(2, "0");
    return `#${toHex(R)}${toHex(G)}${toHex(B)}`;
  }

  function colorFromStyleNode(node, resolveTheme = false) {
    if (!node || typeof node !== "object") return null;
    const idx = node.indexed ?? node.Indexed ?? node.index;
    if (Number.isInteger(idx) && idx >= 64) return null;
    const direct = normalizeHexColor(node.rgb ?? node.RGB);
    if (direct) return direct;
    if (resolveTheme) {
      const tint = Number(node.tint ?? node.Tint) || 0;
      // SheetJS zapisuje kolor czcionki z palety jako {index, rgb} i psuje rgb (indexed 2 → "ff00"
      // bez zer, normalizeHexColor go odrzuca), więc wtedy bierzemy numer z palety.
      if (Number.isInteger(idx) && INDEXED_COLORS[idx]) {
        return tint ? applyColorTint(INDEXED_COLORS[idx], tint) : INDEXED_COLORS[idx];
      }
      const themeIdx = node.theme ?? node.Theme;
      if (Number.isInteger(themeIdx) && themePalette[themeIdx]) {
        return applyColorTint(themePalette[themeIdx], tint);
      }
    }
    return normalizeHexColor(node.auto) || null;
  }

  function isDefaultLikeFill(fill, fillColor) {
    if (!fill || typeof fill !== "object") return true;
    const patternType = String(fill.patternType || fill.PatternType || "none").toLowerCase();
    if (!patternType || patternType === "none") return true;
    if (!fillColor) return true;
    const fg = fill.fgColor || fill.FgColor || null;
    const fgIdx = fg && typeof fg === "object" ? (fg.indexed ?? fg.Indexed ?? fg.index) : null;
    const hasExplicitFgColor = !!(
      fg
      && typeof fg === "object"
      && (
        fg.rgb != null
        || fg.RGB != null
        || (Number.isInteger(fgIdx) && fgIdx < 64)
        || fg.theme != null
        || fg.Theme != null
        || fg.tint != null
        || fg.Tint != null
      )
    );
    const normalized = String(fillColor).toUpperCase();
    if (normalized === "#FFFFFF" || normalized === "#FFFFFE" || normalized === "#000000") {
      return !(patternType === "solid" && hasExplicitFgColor);
    }
    return false;
  }

  /** @param {string | null} fontColor @param {Record<string, any> | null} [colorNode] */
  function isDefaultLikeFontColor(fontColor, colorNode = null) {
    if (!fontColor) return true;
    const normalized = String(fontColor).toUpperCase();
    if (normalized !== "#000000" && normalized !== "#FFFFFF") return false;
    if (colorNode && typeof colorNode === "object") {
      const idx = colorNode.indexed ?? colorNode.Indexed ?? colorNode.index;
      const hasExplicitRgb = !!(colorNode.rgb || colorNode.RGB)
        && idx == null
        && colorNode.theme == null && colorNode.Theme == null
        && !colorNode.auto;
      if (hasExplicitRgb) return false;
    }
    return true;
  }

  function isCustomAlignment(alignment) {
    if (!alignment || typeof alignment !== "object") return false;
    const horizontal = String(alignment.horizontal || alignment.Horizontal || "").toLowerCase();
    const vertical = String(alignment.vertical || alignment.Vertical || "").toLowerCase();
    const wrapText = !!(alignment.wrapText || alignment.wrap || alignment.WrapText);
    return !(!horizontal || horizontal === "general") || !(!vertical || vertical === "bottom") || wrapText;
  }

  function hasCustomBorder(border) {
    if (!border || typeof border !== "object") return false;
    return [border.top || border.Top, border.right || border.Right, border.bottom || border.Bottom, border.left || border.Left]
      .some((edge) => {
        const style = String(edge?.style || edge?.Style || "").toLowerCase();
        return !!style && style !== "none";
      });
  }

  function getWorkbookDefaultFontSize(wb) {
    const fonts = wb?.Styles?.Fonts || wb?.Styles?.fonts;
    const f0 = Array.isArray(fonts) ? fonts[0] : null;
    const sz = f0 ? Number(f0.sz ?? f0.Sz ?? f0.size ?? f0.Size) : 0;
    return sz > 0 ? sz : 11;
  }

  // app/excel-fonts.js (importScripts w build-rows-worker.js) — jak table.js
  function excelFontToCssStack(name, bold = false, italic = false) {
    return typeof global.swbExcelFontStack === "function" ? global.swbExcelFontStack(name, bold, italic) : (name ? `"${name}", sans-serif` : "");
  }

  function resolveXfStyleFromIndex(sIdx, wb) {
    if (!Number.isInteger(sIdx) || !wb || !wb.Styles) return null;
    const st = wb.Styles;
    const xfs = st.CellXf || st.CellXfs || st.cellXfs;
    const xf = Array.isArray(xfs) ? xfs[sIdx] : null;
    if (!xf) return null;
    const pick = (a, b) => {
      const v = a ?? b;
      const n = Number(v);
      return Number.isFinite(n) ? n : null;
    };
    const fontId = pick(xf.fontId, xf.fontid);
    const fillId = pick(xf.fillId, xf.fillid);
    const borderId = pick(xf.borderId, xf.borderid);
    const fonts = st.Fonts || st.fonts || [];
    const fills = st.Fills || st.fills || [];
    const borders = st.Borders || st.borders || [];
    return {
      fontId,
      font: fontId != null ? fonts[fontId] : null,
      fill: fillId != null ? fills[fillId] : null,
      border: borderId != null ? borders[borderId] : null,
      alignment: xf.alignment || xf.Alignment || null,
    };
  }

  // Wypełnienie gradientowe z pliku (<gradientFill>, stopnie z łatki SheetJS) → tło CSS.
  // Excel: linear — kąt 0° = od lewej do prawej, rośnie zgodnie z zegarem (CSS: 90° + kąt);
  // path — od prostokąta left/right/top/bottom (0 = róg lewy-górny, 0,5 = środek) na zewnątrz.
  // Kolory 64/65 (auto) = czarny/biały. Zwraca { css, first } albo null.
  function excelGradientCss(gradient) {
    const stops = gradient && Array.isArray(gradient.stops) ? gradient.stops : [];
    if (stops.length < 2) return null;
    const parts = [];
    for (const st of stops) {
      const c = st.color || {};
      const hex = c.indexed === 64 ? "#000000" : c.indexed === 65 ? "#FFFFFF" : colorFromStyleNode(c, true);
      if (!hex) return null;
      parts.push(`${hex} ${Math.round((Number(st.position) || 0) * 100)}%`);
    }
    // kolor „zastępczy” (kontrast tekstu, zaznaczenie) = średnia stopni — przy fiolet→biały tekst ma być
    // czarny jak w Excelu, a nie biały „bo pierwszy kolor jest ciemny”
    const rgb = parts.map((p) => parseInt(p.slice(1, 7), 16));
    const avg = (shift) => Math.round(rgb.reduce((a, v) => a + ((v >> shift) & 255), 0) / rgb.length);
    const first = `#${[16, 8, 0].map((sh) => avg(sh).toString(16).padStart(2, "0")).join("")}`;
    if (gradient.type === "path") {
      const x = Math.round(((gradient.left || 0) + (gradient.right || 0)) * 50);
      const y = Math.round(((gradient.top || 0) + (gradient.bottom || 0)) * 50);
      return { css: `radial-gradient(farthest-corner at ${x}% ${y}%, ${parts.join(", ")})`, first };
    }
    return { css: `linear-gradient(${Math.round(90 + (Number(gradient.degree) || 0))}deg, ${parts.join(", ")})`, first };
  }

  // kopia z table.js (wspólna krawędź = jedna linia, jak w Excelu)
  const BORDER_EDGE_WEIGHT = { hair: 1, dotted: 1, dashDot: 1, dashDotDot: 1, dashed: 2, thin: 2, slantDashDot: 2, mediumDashDotDot: 3, mediumDashDot: 3, mediumDashed: 3, medium: 3, double: 4, thick: 4 };
  function borderEdgeWeight(edge) {
    const s = edge && (edge.style || edge.Style);
    return s && s !== "none" ? (BORDER_EDGE_WEIGHT[s] || 2) : 0;
  }
  function collapseSharedEdges(style, r, c, xfStyleAt) {
    const b = style && style.hasBorder && style.border;
    if (!b || typeof xfStyleAt !== "function") return style;
    const top = b.top || b.Top;
    const left = b.left || b.Left;
    if (!borderEdgeWeight(top) && !borderEdgeWeight(left)) return style;
    const edgeOf = (rr, cc, side) => {
      if (rr < 0 || cc < 0) return null;
      const xf = xfStyleAt(XLSX.utils.encode_cell({ r: rr, c: cc }));
      return xf && xf.border ? (xf.border[side] || xf.border[side[0].toUpperCase() + side.slice(1)]) : null;
    };
    let out = null;
    const wTop = borderEdgeWeight(top);
    if (wTop && borderEdgeWeight(edgeOf(r - 1, c, "bottom")) >= wTop) out = { ...b, top: null, Top: null };
    const wLeft = borderEdgeWeight(left);
    if (wLeft && borderEdgeWeight(edgeOf(r, c - 1, "right")) >= wLeft) out = { ...(out || b), left: null, Left: null };
    return out ? { ...style, border: out, hasBorder: hasCustomBorder(out) } : style;
  }

  // jawna czcionka = domyślna czcionka skoroszytu (Fonts[0]), znana → rysujemy jak bez stylu (kopia z table.js)
  function sameAsWbFont(wb, fontName) {
    const f0 = (wb?.Styles?.Fonts || [])[0];
    const n0 = f0 ? String(f0.name || f0.Name || "") : "";
    if (!n0) return false;
    if (typeof global.swbIsKnownExcelFont === "function" && !global.swbIsKnownExcelFont(n0)) return false;
    return String(fontName).trim().toLowerCase() === n0.trim().toLowerCase();
  }

  /** @param {any} cell @param {any} wb @param {Record<string, any> | null} [xfStyle] */
  function extractCellStyle(cell, wb, xfStyle = null) {
    const cellS = cell && cell.s && typeof cell.s === "object" ? cell.s : null;
    if (!cellS && !xfStyle) return null;
    const cellFillNode = cellS && (cellS.patternType != null || cellS.fgColor || cellS.FgColor)
      ? cellS
      : (cellS?.fill || cellS?.Fill || null);
    const fill = (xfStyle && xfStyle.fill) || cellFillNode || null;
    const border = (xfStyle && xfStyle.border) || cellS?.border || cellS?.Border || null;
    const alignment = (xfStyle && xfStyle.alignment) || cellS?.alignment || cellS?.Alignment || null;
    const rawFont = (xfStyle && xfStyle.font) || cellS?.font || cellS?.Font || null;
    const isDefaultFont = xfStyle ? xfStyle.fontId === 0 : false;
    const font = isDefaultFont ? null : rawFont;
    const defaultFontNode = isDefaultFont ? rawFont : (!xfStyle && cell ? (wb?.Styles?.Fonts || [])[0] : null); // jak table.js
    const defaultFontName = defaultFontNode ? (defaultFontNode.name || defaultFontNode.Name || "") : "";
    const defaultUnknown = !!defaultFontName && typeof global.swbIsKnownExcelFont === "function" && !global.swbIsKnownExcelFont(defaultFontName);
    const fillGradient = fill && fill.gradient ? excelGradientCss(fill.gradient) : null;
    const fillColor = fillGradient ? fillGradient.first : colorFromStyleNode(fill?.fgColor || fill?.FgColor || fill?.bgColor || fill?.BgColor, true);
    const fontColorNode = font?.color || font?.Color || null;
    const fontColor = colorFromStyleNode(fontColorNode, true);
    const hasCustomFill = fillGradient ? true : !isDefaultLikeFill(fill, fillColor);
    const fontColorIsDefaultLike = isDefaultLikeFontColor(fontColor, fontColorNode);
    const hasCustomFontColor = !!fontColor && (!fontColorIsDefaultLike || hasCustomFill);
    const hasCustomAlign = isCustomAlignment(alignment);
    const hasBorder = hasCustomBorder(border);
    const fontName = (font && (font.name || font.Name || font.rFont)) || "";
    const rawFontSize = font ? Number(font.sz ?? font.Sz ?? font.size ?? font.Size) : 0;
    const baseFontSize = getWorkbookDefaultFontSize(wb);
    return {
      fillColor,
      fillGradient: fillGradient ? fillGradient.css : "",
      hasCustomFill,
      fontColor,
      hasCustomFontColor,
      fontColorIsDefaultLike,
      // jawna czcionka = domyślna skoroszytu → jak bez stylu (kopia z table.js)
      fontFamily: fontName && !sameAsWbFont(wb, fontName)
        ? excelFontToCssStack(fontName, !!(font.bold || font.b || font.Bold), !!(font.italic || font.i || font.Italic))
        : (defaultUnknown ? excelFontToCssStack(defaultFontName) : ""),
      fontScale: rawFontSize > 0 && baseFontSize > 0 ? rawFontSize / baseFontSize : 0,
      bold: !!(font && (font.bold || font.b || font.Bold)),
      italic: !!(font && (font.italic || font.i || font.Italic)),
      underline: !!(font && (font.underline || font.u || font.Underline)),
      horizontal: hasCustomAlign ? (alignment?.horizontal || alignment?.Horizontal || "") : "",
      vertical: hasCustomAlign ? (alignment?.vertical || alignment?.Vertical || "") : "",
      wrapText: hasCustomAlign ? !!(alignment && (alignment.wrapText || alignment.wrap || alignment.WrapText)) : false,
      hasBorder,
      border,
    };
  }

  function isMeaningfulSheetCell(cell) {
    if (!cell || typeof cell !== "object") return false;
    if (cell.f) return true;
    if (cell.l && (cell.l.Target || cell.l.target)) return true;
    if (Array.isArray(cell.c) && cell.c.length) return true;
    if (cell.v instanceof Date) return true;
    if (typeof cell.v === "number" && Number.isFinite(cell.v)) return true;
    if (typeof cell.v === "boolean") return true;
    if (typeof cell.v === "string" && cell.v.trim() !== "") return true;
    if (typeof cell.w === "string" && cell.w.trim() !== "") return true;
    return false;
  }

  const BLANK_GRID_COLS = 8;
  function computeEffectiveSheetRange(sheet, headerRow) {
    const fallback = XLSX.utils.decode_range(sheet["!ref"]);
    const headerIndex0 = Math.max(0, (headerRow || 1) - 1);
    let minCol = fallback.e.c;
    let maxCol = fallback.s.c;
    let maxRow = headerIndex0;
    let found = false;
    for (const key in sheet) {
      if (!key || key.charCodeAt(0) === 33) continue;
      const cell = sheet[key];
      if (!isMeaningfulSheetCell(cell)) continue;
      let c = 0;
      let i = 0;
      const len = key.length;
      while (i < len) {
        const ch = key.charCodeAt(i);
        if (ch >= 65 && ch <= 90) { c = c * 26 + (ch - 64); i++; }
        else break;
      }
      if (i === 0 || i === len) continue;
      let r = 0;
      while (i < len) {
        const ch = key.charCodeAt(i);
        if (ch >= 48 && ch <= 57) { r = r * 10 + (ch - 48); i++; }
        else { r = 0; break; }
      }
      if (r <= 0) continue;
      c -= 1;
      r -= 1;
      if (c < minCol) minCol = c;
      if (c > maxCol) maxCol = c;
      if (r >= headerIndex0 && r > maxRow) maxRow = r;
      found = true;
    }
    for (let c = fallback.s.c; c <= fallback.e.c; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: headerIndex0, c })];
      if (!isMeaningfulSheetCell(cell)) continue;
      minCol = Math.min(minCol, c);
      maxCol = Math.max(maxCol, c);
      found = true;
    }
    // pusty arkusz (nowy skoroszyt, nowy arkusz): siatka kilku kolumn do wpisywania, jak w Excelu
    if (!found) return { s: fallback.s, e: { r: fallback.e.r, c: Math.max(fallback.e.c, fallback.s.c + BLANK_GRID_COLS - 1) } };
    const merges = Array.isArray(sheet["!merges"]) ? sheet["!merges"] : [];
    merges.forEach((merge) => {
      if (!merge || !merge.s || !merge.e) return;
      const anchor = sheet[XLSX.utils.encode_cell({ r: merge.s.r, c: merge.s.c })];
      if (!isMeaningfulSheetCell(anchor)) return;
      minCol = Math.min(minCol, merge.s.c);
      maxCol = Math.max(maxCol, merge.e.c);
      if (merge.e.r >= headerIndex0 && merge.e.r - merge.s.r <= 500) maxRow = Math.max(maxRow, merge.e.r);
    });
    return {
      s: { r: fallback.s.r, c: Math.max(fallback.s.c, minCol) },
      e: { r: Math.max(headerIndex0, maxRow), c: Math.max(Math.max(fallback.s.c, minCol), maxCol) },
    };
  }

  function makeHeadersUnique(headers, lang) {
    const label = lang === "en" ? "Column" : "Kolumna";
    const seen = new Map();
    return headers.map((header, index) => {
      const base = String(header || `${label} ${index + 1}`).trim() || `${label} ${index + 1}`;
      const count = seen.get(base) || 0;
      seen.set(base, count + 1);
      return count ? `${base} (${count + 1})` : base;
    });
  }

  function toDisplay(value) {
    if (value === null || value === undefined) return "";
    if (value instanceof Date) {
      const dd = String(value.getDate()).padStart(2, "0");
      const mm = String(value.getMonth() + 1).padStart(2, "0");
      const yy = String(value.getFullYear()).slice(-2);
      return `${dd}-${mm}-${yy}`;
    }
    return String(value);
  }

  const _zHintCache = new Map();
  function hasMonthDayFmtHint(z) {
    if (typeof z !== "string" || !z) return false;
    const cached = _zHintCache.get(z);
    if (cached !== undefined) return cached;
    const res = /(?:mmm|ddd)/i.test(z);
    if (_zHintCache.size >= 512) _zHintCache.clear();
    _zHintCache.set(z, res);
    return res;
  }

  function localizeDisplayedDate(value, shown, cell, locale) {
    if (!shown || typeof shown !== "string") return shown;
    if (!(value instanceof Date) && typeof value !== "number" && typeof value !== "string") return shown;
    const z = cell && typeof cell.z === "string" ? cell.z : "";
    if (!hasMonthDayFmtHint(z) && !/\b(jan|feb|sty|lut|mar|monday|poniedz)/i.test(shown)) {
      return shown;
    }
    let date = value instanceof Date ? value : null;
    if (!date && typeof value === "number" && Number.isFinite(value)) {
      // numer seryjny = czas „ścienny" — lokalna data z komponentów UTC (bez przesunięcia strefy)
      const u = new Date(Math.round((value - 25569 + (value >= 0 && value < 60 ? 1 : 0)) * 86400000)); // 1900: xlsx-patch.js
      date = new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate());
    }
    if (!date || Number.isNaN(date.getTime())) return shown;
    // Własny format z pliku („d/mmm/yyyy” → „17.wrz.2026”) — jak Excel (excel-date-format.js, importScripts).
    if (cell && typeof cell.z === "string" && typeof global.swbExcelMonthDate === "function") {
      const exact = global.swbExcelMonthDate(date, cell.z, locale || "pl-PL");
      if (exact) return exact;
    }
    try {
      return new Intl.DateTimeFormat(locale || "pl-PL", { day: "2-digit", month: "short", year: "2-digit" })
        .format(date).replace(/\.$/g, "").replace(/\s+/g, " ").trim() || shown;
    } catch {
      return shown;
    }
  }

  // Kopia swbLocalizeCellText z workbook.js (wątek roboczy nie ma dostępu do wątku głównego):
  // SSF daje „1,234.50” / TRUE / #DIV/0!, polski Excel pokazuje „1 234,50” / PRAWDA / #DZIEL/0!.
  const _isDateFmtCache = new Map();
  function isDateFormatCode(code) {
    if (typeof code !== "string" || !code || code === "General" || code === "@") return false;
    const cached = _isDateFmtCache.get(code);
    if (cached !== undefined) return cached;
    let res = false;
    try { res = !!(XLSX.SSF && XLSX.SSF.is_date(code)); } catch { res = /[dmyhs]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g, "")); }
    if (_isDateFmtCache.size >= 512) _isDateFmtCache.clear();
    _isDateFmtCache.set(code, res);
    return res;
  }

  // #DIV/0! → #DZIEL/0! — tylko tekst w widoku, cell.w/cell.v zostają angielskie (zapis, formuły).
  const ERR_PL = {
    "#NULL!": "#ZERO!", "#DIV/0!": "#DZIEL/0!", "#VALUE!": "#ARG!", "#REF!": "#ADR!",
    "#NAME?": "#NAZWA?", "#NUM!": "#LICZBA!", "#N/A": "#N/D", "#SPILL!": "#ROZLANIE!", "#CALC!": "#OBL!",
    "#CIRC!": "#CYKL!", "#N/IMPL": "#N/IMPL",
  };

  // Kopia swbLocalizeDateWords z workbook.js — polskie nazwy miesięcy/dni w datach.
  const DATE_WORDS_EN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December",
    "Jan", "Feb", "Mar", "Apr", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday",
    "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
  const DATE_WORDS_PL = ["styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec", "lipiec", "sierpień", "wrzesień", "październik", "listopad", "grudzień",
    "sty", "lut", "mar", "kwi", "cze", "lip", "sie", "wrz", "paź", "lis", "gru",
    "poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota", "niedziela",
    "pon", "wt", "śr", "czw", "pt", "sob", "niedz"];
  const DATE_WORDS_MAP = new Map(DATE_WORDS_EN.map((w, i) => [w, DATE_WORDS_PL[i]]));
  const DATE_WORDS_RE = new RegExp(`\\b(${DATE_WORDS_EN.join("|")})\\b`, "g");
  function localizeDateWords(shown, code) {
    if (typeof shown !== "string" || !/[A-Za-z]/.test(shown)) return shown;
    const lcid = /\[\$[^\]]*-([0-9a-f]+)\]/i.exec(String(code || ""));
    if (lcid && (parseInt(lcid[1], 16) & 0x3ff) !== 0x15) return shown;
    return shown.replace(DATE_WORDS_RE, (w) => DATE_WORDS_MAP.get(w) || w);
  }

  // Kopia SWB_PL_SHORT_DATE z workbook.js: wbudowane 14/22 po polsku („11.12.2026”, „1.05.2026 08:30”).
  const PL_SHORT_DATE = { "m/d/yy": "d\\.mm\\.yyyy", "m/d/yy h:mm": "d\\.mm\\.yyyy hh:mm" };
  const PAD2 = Array.from({ length: 100 }, (_, i) => (i < 10 ? "0" + i : String(i)));
  function plShortDate(cell) {
    let v = cell.v;
    if (v instanceof Date) {
      if (Number.isNaN(v.getTime())) return null;
      const y = v.getFullYear();
      if (y >= 1000 && y <= 9999) {
        const d = v.getDate();
        const m = v.getMonth() + 1;
        if (cell.z === "m/d/yy") return d + "." + PAD2[m] + "." + y;
        if (cell.z === "m/d/yy h:mm") return d + "." + PAD2[m] + "." + y + " " + PAD2[v.getHours()] + ":" + PAD2[v.getMinutes()];
      }
      v = (Date.UTC(v.getFullYear(), v.getMonth(), v.getDate(), v.getHours(), v.getMinutes(), v.getSeconds()) - Date.UTC(1899, 11, 30)) / 86400000;
      if (v >= 1 && v < 61) v -= 1; // fikcyjny 29.02.1900 (opis w xlsx-patch.js)
    }
    if (typeof v !== "number" || !Number.isFinite(v)) return null;
    try { return XLSX.SSF.format(PL_SHORT_DATE[cell.z], v); } catch { return null; }
  }

  function localizeCellText(shown, cell, lang) {
    if (lang === "en" || typeof shown !== "string" || !cell) return shown;
    const t = cell.t;
    if (t === "s" || t === "z") return shown;
    if (t === "b") return cell.v ? "PRAWDA" : "FAŁSZ";
    if (t === "e") return ERR_PL[shown] || shown;
    if (t === "n" || t === "d") {
      if (PL_SHORT_DATE[cell.z] && cell.v != null) {
        const w = plShortDate(cell);
        if (w != null) return w;
      }
      if (isDateFormatCode(cell.z)) return localizeDateWords(shown, cell.z);
    }
    // data w kolumnie 0,00 to też liczba na ekranie (46361,00); data bez formatu zostaje datą
    if ((t !== "n" && !(t === "d" && cell.z && cell.z !== "General")) || !/[.,]/.test(shown)) return shown;
    const out = shown.replace(/\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d*\.\d+/g, (tok) => tok.replace(/,/g, "\u00a0").replace(".", ","));
    // „5” w formacie 0.## to w Excelu „5.”, po polsku „5,”; samo „.” to zero w #.###
    return /[0#?]\.[#?]/.test(cell.z || "") ? out.replace(/(^|\d)\.(?!\d)/, "$1,") : out;
  }

  function buildRowsCore(sheet, headerRow, wb, options) {
    themePalette = paletteFromWorkbook(wb);
    const opts = options || {};
    const displayMode = opts.displayMode || "values";
    const lang = opts.lang || "pl";
    const locale = opts.locale || "pl-PL";
    const styleIndexMap = opts.styleIndexEntries ? new Map(opts.styleIndexEntries) : null;
    const originalRange = XLSX.utils.decode_range(sheet["!ref"]);
    const range = computeEffectiveSheetRange(sheet, headerRow);
    // wiersze i kolumny wstawione w tej sesji są widoczne, choć puste (kopia z table.js buildRows);
    // puste wiersze W ŚRODKU danych są zawsze widoczne, jak w Excelu — tu tylko wydłużamy zakres
    const kept = opts.kept || null;
    if (kept) {
      kept.rows.forEach((r) => { if (r > range.e.r) range.e.r = r; });
      kept.cols.forEach((c) => { if (c < range.s.c) range.s.c = c; if (c > range.e.c) range.e.c = c; });
    }
    const colMeta = sheet["!cols"] || [];
    const rowMeta = sheet["!rows"] || [];
    const merges = Array.isArray(sheet["!merges"]) ? sheet["!merges"] : [];
    const xfStyleAt = (ref) => (styleIndexMap ? resolveXfStyleFromIndex(styleIndexMap.get(ref), wb) : null);
    const xfsArr = wb && wb.Styles ? (wb.Styles.CellXf || wb.Styles.CellXfs || wb.Styles.cellXfs) : null;
    const xfCount = Array.isArray(xfsArr) ? xfsArr.length : 0;
    const xfBaseStyles = new Array(xfCount);
    const xfFills = new Array(xfCount);
    const xfCollapsed = new Array(xfCount * 4);
    const xfTopW = new Uint8Array(xfCount);
    const xfBotW = new Uint8Array(xfCount);
    const xfLeftW = new Uint8Array(xfCount);
    const xfRightW = new Uint8Array(xfCount);
    xfTopW.fill(255);
    function ensureXfStyle(sIdx) {
      const xfStyle = resolveXfStyleFromIndex(sIdx, wb);
      xfFills[sIdx] = xfStyle ? xfStyle.fill : null;
      xfBaseStyles[sIdx] = xfStyle ? extractCellStyle(null, wb, xfStyle) : null;
      const b = xfStyle && xfStyle.border;
      xfTopW[sIdx] = b ? borderEdgeWeight(b.top || b.Top) : 0;
      xfBotW[sIdx] = b ? borderEdgeWeight(b.bottom || b.Bottom) : 0;
      xfLeftW[sIdx] = b ? borderEdgeWeight(b.left || b.Left) : 0;
      xfRightW[sIdx] = b ? borderEdgeWeight(b.right || b.Right) : 0;
    }
    function collapsedXfStyle(sIdx, hideTop, hideLeft) {
      const mask = (hideTop ? 1 : 0) | (hideLeft ? 2 : 0);
      if (mask === 0) return xfBaseStyles[sIdx];
      const slot = sIdx * 4 + mask;
      let cached = xfCollapsed[slot];
      if (cached !== undefined) return cached;
      const base = xfBaseStyles[sIdx];
      const b = base && base.border;
      if (!b) { xfCollapsed[slot] = base; return base; }
      const out = { ...b };
      if (hideTop) { out.top = null; out.Top = null; }
      if (hideLeft) { out.left = null; out.Left = null; }
      cached = { ...base, border: out, hasBorder: hasCustomBorder(out) };
      xfCollapsed[slot] = cached;
      return cached;
    }

    const startCol = range.s.c;
    const colCount = range.e.c - startCol + 1;
    const colLetters = new Array(colCount);
    for (let ci = 0; ci < colCount; ci++) colLetters[ci] = XLSX.utils.encode_col(startCol + ci);
    const leftOfRangeCol = startCol > 0 ? XLSX.utils.encode_col(startCol - 1) : "";
    const prevRowXf = new Int32Array(colCount);
    prevRowXf.fill(-1);

    const rawHeaders = [];
    const headerStyles = [];
    const hdrRowStr = String(headerRow);
    for (let ci = 0; ci < colCount; ci++) {
      const c = startCol + ci;
      const ref = colLetters[ci] + hdrRowStr;
      const cell = sheet[ref];
      const v = cell ? cell.v : null;
      rawHeaders.push(v ? (v instanceof Date ? toDisplay(v) : String(v).trim()) : colLetters[ci]);
      if (styleIndexMap) {
        const sIdx = styleIndexMap.get(ref);
        prevRowXf[ci] = sIdx !== undefined ? sIdx : -1;
      }
      headerStyles.push(wb ? collapseSharedEdges(extractCellStyle(cell, wb, xfStyleAt(ref)), headerRow - 1, c, xfStyleAt) : null);
    }
    const headers = makeHeadersUnique(rawHeaders, lang);
    const duplicateHeaderCount = rawHeaders.length - new Set(rawHeaders).size;
    const rows = [];
    let formulaCount = 0;
    let formulaMissingResultCount = 0;
    let commentCount = 0;
    let hyperlinkCount = 0;
    const modeFormulas = displayMode === "formulas";
    for (let r = headerRow; r <= range.e.r; r++) {
      const rowStr = String(r + 1);
      const values = new Array(colCount);
      const display = new Array(colCount);
      const cellStyles = new Array(colCount);
      let prevXf = leftOfRangeCol && styleIndexMap ? (styleIndexMap.get(leftOfRangeCol + rowStr) ?? -1) : -1;
      for (let ci = 0; ci < colCount; ci++) {
        const c = startCol + ci;
        const ref = colLetters[ci] + rowStr;
        const cell = sheet[ref];
        let v = cell && cell.v !== undefined ? cell.v : null; // pusta komórka z samym formatem (t:"z") = null
        let shown = cell && cell.w ? String(cell.w) : toDisplay(v);
        shown = localizeDisplayedDate(v, shown, cell, locale);
        shown = localizeCellText(shown, cell, lang);
        if (cell && cell.f) {
          formulaCount += 1;
          if (cell.v == null && cell.w == null) formulaMissingResultCount += 1;
        }
        if (cell && Array.isArray(cell.c) && cell.c.length) commentCount += 1;
        if (cell && cell.l && (cell.l.Target || cell.l.target)) hyperlinkCount += 1;
        if (modeFormulas && cell && cell.f) {
          v = "=" + cell.f;
          shown = v;
        }
        values[ci] = v;
        display[ci] = shown;

        let style = null;
        const sIdx = styleIndexMap ? (styleIndexMap.get(ref) ?? -1) : -1;
        const topXf = prevRowXf[ci];
        prevRowXf[ci] = sIdx;
        if (wb) {
          if (sIdx >= 0 && sIdx < xfCount) {
            if (xfTopW[sIdx] === 255) ensureXfStyle(sIdx);
            if (!cell || !cell.s || cell.s === xfFills[sIdx]) {
              const base = xfBaseStyles[sIdx];
              if (!base || !base.hasBorder || (xfTopW[sIdx] === 0 && xfLeftW[sIdx] === 0)) {
                style = base;
              } else {
                let hideTop = false;
                const wTop = xfTopW[sIdx];
                if (wTop > 0 && topXf >= 0 && topXf < xfCount) {
                  if (xfTopW[topXf] === 255) ensureXfStyle(topXf);
                  if (xfBotW[topXf] >= wTop) hideTop = true;
                }
                let hideLeft = false;
                const wLeft = xfLeftW[sIdx];
                if (wLeft > 0 && prevXf >= 0 && prevXf < xfCount) {
                  if (xfTopW[prevXf] === 255) ensureXfStyle(prevXf);
                  if (xfRightW[prevXf] >= wLeft) hideLeft = true;
                }
                style = collapsedXfStyle(sIdx, hideTop, hideLeft);
              }
            } else {
              style = collapseSharedEdges(extractCellStyle(cell, wb, xfStyleAt(ref)), r, c, xfStyleAt);
            }
          } else if (cell && cell.s) {
            style = collapseSharedEdges(extractCellStyle(cell, wb, null), r, c, xfStyleAt);
          }
        }
        prevXf = sIdx;
        cellStyles[ci] = style;
      }
      rows.push({ values, display, rawValues: values, rowIndex0: r, cellStyles });
    }
    const colWidths = headers.map((_, i) => colMeta[range.s.c + i] || null);
    const rowHeights = {};
    for (let i = 0; i < rowMeta.length; i++) {
      if (rowMeta[i]) rowHeights[i] = rowMeta[i];
    }
    return {
      headers,
      headerStyles,
      rows,
      startCol: range.s.c,
      merges,
      colWidths,
      rowHeights,
      stats: {
        duplicateHeaderCount,
        formulaCount,
        formulaMissingResultCount,
        commentCount,
        hyperlinkCount,
        mergeRegions: merges.length,
        mergedCells: merges.reduce((sum, merge) => sum + ((merge.e.r - merge.s.r + 1) * (merge.e.c - merge.s.c + 1)), 0),
        hiddenColumns: colMeta.filter((meta) => meta && meta.hidden).length,
        hiddenRows: rowMeta.filter((meta) => meta && meta.hidden).length,
        sourceRange: XLSX.utils.encode_range(originalRange),
        effectiveRange: XLSX.utils.encode_range(range),
      },
    };
  }

  global.buildRowsCore = buildRowsCore;
})(typeof self !== "undefined" ? self : globalThis);

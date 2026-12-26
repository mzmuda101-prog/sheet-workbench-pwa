// @ts-check
// number-format.js — tekst liczby według formatu Excela („#,##0.00”, „0%”, „0.00E+00”, „0.00;[Red]-0.00”).
//
// Jedno miejsce dla widoku komórek, szybkiego odczytu pliku (xlsx-wasm.js), =TEKST() i =ZAOKR(). Wcześniej
// liczył to SheetJS SSF i osobne skróty na toFixed(): 1,005 w 0,00 dawało 1,00 (Excel: 1,01), −0,004 dawało
// „-0,00” (Excel: 0,00), a „#,##0.##” rzucało wyjątek i komórka traciła format.
//
// Zasady Excela (wyrocznia: 120 tys. odpowiedzi w scripts/fixtures/number-format-excel.json i pełnym zestawie
// Spreadsheet Accuracy Suite): liczba ma 15 cyfr znaczących (remis na 16. cyfrze w stronę zera), dopiero one
// zaokrąglają się do miejsc z formatu, połówki od zera; minus znika, gdy na ekranie zostały same zera.
// Daty, godziny, ułamki (# ?/?), General i tekst: format() oddaje je SSF bez zmian.
// Wynik jest amerykański („1,234.50”); na polski zamienia go swbLocalizeCellText albo TEKST().

(function (root) {
  "use strict";

  // Liczba tak, jak widzi ją Excel: { neg, d: 15 cyfr, x: wykładnik } = 0,d × 10^(x+1). Zero: same zera.
  function decimal15(/** @type {number} */ v) {
    const a = Math.abs(v);
    let s = a.toExponential(16); // 17 cyfr: o zaokrągleniu do 15 decydują dwie ostatnie
    let e = s.indexOf("e");
    if (s.slice(e - 2, e) === "50") { // możliwy remis: rozstrzyga dokładne rozwinięcie
      s = a.toExponential(99);
      e = s.indexOf("e");
      if (/^50*$/.test(s.slice(16, e))) return { neg: v < 0, d: s[0] + s.slice(2, 16), x: Number(s.slice(e + 1)) };
    }
    s = a.toExponential(14);
    e = s.indexOf("e");
    return { neg: v < 0, d: s[0] + s.slice(2, e), x: Number(s.slice(e + 1)) };
  }

  // Cyfry liczby d×10^x zaokrąglonej (połówki od zera) do `places` miejsc po przecinku, bez przecinka i zer z przodu.
  function roundDigits(/** @type {string} */ d, /** @type {number} */ x, /** @type {number} */ places) {
    const keep = x + places + 1;
    let out;
    if (keep >= d.length) out = d + "0".repeat(keep - d.length);
    else if (keep < 0) return "";
    else {
      out = d.slice(0, keep);
      if (d[keep] >= "5") out = String(Number(out) + 1); // najwyżej 14 cyfr, więc dokładnie
    }
    return out.replace(/^0+/, "");
  }

  function digitsAt(/** @type {number} */ v, /** @type {number} */ pow, /** @type {number} */ places) {
    // zwykła kwota (12,5; 1234,56) mieści się w miejscach formatu: bez rozkładania na cyfry
    if (pow === 0 && places <= 15) {
      const a = Math.abs(v), p = 10 ** places, n = Math.round(a * p);
      if (n < 1e15 && n / p === a) return n === 0 ? "" : String(n);
    }
    const { d, x } = decimal15(v);
    return roundDigits(d, x + pow, places);
  }

  // Liczba zaokrąglona jak w Excelu (podsumowania, które nie mają formatu komórki).
  function round(/** @type {number} */ v, /** @type {number} */ places) {
    if (v === 0) return 0; // -0 wypisałoby się jako „-0”
    if (!Number.isFinite(v)) return v;
    return Number(`${v < 0 ? "-" : ""}${digitsAt(v, 0, places) || 0}e${-places}`) || 0;
  }

  // ── format → sekcje i znaki ─────────────────────────────────────────────────
  function splitSections(/** @type {string} */ code) {
    const out = [""];
    for (let i = 0; i < code.length; i++) {
      const ch = code[i];
      if (ch === ";") { out.push(""); continue; }
      let end = i + 1;
      if (ch === '"') { const j = code.indexOf('"', i + 1); if (j < 0) return null; end = j + 1; }
      else if (ch === "\\" || ch === "_" || ch === "*") end = i + 2;
      out[out.length - 1] += code.slice(i, end);
      i = end - 1;
    }
    return out;
  }

  const COND_RE = /\[(=|>=?|<[>=]?)(-?\d+(?:\.\d*)?)\]/;
  const holds = (/** @type {number} */ v, /** @type {RegExpMatchArray | null} */ m) => {
    if (!m) return false;
    const n = Number(m[2]);
    switch (m[1]) {
      case "=": return v === n;
      case ">": return v > n;
      case "<": return v < n;
      case "<>": return v !== n;
      case ">=": return v >= n;
      default: return v <= n;
    }
  };

  /**
   * Sekcja → znaki do wypisania: tekst, miejsca na cyfry („i” całe, „f” po przecinku, „x” wykładnik), przecinek („p”), znak wykładnika („e”).
   * null = to nie jest sekcja liczbowa (data, ułamek, General, @).
   * @param {string} sec
   */
  function parseSection(sec) {
    /** @type {{ k: string, v: string }[]} */
    const toks = [];
    let ints = 0, places = 0, group = false, pow = 0, point = false, exp = "", commas = 0, tagsOnly = true;
    for (let i = 0; i < sec.length; i++) {
      const ch = sec[i];
      if (ch !== "[") tagsOnly = false;
      if (ch === '"') { const j = sec.indexOf('"', i + 1); toks.push({ k: "t", v: sec.slice(i + 1, j) }); i = j; continue; }
      if (ch === "\\") { toks.push({ k: "t", v: sec[++i] ?? "" }); continue; }
      if (ch === "_") { toks.push({ k: "t", v: " " }); i++; continue; }
      if (ch === "*") { i++; continue; } // wypełnienie kolumny znakiem: w tekście go nie ma
      if (ch === "[") {
        const j = sec.indexOf("]", i);
        if (j < 0) return null;
        const tag = sec.slice(i + 1, j);
        if (/^(h+|m+|s+)$/i.test(tag)) return null; // czas trwania
        if (tag[0] === "$") {
          if (/-(?:sysdate|systime|f[48]00)$/i.test(tag)) return null;
          tagsOnly = false;
          toks.push({ k: "t", v: tag.slice(1).replace(/-.*$/, "") }); // język bywa z myślnikiem: [$€-de-DE]
        }
        i = j;
        continue;
      }
      if (ch === "0" || ch === "#" || ch === "?") {
        if (exp) { toks.push({ k: "x", v: ch }); continue; }
        if (point) { toks.push({ k: "f", v: ch }); places++; }
        else { toks.push({ k: "i", v: ch }); ints++; if (commas) group = true; }
        commas = 0;
        continue;
      }
      // przecinek między cyframi dzieli tysiące, za ostatnią cyfrą dzieli liczbę przez 1000
      if (ch === "," && (ints || places) && !exp) { commas++; continue; }
      if (ch === "." && !point && !exp) { point = true; toks.push({ k: "p", v: "." }); pow -= 3 * commas; commas = 0; continue; }
      if ((ch === "E" || ch === "e") && (sec[i + 1] === "+" || sec[i + 1] === "-") && (ints || places)) {
        exp = sec[++i];
        toks.push({ k: "e", v: ch });
        continue;
      }
      if (ch === "%") { pow += 2; toks.push({ k: "t", v: "%" }); continue; }
      if (ch === "/" && (ints || places)) return null; // ułamek
      if (/[@dmyhsegbDMYHSEGB]/.test(ch) || /^(?:AM\/PM|A\/P)/i.test(sec.slice(i))) return null;
      toks.push({ k: "t", v: ch });
    }
    return { toks, ints, places, group, pow: exp ? 0 : pow - 3 * commas, exp, general: tagsOnly && sec !== "" }; // [Red] bez niczego = Ogólny
  }

  const generalText = (/** @type {number} */ v, /** @type {boolean} */ minus) => (minus ? "-" : "") + Number(Math.abs(v).toPrecision(15));

  /** @param {{ toks: { k: string, v: string }[], ints: number, places: number, group: boolean, pow: number, exp: string, general: boolean }} sec */
  function render(sec, /** @type {number} */ v, /** @type {boolean} */ minus) {
    if (sec.general) return generalText(v, minus);
    const { ints, places, group, exp } = sec;
    let e = 0, digits;
    if (exp) {
      const { d, x } = decimal15(v);
      const step = Math.max(1, ints);
      const at = (/** @type {number} */ k) => Math.floor(k / step) * step;
      e = v === 0 ? 0 : at(x);
      digits = roundDigits(d, x - e, places);
      if (digits.length > step + places) { e += step; digits = roundDigits(d, x - e, places); } // 9,995 → 1,00E+01
    } else digits = digitsAt(v, sec.pow, places);
    const zero = digits === "";
    const all = digits.padStart(places, "0");
    const whole = all.slice(0, all.length - places), frac = places ? all.slice(all.length - places) : "";
    let lastFrac = frac.length;
    while (lastFrac > 0 && frac[lastFrac - 1] === "0") lastFrac--;
    const expDigits = exp ? String(Math.abs(e)) : "";
    let out = minus && !(zero && (ints || places)) ? "-" : "";
    let left = ints, f = 0, xLeft = 0;
    if (exp) for (const t of sec.toks) if (t.k === "x") xLeft++;
    let xFirst = true;
    for (const t of sec.toks) {
      if (t.k === "t") { out += t.v; continue; }
      if (t.k === "p") { out += ints ? "." : `${whole}.`; continue; } // „.00” nie ma miejsca na całe, a Excel je pokazuje
      if (t.k === "i") {
        // cyfry od prawej; pierwsze miejsce bierze wszystkie nadmiarowe z przodu
        let i = left === ints ? Math.max(whole.length, ints) - 1 : left - 1;
        for (; i >= left - 1; i--) {
          const has = i < whole.length;
          if (has) out += whole[whole.length - 1 - i];
          else if (t.v === "0" || (exp && zero)) out += "0";
          else if (t.v === "?") out += " ";
          if (group && i > 0 && i % 3 === 0) out += has || t.v === "0" ? "," : t.v === "?" ? " " : "";
        }
        left--;
        continue;
      }
      if (t.k === "f") {
        if (f < lastFrac || t.v === "0") out += frac[f];
        else if (t.v === "?") out += " ";
        f++;
        continue;
      }
      if (t.k === "e") { out += t.v + (e < 0 ? "-" : exp === "+" ? "+" : ""); continue; }
      if (xFirst && expDigits.length > xLeft) out += expDigits.slice(0, expDigits.length - xLeft);
      xFirst = false;
      if (xLeft <= expDigits.length) out += expDigits[expDigits.length - xLeft];
      else if (t.v === "0") out += "0";
      xLeft--;
    }
    return out;
  }

  /** @returns {((v: number) => string | null) | null} null = format w całości dla SSF */
  function build(/** @type {string} */ code) {
    let secs = splitSections(code);
    if (!secs || secs.length > 4) return null;
    const count = secs.length;
    const hasText = secs[count - 1].replace(/"[^"]*"|\\./g, "").includes("@");
    if (hasText) secs = secs.slice(0, -1); // sekcja tekstu
    if (count === 4) secs = secs.slice(0, 3);
    if (!secs.length) return null;
    const parsed = secs.map((x) => (/general/i.test(x.replace(/"[^"]*"/g, "")) ? null : parseSection(x)));
    if (!parsed.some(Boolean)) return null;
    const n = secs.length;
    const c1 = secs[0].match(COND_RE), c2 = n > 1 ? secs[1].match(COND_RE) : null;
    // Sekcja z warunkiem, który łapie same ujemne ([<0], [<=-1]), sama mówi, że liczba jest ujemna: bez minusa.
    // Pozostałe go pokazują: −5 w „[<100]0.0;0” to „-5.0” (wyrocznia: Excel 16 PL, 2026-12-26, 138 przypadków).
    const onlyNegative = (/** @type {RegExpMatchArray} */ m) => (m[1] === "<" ? Number(m[2]) <= 0 : (m[1] === "<=" || m[1] === "=") && Number(m[2]) < 0);
    return (v) => {
      if (typeof v !== "number" || !Number.isFinite(v)) return null;
      let k = v > 0 || n === 1 ? 0 : v < 0 ? 1 : n > 2 ? 2 : 0;
      let minus = n === 1;
      if (c1 || c2) {
        if (c1 ? holds(v, c1) : v > 0) { k = 0; minus = !c1 || !onlyNegative(c1); }
        else if (n === 1) return generalText(v, v < 0);
        else if (n === 2 && !c2 && c1) { k = 1; minus = c1[1] === "=" || Number(c1[2]) > 0; }
        else if (c2 ? holds(v, c2) : v < 0) { k = 1; minus = !!c2 && !onlyNegative(c2); }
        else if (n > 2) { k = 2; minus = true; }
        else return null;
      }
      const sec = parsed[k];
      return sec ? render(sec, v, v < 0 && minus) : null;
    };
  }

  const cache = new Map();
  /** Formater jednego kodu; null, gdy kod jest dla SSF (data, ułamek, General…). */
  function compile(/** @type {unknown} */ code) {
    if (typeof code !== "string") return null;
    let fn = cache.get(code);
    if (fn === undefined) {
      if (cache.size >= 512) cache.clear();
      cache.set(code, fn = build(code));
    }
    return fn;
  }

  /** Jak SSF.format (też rzuca wyjątek przy nieznanym formacie), ale liczby zaokrągla jak Excel. */
  function format(/** @type {any} */ code, /** @type {any} */ v, /** @type {{ format: (code: any, v: any) => string }} */ ssf) {
    const fn = typeof v === "number" ? compile(code) : null;
    return (fn && fn(v)) ?? ssf.format(code, v);
  }

  const api = { format, compile, round, decimal15 };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.SwbNumberFormat = api;
})(typeof window !== "undefined" ? window : globalThis);
